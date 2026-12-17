' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: PythonExecuteRepairAdvisor.vb
' Purpose: Host-agnostic retry-vs-repair advisor for the python_execute tooling
'          loop. Classifies each python_execute outcome, maintains a compact
'          per-session attempt history with normalized error fingerprints, and
'          annotates the model-facing failure payload with repair guidance so the
'          model stops guessing nonexistent APIs after deterministic errors.
'
' Architecture:
'  - Stateless entry point Annotate(...) is called by every host adapter
'    (Word tooling, Outlook Local Agent, Outlook AutoPilot) right after a
'    python_execute call returns a payload.
'  - Per-session state is keyed on the caller's session object via a
'    ConditionalWeakTable, so no host type has to change and state is released
'    with the session.
'  - Works with the 0.5.0 agent (classifies on error.code / error.source) and
'    an >= 0.5.1 agent (additionally reads error.exceptionType / error.objectType
'    / error.missingAttribute / error.message when present). Unknown extra fields
'    are ignored, so it never breaks on either agent version.
'  - Never throws: on any parsing problem it returns the original payload
'    unchanged, so it can never destabilize a tooling loop.
' =============================================================================


Option Explicit On
Option Strict On
Option Infer On
Imports SharedLibrary.SharedLibrary

Namespace Agents

    ''' <summary>Internal classification of a python_execute outcome, distinct from the agent's raw retryable flag.</summary>
    Public Enum PythonExecuteOutcomeClass
        SUCCESS
        TRANSIENT_FAILURE
        INFRASTRUCTURE_FAILURE
        CODE_REPAIR_REQUIRED
        DIAGNOSTIC_RUN_REQUIRED
        NON_RECOVERABLE_FAILURE
        REPAIR_BUDGET_EXHAUSTED
    End Enum

    ''' <summary>Configurable per-session limits governing automatic continuation.</summary>
    Public NotInheritable Class PythonExecuteRepairLimits
        Public Property MaxTransientRetries As System.Int32 = 2
        ' Broker/worker/protocol infrastructure failures have their own small budget and never consume
        ' code-repair budget. One retry after the initial infrastructure failure is permitted.
        Public Property MaxInfrastructureRetries As System.Int32 = 1
        Public Property MaxCodeRepairs As System.Int32 = 3
        Public Property MaxDiagnosticRuns As System.Int32 = 1
    End Class

    ''' <summary>One recorded attempt in the compact repair history included in every repair prompt.</summary>
    Public NotInheritable Class PythonExecuteAttempt
        Public Property CodeExpression As System.String = System.String.Empty
        Public Property Modification As System.String = System.String.Empty
        Public Property ArgsChanged As System.Boolean
        Public Property ErrorMessage As System.String = System.String.Empty
        Public Property Fingerprint As System.String = System.String.Empty
        Public Property FingerprintChanged As System.Boolean
    End Class

    ''' <summary>Mutable per-session repair state. One instance per tooling-loop session.</summary>
    Public NotInheritable Class PythonExecuteRepairSession
        Public ReadOnly Property Limits As New PythonExecuteRepairLimits()
        Private _attempts As New System.Collections.Generic.List(Of PythonExecuteAttempt)()
        Public ReadOnly Property Attempts As System.Collections.Generic.List(Of PythonExecuteAttempt)
            Get
                Return _attempts
            End Get
        End Property

        Friend Property OutputSource As PythonExecuteRepairAdvisor.RepairSource

        Friend Function CopyHistory() As PythonExecuteRepairSession
            Dim copy As PythonExecuteRepairSession = DirectCast(MemberwiseClone(), PythonExecuteRepairSession)
            copy._attempts = New System.Collections.Generic.List(Of PythonExecuteAttempt)(_attempts)
            Return copy
        End Function
        Public Property TransientRetriesUsed As System.Int32
        Public Property InfrastructureRetriesUsed As System.Int32
        Public Property CodeRepairsUsed As System.Int32
        Public Property DiagnosticRunsUsed As System.Int32
        Public Property SameFingerprintStreak As System.Int32
        Public Property SymbolSwapStreak As System.Int32
        Public Property LastFingerprint As System.String
        Public Property LastCodeHash As System.String
        Public Property LastCodeText As System.String
        Public Property LastSymbol As System.String
        Public Property LastLine As System.Int32
        Public Property LastExceptionType As System.String
        Public Property LastClassification As PythonExecuteOutcomeClass = PythonExecuteOutcomeClass.SUCCESS
        Public Property LastArgsHash As System.String
        ' Signature of the previous SUCCESSFUL run's observable output (published result + output files).
        ' Persisted across ResetSession so a redundant, result-less re-verification run can be detected
        ' without capping how many times Python may legitimately run (skills producing new output differ).
        Public Property LastSuccessObservableSignature As System.String
        ' True once a "reroute to specialized alternative" advisory has been issued for the current task, so the
        ' fallback tool is offered a genuine repair path on any subsequent failure (the alternative was unable to
        ' perform the operation). Reset on success.
        Public Property RerouteToAlternativeOffered As System.Boolean
    End Class

    Public NotInheritable Class PythonExecuteRepairAdvisor
        Public Shared Sub BeginExecution(session As PythonExecuteRepairSession)
            If session IsNot Nothing Then session.OutputSource = Nothing
        End Sub

        ' Capture the authorized source before worker-specific sanitization. A missing
        ' or ambiguous identity never opens a new recovery path.
        Friend Shared Function CaptureInput(files As System.Collections.Generic.List(Of RedInkPythonAgentInputFile),
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object)) As RepairSource
            If files.Count <> 1 OrElse arguments.ContainsKey("stdin") OrElse
               Not arguments.ContainsKey("logical_deliverable_id") OrElse Not arguments.ContainsKey("output_slot_id") Then Return Nothing
            Try
                Dim path = files(0).SourcePath
                If New System.IO.FileInfo(path).Length > 64L * 1024L * 1024L Then Return Nothing
                Return New RepairSource With {.Path = path, .Name = files(0).RelativePath, .Version = TextFileSnapshot.ComputeFileHash(path)}
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("Cannot capture input revision. " & ex.GetType().FullName)
                Return Nothing
            End Try
        End Function

        Friend NotInheritable Class RepairSource
            Friend Path As System.String
            Friend Name As System.String
            Friend Version As System.String
            Friend LogicalId As System.String
            Friend SlotId As System.String
            Friend Code As System.String
            Friend NextFailure As System.Int64
            Friend ContractRevision As System.Int32
        End Class

        ' No script or model-supplied read-only claim crosses this boundary. The host
        ' reads only bounded metadata and leaves the output failure and budgets intact.
        Public Shared Function DescribeOutputFailure(session As PythonExecuteRepairSession,
            state As ToolCallSequencing.ToolingRunState, result As PythonExecuteToolCoreResult,
            metadata As OptionalToolArtifactMetadata, failureCode As System.String, payload As System.String,
            terminal As System.Boolean, log As System.Action(Of System.String)) As System.String
            If session Is Nothing Then Return payload
            session.OutputSource = Nothing
            If terminal OrElse state Is Nothing OrElse result Is Nothing OrElse
               (failureCode <> "OUTPUT_VALIDATION_FAILED" AndAlso failureCode <> "EXPLICIT_ARTIFACT_OUTPUT_COUNT_MISMATCH" AndAlso
                failureCode <> "ARTIFACT_REQUIRED_EFFECT_NOT_VERIFIED") Then Return payload
            Dim source = result.RepairInput
            If source Is Nothing OrElse metadata Is Nothing OrElse Not metadata.ProducesUserDeliverable Then Return payload
            Try
                If Not System.String.Equals(source.Version, TextFileSnapshot.ComputeFileHash(source.Path), System.StringComparison.Ordinal) Then Return payload
                source.LogicalId = metadata.LogicalDeliverableId
                source.SlotId = metadata.OutputSlotId
                source.Code = failureCode
                source.NextFailure = state.FailureSequence + 1
                source.ContractRevision = state.OutputContractRevision
                session.OutputSource = source
                If failureCode <> "EXPLICIT_ARTIFACT_OUTPUT_COUNT_MISMATCH" Then Return payload
                Dim body = Newtonsoft.Json.Linq.JObject.Parse(payload)
                body("host_input_inspection") = FileTools.InspectInput(source.Path)
                body("next_action") = "The host inspected the input without starting another worker. Keep the output contract. For separate read-only checks use inspect_inputs if available. Never drop publication or validation from a repair."
                log?.Invoke("Recovery evidence; phase=input_inspection; success=True")
                Return body.ToString(Newtonsoft.Json.Formatting.None)
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("Input inspection unavailable. " & ex.GetType().FullName)
                log?.Invoke("Recovery evidence; phase=input_inspection; success=False")
                Return payload
            End Try
        End Function

        Public Shared Sub LinkRejectedRepair(session As PythonExecuteRepairSession, state As ToolCallSequencing.ToolingRunState,
            tool As System.String, callId As System.String, arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            log As System.Action(Of System.String))
            If session Is Nothing Then Return
            Dim source = session.OutputSource
            If source Is Nothing OrElse state Is Nothing OrElse arguments Is Nothing OrElse
               source.NextFailure <> state.FailureSequence OrElse source.ContractRevision <> state.OutputContractRevision Then Return
            For Each key In arguments.Keys
                If key <> "code" AndAlso key <> "input_files" AndAlso key <> "timeout_seconds" Then Return
            Next
            Try
                Dim names = PythonExecuteToolCore.GetDeclaredInputFilesForHostVerification(arguments)
                If names.Count <> 1 OrElse Not System.String.Equals(names(0).Replace("/"c, System.IO.Path.DirectorySeparatorChar),
                    source.Name.Replace("/"c, System.IO.Path.DirectorySeparatorChar), System.StringComparison.OrdinalIgnoreCase) Then Return
                Dim current = FileTools.ResolveSelectedFile(names(0))
                If Not System.String.Equals(current, source.Path, System.StringComparison.OrdinalIgnoreCase) OrElse
                   Not System.String.Equals(source.Version, TextFileSnapshot.ComputeFileHash(current), System.StringComparison.Ordinal) Then Return
                Dim linked = state.LinkRejectedOutputAttempt(tool, callId, arguments, source.NextFailure, source.Code,
                    source.LogicalId, source.SlotId, "SUSPICIOUS_REPAIR_REJECTED")
                log?.Invoke("Recovery evidence; phase=output_retry; outputSetBound=" & linked.ToString())
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("Cannot link rejected attempt. " & ex.GetType().FullName)
                log?.Invoke("Recovery evidence; phase=output_retry; outputSetBound=False")
            End Try
        End Sub


        Private Const MaxHistoryEntries As System.Int32 = 6
        Private Const MaxMessageChars As System.Int32 = 300
        Private Const MaxExpressionChars As System.Int32 = 200

        Private Shared ReadOnly SessionsLock As New System.Object()
        Private NotInheritable Class RunHistories
            Public Current As New PythonExecuteRepairSession()
            Public CurrentIsOperation As System.Boolean
            Public ReadOnly ByScope As New System.Collections.Generic.Dictionary(Of System.String, PythonExecuteRepairSession)(System.StringComparer.Ordinal)
        End Class

        Private Shared ReadOnly Sessions As New System.Runtime.CompilerServices.ConditionalWeakTable(Of System.Object, RunHistories)()
        Private Shared ReadOnly FallbackSessionKey As New System.Object()

        Private Sub New()
        End Sub



        ''' <summary>
        ''' Annotates the model-facing python_execute payload with retry-vs-repair semantics and a compact
        ''' attempt history. Safe to call for every outcome (success resets the session). Never throws;
        ''' returns the original payload unchanged when it cannot be parsed or augmented.
        ''' </summary>
        ''' <param name="sessionKey">The tooling-loop session object (e.g. ToolExecutionContext). May be Nothing.</param>
        ''' <param name="arguments">The original python_execute arguments (used to recover the failing source expression).</param>
        ''' <param name="payloadJson">The model-facing JSON payload returned by the core.</param>
        ''' <param name="success">Whether the core reported success.</param>
        Public Shared Function Annotate(
            sessionKey As System.Object,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            payloadJson As System.String,
            success As System.Boolean
        ) As System.String
            Dim ignoredTerminalReason As System.String = Nothing
            Dim ignoredRedundantReason As System.String = Nothing
            Return Annotate(sessionKey, arguments, payloadJson, success, ignoredTerminalReason, ignoredRedundantReason)
        End Function



        ''' <summary>
        ''' Backward-compatible overload that reports, via <paramref name="terminalReason"/>, a non-empty
        ''' reason string when the outcome is terminal (REPAIR_BUDGET_EXHAUSTED or NON_RECOVERABLE_FAILURE).
        ''' Returns an empty reason for success and for recoverable (transient / repair / diagnostic)
        ''' outcomes. Any redundant-success advisory is ignored by this overload.
        ''' </summary>
        Public Shared Function Annotate(
            sessionKey As System.Object,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            payloadJson As System.String,
            success As System.Boolean,
            ByRef terminalReason As System.String
        ) As System.String

            Dim ignoredRedundantSuccessReason As System.String = Nothing
            Return Annotate(sessionKey, arguments, payloadJson, success, terminalReason, ignoredRedundantSuccessReason)
        End Function

        ''' <summary>
        ''' Overload that also reports, via <paramref name="terminalReason"/>, a non-empty reason string when
        ''' the outcome is terminal (REPAIR_BUDGET_EXHAUSTED or NON_RECOVERABLE_FAILURE). Hosts use this to
        ''' stop offering the tool for the current turn (e.g. by requesting no-tool finalization). Returns an
        ''' empty reason for success and for recoverable (transient / repair / diagnostic) outcomes.
        ''' </summary>
        Public Shared Function Annotate(
            sessionKey As System.Object,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            payloadJson As System.String,
            success As System.Boolean,
            ByRef terminalReason As System.String,
            ByRef redundantSuccessReason As System.String
        ) As System.String

            terminalReason = System.String.Empty
            redundantSuccessReason = System.String.Empty

            If System.String.IsNullOrWhiteSpace(payloadJson) Then
                Return payloadJson
            End If

            Try
                Dim session As PythonExecuteRepairSession = GetOrCreateSession(sessionKey)
                Dim payload As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(payloadJson)

                If success Then
                    Dim observableSignature As System.String = ComputeObservableResultSignature(payload)
                    Dim redundantRepeat As System.Boolean =
                        Not System.String.IsNullOrEmpty(observableSignature) AndAlso
                        session.LastSuccessObservableSignature IsNot Nothing AndAlso
                        System.String.Equals(session.LastSuccessObservableSignature, observableSignature, System.StringComparison.Ordinal)

                    ResetSession(session)
                    session.LastSuccessObservableSignature = observableSignature

                    ' Advisory only: never turn a genuine success into a failure and never mark it terminal.
                    ' Only signal when the run reproduced the exact same observable result as the previous
                    ' successful run, i.e. a result-less re-verification loop. Skills that produce new or
                    ' different output have a different signature and are never signalled. The reason string is
                    ' returned so a host MAIN loop can optionally escalate it as a soft finalization nudge; the
                    ' in-payload advisory below is always present regardless of host escalation.
                    If redundantRepeat Then
                        redundantSuccessReason =
                            "The previous python_execute run succeeded but only reproduced the exact same observable result (identical published result and output files) as the run before it. The requested output already exists and has been validated. Do not call python_execute again to re-read or re-verify it. Finalize now and report completion, unless you have a concrete reason to produce a genuinely different or additional result."
                        Return AnnotateRedundantSuccess(payload)
                    End If

                    Return payloadJson
                End If

                Dim errorObj As Newtonsoft.Json.Linq.JObject = TryCast(payload("error"), Newtonsoft.Json.Linq.JObject)
                If errorObj Is Nothing Then
                    Return payloadJson
                End If

                Dim code As System.String = ReadString(errorObj("code"))

                ' Non-Python failures (tool-argument / input-reference errors) must not be routed through the
                ' Python-code repair path, which would wrongly demand a code change. Annotate for argument
                ' correction and return. The Python code was not executed in this case.
                If IsInputOrArgumentFailure(code) Then
                    Return AnnotateArgumentFailure(session, arguments, payload, errorObj, code)
                End If

                Dim exceptionType As System.String = FirstNonEmpty(ReadString(errorObj("exceptionType")), MapExceptionType(code))
                Dim objectType As System.String = FirstNonEmpty(ReadString(errorObj("objectType")), ReadString(errorObj("object_type")))
                Dim agentRetryable As System.Boolean = ReadBoolean(errorObj("retryable"))
                Dim rawMessage As System.String = FirstNonEmpty(ReadString(errorObj("message")), FriendlyForCode(code))

                Dim fileName As System.String = "code.py"
                Dim line As System.Int32 = 0
                Dim symbol As System.String = System.String.Empty
                Dim sourceSymbol As System.String = System.String.Empty
                Dim sourceObj As Newtonsoft.Json.Linq.JObject = TryCast(errorObj("source"), Newtonsoft.Json.Linq.JObject)
                If sourceObj IsNot Nothing Then
                    fileName = FirstNonEmpty(ReadString(sourceObj("file")), "code.py")
                    line = ReadInt(sourceObj("line"))
                    sourceSymbol = ReadString(sourceObj("symbol"))
                End If

                ' Read the enhanced missing-symbol fields independently of error.source so agents that
                ' omit "source" but provide "missingAttribute"/"missing_symbol" are still handled. Legacy
                ' agents (only source.symbol) and agents that provide neither keep their existing behavior.
                symbol = FirstNonEmpty(
                    sourceSymbol,
                    FirstNonEmpty(
                        ReadString(errorObj("missingAttribute")),
                        ReadString(errorObj("missing_symbol"))))

                Dim codeText As System.String = ReadCodeArgument(arguments)

                ' Broker/worker/protocol failures are infrastructure outcomes, not evidence that the submitted
                ' Python program is wrong. Keep them out of the code-repair lineage entirely: do not compare
                ' scripts, do not run destructive-repair heuristics, and do not consume code-repair/diagnostic
                ' budgets. Permit only one bounded infrastructure retry after the initial failure.
                If IsInfrastructureCode(code) Then
                    Dim infrastructureTerminal As System.Boolean =
                        session.InfrastructureRetriesUsed >= session.Limits.MaxInfrastructureRetries
                    session.LastClassification = PythonExecuteOutcomeClass.INFRASTRUCTURE_FAILURE
                    errorObj("retryable") = New Newtonsoft.Json.Linq.JValue(Not infrastructureTerminal)
                    errorObj("repairable") = New Newtonsoft.Json.Linq.JValue(False)

                    Dim infrastructureGuidance As System.String
                    If infrastructureTerminal Then
                        infrastructureGuidance =
                            "The secure Python execution infrastructure failed again after its bounded retry. Do not modify the Python code merely to work around a broker/worker/protocol failure. Stop this Python path and either use a separately authorized execution path when the active workflow permits it, or report the infrastructure block truthfully."
                        terminalReason =
                            "python_execute infrastructure retry budget exhausted (code=" & code & ")."
                    Else
                        session.InfrastructureRetriesUsed += 1
                        infrastructureGuidance =
                            "The secure Python execution infrastructure failed before a trustworthy Python-code outcome was available. Do not change the Python program on account of this failure. Retry the same python_execute request once; if the infrastructure failure persists, stop this Python path rather than entering code-repair iterations."
                    End If

                    Dim infrastructureAdvisor As New Newtonsoft.Json.Linq.JObject(
                        New Newtonsoft.Json.Linq.JProperty("classification", PythonExecuteOutcomeClass.INFRASTRUCTURE_FAILURE.ToString()),
                        New Newtonsoft.Json.Linq.JProperty("worker_outcome_trustworthy", False),
                        New Newtonsoft.Json.Linq.JProperty("code_repair_applicable", False),
                        New Newtonsoft.Json.Linq.JProperty("infrastructure_retries_used", session.InfrastructureRetriesUsed),
                        New Newtonsoft.Json.Linq.JProperty("max_infrastructure_retries", session.Limits.MaxInfrastructureRetries),
                        New Newtonsoft.Json.Linq.JProperty("code_repairs_used", session.CodeRepairsUsed),
                        New Newtonsoft.Json.Linq.JProperty("max_code_repairs", session.Limits.MaxCodeRepairs),
                        New Newtonsoft.Json.Linq.JProperty("guidance", infrastructureGuidance),
                        New Newtonsoft.Json.Linq.JProperty("attempt_history", BuildHistoryJson(session)))
                    errorObj("advisor") = infrastructureAdvisor
                    Return payload.ToString(Newtonsoft.Json.Formatting.None)
                End If

                ' A trustworthy worker/code outcome breaks any prior infrastructure-failure streak.
                session.InfrastructureRetriesUsed = 0

                Dim codeHash As System.String = ComputeHash(codeText)
                Dim expression As System.String = ExtractExpression(codeText, line, symbol)

                Dim fingerprint As System.String = BuildFingerprint(code, fileName, line, symbol, objectType)
                Dim fingerprintChanged As System.Boolean = session.LastFingerprint Is Nothing OrElse
                                                           Not System.String.Equals(session.LastFingerprint, fingerprint, System.StringComparison.Ordinal)

                Dim unchangedResubmission As System.Boolean =
                    session.LastCodeHash IsNot Nothing AndAlso
                    System.String.Equals(session.LastCodeHash, codeHash, System.StringComparison.Ordinal)

                UpdateProgressCounters(session, fingerprint, fingerprintChanged, exceptionType, line, symbol)

                Dim classification As PythonExecuteOutcomeClass = Classify(session, code, exceptionType, objectType, agentRetryable, unchangedResubmission)

                RecordAttempt(session, expression, unchangedResubmission, codeHash, rawMessage, fingerprint, fingerprintChanged)
                AdvanceBudget(session, classification)

                Dim regression As System.String = DetectSuspiciousRepair(session.LastCodeText, codeText)
                Dim repairRejected As System.Boolean = Not System.String.IsNullOrEmpty(regression)

                session.LastFingerprint = fingerprint
                session.LastCodeHash = codeHash
                session.LastCodeText = codeText
                session.LastSymbol = symbol
                session.LastLine = line
                session.LastExceptionType = exceptionType
                session.LastClassification = classification
                session.LastArgsHash = ComputeArgumentsHash(arguments)

                ' Surface a terminal reason so the host loop can stop offering the tool this turn.
                If classification = PythonExecuteOutcomeClass.REPAIR_BUDGET_EXHAUSTED Then
                    terminalReason = "python_execute repair budget exhausted or no progress across attempts (fingerprint=" & fingerprint & ")."
                ElseIf classification = PythonExecuteOutcomeClass.NON_RECOVERABLE_FAILURE Then
                    terminalReason = "python_execute reported a non-recoverable failure (code=" & code & ")."
                ElseIf repairRejected Then
                    ' A destructive/degrading "repair" is rejected outright instead of accepted as progress:
                    ' stop the automatic loop and report, rather than silently continuing with degraded code
                    ' (suppressed errors, removed outputs/validation, dummy results, deleted functionality).
                    terminalReason = "python_execute repair rejected: the proposed change is not a minimal repair (" & regression & ")."
                End If

                ' Override the raw retryable flag: only a genuinely transient outcome may repeat unchanged.
                errorObj("retryable") = New Newtonsoft.Json.Linq.JValue(classification = PythonExecuteOutcomeClass.TRANSIENT_FAILURE)
                errorObj("repairable") = New Newtonsoft.Json.Linq.JValue(
                    (classification = PythonExecuteOutcomeClass.CODE_REPAIR_REQUIRED OrElse
                     classification = PythonExecuteOutcomeClass.DIAGNOSTIC_RUN_REQUIRED) AndAlso
                    Not repairRejected)

                Dim advisor As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("classification", classification.ToString()),
                    New Newtonsoft.Json.Linq.JProperty("exception_type", ToJsonValue(exceptionType)),
                    New Newtonsoft.Json.Linq.JProperty("object_type", ToJsonValue(objectType)),
                    New Newtonsoft.Json.Linq.JProperty("missing_symbol", ToJsonValue(symbol)),
                    New Newtonsoft.Json.Linq.JProperty("fingerprint", fingerprint),
                    New Newtonsoft.Json.Linq.JProperty("fingerprint_changed", fingerprintChanged),
                    New Newtonsoft.Json.Linq.JProperty("unchanged_resubmission", unchangedResubmission),
                    New Newtonsoft.Json.Linq.JProperty("allow_diagnostic_run", classification = PythonExecuteOutcomeClass.DIAGNOSTIC_RUN_REQUIRED),
                    New Newtonsoft.Json.Linq.JProperty("code_repairs_used", session.CodeRepairsUsed),
                    New Newtonsoft.Json.Linq.JProperty("max_code_repairs", session.Limits.MaxCodeRepairs),
                    New Newtonsoft.Json.Linq.JProperty("transient_retries_used", session.TransientRetriesUsed),
                    New Newtonsoft.Json.Linq.JProperty("max_transient_retries", session.Limits.MaxTransientRetries),
                    New Newtonsoft.Json.Linq.JProperty("infrastructure_retries_used", session.InfrastructureRetriesUsed),
                    New Newtonsoft.Json.Linq.JProperty("max_infrastructure_retries", session.Limits.MaxInfrastructureRetries),
                    New Newtonsoft.Json.Linq.JProperty("diagnostic_runs_used", session.DiagnosticRunsUsed),
                    New Newtonsoft.Json.Linq.JProperty("max_diagnostic_runs", session.Limits.MaxDiagnosticRuns),
                    New Newtonsoft.Json.Linq.JProperty("guidance", BuildGuidance(classification, exceptionType, objectType, symbol, RedactSensitive(rawMessage))),
                    New Newtonsoft.Json.Linq.JProperty("suspicious_repair", ToJsonValue(regression)),
                    New Newtonsoft.Json.Linq.JProperty("repair_rejected", repairRejected),
                    New Newtonsoft.Json.Linq.JProperty("attempt_history", BuildHistoryJson(session)))

                errorObj("advisor") = advisor
                Return payload.ToString(Newtonsoft.Json.Formatting.None)

            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine(ex.ToString())
                Return payloadJson
            End Try
        End Function

        ''' <summary>
        ''' Pre-execution guard that rejects an unchanged deterministic resubmission BEFORE the worker is
        ''' started, so a prior code-repair/diagnostic classification that produced no code change does not
        ''' waste a worker invocation. Returns True and emits a model-facing rejection payload only when the
        ''' previous outcome required a code change and the newly proposed code hashes identically. Never
        ''' throws; on any problem it returns False so normal execution proceeds. A rejected submission is
        ''' NOT counted as a worker attempt and does not mutate the session state.
        ''' </summary>
        ''' <param name="sessionKey">The tooling-loop session object (same key passed to Annotate).</param>
        ''' <param name="arguments">The proposed python_execute arguments (the "code" value is hashed).</param>
        ''' <param name="rejectionPayload">Receives the model-facing rejection JSON when True is returned.</param>
        Public Shared Function ShouldRejectUnchangedResubmission(
            sessionKey As System.Object,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            ByRef rejectionPayload As System.String
        ) As System.Boolean

            rejectionPayload = System.String.Empty

            Try
                Dim session As PythonExecuteRepairSession = GetOrCreateSession(sessionKey)

                ' Only a prior deterministic code-repair/diagnostic outcome may block an unchanged resubmission.
                If session.LastClassification <> PythonExecuteOutcomeClass.CODE_REPAIR_REQUIRED AndAlso
                   session.LastClassification <> PythonExecuteOutcomeClass.DIAGNOSTIC_RUN_REQUIRED Then
                    Return False
                End If

                If System.String.IsNullOrEmpty(session.LastCodeHash) Then
                    Return False
                End If

                Dim codeText As System.String = ReadCodeArgument(arguments)
                If System.String.IsNullOrEmpty(codeText) Then
                    Return False
                End If

                Dim codeHash As System.String = ComputeHash(codeText)
                If Not System.String.Equals(session.LastCodeHash, codeHash, System.StringComparison.Ordinal) Then
                    Return False
                End If

                Dim advisorObj As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("classification", session.LastClassification.ToString()),
                    New Newtonsoft.Json.Linq.JProperty("fingerprint", If(session.LastFingerprint, System.String.Empty)),
                    New Newtonsoft.Json.Linq.JProperty("fingerprint_changed", False),
                    New Newtonsoft.Json.Linq.JProperty("unchanged_resubmission", True),
                    New Newtonsoft.Json.Linq.JProperty("worker_invoked", False),
                    New Newtonsoft.Json.Linq.JProperty("guidance", "Do not resubmit the same code after a deterministic failure. State the concrete root cause and change the smallest region that caused the error, preserving all existing functionality and outputs."),
                    New Newtonsoft.Json.Linq.JProperty("code_repairs_used", session.CodeRepairsUsed),
                    New Newtonsoft.Json.Linq.JProperty("max_code_repairs", session.Limits.MaxCodeRepairs),
                    New Newtonsoft.Json.Linq.JProperty("attempt_history", BuildHistoryJson(session)))

                Dim errorObj As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("code", "UNCHANGED_RESUBMISSION_REJECTED"),
                    New Newtonsoft.Json.Linq.JProperty("phase", "pre_execution"),
                    New Newtonsoft.Json.Linq.JProperty("retryable", False),
                    New Newtonsoft.Json.Linq.JProperty("repairable", True),
                    New Newtonsoft.Json.Linq.JProperty("source", Newtonsoft.Json.Linq.JValue.CreateNull()),
                    New Newtonsoft.Json.Linq.JProperty("message", "The submitted Python program is unchanged from the previous deterministic failure. It will fail identically. Modify the failing code before executing it again."),
                    New Newtonsoft.Json.Linq.JProperty("advisor", advisorObj))

                Dim payload As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("status", "failed"),
                    New Newtonsoft.Json.Linq.JProperty("exit_code", 1),
                    New Newtonsoft.Json.Linq.JProperty("duration_ms", 0),
                    New Newtonsoft.Json.Linq.JProperty("diagnostic_id", System.Guid.NewGuid().ToString("D")),
                    New Newtonsoft.Json.Linq.JProperty("human_log_available", False),
                    New Newtonsoft.Json.Linq.JProperty("result", Newtonsoft.Json.Linq.JValue.CreateNull()),
                    New Newtonsoft.Json.Linq.JProperty("output_files", New Newtonsoft.Json.Linq.JArray()),
                    New Newtonsoft.Json.Linq.JProperty("error", errorObj))

                rejectionPayload = payload.ToString(Newtonsoft.Json.Formatting.None)
                Return True

            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine(ex.ToString())
                rejectionPayload = System.String.Empty
                Return False
            End Try
        End Function

        ''' <summary>
        ''' Pre-execution guard that rejects a proposed "repair" whose diff against the previously failed
        ''' program is destructive (removed publish_result/output_path, removed a function/class, a newly
        ''' introduced broad try/except, or a large net deletion) BEFORE the worker is started. Unlike the
        ''' post-execution enforcement in Annotate, this early rejection leaves the task repairable so the model
        ''' can submit a correct minimal repair; it consumes no budget and does not mutate session state. Only
        ''' applies after a prior deterministic code-repair/diagnostic outcome. Identical resubmissions are the
        ''' concern of ShouldRejectUnchangedResubmission and are ignored here. Never throws.
        ''' </summary>
        Public Shared Function ShouldRejectSuspiciousRepair(
            sessionKey As System.Object,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            ByRef rejectionPayload As System.String
        ) As System.Boolean

            rejectionPayload = System.String.Empty

            Try
                Dim session As PythonExecuteRepairSession = GetOrCreateSession(sessionKey)

                If session.LastClassification <> PythonExecuteOutcomeClass.CODE_REPAIR_REQUIRED AndAlso
                   session.LastClassification <> PythonExecuteOutcomeClass.DIAGNOSTIC_RUN_REQUIRED Then
                    Return False
                End If
                If System.String.IsNullOrEmpty(session.LastCodeText) OrElse System.String.IsNullOrEmpty(session.LastCodeHash) Then
                    Return False
                End If

                Dim codeText As System.String = ReadCodeArgument(arguments)
                If System.String.IsNullOrEmpty(codeText) Then Return False

                ' An identical resubmission is handled by the unchanged-resubmission guard, not here.
                If System.String.Equals(session.LastCodeHash, ComputeHash(codeText), System.StringComparison.Ordinal) Then
                    Return False
                End If

                Dim regression As System.String = DetectSuspiciousRepair(session.LastCodeText, codeText)
                If System.String.IsNullOrEmpty(regression) Then Return False

                Dim advisorObj As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("classification", PythonExecuteOutcomeClass.CODE_REPAIR_REQUIRED.ToString()),
                    New Newtonsoft.Json.Linq.JProperty("repair_rejected", True),
                    New Newtonsoft.Json.Linq.JProperty("unchanged_resubmission", False),
                    New Newtonsoft.Json.Linq.JProperty("worker_invoked", False),
                    New Newtonsoft.Json.Linq.JProperty("guidance", regression),
                    New Newtonsoft.Json.Linq.JProperty("attempt_history", BuildHistoryJson(session)))

                Dim errorObj As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("code", "SUSPICIOUS_REPAIR_REJECTED"),
                    New Newtonsoft.Json.Linq.JProperty("phase", "pre_execution"),
                    New Newtonsoft.Json.Linq.JProperty("retryable", False),
                    New Newtonsoft.Json.Linq.JProperty("repairable", True),
                    New Newtonsoft.Json.Linq.JProperty("source", Newtonsoft.Json.Linq.JValue.CreateNull()),
                    New Newtonsoft.Json.Linq.JProperty("message", "The proposed change was not executed because it is not a minimal repair. " & regression),
                    New Newtonsoft.Json.Linq.JProperty("advisor", advisorObj))

                Dim payload As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("status", "failed"),
                    New Newtonsoft.Json.Linq.JProperty("exit_code", 1),
                    New Newtonsoft.Json.Linq.JProperty("duration_ms", 0),
                    New Newtonsoft.Json.Linq.JProperty("diagnostic_id", System.Guid.NewGuid().ToString("D")),
                    New Newtonsoft.Json.Linq.JProperty("human_log_available", False),
                    New Newtonsoft.Json.Linq.JProperty("result", Newtonsoft.Json.Linq.JValue.CreateNull()),
                    New Newtonsoft.Json.Linq.JProperty("output_files", New Newtonsoft.Json.Linq.JArray()),
                    New Newtonsoft.Json.Linq.JProperty("error", errorObj))

                rejectionPayload = payload.ToString(Newtonsoft.Json.Formatting.None)
                Return True

            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine(ex.ToString())
                rejectionPayload = System.String.Empty
                Return False
            End Try
        End Function

        ''' <summary>
        ''' True when the failure originates in the python_execute tool arguments (for example an invalid
        ''' input_files entry) rather than in the executed Python program. For these the Python code was NOT
        ''' run, so the repair is a tool-argument correction, not a code change.
        ''' </summary>
        Private Shared Function IsInputOrArgumentFailure(code As System.String) As System.Boolean
            Select Case code
                Case "INPUT_REFERENCE_INVALID", "REQUEST_INVALID"
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        ''' <summary>
        ''' Annotates a tool-argument / input-reference failure: marks it non-retryable but repairable, requests
        ''' a tool-argument correction (not a code change), preserves any additive fields the core supplied
        ''' (e.g. guidance), and records a compact attempt with an arguments hash. Never throws.
        ''' </summary>
        Private Shared Function AnnotateArgumentFailure(
            session As PythonExecuteRepairSession,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            payload As Newtonsoft.Json.Linq.JObject,
            errorObj As Newtonsoft.Json.Linq.JObject,
            code As System.String
        ) As System.String

            Dim argsHash As System.String = ComputeArgumentsHash(arguments)
            Dim unchangedArgs As System.Boolean =
                session.LastArgsHash IsNot Nothing AndAlso
                System.String.Equals(session.LastArgsHash, argsHash, System.StringComparison.Ordinal)

            Dim rawMessage As System.String = FirstNonEmpty(ReadString(errorObj("message")), FriendlyForCode(code))
            Dim coreGuidance As System.String = ReadString(errorObj("guidance"))

            Dim guidance As System.String =
                "The Python code was not executed. The failure is in the python_execute tool arguments, not in the Python program. Correct input_files before retrying. Do not claim the task failed if a valid output was already produced in a previous successful call."
            If Not System.String.IsNullOrEmpty(coreGuidance) Then
                guidance = coreGuidance & " " & guidance
            End If

            errorObj("retryable") = New Newtonsoft.Json.Linq.JValue(False)
            errorObj("repairable") = New Newtonsoft.Json.Linq.JValue(True)

            session.Attempts.Add(New PythonExecuteAttempt() With {
                .CodeExpression = System.String.Empty,
                .Modification = If(unchangedArgs, "tool arguments unchanged (same invalid input reference resubmitted)", "tool arguments"),
                .ArgsChanged = Not unchangedArgs,
                .ErrorMessage = RedactSensitive(Truncate(rawMessage, MaxMessageChars)),
                .Fingerprint = code,
                .FingerprintChanged = Not unchangedArgs
            })
            While session.Attempts.Count > MaxHistoryEntries
                session.Attempts.RemoveAt(0)
            End While

            session.LastArgsHash = argsHash

            Dim advisor As New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("classification", "TOOL_ARGUMENT_REPAIR_REQUIRED"),
                New Newtonsoft.Json.Linq.JProperty("failure_domain", "tool_arguments"),
                New Newtonsoft.Json.Linq.JProperty("unchanged_resubmission", unchangedArgs),
                New Newtonsoft.Json.Linq.JProperty("guidance", guidance),
                New Newtonsoft.Json.Linq.JProperty("attempt_history", BuildHistoryJson(session)))
            errorObj("advisor") = advisor

            Return payload.ToString(Newtonsoft.Json.Formatting.None)
        End Function

        ''' <summary>Stable hash of the tool arguments (currently code + input_files) used to detect an unchanged argument resubmission.</summary>
        Private Shared Function ComputeArgumentsHash(arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object)) As System.String
            If arguments Is Nothing Then Return ComputeHash(System.String.Empty)
            Dim builder As New System.Text.StringBuilder()
            builder.Append(ReadCodeArgument(arguments))
            builder.Append("|input_files=")
            Dim value As System.Object = Nothing
            If arguments.TryGetValue("input_files", value) AndAlso value IsNot Nothing Then
                builder.Append(System.Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture))
            End If
            Return ComputeHash(builder.ToString())
        End Function

        ' ─────────────────────────────────────────────────────────────────────
        ' Classification
        ' ─────────────────────────────────────────────────────────────────────

        Private Shared Function Classify(
            session As PythonExecuteRepairSession,
            code As System.String,
            exceptionType As System.String,
            objectType As System.String,
            agentRetryable As System.Boolean,
            unchangedResubmission As System.Boolean
        ) As PythonExecuteOutcomeClass

            If IsFatalCode(code) Then
                Return PythonExecuteOutcomeClass.NON_RECOVERABLE_FAILURE
            End If

            ' No meaningful progress across attempts: stop rather than keep swapping guessed names.
            If session.SameFingerprintStreak >= 2 OrElse session.SymbolSwapStreak >= 3 Then
                Return PythonExecuteOutcomeClass.REPAIR_BUDGET_EXHAUSTED
            End If

            If IsDeterministicCode(code) Then
                If session.CodeRepairsUsed >= session.Limits.MaxCodeRepairs Then
                    Return PythonExecuteOutcomeClass.REPAIR_BUDGET_EXHAUSTED
                End If
                ' An unknown object/attribute mismatch earns one safe diagnostic run before another blind repair.
                If IsAttributeLike(code) AndAlso
                   System.String.IsNullOrEmpty(objectType) AndAlso
                   session.DiagnosticRunsUsed < session.Limits.MaxDiagnosticRuns AndAlso
                   Not unchangedResubmission Then
                    Return PythonExecuteOutcomeClass.DIAGNOSTIC_RUN_REQUIRED
                End If
                Return PythonExecuteOutcomeClass.CODE_REPAIR_REQUIRED
            End If

            ' Non-deterministic outcomes: honor the agent's transient signal within a bounded budget.
            If agentRetryable OrElse IsTransientCode(code) Then
                If session.TransientRetriesUsed >= session.Limits.MaxTransientRetries Then
                    Return PythonExecuteOutcomeClass.REPAIR_BUDGET_EXHAUSTED
                End If
                Return PythonExecuteOutcomeClass.TRANSIENT_FAILURE
            End If

            ' Everything else (unknown runtime failure) is treated as repairable, never an unchanged retry.
            If session.CodeRepairsUsed >= session.Limits.MaxCodeRepairs Then
                Return PythonExecuteOutcomeClass.REPAIR_BUDGET_EXHAUSTED
            End If
            Return PythonExecuteOutcomeClass.CODE_REPAIR_REQUIRED
        End Function

        Private Shared Sub AdvanceBudget(session As PythonExecuteRepairSession, classification As PythonExecuteOutcomeClass)
            Select Case classification
                Case PythonExecuteOutcomeClass.TRANSIENT_FAILURE
                    session.TransientRetriesUsed += 1
                Case PythonExecuteOutcomeClass.CODE_REPAIR_REQUIRED
                    session.CodeRepairsUsed += 1
                Case PythonExecuteOutcomeClass.DIAGNOSTIC_RUN_REQUIRED
                    session.DiagnosticRunsUsed += 1
            End Select
        End Sub

        Private Shared Sub UpdateProgressCounters(
            session As PythonExecuteRepairSession,
            fingerprint As System.String,
            fingerprintChanged As System.Boolean,
            exceptionType As System.String,
            line As System.Int32,
            symbol As System.String
        )
            If Not fingerprintChanged Then
                session.SameFingerprintStreak += 1
            Else
                session.SameFingerprintStreak = 0
            End If

            ' Detect "guess swapping": the same failure at the same site with only the missing name changing.
            Dim swapped As System.Boolean =
                session.LastExceptionType IsNot Nothing AndAlso
                System.String.Equals(session.LastExceptionType, exceptionType, System.StringComparison.Ordinal) AndAlso
                session.LastLine = line AndAlso line > 0 AndAlso
                Not System.String.Equals(If(session.LastSymbol, System.String.Empty), If(symbol, System.String.Empty), System.StringComparison.Ordinal)
            If swapped Then
                session.SymbolSwapStreak += 1
            Else
                session.SymbolSwapStreak = 0
            End If
        End Sub

        Private Shared Sub RecordAttempt(
            session As PythonExecuteRepairSession,
            expression As System.String,
            unchangedResubmission As System.Boolean,
            codeHash As System.String,
            rawMessage As System.String,
            fingerprint As System.String,
            fingerprintChanged As System.Boolean
        )
            Dim modification As System.String
            If session.LastCodeHash Is Nothing Then
                modification = "initial submission"
            ElseIf unchangedResubmission Then
                modification = "code unchanged (disproven approach resubmitted)"
            Else
                modification = "code changed"
            End If

            session.Attempts.Add(New PythonExecuteAttempt() With {
                .CodeExpression = Truncate(expression, MaxExpressionChars),
                .Modification = modification,
                .ErrorMessage = RedactSensitive(Truncate(rawMessage, MaxMessageChars)),
                .Fingerprint = fingerprint,
                .FingerprintChanged = fingerprintChanged
            })

            While session.Attempts.Count > MaxHistoryEntries
                session.Attempts.RemoveAt(0)
            End While
        End Sub

        Private Shared Sub ResetSession(session As PythonExecuteRepairSession)
            session.Attempts.Clear()
            session.TransientRetriesUsed = 0
            session.InfrastructureRetriesUsed = 0
            session.CodeRepairsUsed = 0
            session.DiagnosticRunsUsed = 0
            session.SameFingerprintStreak = 0
            session.SymbolSwapStreak = 0
            session.LastFingerprint = Nothing
            session.LastCodeHash = Nothing
            session.LastCodeText = Nothing
            session.LastSymbol = Nothing
            session.LastLine = 0
            session.LastExceptionType = Nothing
            session.LastClassification = PythonExecuteOutcomeClass.SUCCESS
            session.LastArgsHash = Nothing
            session.RerouteToAlternativeOffered = False
        End Sub

        ''' <summary>
        ''' Clears the bounded Python repair-attempt history for one explicit host-level full recovery re-plan.
        ''' Successful observable-output memory is intentionally preserved by ResetSession so the redundant-
        ''' success guard still prevents re-verifying an already produced identical result.
        ''' </summary>
        Public Shared Sub ResetForFullRecovery(sessionKey As System.Object)
            Try
                SyncLock SessionsLock
                    Dim histories As RunHistories = GetRunHistories(sessionKey)
                    ResetSession(histories.Current)
                    For Each history As PythonExecuteRepairSession In histories.ByScope.Values
                        ResetSession(history)
                    Next
                End SyncLock
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine(ex.ToString())
            End Try
        End Sub

        ''' <summary>
        ''' Computes a stable signature of a successful run's observable output: the published result plus the
        ''' set of output-file names, byte counts and (when present) hashes. Returns an empty string when the run
        ''' produced no observable output at all, so a result-less run is never treated as a reproducible result.
        ''' Purely capability-driven: it reads only fields the payload already carries and is agnostic to task,
        ''' document type, or operation.
        ''' </summary>
        Private Shared Function ComputeObservableResultSignature(payload As Newtonsoft.Json.Linq.JObject) As System.String
            If payload Is Nothing Then Return System.String.Empty

            Dim resultToken As Newtonsoft.Json.Linq.JToken = payload("result")
            Dim hasResult As System.Boolean = resultToken IsNot Nothing AndAlso resultToken.Type <> Newtonsoft.Json.Linq.JTokenType.Null

            Dim outputs As Newtonsoft.Json.Linq.JArray = TryCast(payload("output_files"), Newtonsoft.Json.Linq.JArray)
            Dim hasOutputs As System.Boolean = outputs IsNot Nothing AndAlso outputs.Count > 0

            ' No observable output => not a reproducible result; do not participate in redundancy detection.
            If Not hasResult AndAlso Not hasOutputs Then
                Return System.String.Empty
            End If

            Dim builder As New System.Text.StringBuilder()
            builder.Append("result=")
            builder.Append(If(hasResult, resultToken.ToString(Newtonsoft.Json.Formatting.None), "null"))
            builder.Append("|outputs=")
            If hasOutputs Then
                Dim entries As New System.Collections.Generic.List(Of System.String)()
                For Each entry As Newtonsoft.Json.Linq.JToken In outputs
                    Dim entryObj As Newtonsoft.Json.Linq.JObject = TryCast(entry, Newtonsoft.Json.Linq.JObject)
                    If entryObj Is Nothing Then Continue For
                    entries.Add(
                        ReadString(entryObj("name")) & ":" &
                        ReadLong(entryObj("bytes")).ToString(System.Globalization.CultureInfo.InvariantCulture) & ":" &
                        ReadString(entryObj("sha256")))
                Next
                entries.Sort(System.StringComparer.Ordinal)
                builder.Append(System.String.Join(",", entries))
            End If

            Return ComputeHash(builder.ToString())
        End Function

        ''' <summary>
        ''' Adds an advisory (non-blocking) note to a SUCCESSFUL python_execute payload when the run reproduced
        ''' the exact same observable result as the previous successful run. It keeps the outcome successful and
        ''' non-terminal; it only discourages a further re-read/re-verify Python call after the requested output
        ''' already exists and is validated. Never throws; on any problem it returns the payload unchanged.
        ''' </summary>
        Private Shared Function AnnotateRedundantSuccess(payload As Newtonsoft.Json.Linq.JObject) As System.String
            Try
                Dim advisor As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("classification", "SUCCESS"),
                    New Newtonsoft.Json.Linq.JProperty("redundant_repeat", True),
                    New Newtonsoft.Json.Linq.JProperty("guidance",
                        "This successful run reproduced the exact same observable result (identical published result and output files) as the previous successful run. The requested output already exists and is validated. Do not run python_execute again only to re-read or re-verify it; finalize and report completion. Run Python again only to produce a genuinely different or additional result."))
                payload("advisor") = advisor
                Return payload.ToString(Newtonsoft.Json.Formatting.None)
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine(ex.ToString())
                Return payload.ToString(Newtonsoft.Json.Formatting.None)
            End Try
        End Function

        ' ─────────────────────────────────────────────────────────────────────
        ' Guidance / history payload
        ' ─────────────────────────────────────────────────────────────────────

        Private Shared Function BuildGuidance(
            classification As PythonExecuteOutcomeClass,
            exceptionType As System.String,
            objectType As System.String,
            symbol As System.String,
            message As System.String
        ) As System.String
            Dim baseGuidance As System.String = BuildGuidanceCore(classification, exceptionType, objectType, symbol)
            Dim hint As System.String = BuildBoundaryHint(message)
            If Not System.String.IsNullOrEmpty(hint) AndAlso
               (classification = PythonExecuteOutcomeClass.CODE_REPAIR_REQUIRED OrElse
                classification = PythonExecuteOutcomeClass.DIAGNOSTIC_RUN_REQUIRED) Then
                Return hint & " " & baseGuidance
            End If
            Return baseGuidance
        End Function

        ''' <summary>
        ''' Maps a sanitized error message for a known library/serialization boundary error to a specific,
        ''' safe repair hint. Returns an empty string when no known boundary pattern matches. Operates only on
        ''' the already-redacted message text, never on raw exception text.
        ''' </summary>
        Private Shared Function BuildBoundaryHint(message As System.String) As System.String
            If System.String.IsNullOrEmpty(message) Then Return System.String.Empty
            If ContainsCI(message, "unsupported type tuple") Then
                Return "Published results must be JSON-compatible: convert tuples recursively to lists (or dictionaries with string keys) before publish_result()."
            End If
            If ContainsCI(message, "unsupported type set") Then
                Return "Published results must be JSON-compatible: convert sets to deterministic lists before publish_result()."
            End If
            If ContainsCI(message, "WindowsPath") OrElse ContainsCI(message, "PosixPath") OrElse ContainsCI(message, "as a filename or file") Then
                Return "A pathlib.Path was passed where a string filename was required: convert it with str(path) only at that third-party API boundary (for example SimpleDocTemplate(str(output_path)))."
            End If
            If ContainsCI(message, "has no attribute") AndAlso ContainsCI(message, "Header") AndAlso ContainsCI(message, "text") Then
                Return "python-docx header objects have no universal .text property: read text from section.header.paragraphs (join their .text) and, if needed, section.header.tables."
            End If
            If ContainsCI(message, "type Path is not JSON serializable") Then
                Return "Convert pathlib.Path values to strings with str(path) before publish_result()."
            End If
            If ContainsCI(message, "type datetime is not JSON serializable") Then
                Return "Convert datetime values to ISO 8601 strings (value.isoformat()) before publish_result()."
            End If
            Return System.String.Empty
        End Function

        Private Shared Function ContainsCI(haystack As System.String, needle As System.String) As System.Boolean
            If System.String.IsNullOrEmpty(haystack) OrElse System.String.IsNullOrEmpty(needle) Then Return False
            Return haystack.IndexOf(needle, System.StringComparison.OrdinalIgnoreCase) >= 0
        End Function

        Private Shared Function BuildGuidanceCore(
            classification As PythonExecuteOutcomeClass,
            exceptionType As System.String,
            objectType As System.String,
            symbol As System.String
        ) As System.String
            Select Case classification
                Case PythonExecuteOutcomeClass.TRANSIENT_FAILURE
                    Return "Transient failure. The identical request may be executed again unchanged."
                Case PythonExecuteOutcomeClass.INFRASTRUCTURE_FAILURE
                    Return "Infrastructure failure. Do not modify the Python program merely because the broker, worker, or protocol failed; use only the bounded infrastructure retry path."
                Case PythonExecuteOutcomeClass.NON_RECOVERABLE_FAILURE
                    Return "Non-recoverable failure. Do not retry or repair; report the situation instead."
                Case PythonExecuteOutcomeClass.REPAIR_BUDGET_EXHAUSTED
                    Return "Repair budget exhausted or no progress was made across attempts. Stop; do not submit another variation. Explain what is blocking the task."
                Case PythonExecuteOutcomeClass.DIAGNOSTIC_RUN_REQUIRED
                    Dim target As System.String = If(System.String.IsNullOrEmpty(symbol), "the value", "'" & symbol & "'")
                    Return "The real object type is unknown. Before changing the code, run a small diagnostic that prints only safe metadata for the failing value: print(type(value)); print(type(value).__module__); print(type(value).__qualname__); print(hasattr(value, " & Chr(34) & "attribute" & Chr(34) & ")). Then call the API that actually exists on that type instead of guessing " & target & "."
                Case Else ' CODE_REPAIR_REQUIRED
                    Dim head As System.String = "This is a deterministic Python error; resubmitting the same code will fail identically. Change the code."
                    If Not System.String.IsNullOrEmpty(exceptionType) AndAlso
                       (exceptionType = "AttributeError" OrElse exceptionType = "TypeError") Then
                        head &= " After an " & exceptionType & ", do not guess a similarly named attribute or method; use the actual API of " & If(System.String.IsNullOrEmpty(objectType), "the real object type", "'" & objectType & "'") & "."
                    End If
                    Return head & " State the concrete root cause, modify only the smallest necessary region, preserve all existing functionality and outputs, do not reuse any approach listed in attempt_history, do not mask the error with a broad try/except, and do not replace required behavior with dummy output."
            End Select
        End Function

        Private Shared Function BuildHistoryJson(session As PythonExecuteRepairSession) As Newtonsoft.Json.Linq.JArray
            Dim array As New Newtonsoft.Json.Linq.JArray()
            For Each attempt As PythonExecuteAttempt In session.Attempts
                array.Add(New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("code_expression", attempt.CodeExpression),
                    New Newtonsoft.Json.Linq.JProperty("modification", attempt.Modification),
                    New Newtonsoft.Json.Linq.JProperty("args_changed", attempt.ArgsChanged),
                    New Newtonsoft.Json.Linq.JProperty("error_message", attempt.ErrorMessage),
                    New Newtonsoft.Json.Linq.JProperty("fingerprint", attempt.Fingerprint),
                    New Newtonsoft.Json.Linq.JProperty("fingerprint_changed", attempt.FingerprintChanged)))
            Next
            Return array
        End Function

        ' ─────────────────────────────────────────────────────────────────────
        ' Error-code taxonomy (matches the safe-error vocabulary of the current agent)
        ' ─────────────────────────────────────────────────────────────────────

        Private Shared Function IsDeterministicCode(code As System.String) As System.Boolean
            Select Case code
                Case "PYTHON_SYNTAX_ERROR", "PYTHON_NAME_ERROR", "PYTHON_IMPORT_ERROR",
                     "PYTHON_ATTRIBUTE_ERROR", "PYTHON_TYPE_ERROR", "PYTHON_VALUE_ERROR",
                     "PYTHON_KEY_ERROR", "PYTHON_INDEX_ERROR", "TASK_POSTCONDITION_FAILED",
                     "OUTPUT_VALIDATION_FAILED", "ARTIFACT_REQUIRED_EFFECT_NOT_VERIFIED",
                     "EXPLICIT_ARTIFACT_OUTPUT_COUNT_MISMATCH"
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Private Shared Function IsAttributeLike(code As System.String) As System.Boolean
            Return code = "PYTHON_ATTRIBUTE_ERROR" OrElse code = "PYTHON_TYPE_ERROR"
        End Function

        Private Shared Function IsInfrastructureCode(code As System.String) As System.Boolean
            Select Case code
                Case "INTERNAL_BROKER_ERROR", "BROKER_START_FAILED", "BROKER_EXITED_WITHOUT_RESPONSE", "BROKER_HEARTBEAT_LOST", "BROKER_RESPONSE_INVALID"
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Private Shared Function IsTransientCode(code As System.String) As System.Boolean
            Select Case code
                Case "LLM_RATE_LIMITED", "LLM_PROVIDER_UNAVAILABLE", "WEB_REQUEST_TIMEOUT",
                     "HOST_CALL_TIMEOUT", "ROOT_BUSY", "SESSION_LOST", "SESSION_CAPACITY_EXHAUSTED"
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Private Shared Function IsFatalCode(code As System.String) As System.Boolean
            Select Case code
                Case "EXECUTABLE_NOT_FOUND", "EXECUTABLE_HASH_MISMATCH", "EXECUTABLE_SIGNATURE_INVALID",
                     "EXECUTABLE_SIGNER_MISMATCH", "CONFIGURATION_INVALID", "SECURITY_INVARIANT_FAILED",
                     "SESSION_CANCELLED"
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Private Shared Function MapExceptionType(code As System.String) As System.String
            Select Case code
                Case "PYTHON_SYNTAX_ERROR" : Return "SyntaxError"
                Case "PYTHON_NAME_ERROR" : Return "NameError"
                Case "PYTHON_IMPORT_ERROR" : Return "ImportError"
                Case "PYTHON_ATTRIBUTE_ERROR" : Return "AttributeError"
                Case "PYTHON_TYPE_ERROR" : Return "TypeError"
                Case "PYTHON_VALUE_ERROR" : Return "ValueError"
                Case "PYTHON_KEY_ERROR" : Return "KeyError"
                Case "PYTHON_INDEX_ERROR" : Return "IndexError"
                Case "PYTHON_FILE_NOT_FOUND" : Return "FileNotFoundError"
                Case "PYTHON_PERMISSION_ERROR" : Return "PermissionError"
                Case "PYTHON_RUNTIME_ERROR" : Return "RuntimeError"
                Case Else : Return System.String.Empty
            End Select
        End Function

        Private Shared Function FriendlyForCode(code As System.String) As System.String
            If System.String.IsNullOrEmpty(code) Then Return System.String.Empty
            Return code
        End Function

        ' ─────────────────────────────────────────────────────────────────────
        ' Fingerprinting & sanitization
        ' ─────────────────────────────────────────────────────────────────────

        ''' <summary>
        ''' Compares the previous submission with the new one and returns a warning when the "repair"
        ''' looks destructive rather than minimal: removed output generation (publish_result / output_path),
        ''' removed validation, a newly introduced broad try/except, or a large net deletion. Returns an
        ''' empty string when the change looks like a legitimate targeted fix. Advisory only.
        ''' </summary>
        Private Shared Function DetectSuspiciousRepair(previousCode As System.String, newCode As System.String) As System.String
            If System.String.IsNullOrEmpty(previousCode) OrElse System.String.IsNullOrEmpty(newCode) Then
                Return System.String.Empty
            End If

            Dim warnings As New System.Collections.Generic.List(Of System.String)()

            Dim previousOutputs As System.Int32 = CountOccurrences(previousCode, "publish_result") + CountOccurrences(previousCode, "output_path")
            Dim newOutputs As System.Int32 = CountOccurrences(newCode, "publish_result") + CountOccurrences(newCode, "output_path")
            If previousOutputs > 0 AndAlso newOutputs < previousOutputs Then
                warnings.Add("output generation (publish_result/output_path) was removed or reduced")
            End If

            Dim previousDefs As System.Int32 = CountDefinitions(previousCode)
            Dim newDefs As System.Int32 = CountDefinitions(newCode)
            If newDefs < previousDefs Then
                warnings.Add("one or more function/class definitions were removed")
            End If

            If HasBroadExcept(newCode) AndAlso Not HasBroadExcept(previousCode) Then
                warnings.Add("a broad try/except was introduced, which can mask the real error")
            End If

            Dim previousLines As System.Int32 = CountNonEmptyLines(previousCode)
            Dim newLines As System.Int32 = CountNonEmptyLines(newCode)
            If previousLines >= 8 AndAlso newLines * 2 < previousLines Then
                warnings.Add("more than half of the code was deleted, which is unlikely to be a minimal repair")
            End If

            If warnings.Count = 0 Then
                Return System.String.Empty
            End If

            Return "The proposed change does not look like a minimal repair (" & System.String.Join("; ", warnings) &
                   "). Restore the removed functionality and outputs, then fix only the smallest region that caused the error."
        End Function

        ''' <summary>
        ''' Compatibility hook retained for older host call sites. Specialized tools may be
        ''' preferred for efficiency, but the presence of an overlapping non-fallback tool
        ''' must never make python_execute unavailable or bypass its normal repair path.
        ''' </summary>
        Public Shared Function HasCapableNonFallbackAlternative(
            selectedTools As System.Collections.Generic.IEnumerable(Of ModelConfig),
            currentToolName As System.String
        ) As System.Boolean

            Return False
        End Function

        ''' <summary>
        ''' Compatibility hook retained for older host call sites. Hard rerouting away from
        ''' python_execute is disabled: callers must use the normal repair/re-plan loop so
        ''' Python remains an authorized alternative even when a specialized tool exists.
        ''' </summary>
        Public Shared Function TryBuildRerouteInsteadOfRepairPayload(
            sessionKey As System.Object,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            failedPayloadJson As System.String,
            alternativesAvailable As System.Boolean,
            ByRef reroutePayload As System.String,
            ByRef rerouteReason As System.String
        ) As System.Boolean

            reroutePayload = System.String.Empty
            rerouteReason = System.String.Empty
            Return False
        End Function

        ''' <summary>
        ''' Task-postcondition guard, distinct from worker success: given a SUCCESS payload, verifies that the
        ''' run actually produced a valid, observable outcome. Returns True and emits a synthetic failure
        ''' payload (code TASK_POSTCONDITION_FAILED) when the task did not really complete, so the host can flag
        ''' the call as unsuccessful and let the normal repair loop annotate it. Returns False (met) for a
        ''' genuine, observable result. Never throws; on any parsing problem it returns False, so a real success
        ''' is never turned into a spurious failure. Intentionally minimal and contract-driven: it checks only
        ''' postconditions the payload already carries (an observable result or output file, and non-empty
        ''' declared output files). Format-specific validation (e.g. re-opening a DOCX, verifying a PDF header)
        ''' can be layered on by the host where it has enough information to do so safely.
        ''' </summary>
        Public Shared Function TryBuildIncompleteTaskPayload(
            sessionKey As System.Object,
            arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object),
            successPayloadJson As System.String,
            ByRef incompletePayload As System.String
        ) As System.Boolean

            incompletePayload = System.String.Empty
            If System.String.IsNullOrWhiteSpace(successPayloadJson) Then Return False

            Try
                Dim payload As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(successPayloadJson)

                ' Never replace a real worker failure: only genuinely successful runs are evaluated.
                If Not System.String.Equals(ReadString(payload("status")), "success", System.StringComparison.Ordinal) Then
                    Return False
                End If

                ' Diagnostic runs are exempt from the observable-outcome contract.
                Dim session As PythonExecuteRepairSession = GetOrCreateSession(sessionKey)
                If session.LastClassification = PythonExecuteOutcomeClass.DIAGNOSTIC_RUN_REQUIRED Then
                    Return False
                End If

                Dim resultToken As Newtonsoft.Json.Linq.JToken = payload("result")
                Dim hasResult As System.Boolean = resultToken IsNot Nothing AndAlso resultToken.Type <> Newtonsoft.Json.Linq.JTokenType.Null

                Dim outputs As Newtonsoft.Json.Linq.JArray = TryCast(payload("output_files"), Newtonsoft.Json.Linq.JArray)
                Dim outputCount As System.Int32 = If(outputs Is Nothing, 0, outputs.Count)

                Dim postcondition As System.String = Nothing
                Dim outputName As System.String = Nothing
                Dim message As System.String = Nothing

                If Not hasResult AndAlso outputCount = 0 Then
                    postcondition = "observable_outcome_required"
                    message = "The Python program completed but produced no published result or output file."
                ElseIf outputs IsNot Nothing Then
                    For Each entry As Newtonsoft.Json.Linq.JToken In outputs
                        Dim entryObj As Newtonsoft.Json.Linq.JObject = TryCast(entry, Newtonsoft.Json.Linq.JObject)
                        If entryObj Is Nothing Then Continue For
                        If ReadLong(entryObj("bytes")) <= 0L Then
                            postcondition = "non_empty_output"
                            outputName = ReadString(entryObj("name"))
                            message = "The declared output file is empty."
                            Exit For
                        End If
                    Next
                End If

                If postcondition Is Nothing Then Return False

                Dim errorObj As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("code", "TASK_POSTCONDITION_FAILED"),
                    New Newtonsoft.Json.Linq.JProperty("phase", "postcondition"),
                    New Newtonsoft.Json.Linq.JProperty("retryable", False),
                    New Newtonsoft.Json.Linq.JProperty("source", Newtonsoft.Json.Linq.JValue.CreateNull()),
                    New Newtonsoft.Json.Linq.JProperty("message", message),
                    New Newtonsoft.Json.Linq.JProperty("postcondition", postcondition))
                If Not System.String.IsNullOrEmpty(outputName) Then
                    errorObj("output") = New Newtonsoft.Json.Linq.JValue(outputName)
                End If
                errorObj("stack") = New Newtonsoft.Json.Linq.JArray()

                Dim failure As New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("status", "failed"),
                    New Newtonsoft.Json.Linq.JProperty("exit_code", 1),
                    New Newtonsoft.Json.Linq.JProperty("duration_ms", 0),
                    New Newtonsoft.Json.Linq.JProperty("diagnostic_id", System.Guid.NewGuid().ToString("D")),
                    New Newtonsoft.Json.Linq.JProperty("human_log_available", False),
                    New Newtonsoft.Json.Linq.JProperty("result", Newtonsoft.Json.Linq.JValue.CreateNull()),
                    New Newtonsoft.Json.Linq.JProperty("output_files", If(outputs Is Nothing, New Newtonsoft.Json.Linq.JArray(), CType(outputs.DeepClone(), Newtonsoft.Json.Linq.JArray))),
                    New Newtonsoft.Json.Linq.JProperty("error", errorObj))

                incompletePayload = failure.ToString(Newtonsoft.Json.Formatting.None)
                Return True

            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine(ex.ToString())
                incompletePayload = System.String.Empty
                Return False
            End Try
        End Function

        Private Shared Function CountOccurrences(text As System.String, needle As System.String) As System.Int32
            If System.String.IsNullOrEmpty(text) OrElse System.String.IsNullOrEmpty(needle) Then Return 0
            Dim count As System.Int32 = 0
            Dim index As System.Int32 = text.IndexOf(needle, System.StringComparison.Ordinal)
            While index >= 0
                count += 1
                index = text.IndexOf(needle, index + needle.Length, System.StringComparison.Ordinal)
            End While
            Return count
        End Function

        Private Shared Function CountDefinitions(text As System.String) As System.Int32
            Return System.Text.RegularExpressions.Regex.Matches(
                text, "(?m)^\s*(?:async\s+)?(?:def|class)\s+[A-Za-z_]").Count
        End Function

        Private Shared Function HasBroadExcept(text As System.String) As System.Boolean
            Return System.Text.RegularExpressions.Regex.IsMatch(
                text, "(?m)^\s*except\s*(?::|\bException\b\s*(?:as\s+[A-Za-z_]\w*)?\s*:|BaseException\b)")
        End Function

        Private Shared Function CountNonEmptyLines(text As System.String) As System.Int32
            Dim count As System.Int32 = 0
            For Each raw As System.String In text.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Split(CChar(vbLf))
                If Not System.String.IsNullOrWhiteSpace(raw) Then count += 1
            Next
            Return count
        End Function

        Private Shared Function BuildFingerprint(code As System.String, fileName As System.String, line As System.Int32, symbol As System.String, objectType As System.String) As System.String
            Dim parts As New System.Collections.Generic.List(Of System.String) From {
                If(System.String.IsNullOrEmpty(code), "UNKNOWN", code),
                If(System.String.IsNullOrEmpty(fileName), "code.py", fileName),
                If(line > 0, line.ToString(System.Globalization.CultureInfo.InvariantCulture), "0"),
                If(System.String.IsNullOrEmpty(symbol), "-", symbol),
                If(System.String.IsNullOrEmpty(objectType), "-", objectType)
            }
            Return System.String.Join("|", parts)
        End Function

        Private Shared Function ExtractExpression(codeText As System.String, line As System.Int32, symbol As System.String) As System.String
            If System.String.IsNullOrEmpty(codeText) OrElse line < 1 Then
                Return If(symbol, System.String.Empty)
            End If
            Dim lines As System.String() = codeText.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf).Split(CChar(vbLf))
            If line > lines.Length Then
                Return If(symbol, System.String.Empty)
            End If
            Return lines(line - 1).Trim()
        End Function

        Private Shared Function ReadCodeArgument(arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object)) As System.String
            If arguments Is Nothing Then Return System.String.Empty
            Dim value As System.Object = Nothing
            If arguments.TryGetValue("code", value) AndAlso value IsNot Nothing Then
                Return System.Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture)
            End If
            Return System.String.Empty
        End Function

        Private Shared Function ComputeHash(value As System.String) As System.String
            If value Is Nothing Then value = System.String.Empty
            Using sha As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
                Dim bytes As System.Byte() = sha.ComputeHash(System.Text.Encoding.UTF8.GetBytes(value))
                Return System.BitConverter.ToString(bytes).Replace("-", System.String.Empty)
            End Using
        End Function

        ''' <summary>Removes host paths, UNC prefixes, GUIDs and long hex runs so no session-specific data leaks to the model.</summary>
        Private Shared Function RedactSensitive(value As System.String) As System.String
            If System.String.IsNullOrEmpty(value) Then Return System.String.Empty
            Dim result As System.String = value
            result = System.Text.RegularExpressions.Regex.Replace(result, "[A-Za-z]:\\[^\s""']*", "<redacted-path>")
            result = System.Text.RegularExpressions.Regex.Replace(result, "\\\\[^\s""']+", "<redacted-path>")
            result = System.Text.RegularExpressions.Regex.Replace(result, "[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}", "<redacted-id>")
            result = System.Text.RegularExpressions.Regex.Replace(result, "\b[0-9a-fA-F]{32,}\b", "<redacted-id>")
            Return result
        End Function

        ' ─────────────────────────────────────────────────────────────────────
        ' Small helpers
        ' ─────────────────────────────────────────────────────────────────────

        Private Shared Function GetRunHistories(sessionKey As System.Object) As RunHistories
            Return Sessions.GetValue(If(sessionKey, FallbackSessionKey), Function(key) New RunHistories())
        End Function

        ' Both hosts bind the call before dispatch. Pin one history for preflight and worker completion.
        Public Shared Function ResolveHistoryForCall(sessionKey As System.Object, runState As ToolCallSequencing.ToolingRunState,
                toolName As System.String, callId As System.String,
                arguments As System.Collections.Generic.IDictionary(Of System.String, System.Object)) As PythonExecuteRepairSession
            Dim scope As System.String = If(runState?.ResolveBoundRepairScope(toolName, callId, arguments), System.String.Empty)
            Dim isOperation As System.Boolean = scope.StartsWith("operation:", System.StringComparison.Ordinal)
            SyncLock SessionsLock
                Dim histories As RunHistories = GetRunHistories(sessionKey)
                Dim history As PythonExecuteRepairSession = Nothing
                If scope.Length = 0 OrElse Not histories.ByScope.TryGetValue(scope, history) Then
                    ' A host attempt ID identifies a call, not independent work. Inherit the
                    ' latest guards unless the host identifies two distinct operation steps.
                    history = If(isOperation AndAlso histories.CurrentIsOperation,
                        New PythonExecuteRepairSession(), histories.Current.CopyHistory())
                    If scope.Length > 0 Then histories.ByScope(scope) = history
                End If
                histories.Current = history
                histories.CurrentIsOperation = isOperation
                Return history
            End SyncLock
        End Function

        Private Shared Function GetOrCreateSession(sessionKey As System.Object) As PythonExecuteRepairSession
            Dim pinned As PythonExecuteRepairSession = TryCast(sessionKey, PythonExecuteRepairSession)
            If pinned IsNot Nothing Then Return pinned
            SyncLock SessionsLock
                Return GetRunHistories(sessionKey).Current
            End SyncLock
        End Function

        Private Shared Function ReadString(token As Newtonsoft.Json.Linq.JToken) As System.String
            If token Is Nothing OrElse token.Type = Newtonsoft.Json.Linq.JTokenType.Null Then Return System.String.Empty
            Return System.Convert.ToString(token, System.Globalization.CultureInfo.InvariantCulture)
        End Function

        Private Shared Function ReadInt(token As Newtonsoft.Json.Linq.JToken) As System.Int32
            If token Is Nothing OrElse token.Type = Newtonsoft.Json.Linq.JTokenType.Null Then Return 0
            Dim parsed As System.Int32
            If System.Int32.TryParse(ReadString(token), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, parsed) Then Return parsed
            Return 0
        End Function

        Private Shared Function ReadLong(token As Newtonsoft.Json.Linq.JToken) As System.Int64
            If token Is Nothing OrElse token.Type = Newtonsoft.Json.Linq.JTokenType.Null Then Return 0L
            Dim parsed As System.Int64
            If System.Int64.TryParse(ReadString(token), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, parsed) Then Return parsed
            Return 0L
        End Function

        Private Shared Function ReadBoolean(token As Newtonsoft.Json.Linq.JToken) As System.Boolean
            If token Is Nothing OrElse token.Type = Newtonsoft.Json.Linq.JTokenType.Null Then Return False
            Dim parsed As System.Boolean
            If System.Boolean.TryParse(ReadString(token), parsed) Then Return parsed
            Return False
        End Function

        Private Shared Function FirstNonEmpty(ParamArray candidates As System.String()) As System.String
            If candidates IsNot Nothing Then
                For Each candidate As System.String In candidates
                    If Not System.String.IsNullOrEmpty(candidate) Then Return candidate
                Next
            End If
            Return System.String.Empty
        End Function

        Private Shared Function ToJsonValue(value As System.String) As Newtonsoft.Json.Linq.JToken
            If System.String.IsNullOrEmpty(value) Then Return Newtonsoft.Json.Linq.JValue.CreateNull()
            Return New Newtonsoft.Json.Linq.JValue(value)
        End Function

        Private Shared Function Truncate(value As System.String, maxChars As System.Int32) As System.String
            If System.String.IsNullOrEmpty(value) Then Return System.String.Empty
            If value.Length <= maxChars Then Return value
            Return value.Substring(0, maxChars) & "…"
        End Function

    End Class

End Namespace
