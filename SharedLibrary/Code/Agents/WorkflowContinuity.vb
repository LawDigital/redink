' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: WorkflowContinuity.vb
' Purpose:
'   Maintains host-agnostic workflow identity and continuity state across tooling-loop
'   iterations, retries, sub-agents, source grounding and finalization.
'
' Architecture / Function:
'   - Uses AsyncLocal workflow scope so Word, Outlook and Excel can attach one stable
'     WorkflowId and runtime state to nested asynchronous operations.
'   - Tracks tool success/failure, current phase, active skill/agent context, source
'     references, output references, memory-grounding metadata and unresolved failures.
'   - Produces checkpoint/log envelopes for diagnostics and recovery without making
'     host-specific routing decisions itself.
'   - Shared orchestration components update this state; host loops consume it for
'     diagnostics, continuation and completion checks.
' =============================================================================


Option Strict On
Option Explicit On

Imports System.IO
Imports System.Linq
Imports System.Text
Imports System.Text.RegularExpressions
Imports System.Threading
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq

Namespace Agents

    Public Class SessionMemoryMetadata
        Public Property WorkflowId As String = ""
        Public Property Source As String = ""
        Public Property ContentKind As String = "unknown"
        Public Property RelatedTool As String = ""
        Public Property RelatedAgent As String = ""
        Public Property RelatedSkill As String = ""
        Public Property CreatedAt As DateTime
        Public Property TrustLevel As String = "advisory"
        Public Property TrustedForRuntime As Boolean = False
    End Class

    Public Class WorkflowSourceRecord
        Public Property SourceId As String = ""
        Public Property WorkflowId As String = ""
        Public Property Title As String = ""
        Public Property Provider As String = ""
        Public Property SourceType As String = ""
        Public Property Reference As String = ""
        Public Property RetrievedAt As DateTime
        Public Property Summary As String = ""
        Public Property RelatedTool As String = ""
        Public Property UsedInOutput As Boolean = False
    End Class

    Public Class WorkflowRuntimeState
        Public Property WorkflowId As String = ""
        Public Property HostPipeline As String = ""
        Public Property ActiveSkillName As String = ""
        Public Property CurrentPhase As String = ""
        Public Property ContinuationRetryAllowed As System.Boolean = False
        Public Property LastSuccessfulTool As String = ""
        Public Property LastFailedTool As String = ""
        Public Property UnresolvedToolFailure As Boolean = False
        Public Property LastStructuredToolResultRef As String = ""
        Public Property LastKnownOutputReference As String = ""
        Public Property LastKnownSourceRefs As List(Of String) = New List(Of String)()
        Public Property ToolCallSuccessCount As Integer = 0
        Public Property ToolCallFailureCount As Integer = 0
        Public Property RetryCount As Integer = 0
        Public Property CreatedAt As DateTime
        Public Property UpdatedAt As DateTime
        Public Property Authoritative As Boolean = True
    End Class

    Friend NotInheritable Class WorkflowCheckpointEnvelope
        Public Property WorkflowId As String = ""
        Public Property HostPipeline As String = ""
        Public Property CheckpointKind As String = ""
        Public Property WrittenAt As DateTime
        Public Property RuntimeState As WorkflowRuntimeState
        Public Property ContinuationState As ToolCallSequencing.ToolingRunContinuationSnapshot
    End Class

    Public NotInheritable Class WorkflowContinuity

        Private Sub New()
        End Sub

        Public Const DefaultContinuationRetentionDays As System.Int32 = 7

        Private Shared ReadOnly _sync As New Object()
        Private Shared ReadOnly _states As New Dictionary(Of String, WorkflowRuntimeState)(StringComparer.OrdinalIgnoreCase)
        Private Shared ReadOnly _continuations As New Dictionary(Of String, ToolCallSequencing.ToolingRunContinuationSnapshot)(StringComparer.OrdinalIgnoreCase)
        Private Shared ReadOnly _currentWorkflowId As New AsyncLocal(Of String)()
        Private Shared ReadOnly _currentHostPipeline As New AsyncLocal(Of String)()

        Public Shared ReadOnly Property CurrentWorkflowId As String
            Get
                Return If(_currentWorkflowId.Value, "")
            End Get
        End Property

        Public Shared ReadOnly Property CurrentHostPipeline As String
            Get
                Return If(_currentHostPipeline.Value, "")
            End Get
        End Property

        Public Shared Function CreateWorkflowId() As String
            Return "wf_" & Guid.NewGuid().ToString("N")
        End Function

        Public Shared Function BeginWorkflowScope(workflowId As String, hostPipeline As String) As IDisposable
            Return New WorkflowScope(workflowId, hostPipeline)
        End Function

        Private NotInheritable Class WorkflowScope
            Implements IDisposable

            Private ReadOnly _previousWorkflowId As String
            Private ReadOnly _previousHostPipeline As String

            Public Sub New(workflowId As String, hostPipeline As String)
                _previousWorkflowId = If(_currentWorkflowId.Value, "")
                _previousHostPipeline = If(_currentHostPipeline.Value, "")
                _currentWorkflowId.Value = If(workflowId, "")
                _currentHostPipeline.Value = If(hostPipeline, "")
            End Sub

            Public Sub Dispose() Implements IDisposable.Dispose
                _currentWorkflowId.Value = _previousWorkflowId
                _currentHostPipeline.Value = _previousHostPipeline
            End Sub
        End Class

        Public Shared Function BuildWorkflowLogLabel(workflowId As String,
                                                     phase As String,
                                                     Optional toolName As String = "",
                                                     Optional agentName As String = "",
                                                     Optional hostName As String = "") As String
            Dim parts As New List(Of String)()

            If Not String.IsNullOrWhiteSpace(workflowId) Then
                parts.Add("[workflowId: " & workflowId.Trim() & "]")
            End If

            If Not String.IsNullOrWhiteSpace(phase) Then
                parts.Add("[phase: " & phase.Trim() & "]")
            End If

            If Not String.IsNullOrWhiteSpace(toolName) Then
                parts.Add("[tool: " & toolName.Trim() & "]")
            End If

            If Not String.IsNullOrWhiteSpace(agentName) Then
                parts.Add("[agent: " & agentName.Trim() & "]")
            End If

            If Not String.IsNullOrWhiteSpace(hostName) Then
                parts.Add("[host: " & hostName.Trim() & "]")
            End If

            Return String.Join(" ", parts)
        End Function


        Public Shared Function ComposeWorkflowLogMessage(message As String,
                                                         workflowId As String,
                                                         phase As String,
                                                         Optional toolName As String = "",
                                                         Optional agentName As String = "",
                                                         Optional hostName As String = "",
                                                         Optional leadingMarker As String = "") As String
            Dim marker As String = If(leadingMarker, "").Trim()
            Dim coreMessage As String = If(message, "").Trim()
            Dim metadata As String = BuildWorkflowLogLabel(workflowId, phase, toolName, agentName, hostName)

            Dim parts As New List(Of String)()

            If marker <> "" Then
                parts.Add(marker)
            End If

            If coreMessage <> "" Then
                parts.Add(coreMessage)
            End If

            Dim result As String = String.Join(" ", parts).Trim()

            If metadata <> "" Then
                If result <> "" Then
                    result &= " " & metadata
                Else
                    result = metadata
                End If
            End If

            Return result.Trim()
        End Function


        Public Shared Function NormalizeContentKind(value As String) As String
            Select Case If(value, "").Trim().ToLowerInvariant()
                Case "runtime_state", "tool_result", "source_record", "note", "summary", "draft"
                    Return If(value, "").Trim().ToLowerInvariant()
                Case Else
                    Return "unknown"
            End Select
        End Function

        Public Shared Function NormalizeSource(value As String) As String
            Select Case If(value, "").Trim().ToLowerInvariant()
                Case "host", "tool", "agent", "model", "user"
                    Return If(value, "").Trim().ToLowerInvariant()
                Case Else
                    Return "unknown"
            End Select
        End Function

        Public Shared Function NormalizeTrustLevel(value As String) As String
            Select Case If(value, "").Trim().ToLowerInvariant()
                Case "authoritative", "advisory", "validated", "unvalidated"
                    Return If(value, "").Trim().ToLowerInvariant()
                Case Else
                    Return "advisory"
            End Select
        End Function

        Public Shared Function EnsureMetadataDefaults(metadata As SessionMemoryMetadata) As SessionMemoryMetadata
            Dim result As SessionMemoryMetadata = If(metadata, New SessionMemoryMetadata())

            If String.IsNullOrWhiteSpace(result.WorkflowId) Then
                result.WorkflowId = CurrentWorkflowId
            End If

            If result.CreatedAt = DateTime.MinValue Then
                result.CreatedAt = DateTime.UtcNow
            End If

            If String.IsNullOrWhiteSpace(result.Source) Then
                result.Source = If(String.IsNullOrWhiteSpace(result.WorkflowId), "unknown", "model")
            End If

            result.Source = NormalizeSource(result.Source)
            result.ContentKind = NormalizeContentKind(result.ContentKind)

            If result.Source = "host" Then
                result.TrustedForRuntime = True
            End If

            If String.IsNullOrWhiteSpace(result.TrustLevel) Then
                result.TrustLevel = If(result.TrustedForRuntime, "authoritative", "advisory")
            Else
                result.TrustLevel = NormalizeTrustLevel(result.TrustLevel)
            End If

            Return result
        End Function

        Public Shared Function StartWorkflow(workflowId As String, hostPipeline As String) As WorkflowRuntimeState
            If String.IsNullOrWhiteSpace(workflowId) Then
                workflowId = CreateWorkflowId()
            End If

            SyncLock _sync
                Dim state = GetOrLoadUnlocked(workflowId, hostPipeline)
                Dim nowUtc = DateTime.UtcNow

                If state.CreatedAt = DateTime.MinValue Then
                    state.CreatedAt = nowUtc
                End If

                state.UpdatedAt = nowUtc
                state.HostPipeline = If(hostPipeline, "")
                state.CurrentPhase = "workflow_started"
                state.Authoritative = True

                WriteCheckpointUnlocked(state, "workflow_started")
                Return CloneState(state)
            End SyncLock
        End Function

        Public Shared Function AttachWorkflow(workflowId As String, hostPipeline As String) As WorkflowRuntimeState
            If String.IsNullOrWhiteSpace(workflowId) Then
                workflowId = CreateWorkflowId()
            End If

            SyncLock _sync
                Dim state = GetOrLoadUnlocked(workflowId, hostPipeline)

                If state.CreatedAt = DateTime.MinValue Then
                    Dim nowUtc = DateTime.UtcNow
                    state.CreatedAt = nowUtc
                    state.UpdatedAt = nowUtc
                    state.CurrentPhase = "workflow_started"
                    state.Authoritative = True
                    WriteCheckpointUnlocked(state, "workflow_started")
                End If

                Return CloneState(state)
            End SyncLock
        End Function

        Public Shared Function ResumeWorkflow(workflowId As String,
                                              hostPipeline As String,
                                              Optional continuationRetentionDays As System.Int32 = 0) As WorkflowRuntimeState
            If String.IsNullOrWhiteSpace(workflowId) Then
                Throw New System.ArgumentException("A workflow id is required for continuation.", NameOf(workflowId))
            End If

            SyncLock _sync
                Dim state As WorkflowRuntimeState = GetOrLoadUnlocked(workflowId, System.String.Empty)
                Dim requestedHost As System.String = If(hostPipeline, System.String.Empty).Trim()
                If requestedHost <> System.String.Empty AndAlso
                   state IsNot Nothing AndAlso
                   Not System.String.IsNullOrWhiteSpace(state.HostPipeline) AndAlso
                   Not System.String.Equals(state.HostPipeline, requestedHost, System.StringComparison.OrdinalIgnoreCase) Then
                    Throw New System.InvalidOperationException("The requested workflow continuation belongs to a different host pipeline.")
                End If
                Dim snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot = Nothing
                If Not _continuations.TryGetValue(workflowId, snapshot) OrElse snapshot Is Nothing Then
                    Throw New System.InvalidOperationException("The requested workflow has no resumable continuation checkpoint.")
                End If

                If IsContinuationExpired(snapshot) Then
                    _continuations.Remove(workflowId)
                    DeleteContinuationArtifactsUnlocked(workflowId)
                    Throw New System.InvalidOperationException("The requested workflow continuation checkpoint has expired.")
                End If

                snapshot.ResumeCount += 1
                RefreshContinuationExpiryUnlocked(
                    snapshot,
                    If(continuationRetentionDays > 0, continuationRetentionDays, snapshot.RetentionDays))
                state.CurrentPhase = "workflow_resumed"
                state.UpdatedAt = DateTime.UtcNow
                If requestedHost <> System.String.Empty Then state.HostPipeline = requestedHost
                state.Authoritative = True
                WriteCheckpointUnlocked(state, "workflow_resumed")
                Return CloneState(state)
            End SyncLock
        End Function

        Public Shared Function TryGetContinuationSnapshot(
            workflowId As String,
            ByRef snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot) As Boolean

            snapshot = Nothing
            If String.IsNullOrWhiteSpace(workflowId) Then Return False

            SyncLock _sync
                GetOrLoadUnlocked(workflowId, "")
                Dim stored As ToolCallSequencing.ToolingRunContinuationSnapshot = Nothing
                If Not _continuations.TryGetValue(workflowId, stored) OrElse stored Is Nothing Then Return False
                If IsContinuationExpired(stored) Then
                    _continuations.Remove(workflowId)
                    DeleteContinuationArtifactsUnlocked(workflowId)
                    Return False
                End If
                snapshot = CloneContinuationSnapshot(stored)
                Return snapshot IsNot Nothing
            End SyncLock
        End Function

        Public Shared Function HasContinuationSnapshot(workflowId As String) As Boolean
            Dim snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot = Nothing
            Return TryGetContinuationSnapshot(workflowId, snapshot)
        End Function

        ''' <summary>
        ''' Explicitly abandons one resumable continuation without deleting the workflow's
        ''' diagnostic runtime history. The continuation snapshot and cached artifacts are
        ''' removed and the checkpoint is rewritten without resumable state.
        ''' </summary>
        Public Shared Function InvalidateContinuation(
            workflowId As System.String,
            Optional expectedContinuationKey As System.String = "",
            Optional expectedHostPipeline As System.String = "") As System.Boolean

            Dim id As System.String = If(workflowId, System.String.Empty).Trim()
            If id = System.String.Empty Then Return False

            SyncLock _sync
                Dim checkpointPath As System.String = GetCheckpointPath(id)
                If Not _continuations.ContainsKey(id) AndAlso Not System.IO.File.Exists(checkpointPath) Then Return False

                Dim state As WorkflowRuntimeState = GetOrLoadUnlocked(id, System.String.Empty)
                Dim snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot = Nothing
                If Not _continuations.TryGetValue(id, snapshot) OrElse snapshot Is Nothing Then Return False

                Dim expectedKey As System.String = If(expectedContinuationKey, System.String.Empty).Trim()
                If expectedKey <> System.String.Empty AndAlso
                   Not System.String.Equals(If(snapshot.ContinuationKey, System.String.Empty).Trim(), expectedKey, System.StringComparison.Ordinal) Then
                    Return False
                End If

                Dim expectedHost As System.String = If(expectedHostPipeline, System.String.Empty).Trim()
                If expectedHost <> System.String.Empty AndAlso
                   (state Is Nothing OrElse
                    Not System.String.Equals(If(state.HostPipeline, System.String.Empty), expectedHost, System.StringComparison.OrdinalIgnoreCase)) Then
                    Return False
                End If

                _continuations.Remove(id)
                DeleteContinuationArtifactsUnlocked(id)

                If state Is Nothing Then Return True
                state.UpdatedAt = System.DateTime.UtcNow
                Return WriteCheckpointUnlocked(state, "continuation_invalidated")
            End SyncLock
        End Function

        Public Shared Function FindBlockedContinuationWorkflowId(
            continuationKey As String,
            Optional hostPipeline As String = "") As String
            Return FindRetainedOutcomeWorkflowId(continuationKey, hostPipeline, True)
        End Function

        Public Shared Function FindResultRecoveryWorkflowId(continuationKey As System.String,
                                                           hostPipeline As System.String) As System.String
            Return FindRetainedOutcomeWorkflowId(continuationKey, hostPipeline, False)
        End Function

        Private Shared Function FindRetainedOutcomeWorkflowId(continuationKey As System.String,
                                                             hostPipeline As System.String,
                                                             requireRetryEligibility As System.Boolean) As System.String
            Dim key As String = If(continuationKey, "").Trim()
            If key = "" Then Return ""

            SyncLock _sync
                Try
                    Dim dir As String = GetPrivateWorkflowDirectory()
                    If Not Directory.Exists(dir) Then Return ""
                    QueueArtifactMaintenance()

                    Dim bestWorkflowId As String = ""
                    Dim bestWrittenAt As DateTime = DateTime.MinValue

                    For Each checkpointPath As String In Directory.GetFiles(dir, "*.json", SearchOption.TopDirectoryOnly)
                        Dim envelope As WorkflowCheckpointEnvelope = LoadCheckpointEnvelopeFromPathUnlocked(checkpointPath)
                        If envelope Is Nothing OrElse envelope.RuntimeState Is Nothing OrElse envelope.ContinuationState Is Nothing Then Continue For
                        If Not requireRetryEligibility AndAlso (envelope.ContinuationState.SchemaVersion <> 1 OrElse System.String.IsNullOrWhiteSpace(envelope.ContinuationState.SequencingStateJson)) Then Continue For
                        Dim blocked = System.String.Equals(envelope.RuntimeState.CurrentPhase, "final_blocked", System.StringComparison.OrdinalIgnoreCase)
                        Dim deliveryPending = System.String.Equals(envelope.RuntimeState.CurrentPhase, "delivery_pending", System.StringComparison.OrdinalIgnoreCase)
                        If requireRetryEligibility Then
                            If Not blocked OrElse Not envelope.RuntimeState.ContinuationRetryAllowed Then Continue For
                        ElseIf Not blocked AndAlso Not deliveryPending Then
                            Continue For
                        End If
                        If IsContinuationExpired(envelope.ContinuationState) Then Continue For
                        If Not String.Equals(If(envelope.ContinuationState.ContinuationKey, "").Trim(), key, StringComparison.Ordinal) Then Continue For
                        If Not String.IsNullOrWhiteSpace(hostPipeline) AndAlso
                           Not String.Equals(If(envelope.RuntimeState.HostPipeline, ""), hostPipeline, StringComparison.OrdinalIgnoreCase) Then Continue For

                        If envelope.WrittenAt >= bestWrittenAt Then
                            bestWrittenAt = envelope.WrittenAt
                            bestWorkflowId = If(envelope.WorkflowId, "").Trim()
                        End If
                    Next

                    Return bestWorkflowId
                Catch
                    Return ""
                End Try
            End SyncLock
        End Function

        ' Read-only result access uses the same identity, expiry and private checkpoint
        ' boundary as continuation. It never grants permission to execute tools again.
        Public Shared Function TryGetResultRecoverySnapshot(
            workflowId As System.String, continuationKey As System.String, hostPipeline As System.String,
            ByRef snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot) As System.Boolean
            snapshot = Nothing
            If System.String.IsNullOrWhiteSpace(workflowId) OrElse System.String.IsNullOrWhiteSpace(continuationKey) OrElse System.String.IsNullOrWhiteSpace(hostPipeline) Then Return False
            SyncLock _sync
                Dim envelope = LoadCheckpointEnvelopeUnlocked(workflowId)
                If envelope Is Nothing OrElse envelope.RuntimeState Is Nothing OrElse envelope.ContinuationState Is Nothing Then Return False
                If envelope.ContinuationState.SchemaVersion <> 1 OrElse System.String.IsNullOrWhiteSpace(envelope.ContinuationState.SequencingStateJson) Then Return False
                If Not System.String.Equals(envelope.WorkflowId, workflowId, System.StringComparison.Ordinal) OrElse
                   Not System.String.Equals(envelope.RuntimeState.HostPipeline, hostPipeline, System.StringComparison.OrdinalIgnoreCase) OrElse
                   Not System.String.Equals(envelope.ContinuationState.ContinuationKey, continuationKey, System.StringComparison.Ordinal) OrElse
                   IsContinuationExpired(envelope.ContinuationState) Then Return False
                If Not System.String.Equals(envelope.RuntimeState.CurrentPhase, "final_blocked", System.StringComparison.OrdinalIgnoreCase) AndAlso
                   Not System.String.Equals(envelope.RuntimeState.CurrentPhase, "delivery_pending", System.StringComparison.OrdinalIgnoreCase) Then Return False
                snapshot = CloneContinuationSnapshot(envelope.ContinuationState)
                Return snapshot IsNot Nothing
            End SyncLock
        End Function

        Public Shared Function PreserveDeliveryOutcome(
            workflowId As System.String, hostPipeline As System.String,
            sequencingState As ToolCallSequencing.ToolingRunState,
            originalRequest As System.String, userResponse As System.String,
            continuationKey As System.String, retentionDays As System.Int32) As System.Boolean
            If System.String.IsNullOrWhiteSpace(workflowId) OrElse System.String.IsNullOrWhiteSpace(hostPipeline) OrElse sequencingState Is Nothing OrElse System.String.IsNullOrWhiteSpace(continuationKey) Then Return False
            SyncLock _sync
                Try
                    ' Check persisted identity before the legacy loader applies its host label.
                    Dim existingEnvelope = LoadCheckpointEnvelopeUnlocked(workflowId)
                    If existingEnvelope IsNot Nothing Then
                        If existingEnvelope.RuntimeState Is Nothing OrElse Not System.String.Equals(existingEnvelope.RuntimeState.HostPipeline, hostPipeline, System.StringComparison.OrdinalIgnoreCase) Then Return False
                        If existingEnvelope.ContinuationState IsNot Nothing AndAlso Not System.String.Equals(existingEnvelope.ContinuationState.ContinuationKey, continuationKey, System.StringComparison.Ordinal) Then Return False
                    End If
                    Dim state = GetOrLoadUnlocked(workflowId, hostPipeline)
                    If state Is Nothing OrElse Not System.String.Equals(state.HostPipeline, hostPipeline, System.StringComparison.OrdinalIgnoreCase) Then Return False
                    Dim prior As ToolCallSequencing.ToolingRunContinuationSnapshot = Nothing
                    _continuations.TryGetValue(workflowId, prior)
                    If prior IsNot Nothing AndAlso Not System.String.Equals(prior.ContinuationKey, continuationKey, System.StringComparison.Ordinal) Then Return False
                    Dim snapshot = sequencingState.CreateContinuationSnapshot(
                        If(prior IsNot Nothing AndAlso Not System.String.IsNullOrWhiteSpace(prior.OriginalUserRequestRaw), prior.OriginalUserRequestRaw, If(originalRequest, "")),
                        If(Not System.String.IsNullOrWhiteSpace(userResponse), userResponse, If(prior IsNot Nothing, prior.LastUserFacingResponse, "")), continuationKey)
                    If prior IsNot Nothing Then
                        snapshot.CreatedUtc = prior.CreatedUtc
                        snapshot.ResumeCount = prior.ResumeCount
                        snapshot.ToolResultReferences = prior.ToolResultReferences
                    End If
                    RefreshContinuationExpiryUnlocked(snapshot, retentionDays)
                    CacheContinuationArtifactsUnlocked(workflowId, snapshot)
                    _continuations(workflowId) = snapshot
                    If System.String.Equals(state.CurrentPhase, "final_complete", System.StringComparison.OrdinalIgnoreCase) OrElse
                       System.String.Equals(state.CurrentPhase, "delivery_pending", System.StringComparison.OrdinalIgnoreCase) Then
                        state.CurrentPhase = "delivery_pending"
                        state.ContinuationRetryAllowed = False
                    ElseIf Not System.String.Equals(state.CurrentPhase, "final_blocked", System.StringComparison.OrdinalIgnoreCase) Then
                        state.CurrentPhase = "final_blocked"
                        state.ContinuationRetryAllowed = False
                    End If
                    state.UpdatedAt = System.DateTime.UtcNow
                    Return WriteCheckpointUnlocked(state, state.CurrentPhase)
                Catch ex As System.Exception
                    System.Diagnostics.Trace.TraceWarning("Cannot retain delivery outcome: " & ex.ToString())
                    Return False
                End Try
            End SyncLock
        End Function

        Public NotInheritable Class OutcomeReport
            Public Property Template As System.String = ""
            Public ReadOnly Property Literals As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.Ordinal)

            Public Function Render(templateText As System.String) As System.String
                Dim source = If(templateText, "")
                For Each literal In Literals
                    If System.Text.RegularExpressions.Regex.Matches(source, System.Text.RegularExpressions.Regex.Escape(literal.Key)).Count <> 1 Then
                        Throw New System.IO.InvalidDataException("The outcome translation changed a required literal placeholder: " & literal.Key)
                    End If
                Next
                Const pattern As System.String = "\{\{OUTCOME_[A-Z_]+\}\}"
                For Each token As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(source, pattern)
                    If Not Literals.ContainsKey(token.Value) Then Throw New System.IO.InvalidDataException("The outcome translation added an unknown placeholder.")
                Next
                ' One substitution pass: never interpret placeholders inside user content.
                Return System.Text.RegularExpressions.Regex.Replace(source, pattern, Function(token) Literals(token.Value))
            End Function
        End Class

        Public Shared Function BuildOutcomeReport(
            runState As ToolCallSequencing.ToolingRunState, userResponse As System.String,
            deliveredNames As System.Collections.Generic.IEnumerable(Of System.String),
            nextAction As System.String, Optional additionalNotice As System.String = "",
            Optional readOnlyRetrieval As System.Boolean = False) As OutcomeReport
            Dim result As New OutcomeReport()
            Dim sb As New System.Text.StringBuilder()
            Dim names = If(deliveredNames, System.Linq.Enumerable.Empty(Of System.String)()).
                Where(Function(name) Not System.String.IsNullOrWhiteSpace(name)).
                Select(Function(name) System.IO.Path.GetFileName(name)).Distinct(System.StringComparer.OrdinalIgnoreCase).ToList()
            Const incompleteNotice As System.String = "I could not complete your request."
            Dim opening As System.String = additionalNotice
            If System.String.IsNullOrWhiteSpace(opening) Then opening = incompleteNotice
            If readOnlyRetrieval Then opening = "Here is what I could recover from your earlier request."
            Dim blocking = ToolCallSequencing.ReportedOutcomeFailure(runState)
            If blocking IsNot Nothing AndAlso Not readOnlyRetrieval AndAlso System.String.IsNullOrWhiteSpace(additionalNotice) Then
                Select Case blocking.Category
                    Case ToolCallSequencing.ToolFailureCategory.DocumentProcessing
                        opening = "I stopped while processing a document needed for your request."
                    Case ToolCallSequencing.ToolFailureCategory.ArtifactContract
                        opening = "I could not confirm that the requested file was ready to use."
                    Case ToolCallSequencing.ToolFailureCategory.Transport
                        opening = "A service I needed could not complete the request."
                    Case ToolCallSequencing.ToolFailureCategory.Model
                        opening = "I could not finish one part of your request because I received no usable answer."
                End Select
            End If
            If Not readOnlyRetrieval Then
                If System.String.IsNullOrWhiteSpace(additionalNotice) Then
                    If blocking IsNot Nothing Then
                        Select Case If(blocking.IncidentCode, blocking.ErrorCode)
                            Case "unresolved_tool_failure"
                                opening = "A delegated step could not be completed."
                        End Select
                    Else
                        Select Case runState?.FinalOutcomeCode
                            Case "llm_transport_timeout", "llm_transport_retry_exhausted", "model_http_failure"
                                opening = "The model service could not finish this request."
                            Case "empty_model_response", SubAgentRuntimeHardening.ModelEmptyResponseCode, "non_user_facing_final_text"
                                opening = "I could not obtain a usable final answer."
                            Case "max_iterations_no_user_facing_final"
                                opening = "I reached the processing limit before I could finish the request."
                        End Select
                    End If
                End If
                If names.Count > 0 Then
                    Const partialNotice As System.String = "I prepared files for part of your request. Please check them before use."
                    If opening = incompleteNotice Then
                        opening = partialNotice
                    Else
                        opening = partialNotice & " " & opening
                    End If
                End If
            End If
            sb.AppendLine(opening).AppendLine()
            If runState IsNot Nothing AndAlso runState.ExpectedDeliverableSlots IsNot Nothing Then
                Dim missing As New System.Collections.Generic.List(Of System.String)()
                Dim otherFormats As New System.Collections.Generic.List(Of System.String)()
                Dim availableFiles As New System.Collections.Generic.List(Of System.String)(names)
                ' A delivered file covers at most one expected file of that type.
                For Each slot In runState.ExpectedDeliverableSlots
                    Dim ext As System.String = If(slot?.RequiredFileExtension, "").Trim().ToLowerInvariant()
                    If Not System.Text.RegularExpressions.Regex.IsMatch(ext, "\A\.[a-z0-9]+(?:\.[a-z0-9]+)*\z") Then Continue For
                    Dim found As System.Int32 = availableFiles.FindIndex(Function(name) name.EndsWith(ext, System.StringComparison.OrdinalIgnoreCase))
                    If found >= 0 Then
                        availableFiles.RemoveAt(found)
                    Else
                        Dim label As System.String
                        Select Case ext
                            Case ".xlsx", ".xlsm", ".xls"
                                label = "Excel workbook"
                            Case ".docx", ".docm", ".doc"
                                label = "Word document"
                            Case ".pptx", ".pptm"
                                label = "PowerPoint presentation"
                            Case ".pdf"
                                label = "PDF"
                            Case Else
                                If Not otherFormats.Contains(ext) Then otherFormats.Add(ext)
                                Continue For
                        End Select
                        If Not missing.Contains(label) Then missing.Add(label)
                    End If
                Next
                If otherFormats.Count > 0 Then
                    result.Literals.Add("{{OUTCOME_FORMATS}}", System.String.Join(", ", otherFormats))
                    missing.Add("{{OUTCOME_FORMATS}}")
                End If
                If missing.Count > 0 Then sb.AppendLine("Requested files I could not deliver: " & System.String.Join(", ", missing) & ".").AppendLine()
            End If
            If names.Count > 0 Then
                sb.AppendLine("Files prepared for delivery: {{OUTCOME_FILES}}.").AppendLine()
                result.Literals.Add("{{OUTCOME_FILES}}", System.String.Join(", ", names.Select(Function(name) OutcomeLabel(name))))
            End If
            If runState IsNot Nothing AndAlso runState.HasUnresolvedToolFailure AndAlso runState.UnresolvedToolFailures IsNot Nothing Then
                For Each capability In runState.UnresolvedToolFailures.Where(
                    Function(item) item IsNot Nothing AndAlso Not item.RecoveryEvidenceObserved AndAlso
                        If(item.ToolName, "").StartsWith(AgentToolRouter.AgentToolPrefix, System.StringComparison.OrdinalIgnoreCase) AndAlso
                        Not System.String.IsNullOrWhiteSpace(item.ServiceErrorDetails?.MissingCapability)).
                    Select(Function(item) item.ServiceErrorDetails.MissingCapability).Distinct(System.StringComparer.OrdinalIgnoreCase)
                    sb.AppendLine("I could not complete a step that requires " & capability & ".").AppendLine()
                Next
            End If
            Dim answer As System.String = ToolCallSequencing.UserFacingOutcomeText(userResponse, runState)
            If answer.Length > 0 Then
                sb.AppendLine("{{OUTCOME_ANSWER}}").AppendLine()
                result.Literals.Add("{{OUTCOME_ANSWER}}", answer)
            End If
            sb.AppendLine(nextAction)
            result.Template = sb.ToString()
            Return result
        End Function

        Private Shared Function OutcomeLabel(value As System.String) As System.String
            Return If(value, "").Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").
                Replace("[", "\[").Replace("]", "\]").Replace("*", "\*").Replace("_", "\_").Replace("`", "\`").
                Replace(Microsoft.VisualBasic.vbCr, " ").Replace(Microsoft.VisualBasic.vbLf, " ")
        End Function

        Public Shared Function GetLatestBlockedContinuationUserLanguage(
            continuationKey As String,
            Optional hostPipeline As String = "") As String

            Dim key As String = If(continuationKey, "").Trim()
            If key = "" Then Return ""

            SyncLock _sync
                Try
                    Dim dir As String = GetPrivateWorkflowDirectory()
                    If Not Directory.Exists(dir) Then Return ""

                    Dim bestLanguage As String = ""
                    Dim bestWrittenAt As DateTime = DateTime.MinValue

                    For Each checkpointPath As String In Directory.GetFiles(dir, "*.json", SearchOption.TopDirectoryOnly)
                        Dim envelope As WorkflowCheckpointEnvelope = LoadCheckpointEnvelopeFromPathUnlocked(checkpointPath)
                        If envelope Is Nothing OrElse envelope.RuntimeState Is Nothing OrElse envelope.ContinuationState Is Nothing Then Continue For
                        If Not String.Equals(envelope.RuntimeState.CurrentPhase, "final_blocked", StringComparison.OrdinalIgnoreCase) Then Continue For
                        If Not String.Equals(If(envelope.ContinuationState.ContinuationKey, "").Trim(), key, StringComparison.Ordinal) Then Continue For
                        If Not String.IsNullOrWhiteSpace(hostPipeline) AndAlso
                           Not String.Equals(If(envelope.RuntimeState.HostPipeline, ""), hostPipeline, StringComparison.OrdinalIgnoreCase) Then Continue For

                        If envelope.WrittenAt >= bestWrittenAt Then
                            bestWrittenAt = envelope.WrittenAt
                            bestLanguage = ExtractContinuationUserLanguage(envelope.ContinuationState)
                        End If
                    Next

                    Return bestLanguage
                Catch
                    Return ""
                End Try
            End SyncLock
        End Function

        ' Offer retry only from positive host evidence, never from blocked prose or a URL.
        Private Shared Function IsTransientContinuationReason(reason As System.String,
                                                               runState As ToolCallSequencing.ToolingRunState) As System.Boolean
            If runState IsNot Nothing AndAlso runState.HasUnresolvedToolFailure Then Return False
            Select Case If(reason, System.String.Empty).Trim().ToLowerInvariant()
                Case "llm_transport_retry_exhausted", "llm_transport_timeout"
                    Return True
                Case Else
                    Return False
            End Select
        End Function

        Public Shared Function CanOfferContinuationRetry(workflowId As System.String) As System.Boolean
            Dim state As WorkflowRuntimeState = GetState(workflowId)
            Return state IsNot Nothing AndAlso state.ContinuationRetryAllowed AndAlso
                   System.String.Equals(state.CurrentPhase, "final_blocked", System.StringComparison.OrdinalIgnoreCase) AndAlso
                   HasContinuationSnapshot(workflowId)
        End Function

        Public Shared Function PrependContinuationNotice(text As System.String, notice As System.String) As System.String
            Dim body As System.String = If(text, System.String.Empty).Trim()
            Dim hint As System.String = If(notice, System.String.Empty).Trim()
            If hint.Length = 0 OrElse body.IndexOf(hint, System.StringComparison.Ordinal) >= 0 Then Return body
            If body.Length = 0 Then Return hint
            Return hint & System.Environment.NewLine & System.Environment.NewLine & body
        End Function

        Public Shared Function BuildContinuationRetryHint(userLanguage As String) As String
            Select Case NormalizeUserLanguageKey(userLanguage)
                Case "de"
                    Return "Antworten Sie auf diese E-Mail mit `retry` als erster Zeile. Ich setze den Vorgang am gespeicherten Stand fort und nutze passende, verifizierte Ergebnisse weiter. Darunter können Sie weitere Anweisungen ergänzen."
                Case "fr"
                    Return "Répondez à cet e-mail avec `retry` sur la première ligne. Je reprendrai le travail à partir du point de reprise et réutiliserai les résultats vérifiés appropriés. Vous pouvez ajouter des instructions en dessous."
                Case "it"
                    Return "Rispondi a questa e-mail con `retry` nella prima riga. Riprenderò il lavoro dal punto di ripresa e riutilizzerò i risultati verificati appropriati. Puoi aggiungere istruzioni nelle righe successive."
                Case Else
                    Return "Reply to this email with `retry` as the first line. I will continue from the checkpoint and reuse suitable verified results. You may add further instructions below it."
            End Select
        End Function

        Public Shared Function BuildContinuationUnavailableNotice(userLanguage As String) As String
            Select Case NormalizeUserLanguageKey(userLanguage)
                Case "de"
                    Return "Ich finde für diese Unterhaltung keinen nutzbaren Fortsetzungspunkt. Ich habe keinen neuen Lauf gestartet, damit ich keine Dateien oder andere bereits erledigte Aktionen wiederhole. Wenn Sie die Aufgabe neu starten möchten, senden oder formulieren Sie sie bitte erneut als neue Anfrage."
                Case "fr"
                    Return "Je n’ai plus trouvé d’exécution bloquée pouvant être reprise pour cette conversation. Je n’ai pas lancé une nouvelle exécution, car cela pourrait recréer des fichiers ou répéter d’autres actions déjà effectuées avec succès. Si vous souhaitez recommencer la tâche, veuillez la renvoyer ou la reformuler comme une nouvelle demande."
                Case "it"
                    Return "Non trovo un punto di ripresa valido per questa conversazione. Non ho avviato una nuova esecuzione, perché ciò potrebbe ricreare file o ripetere altre azioni già completate con successo. Se desideri ricominciare l’attività, inviala o formulala nuovamente come nuova richiesta."
                Case Else
                    Return "I could not find a resumable blocked workflow checkpoint for this conversation. I have not started a fresh run, because doing so could repeat file creation or other actions that may already have succeeded. Please resend or restate the task if you want to start it again as a new request."
            End Select
        End Function

        Public Shared Function GetState(workflowId As String) As WorkflowRuntimeState
            If String.IsNullOrWhiteSpace(workflowId) Then Return Nothing

            SyncLock _sync
                Dim state = GetOrLoadUnlocked(workflowId, "")
                Return CloneState(state)
            End SyncLock
        End Function

        Public Shared Function NoteSkillLoaded(workflowId As String,
                                               hostPipeline As String,
                                               skillName As String) As Boolean
            If String.IsNullOrWhiteSpace(workflowId) Then Return False

            SyncLock _sync
                Dim state = GetOrLoadUnlocked(workflowId, hostPipeline)
                state.ActiveSkillName = If(skillName, "")
                state.CurrentPhase = "skill_loaded"
                state.UpdatedAt = DateTime.UtcNow
                Return WriteCheckpointUnlocked(state, "skill_loaded")
            End SyncLock
        End Function

        Public Shared Function NoteToolCallResult(workflowId As String,
                                                  hostPipeline As String,
                                                  toolName As String,
                                                  succeeded As Boolean,
                                                  resultRef As String,
                                                  outputReference As String,
                                                  sourceRefs As IEnumerable(Of String),
                                                  retryCount As Integer) As Boolean
            If String.IsNullOrWhiteSpace(workflowId) Then Return False

            SyncLock _sync
                Dim state = GetOrLoadUnlocked(workflowId, hostPipeline)
                state.CurrentPhase = If(succeeded, "tool_call_succeeded", "tool_call_failed")
                state.UpdatedAt = DateTime.UtcNow
                state.RetryCount = Math.Max(0, retryCount)

                If succeeded Then
                    state.LastSuccessfulTool = If(toolName, "")
                    state.ToolCallSuccessCount += 1
                    state.UnresolvedToolFailure = False
                Else
                    state.LastFailedTool = If(toolName, "")
                    state.ToolCallFailureCount += 1
                    state.UnresolvedToolFailure = True
                End If

                If Not String.IsNullOrWhiteSpace(resultRef) Then
                    state.LastStructuredToolResultRef = resultRef
                End If

                If Not String.IsNullOrWhiteSpace(outputReference) Then
                    state.LastKnownOutputReference = outputReference
                End If

                If sourceRefs IsNot Nothing Then
                    state.LastKnownSourceRefs =
                        sourceRefs.
                            Where(Function(x) Not String.IsNullOrWhiteSpace(x)).
                            Select(Function(x) x.Trim()).
                            Distinct(StringComparer.OrdinalIgnoreCase).
                            Take(5).
                            ToList()
                End If

                Return WriteCheckpointUnlocked(state, state.CurrentPhase)
            End SyncLock
        End Function

        Public Shared Function NoteSubAgentInvoked(workflowId As String,
                                                   hostPipeline As String,
                                                   agentName As String) As Boolean
            If String.IsNullOrWhiteSpace(workflowId) Then Return False

            SyncLock _sync
                Dim state = GetOrLoadUnlocked(workflowId, hostPipeline)
                state.CurrentPhase = "sub_agent_invoked"
                state.UpdatedAt = DateTime.UtcNow
                Return WriteCheckpointUnlocked(state, "sub_agent_invoked")
            End SyncLock
        End Function

        Public Shared Function NoteSubAgentReturned(workflowId As String,
                                                    hostPipeline As String,
                                                    agentName As String,
                                                    succeeded As Boolean) As Boolean
            If String.IsNullOrWhiteSpace(workflowId) Then Return False

            SyncLock _sync
                Dim state = GetOrLoadUnlocked(workflowId, hostPipeline)
                state.CurrentPhase = "sub_agent_returned"
                state.UpdatedAt = DateTime.UtcNow
                If Not succeeded Then
                    state.UnresolvedToolFailure = True
                End If
                Return WriteCheckpointUnlocked(state, "sub_agent_returned")
            End SyncLock
        End Function

        Public Shared Function NoteMemoryReferenceCreated(workflowId As String,
                                                          hostPipeline As String,
                                                          memoryKey As String,
                                                          metadata As SessionMemoryMetadata,
                                                          Optional sourceRecord As WorkflowSourceRecord = Nothing) As Boolean
            If String.IsNullOrWhiteSpace(workflowId) Then Return False

            SyncLock _sync
                Dim state = GetOrLoadUnlocked(workflowId, hostPipeline)
                state.UpdatedAt = DateTime.UtcNow

                Dim contentKind As String = NormalizeContentKind(If(metadata?.ContentKind, "unknown"))

                If contentKind = "source_record" Then
                    state.CurrentPhase = "source_reference_created"

                    Dim newRefs As New List(Of String)(state.LastKnownSourceRefs)

                    If sourceRecord IsNot Nothing Then
                        If Not String.IsNullOrWhiteSpace(sourceRecord.SourceId) Then
                            newRefs.Add(sourceRecord.SourceId)
                        ElseIf Not String.IsNullOrWhiteSpace(sourceRecord.Reference) Then
                            newRefs.Add(sourceRecord.Reference)
                        ElseIf Not String.IsNullOrWhiteSpace(sourceRecord.Title) Then
                            newRefs.Add(sourceRecord.Title)
                        End If
                    ElseIf Not String.IsNullOrWhiteSpace(memoryKey) Then
                        newRefs.Add(memoryKey)
                    End If

                    state.LastKnownSourceRefs =
                        newRefs.
                            Where(Function(x) Not String.IsNullOrWhiteSpace(x)).
                            Select(Function(x) x.Trim()).
                            Distinct(StringComparer.OrdinalIgnoreCase).
                            Take(5).
                            ToList()

                    Return WriteCheckpointUnlocked(state, "source_reference_created")
                End If

                state.CurrentPhase = "memory_reference_created"

                If contentKind = "tool_result" AndAlso Not String.IsNullOrWhiteSpace(memoryKey) Then
                    state.LastStructuredToolResultRef = memoryKey
                End If

                Return WriteCheckpointUnlocked(state, "memory_reference_created")
            End SyncLock
        End Function

        ' Record monotonic timestamps on the worker. Only the host logs the
        ' intervals, after the lock and disk handles have been released.
        Public NotInheritable Class FinalCheckpointTiming
            Friend ReadOnly Clock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
            Friend Worker, Acquired, Writing, Serialized, Flushed, Finished As System.Int64
            Friend Published As System.Int64 = -1
            Friend Snapshot As WorkflowRuntimeState

            Public ReadOnly Property RuntimeState As WorkflowRuntimeState
                Get
                    Return Snapshot
                End Get
            End Property

            Public Function Details() As System.String
                If Snapshot Is Nothing Then Return "worker_incomplete"
                Dim detail As System.String = $"queueMs={Worker} lockMs={Acquired - Worker} prepareMs={Writing - Acquired}"
                If Published < 0 Then
                    detail &= $" writeAttemptMs={Finished - Writing}"
                Else
                    detail &= $" serializeMs={Serialized - Writing} flushMs={Flushed - Serialized} publishMs={Published - Flushed}"
                End If
                Return detail & $" workerTotalMs={Finished} resumeMs={Clock.ElapsedMilliseconds - Finished}"
            End Function
        End Class

        Public Shared Function NoteFinalStatusAsync(workflowId As System.String, hostPipeline As System.String,
            isBlocked As System.Boolean, sequencingState As ToolCallSequencing.ToolingRunState,
            originalUserRequestRaw As System.String, lastUserFacingResponse As System.String,
            continuationKey As System.String, continuationRetentionDays As System.Int32,
            blockedReason As System.String, Optional timing As FinalCheckpointTiming = Nothing) As System.Threading.Tasks.Task(Of System.Boolean)
            Return System.Threading.Tasks.Task.Run(
                Function() As System.Boolean
                    If timing IsNot Nothing Then timing.Worker = timing.Clock.ElapsedMilliseconds
                    Dim saved As System.Boolean = NoteFinalStatus(workflowId, hostPipeline, isBlocked,
                        sequencingState, originalUserRequestRaw, lastUserFacingResponse, continuationKey,
                        continuationRetentionDays, blockedReason, timing)
                    If saved Then QueueArtifactMaintenance()
                    If timing IsNot Nothing Then timing.Finished = timing.Clock.ElapsedMilliseconds
                    Return saved
                End Function)
        End Function

        Public Shared Function NoteFinalStatus(
            workflowId As String,
            hostPipeline As String,
            isBlocked As Boolean,
            Optional sequencingState As ToolCallSequencing.ToolingRunState = Nothing,
            Optional originalUserRequestRaw As String = "",
            Optional lastUserFacingResponse As String = "",
            Optional continuationKey As String = "",
            Optional continuationRetentionDays As System.Int32 = DefaultContinuationRetentionDays,
            Optional blockedReason As System.String = "",
            Optional timing As FinalCheckpointTiming = Nothing) As Boolean

            If String.IsNullOrWhiteSpace(workflowId) Then Return False

            SyncLock _sync
                If timing IsNot Nothing Then timing.Acquired = timing.Clock.ElapsedMilliseconds
                Dim state = GetOrLoadUnlocked(workflowId, hostPipeline)
                state.CurrentPhase = If(isBlocked, "final_blocked", "final_complete")
                state.ContinuationRetryAllowed = isBlocked AndAlso IsTransientContinuationReason(blockedReason, sequencingState)
                state.UpdatedAt = DateTime.UtcNow

                If isBlocked AndAlso sequencingState IsNot Nothing Then
                    Dim prior As ToolCallSequencing.ToolingRunContinuationSnapshot = Nothing
                    _continuations.TryGetValue(workflowId, prior)

                    Dim originalRequest As String = If(originalUserRequestRaw, "")
                    If prior IsNot Nothing AndAlso Not String.IsNullOrWhiteSpace(prior.OriginalUserRequestRaw) Then
                        originalRequest = prior.OriginalUserRequestRaw
                    End If

                    Dim effectiveKey As String = If(continuationKey, "").Trim()
                    If effectiveKey = "" AndAlso prior IsNot Nothing Then effectiveKey = If(prior.ContinuationKey, "").Trim()

                    Dim snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot =
                        sequencingState.CreateContinuationSnapshot(
                            originalRequest,
                            If(System.String.IsNullOrWhiteSpace(lastUserFacingResponse) AndAlso prior IsNot Nothing,
                               If(prior?.LastUserFacingResponse, ""), If(lastUserFacingResponse, "")),
                            effectiveKey)

                    If prior IsNot Nothing Then
                        snapshot.CreatedUtc = prior.CreatedUtc
                        snapshot.ResumeCount = prior.ResumeCount
                    End If

                    snapshot.ToolResultReferences = ToolResultStore.ExportReferences(workflowId)
                    If prior IsNot Nothing AndAlso prior.ToolResultReferences IsNot Nothing Then
                        snapshot.ToolResultReferences = snapshot.ToolResultReferences.Concat(prior.ToolResultReferences).Distinct(System.StringComparer.Ordinal).ToList()
                    End If
                    RefreshContinuationExpiryUnlocked(snapshot, continuationRetentionDays)
                    CacheContinuationArtifactsUnlocked(workflowId, snapshot)
                    _continuations(workflowId) = snapshot
                ElseIf Not isBlocked Then
                    ' Do not delete the durable artifact cache here. Host delivery happens
                    ' after finalization and may still reference these restored paths. Stale
                    ' continuation caches are pruned separately by age.
                    _continuations.Remove(workflowId)
                End If

                If timing IsNot Nothing Then
                    timing.Snapshot = CloneState(state)
                    timing.Writing = timing.Clock.ElapsedMilliseconds
                End If
                Return WriteCheckpointUnlocked(state, state.CurrentPhase, timing)
            End SyncLock
        End Function

        Public Shared Function BuildPromptContextBlock(workflowId As String,
                                                       Optional maxMemoryStubs As Integer = 4,
                                                       Optional maxSourceStubs As Integer = 4,
                                                       Optional includeRecentWorkflowMemoryStubs As Boolean = True) As String

            If String.IsNullOrWhiteSpace(workflowId) Then Return ""

            Dim state = GetState(workflowId)
            If state Is Nothing Then Return ""

            Dim currentEntries =
                SessionMemory.ListByWorkflowId(
                    workflowId,
                    maxItems:=Math.Max(8, maxMemoryStubs + maxSourceStubs + 2))

            Dim recentWorkflowEntries As List(Of SessionMemoryEntry) = New List(Of SessionMemoryEntry)()

            If includeRecentWorkflowMemoryStubs AndAlso currentEntries.Count = 0 Then
                recentWorkflowEntries =
                    SessionMemory.ListMostRecentWorkflowEntries(
                        excludedWorkflowId:=workflowId,
                        maxItems:=Math.Max(8, maxMemoryStubs + maxSourceStubs + 2))
            End If

            Dim memoryEntries = FilterPromptEntries(currentEntries, includeSourceRecords:=False, maxItems:=maxMemoryStubs)
            Dim sourceEntries = FilterPromptEntries(currentEntries, includeSourceRecords:=True, maxItems:=maxSourceStubs)

            Dim recentMemoryEntries = FilterPromptEntries(recentWorkflowEntries, includeSourceRecords:=False, maxItems:=maxMemoryStubs)
            Dim recentSourceEntries = FilterPromptEntries(recentWorkflowEntries, includeSourceRecords:=True, maxItems:=maxSourceStubs)
            Dim recentWorkflowId As String = GetEntriesWorkflowId(recentWorkflowEntries)

            Dim sb As New StringBuilder()
            sb.AppendLine("[RUNTIME_CONTEXT]")
            sb.AppendLine("Compact host-authored runtime context. Every memory/source stub is incomplete; use memory_get for full content before relying on omitted facts:")
            sb.AppendLine("- workflowId: " & state.WorkflowId)
            sb.AppendLine("- hostPipeline: " & state.HostPipeline)
            sb.AppendLine("- authoritativeRuntimeState: true")

            If Not String.IsNullOrWhiteSpace(state.CurrentPhase) Then
                sb.AppendLine("- currentPhase: " & state.CurrentPhase)
            End If

            If Not String.IsNullOrWhiteSpace(state.ActiveSkillName) Then
                sb.AppendLine("- activeSkillName: " & state.ActiveSkillName)
            End If

            If Not String.IsNullOrWhiteSpace(state.LastSuccessfulTool) Then
                sb.AppendLine("- lastSuccessfulTool: " & state.LastSuccessfulTool)
            End If

            If Not String.IsNullOrWhiteSpace(state.LastFailedTool) Then
                sb.AppendLine("- lastFailedTool: " & state.LastFailedTool)
            End If

            sb.AppendLine("- unresolvedToolFailure: " & If(state.UnresolvedToolFailure, "true", "false"))

            If Not String.IsNullOrWhiteSpace(state.LastStructuredToolResultRef) Then
                sb.AppendLine("- lastStructuredToolResultRef: " & state.LastStructuredToolResultRef)
            End If

            If Not String.IsNullOrWhiteSpace(state.LastKnownOutputReference) Then
                sb.AppendLine("- lastKnownOutputReference: " & state.LastKnownOutputReference)
            End If

            If state.LastKnownSourceRefs IsNot Nothing AndAlso state.LastKnownSourceRefs.Count > 0 Then
                sb.AppendLine("- lastKnownSourceRefs: " & String.Join(", ", state.LastKnownSourceRefs))
            End If

            Dim continuation As ToolCallSequencing.ToolingRunContinuationSnapshot = Nothing
            If TryGetContinuationSnapshot(workflowId, continuation) AndAlso continuation IsNot Nothing AndAlso continuation.ResumeCount > 0 Then
                sb.AppendLine("[CROSS_RUN_CONTINUATION]")
                sb.AppendLine("This is an explicit continuation of a previously blocked workflow.")
                If continuation.ToolResultReferences IsNot Nothing Then
                    Dim referenceIndex As New Newtonsoft.Json.Linq.JArray()
                    For Each resultRef As System.String In continuation.ToolResultReferences
                        Dim stored As ToolResultStore.StoredResult = Nothing
                        If ToolResultStore.TryGetForWorkflow(resultRef, workflowId, stored) Then
                            Dim descriptor As JObject = ToolResultStore.DescribeReference(stored)
                            descriptor("tool") = stored.ToolName
                            referenceIndex.Add(descriptor)
                        Else
                            referenceIndex.Add(New Newtonsoft.Json.Linq.JObject(
                                New Newtonsoft.Json.Linq.JProperty("result_ref", resultRef),
                                New Newtonsoft.Json.Linq.JProperty("full_content_available", False),
                                New Newtonsoft.Json.Linq.JProperty("recovery_required", "Stored evidence unavailable. Recover the authorized original; do not infer its contents.")))
                        End If
                    Next
                    sb.AppendLine("Complete retained-result index (may itself be referenced). Retrieve this index and then its required source references; reading an index does not read its sources:")
                    sb.AppendLine(BoundedContinuationText(referenceIndex.ToString(Formatting.None), 12000))
                End If
                sb.AppendLine("Reuse successful operations and registered artifacts from the restored host state. Do not repeat a successful mutating operation merely because this is a new mail/run. Revalidate existing outputs first and retry only unresolved or missing work.")
                If Not String.IsNullOrWhiteSpace(continuation.OriginalUserRequestRaw) Then
                    sb.AppendLine("Original request from the blocked workflow:")
                    sb.AppendLine(BoundedContinuationText(continuation.OriginalUserRequestRaw, 12000))
                End If
                Dim continuationDetails As String = BuildContinuationPromptDetails(continuation)
                If continuationDetails <> "" Then sb.AppendLine(continuationDetails)
                If Not String.IsNullOrWhiteSpace(continuation.LastUserFacingResponse) Then
                    sb.AppendLine("Prior provisional user-facing response:")
                    sb.AppendLine(BoundedContinuationText(continuation.LastUserFacingResponse, 6000))
                End If
                sb.AppendLine("[/CROSS_RUN_CONTINUATION]")
            End If

            If memoryEntries.Count > 0 Then
                sb.AppendLine("Memory stubs (retrieve full content explicitly with memory_get):")
                For Each entry In memoryEntries
                    sb.AppendLine("- " & BuildMemoryStub(entry))
                Next
            End If

            If sourceEntries.Count > 0 Then
                sb.AppendLine("Source stubs (retrieve full content explicitly with memory_get):")
                For Each entry In sourceEntries
                    sb.AppendLine("- " & BuildSourceStub(entry))
                Next
            End If

            If includeRecentWorkflowMemoryStubs AndAlso (recentMemoryEntries.Count > 0 OrElse recentSourceEntries.Count > 0) Then
                sb.AppendLine("Recent workflow memory stubs (retrieve full content explicitly with memory_get):")
                If Not String.IsNullOrWhiteSpace(recentWorkflowId) Then
                    sb.AppendLine("- recentWorkflowId: " & recentWorkflowId)
                End If

                For Each entry In recentMemoryEntries
                    sb.AppendLine("- " & BuildMemoryStub(entry))
                Next

                For Each entry In recentSourceEntries
                    sb.AppendLine("- " & BuildSourceStub(entry))
                Next
            End If

            sb.AppendLine("[/RUNTIME_CONTEXT]")
            Return sb.ToString().Trim()
        End Function


        Private Shared Function FilterPromptEntries(entries As IEnumerable(Of SessionMemoryEntry),
                                                    includeSourceRecords As Boolean,
                                                    maxItems As Integer) As List(Of SessionMemoryEntry)
            If entries Is Nothing Then
                Return New List(Of SessionMemoryEntry)()
            End If

            Return entries.
                Where(
                    Function(e)
                        If e Is Nothing Then Return False

                        Dim isSourceRecord As Boolean =
                            String.Equals(
                                NormalizeContentKind(If(e.Metadata?.ContentKind, "unknown")),
                                "source_record",
                                StringComparison.OrdinalIgnoreCase)

                        Return isSourceRecord = includeSourceRecords
                    End Function).
                OrderByDescending(
                    Function(e)
                        If e Is Nothing Then Return DateTime.MinValue
                        If e.UpdatedAt <> DateTime.MinValue Then Return e.UpdatedAt
                        Return e.CreatedAt
                    End Function).
                Take(Math.Max(0, maxItems)).
                ToList()
        End Function

        Private Shared Function GetEntriesWorkflowId(entries As IEnumerable(Of SessionMemoryEntry)) As String
            If entries Is Nothing Then Return ""

            For Each entry In entries
                Dim workflowId As String = If(entry?.Metadata?.WorkflowId, "").Trim()
                If workflowId <> "" Then
                    Return workflowId
                End If
            Next

            Return ""
        End Function


        Public Shared Function TryParseSourceRecord(entry As SessionMemoryEntry, ByRef record As WorkflowSourceRecord) As Boolean
            record = Nothing
            If entry Is Nothing Then Return False
            Return TryParseSourceRecord(entry.Value, record)
        End Function

        Public Shared Function TryParseSourceRecord(value As JToken, ByRef record As WorkflowSourceRecord) As Boolean
            record = Nothing

            Dim obj As JObject = TryCast(value, JObject)
            If obj Is Nothing Then Return False

            Dim sourceRecord As New WorkflowSourceRecord() With {
                .SourceId = GetScalarString(obj, "sourceId", "source_id", "id"),
                .WorkflowId = GetScalarString(obj, "workflowId", "workflow_id"),
                .Title = GetScalarString(obj, "title", "name"),
                .Provider = GetScalarString(obj, "provider"),
                .SourceType = GetScalarString(obj, "sourceType", "source_type"),
                .Reference = GetScalarString(obj, "reference", "ref", "url"),
                .Summary = GetScalarString(obj, "summary", "snippet", "shortSummary", "short_summary"),
                .RelatedTool = GetScalarString(obj, "relatedTool", "related_tool")
            }

            Dim usedInOutputValue As Boolean = False
            Dim usedInOutputToken As JToken = obj("usedInOutput")
            If usedInOutputToken IsNot Nothing Then
                If usedInOutputToken.Type = JTokenType.Boolean Then
                    usedInOutputValue = usedInOutputToken.Value(Of Boolean)()
                Else
                    Boolean.TryParse(usedInOutputToken.ToString(), usedInOutputValue)
                End If
            End If
            sourceRecord.UsedInOutput = usedInOutputValue

            Dim retrievedAtText As String = GetScalarString(obj, "retrievedAt", "retrieved_at")
            Dim parsedDate As DateTime
            If DateTime.TryParse(retrievedAtText, parsedDate) Then
                sourceRecord.RetrievedAt = parsedDate.ToUniversalTime()
            End If

            If String.IsNullOrWhiteSpace(sourceRecord.SourceId) AndAlso
               String.IsNullOrWhiteSpace(sourceRecord.Title) AndAlso
               String.IsNullOrWhiteSpace(sourceRecord.Reference) Then
                Return False
            End If

            record = sourceRecord
            Return True
        End Function

        Public Shared Function ExtractStructuredResultReference(rawContent As String) As String
            Dim match = Regex.Match(If(rawContent, ""), "\[memory:(?<key>[^\]]+)\]", RegexOptions.IgnoreCase)
            If match.Success Then
                Return match.Groups("key").Value.Trim()
            End If

            Dim token = TryParseJson(rawContent)
            If token Is Nothing Then Return ""

            Dim candidates As String() = {
                "memory_key",
                "memoryKey",
                "result.memory_key",
                "result.memoryKey",
                "output_reference",
                "result.output_reference",
                "reference",
                "result.reference"
            }

            For Each candidate In candidates
                Dim value = SelectScalar(token, candidate)
                If Not String.IsNullOrWhiteSpace(value) Then
                    Return value
                End If
            Next

            Return ""
        End Function

        Public Shared Function ExtractOutputReference(rawContent As String) As String
            Dim token = TryParseJson(rawContent)
            If token Is Nothing Then Return ""

            Dim candidates As String() = {
                "path",
                "saved_path",
                "output_reference",
                "reference",
                "result.path",
                "result.saved_path",
                "result.output_reference",
                "results[0].path",
                "results[0].reference"
            }

            For Each candidate In candidates
                Dim value = SelectScalar(token, candidate)
                If Not String.IsNullOrWhiteSpace(value) Then
                    Return value
                End If
            Next

            Return ""
        End Function

        Public Shared Function ExtractSourceReferences(rawContent As String) As List(Of String)
            Dim token = TryParseJson(rawContent)
            Dim results As New List(Of String)()

            If token Is Nothing Then
                Return results
            End If

            CollectSourceReferences(token, results)

            Return results.
                Where(Function(x) Not String.IsNullOrWhiteSpace(x)).
                Select(Function(x) x.Trim()).
                Distinct(StringComparer.OrdinalIgnoreCase).
                Take(5).
                ToList()
        End Function

        Private Shared Function GetOrLoadUnlocked(workflowId As String, hostPipeline As String) As WorkflowRuntimeState
            Dim state As WorkflowRuntimeState = Nothing

            If _states.TryGetValue(workflowId, state) Then
                Return state
            End If

            Dim envelope As WorkflowCheckpointEnvelope = LoadCheckpointEnvelopeUnlocked(workflowId)
            state = If(envelope Is Nothing, Nothing, envelope.RuntimeState)
            If envelope IsNot Nothing AndAlso envelope.ContinuationState IsNot Nothing Then
                If Not IsContinuationExpired(envelope.ContinuationState) Then
                    _continuations(workflowId) = envelope.ContinuationState
                Else
                    DeleteContinuationArtifactsUnlocked(workflowId)
                End If
            End If

            If state Is Nothing Then
                Dim nowUtc = DateTime.UtcNow
                state = New WorkflowRuntimeState() With {
                    .WorkflowId = workflowId,
                    .HostPipeline = If(hostPipeline, ""),
                    .CreatedAt = nowUtc,
                    .UpdatedAt = nowUtc,
                    .Authoritative = True
                }
            ElseIf Not String.IsNullOrWhiteSpace(hostPipeline) Then
                state.HostPipeline = hostPipeline
            End If

            _states(workflowId) = state
            Return state
        End Function

        Private Shared Function LoadCheckpointEnvelopeUnlocked(workflowId As String) As WorkflowCheckpointEnvelope
            Return LoadCheckpointEnvelopeFromPathUnlocked(GetCheckpointPath(workflowId))
        End Function

        Private Shared Function LoadCheckpointEnvelopeFromPathUnlocked(path As String) As WorkflowCheckpointEnvelope
            Try
                If String.IsNullOrWhiteSpace(path) OrElse Not File.Exists(path) Then Return Nothing
                Dim raw As String = File.ReadAllText(path, Encoding.UTF8)
                Return JsonConvert.DeserializeObject(Of WorkflowCheckpointEnvelope)(raw)
            Catch
                Return Nothing
            End Try
        End Function

        Private Shared Function WriteCheckpointUnlocked(state As WorkflowRuntimeState, checkpointKind As String,
            Optional timing As FinalCheckpointTiming = Nothing) As Boolean
            Try
                Dim dir = GetPrivateWorkflowDirectory()
                If Not Directory.Exists(dir) Then Directory.CreateDirectory(dir)

                Dim continuation As ToolCallSequencing.ToolingRunContinuationSnapshot = Nothing
                _continuations.TryGetValue(state.WorkflowId, continuation)

                Dim envelope As New WorkflowCheckpointEnvelope() With {
                    .WorkflowId = state.WorkflowId,
                    .HostPipeline = state.HostPipeline,
                    .CheckpointKind = checkpointKind,
                    .WrittenAt = DateTime.UtcNow,
                    .RuntimeState = CloneState(state),
                    .ContinuationState = CloneContinuationSnapshot(continuation)
                }

                Dim checkpointPath = GetCheckpointPath(state.WorkflowId)
                Dim pendingPath = System.IO.Path.Combine(dir, "cp_" & System.Guid.NewGuid().ToString("N") & ".pending")
                Try
                    Dim bytes = System.Text.Encoding.UTF8.GetBytes(JsonConvert.SerializeObject(envelope, Formatting.None))
                    If timing IsNot Nothing Then timing.Serialized = timing.Clock.ElapsedMilliseconds
                    Using stream As New System.IO.FileStream(pendingPath, System.IO.FileMode.CreateNew, System.IO.FileAccess.Write, System.IO.FileShare.None)
                        stream.Write(bytes, 0, bytes.Length)
                        stream.Flush(True)
                    End Using
                    If timing IsNot Nothing Then timing.Flushed = timing.Clock.ElapsedMilliseconds
                    If System.IO.File.Exists(checkpointPath) Then
                        System.IO.File.Replace(pendingPath, checkpointPath, Nothing)
                    Else
                        System.IO.File.Move(pendingPath, checkpointPath)
                    End If
                    If timing IsNot Nothing Then timing.Published = timing.Clock.ElapsedMilliseconds
                Finally
                    If System.IO.File.Exists(pendingPath) Then
                        Try
                            System.IO.File.Delete(pendingPath)
                        Catch cleanupEx As System.Exception
                            System.Diagnostics.Trace.TraceWarning("Checkpoint staging cleanup: " & cleanupEx.Message)
                        End Try
                    End If
                End Try

                Debug.WriteLine(
                    ComposeWorkflowLogMessage(
                        "Checkpoint written.",
                        state.WorkflowId,
                        checkpointKind,
                        hostName:=state.HostPipeline) &
                    " [checkpointWritten: true]")
                Return True
            Catch ex As Exception
                Debug.WriteLine(
                    ComposeWorkflowLogMessage(
                        "Checkpoint write failed.",
                        state.WorkflowId,
                        checkpointKind,
                        hostName:=state.HostPipeline) &
                    " [checkpointWritten: false] [error: " & ex.Message & "]")
                Return False
            End Try
        End Function

        Private Shared Function CloneState(state As WorkflowRuntimeState) As WorkflowRuntimeState
            If state Is Nothing Then Return Nothing

            Return New WorkflowRuntimeState() With {
                .WorkflowId = state.WorkflowId,
                .HostPipeline = state.HostPipeline,
                .ActiveSkillName = state.ActiveSkillName,
                .CurrentPhase = state.CurrentPhase,
                .ContinuationRetryAllowed = state.ContinuationRetryAllowed,
                .LastSuccessfulTool = state.LastSuccessfulTool,
                .LastFailedTool = state.LastFailedTool,
                .UnresolvedToolFailure = state.UnresolvedToolFailure,
                .LastStructuredToolResultRef = state.LastStructuredToolResultRef,
                .LastKnownOutputReference = state.LastKnownOutputReference,
                .LastKnownSourceRefs = New List(Of String)(If(state.LastKnownSourceRefs, New List(Of String)())),
                .ToolCallSuccessCount = state.ToolCallSuccessCount,
                .ToolCallFailureCount = state.ToolCallFailureCount,
                .RetryCount = state.RetryCount,
                .CreatedAt = state.CreatedAt,
                .UpdatedAt = state.UpdatedAt,
                .Authoritative = state.Authoritative
            }
        End Function

        Private Shared Function BuildContinuationPromptDetails(
            snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot) As String

            If snapshot Is Nothing OrElse System.String.IsNullOrWhiteSpace(snapshot.SequencingStateJson) Then Return ""
            Return "Restored host state and COMPLETE operation/artifact inventory. If replaced by a reference, retrieve the relevant inventory before deciding what is complete or repeating prior work. Inventory metadata is not the underlying source evidence:" & vbCrLf &
                BoundedContinuationText(snapshot.SequencingStateJson, 12000)
        End Function

        Private Shared Function CloneContinuationSnapshot(
            snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot) As ToolCallSequencing.ToolingRunContinuationSnapshot

            If snapshot Is Nothing Then Return Nothing
            Try
                Dim json As String = JsonConvert.SerializeObject(snapshot, Formatting.None)
                Return JsonConvert.DeserializeObject(Of ToolCallSequencing.ToolingRunContinuationSnapshot)(json)
            Catch
                Return Nothing
            End Try
        End Function

        Private Shared Function BoundedContinuationText(value As String, maxChars As Integer) As String
            Dim text As String = If(value, "")
            If maxChars <= 0 OrElse text.Length <= maxChars Then Return text
            Dim stored As ToolResultStore.StoredResult = ToolResultStore.Put(CurrentWorkflowId, "workflow_continuation", text)
            If Not stored.IsDurable Then Return text
            Return ToolResultStore.DescribeReference(stored).ToString(Newtonsoft.Json.Formatting.None)
        End Function

        Private Shared Sub CacheContinuationArtifactsUnlocked(
            workflowId As String,
            snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot)

            If snapshot Is Nothing OrElse System.String.IsNullOrWhiteSpace(snapshot.SequencingStateJson) Then Return
            Try
                Dim root As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(snapshot.SequencingStateJson)
                Dim artifacts As Newtonsoft.Json.Linq.JArray = TryCast(root("RegisteredDeliverableArtifacts"), Newtonsoft.Json.Linq.JArray)
                If artifacts Is Nothing Then Return
                Dim cacheRoot As System.String = GetContinuationArtifactDirectory(workflowId)
                System.IO.Directory.CreateDirectory(cacheRoot)
                For Each token As Newtonsoft.Json.Linq.JToken In artifacts
                    Dim artifact As Newtonsoft.Json.Linq.JObject = TryCast(token, Newtonsoft.Json.Linq.JObject)
                    If artifact Is Nothing Then Continue For
                    Try
                        Dim sourcePath As System.String = If(artifact.Value(Of System.String)("SessionPath"), "").Trim()
                        If sourcePath = "" OrElse Not System.IO.File.Exists(sourcePath) Then
                            Throw New System.IO.IOException("The registered artifact file is unavailable; no replacement content was inferred.")
                        End If
                        Dim contentHash As System.String = ComputeContinuationFileHash(sourcePath)
                        Dim expectedHash As System.String = If(artifact.Value(Of System.String)("VerifiedContentSha256"), "")
                        If expectedHash <> "" AndAlso Not System.String.Equals(contentHash, expectedHash, System.StringComparison.Ordinal) Then
                            Throw New System.IO.IOException("Artifact bytes changed since verification; the preserved revision requires explicit recovery.")
                        End If
                        Dim identity As System.String = New Newtonsoft.Json.Linq.JArray(
                            If(artifact.Value(Of System.String)("ArtifactId"), ""),
                            If(artifact.Value(Of System.String)("LogicalDeliverableId"), ""),
                            If(artifact.Value(Of System.String)("OutputSlotId"), "")
                        ).ToString(Formatting.None)
                        Dim identityHash As System.String
                        Using hash As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
                            identityHash = System.BitConverter.ToString(hash.ComputeHash(System.Text.Encoding.UTF8.GetBytes(identity))).Replace("-", "").ToLowerInvariant()
                        End Using
                        Dim artifactDir As System.String
                        Dim name As System.String = If(artifact.Value(Of System.String)("CachedOriginalFileName"), System.String.Empty)
                        If name = "" Then name = System.IO.Path.GetFileName(sourcePath)
                        Dim targetPath As System.String
                        If CLng(cacheRoot.Length) + identityHash.Length + contentHash.Length + name.Length + 3L <= FilePathBudget.MaximumGeneratedPathLength Then
                            artifactDir = System.IO.Path.Combine(cacheRoot, identityHash, contentHash)
                            targetPath = System.IO.Path.Combine(artifactDir, FilePathBudget.FitFileName(name, FilePathBudget.FileNameBudget(artifactDir)))
                        Else
                            ' Keep the cache inside its workflow's existing retention/cleanup tree.
                            ' The compact key includes the complete artifact identity AND byte hash.
                            Dim key As System.String
                            Using sha As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
                                key = System.BitConverter.ToString(sha.ComputeHash(System.Text.Encoding.ASCII.GetBytes(identityHash & contentHash))).Replace("-", "").Substring(0, 32)
                            End Using
                            artifactDir = System.IO.Path.Combine(cacheRoot, "c" & key)
                            Dim leaf As System.String = FilePathBudget.FitFileName(name, FilePathBudget.FileNameBudget(artifactDir))
                            targetPath = System.IO.Path.Combine(artifactDir, leaf)
                            If Not System.String.Equals(leaf, name, System.StringComparison.Ordinal) Then artifact("CachedOriginalFileName") = name
                            System.Diagnostics.Trace.TraceInformation("Bounded workflow artifact cache copy: " & name & " -> " & targetPath)
                        End If
                        System.IO.Directory.CreateDirectory(artifactDir)
                        If Not System.IO.File.Exists(targetPath) Then
                            Dim stagingPath As System.String = FilePathBudget.UniqueCopyPath(artifactDir, "." & System.Guid.NewGuid().ToString("N") & ".tmp")
                            Try
                                System.IO.File.Copy(sourcePath, stagingPath, overwrite:=False)
                                If Not System.String.Equals(ComputeContinuationFileHash(stagingPath), contentHash, System.StringComparison.Ordinal) Then
                                    Throw New System.IO.IOException("Continuation artifact changed while being copied.")
                                End If
                                Try
                                    System.IO.File.Move(stagingPath, targetPath)
                                Catch ex As System.IO.IOException When System.IO.File.Exists(targetPath)
                                    ' Another writer published first. Verify those bytes below.
                                End Try
                            Finally
                                If System.IO.File.Exists(stagingPath) Then System.IO.File.Delete(stagingPath)
                            End Try
                        End If
                        If Not System.String.Equals(ComputeContinuationFileHash(targetPath), contentHash, System.StringComparison.Ordinal) Then
                            Throw New System.IO.IOException("Continuation artifact copy failed byte verification.")
                        End If
                        artifact("SessionPath") = targetPath
                        artifact.Remove("continuation_cache_error")
                    Catch ex As System.Exception
                        ' Retain earlier successful siblings, and disclose this exact failure in the inventory.
                        artifact("continuation_cache_error") = ex.Message
                        System.Diagnostics.Trace.TraceWarning("Continuation artifact retained without a verified cache copy: " & ex.Message)
                    End Try
                Next
                snapshot.SequencingStateJson = root.ToString(Formatting.None)
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("Continuation artifact caching failed; original state retained: " & ex.Message)
            End Try
        End Sub

        Private Shared Function ComputeContinuationFileHash(path As System.String) As System.String
            Using stream As New System.IO.FileStream(path, System.IO.FileMode.Open, System.IO.FileAccess.Read, System.IO.FileShare.Read)
                Using hash As System.Security.Cryptography.SHA256 = System.Security.Cryptography.SHA256.Create()
                    Return System.BitConverter.ToString(hash.ComputeHash(stream)).Replace("-", "")
                End Using
            End Using
        End Function

        Private Shared Function GetContinuationArtifactDirectory(workflowId As String) As String
            Dim safeWorkflowId As String = Regex.Replace(If(workflowId, "").Trim(), "[^A-Za-z0-9_\-]", "_")
            If safeWorkflowId = "" Then safeWorkflowId = "workflow"
            Return Path.Combine(GetPrivateWorkflowDirectory(), safeWorkflowId & "_artifacts")
        End Function

        Private Shared Function NormalizeContinuationRetentionDays(value As System.Int32) As System.Int32
            If value > 0 Then Return value
            Return DefaultContinuationRetentionDays
        End Function

        Private Shared Sub RefreshContinuationExpiryUnlocked(
            snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot,
            retentionDays As System.Int32)

            If snapshot Is Nothing Then Return
            Dim effectiveDays As System.Int32 = NormalizeContinuationRetentionDays(retentionDays)
            Dim nowUtc As System.DateTime = System.DateTime.UtcNow
            snapshot.RetentionDays = effectiveDays
            snapshot.UpdatedUtc = nowUtc
            snapshot.ExpiresUtc = nowUtc.AddDays(effectiveDays)
        End Sub

        Private Shared Function GetContinuationExpiresUtc(
            snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot) As System.DateTime

            If snapshot Is Nothing Then Return System.DateTime.MinValue
            If snapshot.ExpiresUtc <> System.DateTime.MinValue Then
                Return snapshot.ExpiresUtc.ToUniversalTime()
            End If

            Dim anchorUtc As System.DateTime = snapshot.UpdatedUtc
            If anchorUtc = System.DateTime.MinValue Then anchorUtc = snapshot.CreatedUtc
            If anchorUtc = System.DateTime.MinValue Then Return System.DateTime.MinValue
            If anchorUtc.Kind <> System.DateTimeKind.Utc Then anchorUtc = anchorUtc.ToUniversalTime()

            Return anchorUtc.AddDays(NormalizeContinuationRetentionDays(snapshot.RetentionDays))
        End Function

        Private Shared Function IsContinuationExpired(
            snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot) As System.Boolean

            Dim expiresUtc As System.DateTime = GetContinuationExpiresUtc(snapshot)
            If expiresUtc = System.DateTime.MinValue Then Return True
            Return expiresUtc <= System.DateTime.UtcNow
        End Function

        Private Shared Function ExtractContinuationUserLanguage(
            snapshot As ToolCallSequencing.ToolingRunContinuationSnapshot) As System.String

            If snapshot Is Nothing OrElse System.String.IsNullOrWhiteSpace(snapshot.SequencingStateJson) Then Return System.String.Empty
            Try
                Dim root As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(snapshot.SequencingStateJson)
                Return If(root.Value(Of System.String)("UserLanguage"), System.String.Empty).Trim()
            Catch
                Return System.String.Empty
            End Try
        End Function

        Private Shared Function NormalizeUserLanguageKey(value As System.String) As System.String
            Dim language As System.String = If(value, System.String.Empty).Trim().ToLowerInvariant()
            Dim separator As System.Int32 = language.IndexOfAny(New System.Char() {"-"c, "_"c})
            If separator > 0 Then language = language.Substring(0, separator)
            Return language
        End Function

        ' Maintenance must never delay delivery of a committed result. Coalesce
        ' requests across documents and never hold the lock for a directory scan.
        Private Shared _maintenancePending As System.Int32
        Private Shared _nextMaintenance As System.Int64

        Private Shared Sub QueueArtifactMaintenance()
            If System.Diagnostics.Stopwatch.GetTimestamp() < System.Threading.Interlocked.Read(_nextMaintenance) OrElse
               System.Threading.Interlocked.CompareExchange(_maintenancePending, 1, 0) <> 0 Then Return
            Try
                If System.Threading.ThreadPool.QueueUserWorkItem(
                    Sub(unused As System.Object)
                        Try
                            PruneStaleContinuationArtifacts(GetPrivateWorkflowDirectory())
                            System.Threading.Interlocked.Exchange(_nextMaintenance, System.Diagnostics.Stopwatch.GetTimestamp() +
                                900L * System.Diagnostics.Stopwatch.Frequency)
                        Catch ex As System.Exception
                            System.Diagnostics.Trace.WriteLine("Workflow maintenance: " & ex.GetType().Name)
                        Finally
                            System.Threading.Interlocked.Exchange(_maintenancePending, 0)
                        End Try
                    End Sub) Then Return
                System.Diagnostics.Trace.WriteLine("Workflow maintenance queue unavailable.")
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("Workflow maintenance scheduling: " & ex.GetType().Name)
            End Try
            System.Threading.Interlocked.Exchange(_maintenancePending, 0)
        End Sub

        Private Shared Sub PruneStaleContinuationArtifacts(workflowDirectory As String)
            Try
                If String.IsNullOrWhiteSpace(workflowDirectory) OrElse Not Directory.Exists(workflowDirectory) Then Return

                ' Check only actual artifact directories. Both paths use the same
                ' sanitized workflow ID. Reading every historical JSON checkpoint
                ' here previously multiplied the cost of each new agent turn.
                Const suffix As System.String = "_artifacts"
                Dim cutoff = System.DateTime.UtcNow.AddDays(-DefaultContinuationRetentionDays)
                For Each folder As System.String In System.IO.Directory.EnumerateDirectories(workflowDirectory, "*" & suffix, System.IO.SearchOption.TopDirectoryOnly)
                    ' Leave a busy workflow for the next pass. Revalidate the
                    ' folder and matching checkpoint together before deleting.
                    If Not System.Threading.Monitor.TryEnter(_sync) Then Continue For
                    Try
                        Dim info As New System.IO.DirectoryInfo(folder)
                        If (info.Attributes And System.IO.FileAttributes.ReparsePoint) <> 0 OrElse
                           Not info.Name.EndsWith(suffix, System.StringComparison.OrdinalIgnoreCase) OrElse info.Name.Length <= suffix.Length Then Continue For
                        Dim key = info.Name.Substring(0, info.Name.Length - suffix.Length)
                        Dim checkpoint = System.IO.Path.Combine(workflowDirectory, key & ".json")
                        Dim expire As System.Boolean = info.LastWriteTimeUtc < cutoff
                        If System.IO.File.Exists(checkpoint) Then
                            Dim envelope = LoadCheckpointEnvelopeFromPathUnlocked(checkpoint)
                            ' A damaged or mismatched checkpoint cannot authorize deletion.
                            If envelope Is Nothing OrElse System.String.IsNullOrWhiteSpace(envelope.WorkflowId) OrElse
                               Not System.String.Equals(GetContinuationArtifactDirectory(envelope.WorkflowId), info.FullName, System.StringComparison.OrdinalIgnoreCase) Then Continue For
                            If envelope.ContinuationState IsNot Nothing Then
                                expire = IsContinuationExpired(envelope.ContinuationState)
                            Else
                                ' Host delivery can still use an old cached file after a
                                ' fresh completion. Start its grace period at publication.
                                expire = expire AndAlso envelope.WrittenAt < cutoff
                            End If
                        End If
                        If expire Then System.IO.Directory.Delete(folder, recursive:=True)
                    Catch ex As System.Exception
                        System.Diagnostics.Trace.WriteLine("Workflow artifact cleanup: " & ex.GetType().Name)
                    Finally
                        System.Threading.Monitor.Exit(_sync)
                    End Try
                Next
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("Workflow artifact enumeration: " & ex.GetType().Name)
            End Try
        End Sub

        Private Shared Sub DeleteContinuationArtifactsUnlocked(workflowId As String)
            Try
                Dim artifactDirectory As String = GetContinuationArtifactDirectory(workflowId)
                If Directory.Exists(artifactDirectory) Then Directory.Delete(artifactDirectory, recursive:=True)
            Catch
            End Try
        End Sub

        Private Shared Function GetPrivateWorkflowDirectory() As String
            Dim root As String = TryGetSharedPath("INI_AgentResourcesPathLocal")

            If Not System.String.IsNullOrWhiteSpace(root) Then
                root = SharedLibrary.SharedMethods.ExpandEnvironmentVariables(root)
            End If

            If System.String.IsNullOrWhiteSpace(root) Then
                root = System.IO.Path.Combine(
                    System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData),
                    "RedInk")
            End If

            Return System.IO.Path.Combine(root, ".session", "workflow_runtime")
        End Function

        Public Shared Function GetToolResultExpiryUtc(workflowId As System.String, fallback As System.DateTime) As System.DateTime
            SyncLock _sync
                Dim envelope As WorkflowCheckpointEnvelope = LoadCheckpointEnvelopeUnlocked(workflowId)
                If envelope IsNot Nothing AndAlso envelope.ContinuationState IsNot Nothing Then
                    Return GetContinuationExpiresUtc(envelope.ContinuationState)
                End If
            End SyncLock
            Return fallback
        End Function

        Public Shared Function GetCheckpointPath(workflowId As String) As String
            Dim safeWorkflowId As String = Regex.Replace(If(workflowId, "").Trim(), "[^A-Za-z0-9_\-]", "_")
            If safeWorkflowId = "" Then safeWorkflowId = "workflow"
            Return Path.Combine(GetPrivateWorkflowDirectory(), safeWorkflowId & ".json")
        End Function

        Private Shared Function BuildMemoryStub(entry As SessionMemoryEntry) As String
            Dim metadata As SessionMemoryMetadata = EnsureMetadataDefaults(entry.Metadata)
            Dim parts As New List(Of String) From {
                SessionMemory.BuildStub(entry),
                "contentKind=" & metadata.ContentKind,
                "source=" & metadata.Source
            }

            If Not String.IsNullOrWhiteSpace(metadata.WorkflowId) Then
                parts.Add("workflowId=" & metadata.WorkflowId)
            End If

            If Not String.IsNullOrWhiteSpace(metadata.RelatedTool) Then
                parts.Add("relatedTool=" & metadata.RelatedTool)
            End If

            If Not String.IsNullOrWhiteSpace(metadata.RelatedAgent) Then
                parts.Add("relatedAgent=" & metadata.RelatedAgent)
            End If

            If Not String.IsNullOrWhiteSpace(metadata.RelatedSkill) Then
                parts.Add("relatedSkill=" & metadata.RelatedSkill)
            End If

            parts.Add("trust=" & If(metadata.TrustedForRuntime, "authoritative", "advisory"))

            Return String.Join(" | ", parts)
        End Function

        Private Shared Function BuildSourceStub(entry As SessionMemoryEntry) As String
            Dim metadata As SessionMemoryMetadata = EnsureMetadataDefaults(entry.Metadata)
            Dim record As WorkflowSourceRecord = Nothing

            If TryParseSourceRecord(entry, record) Then
                Dim typeLabel As String = If(
                    Not String.IsNullOrWhiteSpace(record.Provider),
                    record.Provider,
                    record.SourceType)

                Dim summaryText As String = If(record.Summary, "").Trim()
                If summaryText.Length > 120 Then
                    summaryText = summaryText.Substring(0, 117) & "..."
                End If

                Dim retrievedText As String = ""
                If record.RetrievedAt <> DateTime.MinValue Then
                    retrievedText = record.RetrievedAt.ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ")
                End If

                Dim parts As New List(Of String) From {
                    SessionMemory.BuildStub(entry),
                    "title=" & If(record.Title, ""),
                    "contentKind=" & metadata.ContentKind,
                    "source=" & metadata.Source
                }

                If Not String.IsNullOrWhiteSpace(metadata.WorkflowId) Then
                    parts.Add("workflowId=" & metadata.WorkflowId)
                End If

                If Not String.IsNullOrWhiteSpace(metadata.RelatedTool) Then
                    parts.Add("relatedTool=" & metadata.RelatedTool)
                End If

                If Not String.IsNullOrWhiteSpace(metadata.RelatedAgent) Then
                    parts.Add("relatedAgent=" & metadata.RelatedAgent)
                End If

                If Not String.IsNullOrWhiteSpace(typeLabel) Then
                    parts.Add("type=" & typeLabel)
                End If

                If retrievedText <> "" Then
                    parts.Add("retrievedAt=" & retrievedText)
                End If

                If summaryText <> "" Then
                    parts.Add("summary=" & summaryText)
                End If

                Return String.Join(" | ", parts)
            End If

            Return String.Join(
                " | ",
                New String() {
                    SessionMemory.BuildStub(entry),
                    "contentKind=" & metadata.ContentKind,
                    "source=" & metadata.Source,
                    If(String.IsNullOrWhiteSpace(metadata.WorkflowId), "", "workflowId=" & metadata.WorkflowId)
                }.Where(Function(part) Not String.IsNullOrWhiteSpace(part)))
        End Function

        Private Shared Function TryParseJson(rawContent As String) As JToken
            Try
                If String.IsNullOrWhiteSpace(rawContent) Then Return Nothing
                Return JToken.Parse(rawContent)
            Catch
                Return Nothing
            End Try
        End Function

        Private Shared Function SelectScalar(root As JToken, path As String) As String
            If root Is Nothing OrElse String.IsNullOrWhiteSpace(path) Then Return ""

            Try
                Dim token = root.SelectToken(path, errorWhenNoMatch:=False)
                If token Is Nothing OrElse token.Type = JTokenType.Null Then Return ""

                If token.Type = JTokenType.String OrElse
                   token.Type = JTokenType.Integer OrElse
                   token.Type = JTokenType.Float OrElse
                   token.Type = JTokenType.Boolean Then
                    Return token.ToString().Trim()
                End If
            Catch
            End Try

            Return ""
        End Function

        Private Shared Sub CollectSourceReferences(token As JToken, results As List(Of String))
            If token Is Nothing OrElse results Is Nothing Then Return

            Dim obj As JObject = TryCast(token, JObject)
            If obj IsNot Nothing Then
                For Each propertyName In New String() {"sourceId", "source_id", "reference", "ref"}
                    Dim value = GetScalarString(obj, propertyName)
                    If Not String.IsNullOrWhiteSpace(value) Then
                        results.Add(value)
                    End If
                Next

                For Each prop In obj.Properties()
                    CollectSourceReferences(prop.Value, results)
                Next

                Return
            End If

            Dim arr As JArray = TryCast(token, JArray)
            If arr IsNot Nothing Then
                For Each item In arr
                    CollectSourceReferences(item, results)
                Next
            End If
        End Sub

        Private Shared Function GetScalarString(obj As JObject, ParamArray names() As String) As String
            If obj Is Nothing OrElse names Is Nothing Then Return ""

            For Each name In names
                Dim token As JToken = obj(name)
                If token Is Nothing OrElse token.Type = JTokenType.Null Then Continue For

                If token.Type = JTokenType.String OrElse
                   token.Type = JTokenType.Integer OrElse
                   token.Type = JTokenType.Float OrElse
                   token.Type = JTokenType.Boolean Then
                    Dim value As String = token.ToString().Trim()
                    If value <> "" Then
                        Return value
                    End If
                End If
            Next

            Return ""
        End Function

        Private Shared Function TryGetSharedPath(propertyName As String) As String
            Try
                Dim asm = GetType(SharedLibrary.SharedContext).Assembly

                For Each typeFullName In {"SharedLibrary.SharedProperties", "SharedLibrary.SharedContext"}
                    Dim t = asm.GetType(typeFullName, throwOnError:=False, ignoreCase:=False)
                    If t Is Nothing Then Continue For

                    Dim pi = t.GetProperty(
                        propertyName,
                        Reflection.BindingFlags.Public Or Reflection.BindingFlags.Static Or Reflection.BindingFlags.Instance)

                    If pi Is Nothing Then Continue For

                    Dim getter = pi.GetGetMethod()
                    If getter Is Nothing OrElse Not getter.IsStatic Then Continue For

                    Dim value As Object = pi.GetValue(Nothing, Nothing)
                    If TypeOf value Is String AndAlso Not String.IsNullOrWhiteSpace(CStr(value)) Then
                        Return CStr(value)
                    End If
                Next
            Catch
            End Try

            Return Nothing
        End Function

    End Class

End Namespace