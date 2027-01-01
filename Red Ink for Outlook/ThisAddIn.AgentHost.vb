' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: ThisAddIn.AgentHost.vb
' Purpose: Implements ISubAgentHost for managing isolated sub-agent execution within the Outlook host.
'          Handles model swapping, tool registry snapshots, tool scope filtering, and execution isolation.
'
' Architecture:
'  - RunIsolatedToolingLoopAsync(): Entry point for sub-agent requests.
'      - Captures parent model configuration scope.
'      - Swaps to special-task model (from INI_AlternateModelPath).
'      - Initializes tool scope via SubAgentToolScopeInitializer with parent registry snapshot.
'      - Executes single isolated ExecuteToolingLoop pass with clean message history.
'      - Restores parent model configuration on completion.
'      - Returns final model response or error payload.
'  - Tool Registry Snapshot:
'      - Captures parent's AuthoritativeToolRegistrySnapshot before sub-agent run.
'      - Passes snapshot to tool scope initializer for safe tool selection.
'      - Filters required tools based on AllowedToolNames and adds only registry-present OptionalToolNames.
'  - Execution Tracking:
'      - Maintains SubAgentInvocationCount and per-agent invocation counters.
'      - Logs nested invocation depth and registry state.
'      - Routes all logs through ToolingFileLogger with [subagent] marker.
'  - Error Handling:
'      - Returns structured error payloads (SubAgentRuntimeHardening) on:
'          - Missing parent registry snapshot.
'          - Unresolved required tools.
'          - Model configuration failures.
' =============================================================================

Option Strict Off
Option Explicit On

Imports System.Threading
Imports System.Threading.Tasks
Imports SharedLibrary
Imports SharedLibrary.SharedLibrary
Imports SharedLibrary.SharedLibrary.SharedContext
Imports SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn
    Implements Agents.ISubAgentHost

    ''' <summary>
    ''' Sub-agent isolated tooling-loop pass. Snapshots the current model, swaps to the agent's
    ''' resolved special-task-model (fallback agentdefaultmodel), narrows tools, runs ONE
    ''' ExecuteToolingLoop with a clean message history, then restores the model.
    ''' </summary>
    Public Async Function RunIsolatedToolingLoopAsync(
        request As SharedLibrary.Agents.SubAgentRunRequest,
        ct As CancellationToken) As Task(Of String) _
        Implements SharedLibrary.Agents.ISubAgentHost.RunIsolatedToolingLoopAsync

        If request Is Nothing Then
            Return Newtonsoft.Json.JsonConvert.SerializeObject(
                New With {
                    Key .summary = "The requested sub-agent run is invalid.",
                    Key .result = New With {Key .status = "blocked", Key .reason = "missing_subagent_run_request"}
                })
        End If

        If request.RunnerRetryIndex < 0 OrElse request.RunnerRetryIndex > 1 Then
            Return Newtonsoft.Json.JsonConvert.SerializeObject(
                New With {
                    Key .summary = "The requested sub-agent retry index is invalid.",
                    Key .result = New With {Key .status = "blocked", Key .reason = "invalid_subagent_retry_index", Key .retry_index = request.RunnerRetryIndex}
                })
        End If

        Dim childOperations As Global.SharedLibrary.Agents.ExplicitOperationRegistry = Nothing
        Dim retainedToolResults As Newtonsoft.Json.Linq.JArray = Nothing
        Dim coverageOwner = _activeToolingContext
        Dim completedWindows As Global.SharedLibrary.Agents.ContextProgressPolicy = Nothing
        Dim scope = CaptureModelConfigScope(_context)
        Dim modelKey As String = If(String.IsNullOrWhiteSpace(request.SpecialModelKey), "agentdefaultmodel", request.SpecialModelKey)
        Dim swapped As Boolean = False

        Dim subAgentTaskId As String =
            If(request.SubAgentTaskId, "").Trim()

        If subAgentTaskId = "" Then
            Return Newtonsoft.Json.JsonConvert.SerializeObject(
                New With {
                    Key .summary = "The requested sub-agent task is missing its explicit identity.",
                    Key .result = New With {Key .status = "blocked", Key .reason = "missing_subagent_task_id", Key .agent = request.AgentName}
                })
        End If

        If System.String.IsNullOrWhiteSpace(request.ExpectedArtifactsJson) Then
            Return Newtonsoft.Json.JsonConvert.SerializeObject(
                New With {
                    Key .summary = "The requested sub-agent task is missing its explicit expected-artifact contract.",
                    Key .result = New With {Key .status = "blocked", Key .reason = "missing_expected_artifacts", Key .subagent_task_id = subAgentTaskId, Key .agent = request.AgentName}
                })
        End If

        If _activeToolingContext Is Nothing OrElse
           _activeToolingContext.SequencingState Is Nothing OrElse
           _activeToolingContext.SequencingState.SubAgentTaskRegistry Is Nothing Then

            Return Newtonsoft.Json.JsonConvert.SerializeObject(
                New With {
                    Key .summary = "The requested sub-agent task cannot start without the parent task registry.",
                    Key .result = New With {Key .status = "blocked", Key .reason = "subagent_task_registry_unavailable", Key .subagent_task_id = subAgentTaskId, Key .agent = request.AgentName}
                })
        End If

        If Not _activeToolingContext.SequencingState.SubAgentTaskRegistry.TryBegin(
            request.AgentName,
            subAgentTaskId,
            allowActiveContinuation:=(request.RunnerRetryIndex = 1), expectedOutputs:=request.ExpectedArtifactsJson) Then

            Return Newtonsoft.Json.JsonConvert.SerializeObject(
                New With {
                    Key .summary = "The requested sub-agent task is already active or terminal.",
                    Key .result = New With {Key .status = "unresolved", Key .reason = "subagent_task_not_startable", Key .subagent_task_id = subAgentTaskId, Key .agent = request.AgentName}
                })
        End If

        ' Every isolated sub-agent invocation owns a fresh child cancellation source.
        ' The parent token can cancel the child, but a child timeout/cancellation can
        ' never cancel or poison the parent tooling run. Runner retries call this host
        ' again and therefore receive a completely fresh source/deadline.
        Dim attemptCts As System.Threading.CancellationTokenSource =
            System.Threading.CancellationTokenSource.CreateLinkedTokenSource(ct)
        If request.TimeoutSeconds > 0 Then
            attemptCts.CancelAfter(System.TimeSpan.FromSeconds(request.TimeoutSeconds))
        End If

        ' Keep the retry profile, but isolate the transient-failure wall-clock budget
        ' from the parent async flow. Nested LLM calls within this attempt still share
        ' one bounded child budget.
        Dim isolatedFailureBudgetScope As System.IDisposable =
            Global.SharedLibrary.SharedLibrary.LlmTransportRetryPolicyScope.PushIsolatedFailureBudget()
        Dim subAgentLogIdentity As SharedLibrary.Agents.SubAgentLogScope =
            SharedLibrary.Agents.SubAgentLogScope.Enter(request.AgentName)
        Dim subAgentLogClock As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()

        Try
            If _apActive Then ApDashboardLog("Subagent starting (attempt " & (request.RunnerRetryIndex + 1).ToString(System.Globalization.CultureInfo.InvariantCulture) & ").", "info")
            If String.IsNullOrWhiteSpace(INI_AlternateModelPath) Then
                Throw New InvalidOperationException(
                    $"Sub-agent model '{modelKey}' could not be resolved because INI_AlternateModelPath is empty.")
            End If

            Dim resolutionReason As System.String = Nothing
            Try
                swapped = GetSpecialTaskModelWithReason(_context, INI_AlternateModelPath, modelKey, resolutionReason)

                If Not swapped AndAlso Not modelKey.Equals("agentdefaultmodel", StringComparison.OrdinalIgnoreCase) Then
                    ToolingFileLogger.LogWarn(
                        $"[subagent-host] Model '{modelKey}' was not found. Falling back to 'agentdefaultmodel'.")
                    swapped = GetSpecialTaskModelWithReason(_context, INI_AlternateModelPath, "agentdefaultmodel", resolutionReason)
                End If
            Catch ex As System.Exception
                Throw New InvalidOperationException(
                    $"Sub-agent model '{modelKey}' could not be resolved via GetSpecialTaskModel: {ex.Message}", ex)
            End Try

            If Not swapped Then
                ToolingFileLogger.LogWarn("[subagent-host] phase=model_resolution status=failed reason=" & resolutionReason)
                Throw New InvalidOperationException(
                    $"Sub-agent model '{modelKey}' could not be resolved via GetSpecialTaskModel.")
            End If

            ToolingFileLogger.LogStep(
                SharedLibrary.Agents.WorkflowContinuity.ComposeWorkflowLogMessage(
                    "Sub-agent model resolved via GetSpecialTaskModel('" & modelKey & "').",
                    If(request.WorkflowId, ""),
                    "sub_agent_host_ready",
                    agentName:=If(request.AgentName, ""),
                    hostName:="Outlook",
                    leadingMarker:="[subagent]"))

            ToolingFileLogger.LogStep(
                SharedLibrary.Agents.WorkflowContinuity.ComposeWorkflowLogMessage(
                    "Secondary API enforced for isolated sub-agent execution.",
                    If(request.WorkflowId, ""),
                    "sub_agent_host_ready",
                    agentName:=If(request.AgentName, ""),
                    hostName:="Outlook",
                    leadingMarker:="[subagent]"))

            ToolingFileLogger.LogStep(
                SharedLibrary.Agents.WorkflowContinuity.ComposeWorkflowLogMessage(
                    "Sub-agent host initialized.",
                    If(request.WorkflowId, ""),
                    "sub_agent_host_ready",
                    agentName:=If(request.AgentName, ""),
                    hostName:="Outlook",
                    leadingMarker:="[subagent]") &
                " [allowedTools: " &
                If(request.AllowedToolNames Is Nothing,
                   "(default-host-scope)",
                   If(request.AllowedToolNames.Count = 0,
                      "(none)",
                      String.Join(", ", request.AllowedToolNames))) &
                "]")

            ToolingFileLogger.LogStep(
                SharedLibrary.Agents.WorkflowContinuity.ComposeWorkflowLogMessage(
                    "Shared tool-call sequencing is active.",
                    If(request.WorkflowId, ""),
                    "sub_agent_host_ready",
                    agentName:=If(request.AgentName, ""),
                    hostName:="Outlook",
                    leadingMarker:="[subagent]"))

            Dim registrySource As String = "parent_registry_snapshot"
            Dim parentRunId As String = "(no_parent_run)"
            Dim invocationIndex As Integer = 1
            Dim sameAgentInvocationCount As Integer = 1

            If _activeToolingContext IsNot Nothing Then
                parentRunId = If(_activeToolingContext.RunId, "(no_parent_run)")
                _activeToolingContext.SubAgentInvocationCount += 1
                invocationIndex = _activeToolingContext.SubAgentInvocationCount

                If request.RunnerRetryIndex > 0 Then
                    _activeToolingContext.SubAgentInternalRetryCount += 1
                    ToolingFileLogger.LogWarn(
                        $"[subagent-host] agent_empty_result: re-invoking {request.AgentName} (attempt {request.RunnerRetryIndex + 1}); subagent_task_id={subAgentTaskId}.",
                        details:=$"discardedRawChars={request.PreviousDiscardedResponseLength}; discardedExcerpt={If(request.PreviousDiscardedResponseExcerpt, "")}")
                End If

                Dim existingAgentInvocationCount As Integer = 0

                If _activeToolingContext.SubAgentInvocationCountsByAgent.TryGetValue(request.AgentName, existingAgentInvocationCount) Then
                    sameAgentInvocationCount = existingAgentInvocationCount + 1
                    _activeToolingContext.SubAgentInvocationCountsByAgent(request.AgentName) = sameAgentInvocationCount
                Else
                    sameAgentInvocationCount = 1
                    _activeToolingContext.SubAgentInvocationCountsByAgent(request.AgentName) = 1
                End If
            End If

            Dim parentRegistrySnapshot As SharedLibrary.Agents.ToolRegistry = Nothing

            If _activeToolingContext IsNot Nothing Then
                parentRegistrySnapshot = _activeToolingContext.AuthoritativeToolRegistrySnapshot
            End If

            Dim authoritativeSnapshotAvailable As Boolean = (parentRegistrySnapshot IsNot Nothing)
            Dim authoritativeSnapshot As SharedLibrary.Agents.ToolRegistry =
    If(authoritativeSnapshotAvailable,
       parentRegistrySnapshot.Snapshot(),
       Nothing)

            If Not authoritativeSnapshotAvailable Then
                registrySource = "parent_registry_snapshot_missing"
            End If

            Dim snapshotToolCount As Integer =
    If(authoritativeSnapshot Is Nothing,
       0,
       authoritativeSnapshot.ListNames().Count)

            Dim expandedRequiredToolNames As IReadOnlyList(Of String) =
                ExpandAllowedToolNamesForRegistry(
                    request.AllowedToolNames,
                    authoritativeSnapshot)

            Dim expandedOptionalCandidates As IReadOnlyList(Of String) =
                ExpandAllowedToolNamesForRegistry(
                    request.OptionalToolNames,
                    authoritativeSnapshot)

            Dim expandedOptionalToolNames As New System.Collections.Generic.List(Of String)()
            Dim optionalToolNameSet As New System.Collections.Generic.HashSet(Of String)(System.StringComparer.OrdinalIgnoreCase)
            If expandedOptionalCandidates IsNot Nothing AndAlso authoritativeSnapshot IsNot Nothing Then
                For Each optionalName As String In expandedOptionalCandidates
                    Dim normalizedOptionalName As String = If(optionalName, "").Trim()
                    If normalizedOptionalName <> "" AndAlso
                       authoritativeSnapshot.Contains(normalizedOptionalName) AndAlso
                       optionalToolNameSet.Add(normalizedOptionalName) Then
                        expandedOptionalToolNames.Add(normalizedOptionalName)
                    End If
                Next
            End If

            Dim effectiveAllowedToolNames As New System.Collections.Generic.List(Of String)()
            Dim effectiveAllowedToolNameSet As New System.Collections.Generic.HashSet(Of String)(System.StringComparer.OrdinalIgnoreCase)
            If expandedRequiredToolNames IsNot Nothing Then
                For Each requiredName As String In expandedRequiredToolNames
                    Dim normalizedRequiredName As String = If(requiredName, "").Trim()
                    If normalizedRequiredName <> "" AndAlso effectiveAllowedToolNameSet.Add(normalizedRequiredName) Then
                        effectiveAllowedToolNames.Add(normalizedRequiredName)
                    End If
                Next
            End If
            For Each optionalName As String In expandedOptionalToolNames
                If effectiveAllowedToolNameSet.Add(optionalName) Then
                    effectiveAllowedToolNames.Add(optionalName)
                End If
            Next

            Dim preflight = SharedLibrary.Agents.SubAgentToolScopeInitializer.Initialize(
                authoritativeSnapshot,
                effectiveAllowedToolNames)

            Dim requestedNamesText As String =
                If(expandedRequiredToolNames Is Nothing OrElse expandedRequiredToolNames.Count = 0,
                   "(none)",
                   System.String.Join(", ", expandedRequiredToolNames))

            Dim optionalNamesText As String =
                If(expandedOptionalToolNames.Count = 0,
                   "(none)",
                   System.String.Join(", ", expandedOptionalToolNames))

            Dim resolvedNamesText As String =
    If(preflight.ResolvedToolNames.Count = 0,
       "(none)",
       String.Join(", ", preflight.ResolvedToolNames))

            Dim missingNamesText As String =
    If(preflight.MissingToolNames.Count = 0,
       "(none)",
       String.Join(", ", preflight.MissingToolNames))

            Dim finalSelectedNamesText As String =
    If(preflight.FinalSelectedToolNames.Count = 0,
       "(none)",
       String.Join(", ", preflight.FinalSelectedToolNames))

            Dim repeatedInvocationLabel As String =
    If(sameAgentInvocationCount > 1, "later", "first")

            ToolingFileLogger.LogStep(
                SharedLibrary.Agents.WorkflowContinuity.ComposeWorkflowLogMessage(
                    "Sub-agent tool scope initialized.",
                    If(request.WorkflowId, ""),
                    "sub_agent_scope_init",
                    agentName:=If(request.AgentName, ""),
                    hostName:="Outlook",
                    leadingMarker:="[subagent]") &
                " [parentRunId: " & parentRunId & "]" &
                " [invocationIndex: " & invocationIndex & "]" &
                " [parentRegistrySnapshotExists: " & authoritativeSnapshotAvailable & "]" &
                " [snapshotToolCount: " & snapshotToolCount & "]" &
                " [requestedAllowedTools: " & requestedNamesText & "]" &
                " [resolvedOptionalTools: " & optionalNamesText & "]" &
                " [resolvedTools: " & resolvedNamesText & "]" &
                " [missingTools: " & missingNamesText & "]" &
                " [finalSelectedTools: " & finalSelectedNamesText & "]" &
                " [sameAgentInvocation: " & repeatedInvocationLabel & "]")

            If Not authoritativeSnapshotAvailable Then
                Dim payload = SharedLibrary.Agents.SubAgentRuntimeHardening.BuildParentRegistryMissingPayload(
        requestedToolNames:=preflight.RequestedToolNames)

                ToolingFileLogger.LogError(
        "[subagent-host] Parent tool registry snapshot missing before sub-agent model call.",
        details:=$"parentRunId={parentRunId}; invocationIndex={invocationIndex}; agent={If(request.AgentName, "")}; requested={requestedNamesText}")

                If subAgentTaskId <> "" AndAlso
                   _activeToolingContext IsNot Nothing AndAlso
                   _activeToolingContext.SequencingState IsNot Nothing AndAlso
                   _activeToolingContext.SequencingState.SubAgentTaskRegistry IsNot Nothing Then

                    _activeToolingContext.SequencingState.SubAgentTaskRegistry.MarkBlocked(
                        request.AgentName,
                        subAgentTaskId,
                        "parent_registry_snapshot_missing")
                End If

                Return payload
            End If

            If preflight.HasRequestedTools AndAlso
   (preflight.HasMissingRequestedTools OrElse preflight.HasMissingFinalToolNames) Then

                Dim missingRequiredToolNames As List(Of String) = preflight.MissingFinalToolNames
                If missingRequiredToolNames.Count = 0 Then
                    missingRequiredToolNames = New List(Of String)(preflight.MissingToolNames)
                End If

                Dim payload = SharedLibrary.Agents.SubAgentRuntimeHardening.BuildRequiredToolMissingPayload(
        missingRequiredToolNames,
        requestedToolNames:=preflight.RequestedToolNames,
        resolvedToolNames:=preflight.ResolvedToolNames)

                ToolingFileLogger.LogError(
        "[subagent-host] Sub-agent required tools could not be resolved before model call.",
        details:=$"parentRunId={parentRunId}; invocationIndex={invocationIndex}; agent={If(request.AgentName, "")}; requested={requestedNamesText}; resolved={resolvedNamesText}; missing={missingNamesText}; finalSelected={finalSelectedNamesText}")

                If subAgentTaskId <> "" AndAlso
                   _activeToolingContext IsNot Nothing AndAlso
                   _activeToolingContext.SequencingState IsNot Nothing AndAlso
                   _activeToolingContext.SequencingState.SubAgentTaskRegistry IsNot Nothing Then

                    _activeToolingContext.SequencingState.SubAgentTaskRegistry.MarkBlocked(
                        request.AgentName,
                        subAgentTaskId,
                        "required_subagent_tools_missing")
                End If

                Return payload
            End If

            Dim allTools As List(Of ModelConfig) = authoritativeSnapshot.MaterializeAll()

            ToolingFileLogger.LogStep("[subagent-host] Resolved sub-agent tool universe: " &
                          If(allTools.Count = 0,
                             "(none)",
                             String.Join(", ", allTools.Select(Function(t) t.ToolName))))

            If _activeToolingContext IsNot Nothing AndAlso _activeToolingContext.SequencingState IsNot Nothing Then
                _activeToolingContext.SequencingState.AgentExecutionStarted = True
            End If
            Dim result = Await ExecuteToolingLoop(
                    sysCommand:=request.SystemPrompt,
                    userText:="",
                    selectedTools:=allTools,
                    useSecondAPI:=True,
                    fullPromptOverride:=request.UserMessage,
                    hideSplash:=True,
                    hideLogWindow:=True,
                    cancellationToken:=attemptCts.Token,
                    subAgentMode:=True,
                    subAgentAllowedToolNames:=effectiveAllowedToolNames,
                    subAgentSpecialModelKey:=request.SpecialModelKey,
                    subAgentAuthoritativeRegistry:=authoritativeSnapshot,
                    subAgentRegistrySource:=registrySource,
                    subAgentParentRunId:=parentRunId,
                    subAgentInvocationIndex:=invocationIndex,
                    subAgentAgentInvocationCount:=sameAgentInvocationCount,
                    subAgentName:=request.AgentName,
                    workflowId:=request.WorkflowId,
                    finalResponseContract:=SharedLibrary.Agents.ToolingFinalResponseContract.RawCallerText,
                    subAgentExpectedArtifactsJson:=request.ExpectedArtifactsJson,
                    subAgentRequiredSuccessfulToolNames:=request.RequiredSuccessfulToolNames,
                    childOperationsSink:=Sub(registry) childOperations = registry,
                    completedWindowsSink:=Sub(replayed) completedWindows = replayed,
                    retainedToolResultsSink:=Sub(results As Newtonsoft.Json.Linq.JArray) retainedToolResults = results).ConfigureAwait(False)

            ' A lower transport/loop may return after cancellation instead of throwing.
            ' Resolve the actual token owner before normalizing or accepting that response.
            ct.ThrowIfCancellationRequested()
            attemptCts.Token.ThrowIfCancellationRequested()

            If subAgentTaskId <> "" AndAlso
               _activeToolingContext IsNot Nothing AndAlso
               _activeToolingContext.SequencingState IsNot Nothing AndAlso
               _activeToolingContext.SequencingState.SubAgentTaskRegistry IsNot Nothing Then

                Dim normalized =
                    SharedLibrary.Agents.SubAgentRuntimeHardening.NormalizeFinalOutput(
                        result,
                        jsonRequired:=True)

                Dim errorCode As String =
                    If(normalized Is Nothing, "", normalized.GetErrorCode())
                Dim declaredResultKind As String = ""
                Dim hasDeclaredContractFailure As Boolean = False
                If normalized IsNot Nothing Then
                    hasDeclaredContractFailure =
                        Global.SharedLibrary.Agents.SubAgentRuntimeHardening.TryGetEnvelopeErrorInfo(
                            normalized.ToJson(),
                            errorCode,
                            declaredResultKind)
                End If

                Dim isRetryableEmptyResult As System.Boolean =
                    normalized IsNot Nothing AndAlso normalized.IsError AndAlso
                    Global.SharedLibrary.Agents.SubAgentRuntimeHardening.IsEmptyResultRetryAllowed(normalized.ToJson(), errorCode)

                If isRetryableEmptyResult AndAlso request.RunnerRetryIndex = 0 Then
                    ' Deliberately leave the task Active. SubAgentRunner owns the one
                    ' permitted internal empty-response retry and will call this host
                    ' again with the same SubAgentTaskId and RunnerRetryIndex = 1.

                ElseIf normalized IsNot Nothing AndAlso
                       Not normalized.IsError AndAlso
                       Not hasDeclaredContractFailure Then

                    _activeToolingContext.SequencingState.SubAgentTaskRegistry.RecordReturnedWork(
                        request.AgentName, subAgentTaskId, normalized.Result, childOperations)
                    If completedWindows IsNot Nothing AndAlso coverageOwner Is _activeToolingContext AndAlso
                        System.String.Equals(coverageOwner.WorkflowId, request.WorkflowId, System.StringComparison.Ordinal) AndAlso
                        coverageOwner.SequencingState.SubAgentTaskRegistry.ExportRecords().Exists(
                            Function(entry) entry.Status = Global.SharedLibrary.Agents.ExplicitSubAgentTaskStatus.Completed AndAlso
                                System.String.Equals(entry.AgentName, request.AgentName, System.StringComparison.OrdinalIgnoreCase) AndAlso
                                System.String.Equals(entry.TaskId, subAgentTaskId, System.StringComparison.Ordinal)) Then
                        Dim added = coverageOwner.ContextProgress.MergeCompletedWindows(completedWindows, request.WorkflowId, normalized.Result)
                        If added > 0 Then coverageOwner.Log($"Verified delegated source windows merged. Additional characters={added}", "diag")
                    End If

                ElseIf isRetryableEmptyResult Then

                    _activeToolingContext.SequencingState.SubAgentTaskRegistry.MarkUnresolved(
                        request.AgentName,
                        subAgentTaskId,
                        If(errorCode, ""))

                Else
                    Dim explicitlyRetryable As Boolean = True
                    Dim declaredRetryable As Boolean = True
                    If normalized IsNot Nothing AndAlso
                       Global.SharedLibrary.Agents.SubAgentRuntimeHardening.TryGetEnvelopeRetryable(
                           normalized.ToJson(),
                           declaredRetryable) Then
                        explicitlyRetryable = declaredRetryable
                    End If

                    _activeToolingContext.SequencingState.SubAgentTaskRegistry.MarkBlocked(
                        request.AgentName,
                        subAgentTaskId,
                        If(errorCode, "subagent_failed"),
                        forceTerminal:=Not explicitlyRetryable)
                End If
            End If

            Return If(result, "")
        Catch ex As System.OperationCanceledException When ct.IsCancellationRequested
            ToolingFileLogger.LogStep(Global.SharedLibrary.Agents.ToolingPhaseTelemetry.BuildCancellationRecord(
                "subagent_execution", "Outlook", subAgentLogClock.ElapsedMilliseconds, ex, ct))
            If subAgentTaskId <> "" AndAlso
               _activeToolingContext IsNot Nothing AndAlso
               _activeToolingContext.SequencingState IsNot Nothing AndAlso
               _activeToolingContext.SequencingState.SubAgentTaskRegistry IsNot Nothing Then

                _activeToolingContext.SequencingState.SubAgentTaskRegistry.MarkUnresolved(
                    request.AgentName,
                    subAgentTaskId,
                    "parent_cancelled",
                    forceTerminal:=False)
            End If

            Throw
        Catch ex As System.OperationCanceledException When attemptCts.IsCancellationRequested AndAlso
                                                           Not ct.IsCancellationRequested
            If subAgentTaskId <> "" AndAlso
               _activeToolingContext IsNot Nothing AndAlso
               _activeToolingContext.SequencingState IsNot Nothing AndAlso
               _activeToolingContext.SequencingState.SubAgentTaskRegistry IsNot Nothing Then

                _activeToolingContext.SequencingState.SubAgentTaskRegistry.MarkBlocked(
                    request.AgentName,
                    subAgentTaskId,
                    Global.SharedLibrary.Agents.SubAgentRuntimeHardening.TimeoutCode,
                    forceTerminal:=False)
            End If

            ToolingFileLogger.LogWarn(
                "[subagent-host] Isolated sub-agent attempt reached its local cancellation deadline; parent run remains active.",
                details:=$"agent={If(request.AgentName, "")}; timeoutSeconds={request.TimeoutSeconds}; retryIndex={request.RunnerRetryIndex}")

            Return Global.SharedLibrary.Agents.SubAgentRuntimeHardening.BuildTimeoutPayload(
                request.AgentName,
                request.TimeoutSeconds,
                ex.Message,
                completedResults:=retainedToolResults,
                runState:=_activeToolingContext?.SequencingState)
        Catch ex As System.OperationCanceledException
            If _activeToolingContext?.SequencingState?.SubAgentTaskRegistry IsNot Nothing Then
                _activeToolingContext.SequencingState.SubAgentTaskRegistry.MarkUnresolved(
                    request.AgentName, subAgentTaskId, "subagent_interrupted", forceTerminal:=False)
            End If
            ToolingFileLogger.LogWarn("[subagent-host] Sub-agent interrupted without parent cancellation or local deadline.", details:=ex.Message)
            Return Global.SharedLibrary.Agents.ToolCallSequencing.BuildBlockedResultPayload(
                "subagent_interrupted", "subagent_execution", ex.Message, retryable:=True,
                completedResults:=retainedToolResults)
        Catch ex As System.TimeoutException
            If subAgentTaskId <> "" AndAlso
               _activeToolingContext IsNot Nothing AndAlso
               _activeToolingContext.SequencingState IsNot Nothing AndAlso
               _activeToolingContext.SequencingState.SubAgentTaskRegistry IsNot Nothing Then

                _activeToolingContext.SequencingState.SubAgentTaskRegistry.MarkBlocked(
                    request.AgentName,
                    subAgentTaskId,
                    Global.SharedLibrary.Agents.SubAgentRuntimeHardening.TimeoutCode,
                    forceTerminal:=False)
            End If

            ToolingFileLogger.LogWarn(
                "[subagent-host] Isolated sub-agent attempt timed out; parent run remains active.",
                details:=$"agent={If(request.AgentName, "")}; timeoutSeconds={request.TimeoutSeconds}; retryIndex={request.RunnerRetryIndex}; error={ex.Message}")

            Return Global.SharedLibrary.Agents.SubAgentRuntimeHardening.BuildTimeoutPayload(
                request.AgentName,
                request.TimeoutSeconds,
                ex.Message,
                completedResults:=retainedToolResults,
                runState:=_activeToolingContext?.SequencingState)
        Catch ex As System.Exception
            If subAgentTaskId <> "" AndAlso
               _activeToolingContext IsNot Nothing AndAlso
               _activeToolingContext.SequencingState IsNot Nothing AndAlso
               _activeToolingContext.SequencingState.SubAgentTaskRegistry IsNot Nothing Then

                _activeToolingContext.SequencingState.SubAgentTaskRegistry.MarkBlocked(
                    request.AgentName,
                    subAgentTaskId,
                    "subagent_host_exception")
            End If
            ToolingFileLogger.LogError("[subagent-host] Isolated execution failed; retained tool results remain available.", ex:=ex)
            Return Global.SharedLibrary.Agents.ToolCallSequencing.BuildBlockedResultPayload(
                "subagent_host_exception", "subagent_execution", ex.Message, retryable:=True,
                completedResults:=retainedToolResults)
        Finally
            Try
                subAgentLogClock.Stop()
                If _apActive Then ApDashboardLog("Subagent run ended after " & subAgentLogClock.Elapsed.TotalSeconds.ToString("F1", System.Globalization.CultureInfo.InvariantCulture) & "s.", "info")
                If isolatedFailureBudgetScope IsNot Nothing Then isolatedFailureBudgetScope.Dispose()
                If attemptCts IsNot Nothing Then attemptCts.Dispose()
                RestoreModelConfigScope(_context, scope)
            Finally
                subAgentLogIdentity.Dispose()
            End Try
        End Try
    End Function

End Class
