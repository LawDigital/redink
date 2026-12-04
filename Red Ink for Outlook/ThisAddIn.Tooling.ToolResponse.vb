' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: ThisAddIn.Tooling.ToolResponse.vb
' Purpose: Tool response building, serialization, and formatting utilities.
'          Prepares tool execution results for model injection and user display.
'
' Architecture:
'  - Model Response Serialization:
'      - BuildToolResponsesForModel(): Converts List(Of ToolResponse) to model-specific JSON payload.
'      - BuildToolResponseContentForModel(): Formats individual response content.
'      - Supports compaction for sub-agent contexts via CompactToolResponseContentForSubAgent().
'      - Handles both success and structured error responses (resultKind="error").
'  - Response Formatting & Display:
'      - BuildResultExcerpt(): Creates brief summaries for log window display.
'      - BuildCondensedParamSummary(): Formats tool call parameters for diagnostics.
'      - BuildToolReplaySummary(): Extracts summary field from structured responses.
'  - Sub-Agent Response Handling:
'      - CompactToolResponseContentForSubAgent(): Truncates large responses with continuation hints.
'      - Tracks compaction state via WasCompactedForModelReplay and ModelReplayContent.
'  - Recovery Prompts:
'      - BuildSubAgentEmptyResponseRecoveryPrompt(): Generates repair prompt for empty sub-agent turns.
'      - GetLastSuccessfulToolResponse(): Retrieves most recent successful tool execution.
'  - Template-Based Serialization:
'      - Uses APICall_ToolResponses, APICall_ToolResponses_Template, APICall_ToolCallPart_Template.
'      - Supports model-agnostic placeholders: {call_id}, {name}, {arguments}, {response}.
'      - Handles quoted vs. raw JSON injection based on template structure.
'      - Special handling for Gemini-style functionResponse/function_response payloads.
'
' Key Functions:
'  - BuildToolResponsesForModel(): Primary serialization entry point.
'  - BuildResultExcerpt(): User-friendly result summaries.
'  - BuildCondensedParamSummary(): Parameter display formatting.
'  - CompactToolResponseContentForSubAgent(): Large response truncation.
' =============================================================================


Option Explicit On
Option Strict Off

Imports System.Diagnostics
Imports System.IO
Imports System.Reflection
Imports System.Text.RegularExpressions
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports Microsoft.Web.WebView2.Core
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq
Imports SharedLibrary
Imports SharedLibrary.SharedLibrary
Imports SharedLibrary.SharedLibrary.SharedContext
Imports SharedLibrary.SharedLibrary.SharedMethods

''' <summary>
''' Provides tooling support helpers for model-agnostic tool/function calling in LLM interactions.
''' </summary>
Partial Public Class ThisAddIn

    ''' <summary>
    ''' Builds the model-specific tool response payload to inject into the next iteration of the tooling loop.
    ''' </summary>
    ''' <param name="responses">Tool execution outcomes to serialize.</param>
    ''' <param name="toolingModel">Tooling model that defines response templates and container structure.</param>
    ''' <returns>Serialized tool response payload.</returns>
    Public Function BuildToolResponsesForModel(responses As List(Of ToolResponse),
                                           toolingModel As ModelConfig,
                                           Optional compactForSubAgent As Boolean = False,
                                           Optional compactStaleLargeResponses As Boolean = False,
                                           Optional keepRecentFullCount As Integer = 2,
                                           Optional staleCompactionThresholdChars As Integer = -1,
                                           Optional staleCompactionPreviewChars As Integer = -1,
                                           Optional currentIteration As Integer = -1,
                                           Optional allowCurrentTurnStructuredCompaction As System.Boolean = False,
                                           Optional allowCurrentTurnReferenceCompaction As System.Boolean = False,
                                           Optional recoveryReferenceThreshold As System.Int32 = -1) As String
        If toolingModel Is Nothing Then
            ToolingFileLogger.LogWarn("BuildToolResponsesForModel: toolingModel is Nothing.")
            Return ""
        End If

        If String.IsNullOrWhiteSpace(toolingModel.APICall_ToolResponses) Then
            ToolingFileLogger.LogWarn("BuildToolResponsesForModel: toolingModel.APICall_ToolResponses is empty.")
            Return ""
        End If

        Dim responsePartTemplate As String = toolingModel.APICall_ToolResponses_Template
        If String.IsNullOrWhiteSpace(responsePartTemplate) Then
            ToolingFileLogger.LogWarn("BuildToolResponsesForModel: toolingModel.APICall_ToolResponses_Template is empty.")
            Return ""
        End If

        Dim callPartTemplate As String = If(toolingModel.APICall_ToolCallPart_Template, "")
        Dim useCallParts As Boolean = Not String.IsNullOrWhiteSpace(callPartTemplate)

        Dim callParts As New StringBuilder()
        Dim responseParts As New StringBuilder()
        Dim firstCall As Boolean = True
        Dim firstResp As Boolean = True

        ' The recent-full window is defined over historical responses only. A large batch of
        ' newly produced current-turn results must not evict the immediately preceding source
        ' evidence from protection before those new results have even been replayed once.
        Dim protectedHistoricalIndexes As New System.Collections.Generic.HashSet(Of Integer)()
        If responses IsNot Nothing AndAlso keepRecentFullCount > 0 Then
            Dim historicalIndexes As New System.Collections.Generic.List(Of Integer)()
            For historyIndex As Integer = 0 To responses.Count - 1
                If ResolveEffectiveReplayRetention(responses(historyIndex), currentIteration) =
                   SharedLibrary.Agents.ToolReplayRetentionKind.NormalHistorical Then
                    historicalIndexes.Add(historyIndex)
                End If
            Next

            Dim firstProtected As Integer = System.Math.Max(0, historicalIndexes.Count - keepRecentFullCount)
            For protectedIndex As Integer = firstProtected To historicalIndexes.Count - 1
                protectedHistoricalIndexes.Add(historicalIndexes(protectedIndex))
            Next
        End If

        Dim respIndex As Integer = -1
        For Each resp In responses
            respIndex += 1
            ' The protected recent-history window stays lossless on the first pass, even
            ' for large results. Older historical results may be compacted; current-turn results
            ' stay lossless until the outer payload-budget pass explicitly permits structured
            ' evidence-core or, as a final fallback, reference compaction.
            Dim replayRetention As SharedLibrary.Agents.ToolReplayRetentionKind =
                ResolveEffectiveReplayRetention(resp, currentIteration)
            Dim isStaleForCompaction As Boolean =
                replayRetention = SharedLibrary.Agents.ToolReplayRetentionKind.NormalHistorical AndAlso
                compactStaleLargeResponses AndAlso
                Not protectedHistoricalIndexes.Contains(respIndex)
            If useCallParts Then
                ' Extract the original arguments from the parsed tool call JSON
                Dim argsJson As String = "{}"
                Try
                    Dim jCall = JObject.Parse(resp.OriginalCallJson)
                    Dim argsToken = jCall("arguments")
                    If argsToken IsNot Nothing Then
                        If argsToken.Type = JTokenType.String Then
                            argsJson = argsToken.ToString()
                        Else
                            argsJson = argsToken.ToString(Formatting.None)
                        End If
                    End If
                Catch
                    argsJson = "{}"
                End Try

                ' Determine if arguments should be escaped (template has quoted placeholder)
                Dim escapedArgsJson As String
                If callPartTemplate.Contains("""{arguments}""") Then
                    escapedArgsJson = EscapeJsonString(argsJson)
                Else
                    escapedArgsJson = argsJson
                End If

                ' Build the call part, also support {call} placeholder for raw call JSON
                Dim callPart As System.String = SharedLibrary.Agents.ToolingRuntimePrimitives.RenderReplayTemplate(
                    callPartTemplate,
                    New System.Collections.Generic.Dictionary(Of System.String, System.String) From {
                        {"{call_id}", If(resp.CallId, "")},
                        {"{name}", If(resp.ToolName, "")},
                        {"{arguments}", escapedArgsJson},
                        {"{call}", resp.OriginalCallJson}
                    })

                If Not firstCall Then callParts.Append(",")
                callParts.Append(callPart)
                firstCall = False
            End If

            ' Build response content. Under budget pressure, older stale results may be
            ' reference-compacted using a lower threshold/preview so medium-sized results
            ' also move into the drawer; everything stays retrievable via context_expand.
            Dim effStaleThresholdChars As Integer = -1
            Dim effStalePreviewChars As Integer = -1
            If staleCompactionThresholdChars > 0 AndAlso
               (isStaleForCompaction OrElse
                (allowCurrentTurnReferenceCompaction AndAlso
                 replayRetention = SharedLibrary.Agents.ToolReplayRetentionKind.CurrentTurnCritical)) Then
                effStaleThresholdChars = staleCompactionThresholdChars
                effStalePreviewChars = staleCompactionPreviewChars
            End If
            Dim compactCurrentTurnByReference As System.Boolean =
                allowCurrentTurnReferenceCompaction AndAlso
                replayRetention = SharedLibrary.Agents.ToolReplayRetentionKind.CurrentTurnCritical

            Dim responseContent As String = BuildToolResponseContentForModel(
                resp,
                compactForSubAgent OrElse isStaleForCompaction OrElse compactCurrentTurnByReference,
                effStaleThresholdChars,
                effStalePreviewChars,
                replayRetention,
                allowCurrentTurnStructuredCompaction,
                allowCurrentTurnReferenceCompaction, recoveryReferenceThreshold)

            ' Model-agnostic handling:
            ' - If the response placeholder is quoted, emit an escaped string.
            ' - If the template is a Gemini-style functionResponse/function_response payload,
            '   force the inserted response to be a JSON object (arrays/scalars wrapped).
            ' - Otherwise preserve raw valid JSON for providers that accept arrays/scalars.
            Dim finalResponseContent As String
            Dim templateRequiresQuotedString As Boolean = responsePartTemplate.Contains("""{response}""")
            Dim templateLooksLikeGeminiFunctionResponse As Boolean =
                    responsePartTemplate.IndexOf("functionResponse", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                    responsePartTemplate.IndexOf("function_response", StringComparison.OrdinalIgnoreCase) >= 0

            If templateRequiresQuotedString Then
                finalResponseContent = EscapeJsonString(responseContent)
            ElseIf responsePartTemplate.Contains("{response}") Then
                Try
                    Dim parsed As JToken = JToken.Parse(responseContent)

                    If templateLooksLikeGeminiFunctionResponse Then
                        If TypeOf parsed Is JObject Then
                            finalResponseContent = parsed.ToString(Formatting.None)
                        ElseIf TypeOf parsed Is JArray Then
                            finalResponseContent = New JObject(
                                    New JProperty("items", parsed)
                                ).ToString(Formatting.None)
                        Else
                            finalResponseContent = New JObject(
                                    New JProperty("result", parsed)
                                ).ToString(Formatting.None)
                        End If
                    Else
                        finalResponseContent = parsed.ToString(Formatting.None)
                    End If
                Catch
                    finalResponseContent = New JObject(
                            New JProperty("result", responseContent)
                        ).ToString(Formatting.None)
                End Try
            Else
                finalResponseContent = EscapeJsonString(responseContent)
            End If

            Dim respPart As System.String = SharedLibrary.Agents.ToolingRuntimePrimitives.RenderReplayTemplate(
                responsePartTemplate,
                New System.Collections.Generic.Dictionary(Of System.String, System.String) From {
                    {"{call_id}", If(resp.CallId, "")},
                    {"{name}", If(resp.ToolName, "")},
                    {"{response}", finalResponseContent}
                })

            If Not firstResp Then responseParts.Append(",")
            responseParts.Append(respPart)
            firstResp = False
        Next

        Dim functionCallsOutput As String = callParts.ToString()
        Dim responsesOutput As String = responseParts.ToString()

        ' Replace placeholders - NO comma manipulation by code
        ' Templates are responsible for their own structure
        Dim result As System.String = SharedLibrary.Agents.ToolingRuntimePrimitives.RenderReplayTemplate(
            toolingModel.APICall_ToolResponses,
            New System.Collections.Generic.Dictionary(Of System.String, System.String) From {
                {"{functioncalls}", functionCallsOutput},
                {"{responses}", responsesOutput}
            })

        ' Clean up any empty structural remnants (empty arrays, double commas, etc.)
        ' This handles cases where one placeholder was empty
        result = SharedLibrary.Agents.ToolingRuntimePrimitives.NormalizeReplayJsonSeparators(result)

        Return result
    End Function

    ''' <summary>
    ''' Wraps <see cref="BuildToolResponsesForModel"/> with a payload-size budget. The first
    ''' pass keeps current-turn results and recent history fully visible. Only when the overall
    ''' payload grows beyond the budget does it progressively shrink historical replay first;
    ''' only a final budget stage may reference-compact current-turn results. Everything moved
    ''' this way stays fully retrievable via context_expand, so compaction is lossless. The
    ''' model can also voluntarily tighten this via the context_compact tool.
    ''' Capability-driven: no tool-name or content-type heuristics.
    ''' </summary>
    Public Function BuildToolResponsesForModelBudgeted(responses As List(Of ToolResponse),
                                                       toolingModel As ModelConfig,
                                                       Optional compactForSubAgent As Boolean = False,
                                                       Optional currentIteration As Integer = -1) As String
        Dim keepRecentFullCount As System.Int32 = System.Math.Max(0, INI_ToolResponseKeepRecentFullCount)

        Dim requestedKeep As Integer
        Dim requestedCompaction As System.Boolean = SharedLibrary.Agents.ToolResultStore.TryTakeRequestedKeepRecent(
                SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId, requestedKeep)
        If requestedCompaction Then
            keepRecentFullCount = requestedKeep
        End If

        ' A configured protection count is an upper bound, not a retry-loop count.
        ' Clamp to actual historical responses before the progressive budget passes.
        Dim historicalResponseCount As System.Int32 = 0
        If responses IsNot Nothing Then
            For Each historicalResponse As ToolResponse In responses
                If historicalResponse IsNot Nothing AndAlso
                   ResolveEffectiveReplayRetention(historicalResponse, currentIteration) =
                   SharedLibrary.Agents.ToolReplayRetentionKind.NormalHistorical Then historicalResponseCount += 1
            Next
        End If
        keepRecentFullCount = System.Math.Min(keepRecentFullCount, historicalResponseCount)

        Dim recoveryRequested As System.Boolean = SharedLibrary.Agents.ToolResultStore.IsContextRecoveryRequested(
            SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId)

        Dim payload As String = BuildToolResponsesForModel(
            responses,
            toolingModel,
            compactForSubAgent:=False,
            compactStaleLargeResponses:=requestedCompaction,
            keepRecentFullCount:=keepRecentFullCount,
            currentIteration:=currentIteration,
            allowCurrentTurnStructuredCompaction:=False,
            allowCurrentTurnReferenceCompaction:=False)

        Dim budget As Integer =
            If(ThisAddIn.INI_ToolResponsePayloadBudgetChars >= 0,
               ThisAddIn.INI_ToolResponsePayloadBudgetChars,
               SharedLibrary.Agents.ToolingConstants.ToolResponsePayloadBudgetChars)
        Dim budgetPolicyActive As System.Boolean = requestedCompaction OrElse recoveryRequested OrElse
            (Not INI_ToolResponseCompactOnlyAfterEmpty AndAlso budget > 0)
        If budget <= 0 AndAlso (requestedCompaction OrElse recoveryRequested) Then
            budget = INI_ToolResponseRecoveryBudgetChars
        End If
        Dim mediumThreshold As Integer =
            If(ThisAddIn.INI_BudgetMediumCompactionThresholdChars > 0,
               ThisAddIn.INI_BudgetMediumCompactionThresholdChars,
               SharedLibrary.Agents.ToolingConstants.BudgetMediumCompactionThresholdChars)
        Dim aggressiveThreshold As Integer =
            If(ThisAddIn.INI_BudgetAggressiveCompactionThresholdChars > 0,
               ThisAddIn.INI_BudgetAggressiveCompactionThresholdChars,
               SharedLibrary.Agents.ToolingConstants.BudgetAggressiveCompactionThresholdChars)
        Dim previewChars As Integer =
            If(ThisAddIn.INI_BudgetCompactionPreviewChars > 0,
               ThisAddIn.INI_BudgetCompactionPreviewChars,
               SharedLibrary.Agents.ToolingConstants.BudgetCompactionPreviewChars)

        If Not budgetPolicyActive OrElse budget <= 0 OrElse String.IsNullOrEmpty(payload) OrElse payload.Length <= budget Then
            LogToolReplayRetentionDiagnostics(responses, currentIteration, payload.Length, budget)
            Return payload
        End If

        ' Stage 0: before sacrificing historical evidence, compact newly produced large
        ' structured results to deterministic evidence cores. Exact retained scalar values
        ' remain visible while the full original stays available by result_ref.
        payload = BuildToolResponsesForModel(
            responses,
            toolingModel,
            compactForSubAgent:=False,
            compactStaleLargeResponses:=True,
            keepRecentFullCount:=keepRecentFullCount,
            currentIteration:=currentIteration,
            allowCurrentTurnStructuredCompaction:=True,
            allowCurrentTurnReferenceCompaction:=False)

        If payload.Length <= budget Then
            LogToolReplayRetentionDiagnostics(responses, currentIteration, payload.Length, budget)
            Return payload
        End If

        ' Stage 1: shrink only the historical recent-full window. Current-turn results may
        ' continue using evidence-core replay, and current results never displace historical
        ' responses merely because they were emitted in the same new batch.
        While payload.Length > budget AndAlso keepRecentFullCount > 0
            keepRecentFullCount -= 1
            payload = BuildToolResponsesForModel(
                responses,
                toolingModel,
                compactForSubAgent:=False,
                compactStaleLargeResponses:=True,
                keepRecentFullCount:=keepRecentFullCount,
                currentIteration:=currentIteration,
                allowCurrentTurnStructuredCompaction:=True,
                allowCurrentTurnReferenceCompaction:=False)
        End While

        If payload.Length <= budget Then
            LogToolReplayRetentionDiagnostics(responses, currentIteration, payload.Length, budget)
            Return payload
        End If

        ' Stage 2: progressively compact historical medium-sized results. Structured JSON
        ' is reduced to an exact evidence core before falling back to preview-only replay.
        For Each mediumThresholdChars As Integer In New Integer() {mediumThreshold, aggressiveThreshold}
            payload = BuildToolResponsesForModel(
                responses,
                toolingModel,
                compactForSubAgent:=False,
                compactStaleLargeResponses:=True,
                keepRecentFullCount:=0,
                staleCompactionThresholdChars:=mediumThresholdChars,
                staleCompactionPreviewChars:=previewChars,
                currentIteration:=currentIteration,
                allowCurrentTurnStructuredCompaction:=True,
                allowCurrentTurnReferenceCompaction:=False)
            If payload.Length <= budget Then Exit For
        Next

        ' Stage 3: only after evidence-preserving compaction is exhausted may opaque
        ' current-turn results fall back to reference/preview compaction. context_expand
        ' itself remains lossless on its current turn.
        If payload.Length > budget Then
            payload = BuildToolResponsesForModel(
                responses,
                toolingModel,
                compactForSubAgent:=False,
                compactStaleLargeResponses:=True,
                keepRecentFullCount:=0,
                staleCompactionThresholdChars:=aggressiveThreshold,
                staleCompactionPreviewChars:=previewChars,
                currentIteration:=currentIteration,
                allowCurrentTurnStructuredCompaction:=True,
                allowCurrentTurnReferenceCompaction:=True)
        End If

        If payload.Length > budget Then
            ToolingFileLogger.LogWarn(
                "Tool response payload still exceeds budget after progressive compaction.",
                details:=$"payloadChars={payload.Length}; budgetChars={budget}")
        End If

        LogToolReplayRetentionDiagnostics(responses, currentIteration, payload.Length, budget)
        Return payload
    End Function

    Private Sub LogToolReplayRetentionDiagnostics(responses As List(Of ToolResponse),
                                                   currentIteration As Integer,
                                                   payloadChars As Integer,
                                                   budgetChars As Integer)
        If responses Is Nothing Then Return

        For responseIndex As Integer = 0 To responses.Count - 1
            Dim resp As ToolResponse = responses(responseIndex)
            If resp Is Nothing Then Continue For

            Dim retention As SharedLibrary.Agents.ToolReplayRetentionKind =
                ResolveEffectiveReplayRetention(resp, currentIteration)

            If retention = SharedLibrary.Agents.ToolReplayRetentionKind.NormalHistorical AndAlso
               Not resp.WasCompactedForModelReplay Then
                Continue For
            End If

            Dim originalChars As Integer = If(resp.Response, "").Length
            Dim replayChars As Integer =
                If(resp.WasCompactedForModelReplay,
                   If(resp.ModelReplayContent, "").Length,
                   originalChars)
            Dim replayReference As String = ""
            Dim replayMode As String = If(resp.WasCompactedForModelReplay, "compacted", "full")

            If resp.WasCompactedForModelReplay AndAlso Not String.IsNullOrWhiteSpace(resp.ModelReplayContent) Then
                Try
                    Dim replayObject As JObject = JObject.Parse(resp.ModelReplayContent)
                    replayReference = If(replayObject.Value(Of String)("result_ref"), "")
                    If String.IsNullOrWhiteSpace(replayReference) Then
                        replayReference = If(replayObject.Value(Of String)("control_plane_key"), "")
                    End If

                    If replayObject("evidence_core") IsNot Nothing Then
                        replayMode = "evidence_core"
                    ElseIf replayObject("preview") IsNot Nothing Then
                        replayMode = "preview"
                    ElseIf replayObject("omitted_window_chars") IsNot Nothing Then
                        replayMode = "window_stub"
                    ElseIf Not String.IsNullOrWhiteSpace(replayObject.Value(Of String)("control_plane_key")) Then
                        replayMode = "control_plane"
                    End If
                Catch
                    replayMode = "compacted_unclassified"
                End Try
            End If

            ToolingFileLogger.LogDiag(
                $"Tool replay retention: index={responseIndex}; tool={If(resp.ToolName, "")}; retention={retention}; producedIteration={resp.ProducedIteration}; currentIteration={currentIteration}; compacted={If(resp.WasCompactedForModelReplay, "true", "false")}; replayMode={replayMode}; originalChars={originalChars}; replayChars={replayChars}; replayRef={replayReference}; payloadChars={payloadChars}; budgetChars={budgetChars}")
        Next
    End Sub

    Private Function BuildToolResponseContentForModel(resp As ToolResponse,
                                                  Optional compactForSubAgent As Boolean = False,
                                                  Optional overrideThresholdChars As Integer = -1,
                                                  Optional overridePreviewChars As Integer = -1,
                                                  Optional replayRetention As SharedLibrary.Agents.ToolReplayRetentionKind = SharedLibrary.Agents.ToolReplayRetentionKind.NormalHistorical,
                                                  Optional allowCurrentTurnStructuredCompaction As System.Boolean = False,
                                                  Optional allowCurrentTurnReferenceCompaction As System.Boolean = False,
                                           Optional recoveryReferenceThreshold As System.Int32 = -1) As String
        If resp Is Nothing Then Return ""

        Dim rawContent As String

        If resp.Success Then
            rawContent = If(resp.Response, "")
        ElseIf IsStructuredErrorToolResponse(resp) Then
            rawContent = If(resp.Response, "")
        ElseIf Not System.String.IsNullOrEmpty(resp.Response) Then
            ' Failed tools may contain completed work or partial source evidence.
            ' Keep the complete body and label the failed execution explicitly.
            Dim failureEnvelope As New Newtonsoft.Json.Linq.JObject(
                New Newtonsoft.Json.Linq.JProperty("ok", False),
                New Newtonsoft.Json.Linq.JProperty("execution_succeeded", False),
                New Newtonsoft.Json.Linq.JProperty("error", If(resp.ErrorMessage, "Tool failed.")),
                New Newtonsoft.Json.Linq.JProperty("raw_result", resp.Response),
                New Newtonsoft.Json.Linq.JProperty("result_contract", "Unabridged output of a failed tool. Preserve useful evidence, but do not infer successful completion from this body."))
            If resp.ServiceErrorDetails IsNot Nothing Then
                failureEnvelope("service_error") = Newtonsoft.Json.Linq.JObject.Parse(resp.ServiceErrorDetails.ToDiagnosticJson())
            End If
            rawContent = failureEnvelope.ToString(Newtonsoft.Json.Formatting.None)
        Else
            rawContent = $"Error: {If(resp.ErrorMessage, "Tool failed.")}"
        End If

        If replayRetention = SharedLibrary.Agents.ToolReplayRetentionKind.CurrentTurnCritical AndAlso
           SharedLibrary.Agents.ToolingRuntimePrimitives.RequiresLosslessCurrentTurnReplay(resp.ToolName) Then

            ' A model-requested expansion must reach the model losslessly at least once.
            ' Historical compaction may replace it with a navigation stub on later turns.
            resp.ModelReplayContent = rawContent
            resp.ModelReplaySummary = BuildToolReplaySummary(resp)
            resp.WasCompactedForModelReplay = False
            Return rawContent
        End If

        If recoveryReferenceThreshold >= 0 AndAlso replayRetention <> SharedLibrary.Agents.ToolReplayRetentionKind.ControlPlanePinned Then
            ' Keep small results inline. A reference must cost less than the complete result.
            Dim compact As System.String = Nothing
            If rawContent.Length > recoveryReferenceThreshold Then compact = TryBuildLargeResultReferenceReplay(resp, rawContent, omitPreview:=True)
            resp.WasCompactedForModelReplay = compact IsNot Nothing
            resp.ModelReplayContent = If(compact, rawContent)
            resp.ModelReplaySummary = BuildToolReplaySummary(resp)
            Return resp.ModelReplayContent
        End If

        If replayRetention = SharedLibrary.Agents.ToolReplayRetentionKind.NormalHistorical AndAlso
           Not compactForSubAgent AndAlso resp.WasCompactedForModelReplay AndAlso
           SharedLibrary.Agents.ContextProgressPolicy.CanRetainHistoricalReplay(resp.ModelReplayContent) Then
            Return resp.ModelReplayContent
        End If

        If resp.Success AndAlso
           replayRetention <> SharedLibrary.Agents.ToolReplayRetentionKind.ControlPlanePinned AndAlso
           INI_ToolResultReferenceThresholdChars > 0 AndAlso rawContent.Length > INI_ToolResultReferenceThresholdChars Then
            Dim sourceReference As System.String = TryBuildLargeResultReferenceReplay(resp, rawContent)
            If sourceReference IsNot Nothing Then
                resp.ModelReplayContent = sourceReference
                resp.ModelReplaySummary = BuildToolReplaySummary(resp)
                resp.WasCompactedForModelReplay = True
                Return sourceReference
            End If
        End If

        If replayRetention = SharedLibrary.Agents.ToolReplayRetentionKind.CurrentTurnCritical AndAlso
           allowCurrentTurnStructuredCompaction Then

            ' Under budget pressure, a newly produced structured result may be replayed as
            ' an exact evidence core before older source evidence is sacrificed. Values that
            ' remain in evidence_core are verbatim; omitted fields stay retrievable by ref.
            Dim evidenceEnvelope As String = TryBuildEvidenceReplayEnvelope(resp, rawContent)
            If evidenceEnvelope IsNot Nothing AndAlso evidenceEnvelope.Length < rawContent.Length Then
                resp.ModelReplayContent = evidenceEnvelope
                resp.ModelReplaySummary = BuildToolReplaySummary(resp)
                resp.WasCompactedForModelReplay = True
                Return evidenceEnvelope
            End If
        End If

        If replayRetention = SharedLibrary.Agents.ToolReplayRetentionKind.CurrentTurnCritical AndAlso
           Not allowCurrentTurnReferenceCompaction Then

            ' A current-turn result that cannot be reduced safely to a structured evidence
            ' core remains full until historical/evidence-preserving compaction is exhausted.
            resp.ModelReplayContent = rawContent
            resp.ModelReplaySummary = BuildToolReplaySummary(resp)
            resp.WasCompactedForModelReplay = False
            Return rawContent
        End If

        If replayRetention = SharedLibrary.Agents.ToolReplayRetentionKind.ControlPlanePinned Then
            Dim controlPlaneEnvelope As String = TryBuildControlPlaneReplayEnvelope(resp, rawContent)
            If controlPlaneEnvelope IsNot Nothing Then
                resp.ModelReplayContent = controlPlaneEnvelope
                resp.ModelReplaySummary = BuildToolReplaySummary(resp)
                resp.WasCompactedForModelReplay = True
                Return controlPlaneEnvelope
            End If

            ' Fail safe: if the host could not prove that the control payload is pinned
            ' elsewhere, preserve the full response rather than silently degrading it.
            resp.ModelReplayContent = rawContent
            resp.ModelReplaySummary = BuildToolReplaySummary(resp)
            resp.WasCompactedForModelReplay = False
            Return rawContent
        End If

        If Not compactForSubAgent Then
            ' Keep replay-state metadata synchronized with what the model actually receives.
            ' A response that is full again must not remain marked as compacted from an
            ' earlier budget pass, otherwise final evidence review would act on stale state.
            resp.ModelReplayContent = rawContent
            resp.ModelReplaySummary = BuildToolReplaySummary(resp)
            resp.WasCompactedForModelReplay = False
            Return rawContent
        End If

        Return CompactToolResponseContentForSubAgent(resp, rawContent, overrideThresholdChars, overridePreviewChars)
    End Function

    Private Function ResolveEffectiveReplayRetention(resp As ToolResponse,
                                                     currentIteration As Integer) As SharedLibrary.Agents.ToolReplayRetentionKind
        If resp Is Nothing Then Return SharedLibrary.Agents.ToolReplayRetentionKind.NormalHistorical
        If resp.ReplayRetention = SharedLibrary.Agents.ToolReplayRetentionKind.ControlPlanePinned Then
            Return SharedLibrary.Agents.ToolReplayRetentionKind.ControlPlanePinned
        End If
        If currentIteration >= 0 AndAlso resp.ProducedIteration = currentIteration Then
            Return SharedLibrary.Agents.ToolReplayRetentionKind.CurrentTurnCritical
        End If
        Return SharedLibrary.Agents.ToolReplayRetentionKind.NormalHistorical
    End Function

    Private Function TryBuildControlPlaneReplayEnvelope(resp As ToolResponse,
                                                        rawContent As String) As String
        If resp Is Nothing OrElse String.IsNullOrWhiteSpace(resp.ControlPlanePayloadKey) Then Return Nothing
        Dim pinned As SharedLibrary.Agents.ToolingControlPlaneStore.PinnedPayload = Nothing
        If Not SharedLibrary.Agents.ToolingControlPlaneStore.TryGetActiveSkillPayload(
            SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId, pinned) OrElse pinned Is Nothing OrElse
           Not System.String.Equals(pinned.Key, resp.ControlPlanePayloadKey, System.StringComparison.Ordinal) OrElse
           Not System.String.Equals(pinned.FullPayload, If(rawContent, ""), System.StringComparison.Ordinal) Then
            Return Nothing
        End If

        Dim envelope As New JObject(
            New JProperty("ok", resp.Success),
            New JProperty("tool", If(resp.ToolName, "")),
            New JProperty("control_plane_pinned", True),
            New JProperty("content_complete", False),
            New JProperty("representation", "control_plane_stub"),
            New JProperty("is_semantic_summary", False),
            New JProperty("retrieval_required", "This is an incomplete pointer. Use the full authoritative control payload replayed separately by the host on this turn; do not infer missing instructions from this stub."),
            New JProperty("control_plane_key", resp.ControlPlanePayloadKey),
            New JProperty("total_chars", If(rawContent, "").Length),
            New JProperty("summary", "The full authoritative control payload is pinned by the host and replayed separately on every parent turn."))

        Try
            Dim source As JObject = JObject.Parse(If(rawContent, ""))
            For Each fieldName As String In New String() {
                "name",
                "description",
                "origin",
                "network_allowed",
                "allowed_tools",
                "declared_deliverable_count",
                "declared_deliverable_required_effects",
                "declared_required_successful_tools",
                "declared_required_successful_tools_before_final_mutation"
            }
                Dim token As JToken = source(fieldName)
                If token IsNot Nothing AndAlso token.Type <> JTokenType.Null Then
                    envelope(fieldName) = token.DeepClone()
                End If
            Next
        Catch
            ' The payload itself remains pinned losslessly. Envelope enrichment is optional.
        End Try

        Return envelope.ToString(Formatting.None)
    End Function

    ''' <summary>
    ''' Returns True when a large tool response must be replayed in full rather than
    ''' compacted, because truncation could drop deliverable/M365 reference fields
    ''' (path, saved_path, output_reference, memory_key, reference) that downstream
    ''' logic relies on. Capability-driven: no tool-name-specific heuristics.
    ''' </summary>
    Private Function MustPreserveFullResponseForReplay(resp As ToolResponse, rawContent As String) As Boolean
        If resp Is Nothing Then Return False

        Dim toolName As String = If(resp.ToolName, "").Trim()
        If toolName <> "" Then
            Try
                Dim deliverableTools = SharedLibrary.Agents.HostToolRegistration.GetDeliverableCapableToolNames(
                    SharedLibrary.Agents.ToolingHostKind.Outlook)
                If deliverableTools IsNot Nothing AndAlso deliverableTools.Contains(toolName) Then
                    Return True
                End If
            Catch
            End Try
        End If

        Dim raw As String = If(rawContent, "")
        If raw <> "" Then
            Try
                If Not String.IsNullOrWhiteSpace(
                    SharedLibrary.Agents.WorkflowContinuity.ExtractStructuredResultReference(raw)) Then
                    Return True
                End If

                If Not String.IsNullOrWhiteSpace(
                    SharedLibrary.Agents.WorkflowContinuity.ExtractOutputReference(raw)) Then
                    Return True
                End If
            Catch
            End Try
        End If

        Return False
    End Function

    ''' <summary>
    ''' When a stale response is a previously expanded window (carries a result_ref plus a
    ''' content_window), returns a compact stub that keeps the navigation pointer but drops
    ''' the window body. The full result remains retrievable via context_expand, so this is
    ''' lossless. Returns Nothing when the response is not a windowed reference.
    ''' </summary>
    Private Function TryBuildReferencedWindowStub(rawContent As String) As String
        Dim raw As String = If(rawContent, "")
        If raw = "" Then Return Nothing

        Dim obj As JObject
        Try
            obj = JObject.Parse(raw)
        Catch
            Return Nothing
        End Try

        Dim refToken = obj("result_ref")
        Dim windowToken = obj("content_window")
        If refToken Is Nothing OrElse windowToken Is Nothing Then Return Nothing

        Dim refValue As String = refToken.ToString()
        If String.IsNullOrWhiteSpace(refValue) Then Return Nothing

        Dim referenced As SharedLibrary.Agents.ToolResultStore.StoredResult = Nothing
        If Not SharedLibrary.Agents.ToolResultStore.TryGetForWorkflow(
            refValue, SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId, referenced) OrElse
           Not referenced.IsDurable Then Return Nothing

        Dim windowLength As Integer = windowToken.ToString().Length
        If windowLength <= 1024 Then Return Nothing

        Dim toolValue As String = If(obj("tool") IsNot Nothing, obj("tool").ToString(), "")

        Dim stub As New JObject(
            New JProperty("ok", True),
            New JProperty("tool", toolValue),
            New JProperty("result_ref", refValue),
            New JProperty("start_char", obj("start_char")),
            New JProperty("returned_chars", obj("returned_chars")),
            New JProperty("total_chars", obj("total_chars")),
            New JProperty("next_offset", obj("next_offset")),
            New JProperty("truncated", obj("truncated")),
            New JProperty("omitted_window_chars", windowLength),
            New JProperty("note", "A previously expanded window was omitted from context to save space. Call context_expand with this result_ref and the offsets to re-read it."))

        Return SharedLibrary.Agents.ToolResultStore.AnnotateReferenceEnvelope(stub).ToString(Formatting.None)
    End Function


    Private Sub CopyReplayFieldIfPresent(source As JObject, target As JObject, fieldName As String)
        If source Is Nothing OrElse target Is Nothing OrElse String.IsNullOrWhiteSpace(fieldName) Then Return
        Dim token As JToken = source(fieldName)
        If token Is Nothing OrElse token.Type = JTokenType.Null Then Return
        target(fieldName) = token.DeepClone()
    End Sub

    ''' <summary>
    ''' Builds a compact replay envelope for large deliverable/reference-bearing tool
    ''' results. The full raw response is stored losslessly in ToolResultStore, while
    ''' artifact identity/reference fields and mutation counts remain directly visible
    ''' to the model. Artifact registration itself always uses ToolResponse.Response and
    ''' therefore occurs independently of this replay-only compaction.
    ''' </summary>
    Private Function TryBuildDeliverableSafeReplayEnvelope(resp As ToolResponse, rawContent As String) As String
        If resp Is Nothing Then Return Nothing

        Dim raw As String = If(rawContent, "")
        If raw = "" OrElse Not MustPreserveFullResponseForReplay(resp, raw) Then Return Nothing

        ' Reuse an existing lossless replay envelope for this immutable ToolResponse.
        ' This keeps result_ref stable across iterations and avoids storing the same
        ' large result repeatedly merely because the parent prompt is rebuilt.
        If resp.WasCompactedForModelReplay AndAlso Not String.IsNullOrWhiteSpace(resp.ModelReplayContent) Then
            Try
                Dim existing As JObject = JObject.Parse(resp.ModelReplayContent)
                Dim compactedToken As JToken = existing("compacted_for_model_replay")
                If compactedToken IsNot Nothing AndAlso
                   compactedToken.Type = JTokenType.Boolean AndAlso
                   compactedToken.Value(Of Boolean)() AndAlso
                   Not String.IsNullOrWhiteSpace(existing.Value(Of String)("result_ref")) Then
                    Dim reusable As SharedLibrary.Agents.ToolResultStore.StoredResult = Nothing
                    If Global.SharedLibrary.Agents.ToolResultStore.TryReuseReference(existing.Value(Of System.String)("result_ref"),
                        Global.SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId, resp.ToolName, raw, reusable) AndAlso reusable.IsDurable Then
                        Return SharedLibrary.Agents.ToolResultStore.AnnotateReferenceEnvelope(existing).ToString(Formatting.None)
                    End If
                End If
            Catch
            End Try
        End If

        Dim source As JObject
        Try
            source = JObject.Parse(raw)
        Catch
            Return Nothing
        End Try

        Dim stored As SharedLibrary.Agents.ToolResultStore.StoredResult = Nothing
        If Not TryResolveReusableReplayStoredResult(resp, raw, stored) Then
            stored = SharedLibrary.Agents.ToolResultStore.Put(
                SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId, If(resp.ToolName, ""), raw)
        End If
        resp.PreservedResultRef = stored.Ref
        If Not stored.IsDurable Then Return Nothing

        Dim compact As New JObject(
            New JProperty("ok", resp.Success),
            New JProperty("tool", If(resp.ToolName, "")),
            New JProperty("summary", BuildToolReplaySummary(resp)),
            New JProperty("result_ref", stored.Ref),
            New JProperty("total_chars", raw.Length),
            New JProperty("compacted_for_model_replay", True))

        Dim replayFields As String() = {
            "resource_id",
            "extraction_complete",
            "processed_ranges",
            "coverage",
            "source_hash",
            "source_sha256",
            "artifact_id",
            "logical_deliverable_id",
            "output_slot_id",
            "artifact_state",
            "storage_kind",
            "output_reference",
            "output_file",
            "output_filename",
            "output_path",
            "saved_path",
            "path",
            "attachment_name",
            "memory_key",
            "reference",
            "applied_update_count",
            "content_mutation_update_count",
            "failed_update_count",
            "skipped_non_writable_count",
            "partial_success",
            "write_blocked_by_protection",
            "edited_in_place",
            "mutated_worksheets"
        }

        For Each fieldName As String In replayFields
            CopyReplayFieldIfPresent(source, compact, fieldName)
        Next

        ' Preserve generic structured/output references even when the producing tool
        ' nests them instead of exposing a conventional top-level property.
        Try
            Dim structuredRef As String = SharedLibrary.Agents.WorkflowContinuity.ExtractStructuredResultReference(raw)
            If Not String.IsNullOrWhiteSpace(structuredRef) AndAlso compact("structured_result_reference") Is Nothing Then
                compact("structured_result_reference") = structuredRef
            End If

            Dim outputRef As String = SharedLibrary.Agents.WorkflowContinuity.ExtractOutputReference(raw)
            If Not String.IsNullOrWhiteSpace(outputRef) AndAlso compact("output_reference") Is Nothing Then
                compact("output_reference") = outputRef
            End If
        Catch
        End Try

        If source("result_ref") IsNot Nothing Then compact("source_result_ref") = source("result_ref").DeepClone()
        Dim issues As JArray = TryCast(source("issues"), JArray)
        If issues IsNot Nothing Then
            compact("issue_count") = issues.Count

            Dim nonAppliedIssues As New JArray()
            For Each issueToken As JToken In issues
                Dim issueObject As JObject = TryCast(issueToken, JObject)
                If issueObject Is Nothing Then Continue For

                Dim status As String = If(issueObject.Value(Of String)("status"), "").Trim()
                If String.Equals(status, "applied", StringComparison.OrdinalIgnoreCase) Then Continue For

                nonAppliedIssues.Add(issueObject.DeepClone())
                If nonAppliedIssues.Count >= 5 Then Exit For
            Next

            If nonAppliedIssues.Count > 0 Then
                compact("issues") = nonAppliedIssues
                If nonAppliedIssues.Count < issues.Count Then
                    compact("issues_truncated") = True
                End If
            End If
        End If

        compact("continuation") =
            "This envelope omits tool-result content. Retrieve every omitted part needed for the task through context_expand before using it; whole-source conclusions require complete coverage."

        Return SharedLibrary.Agents.ToolResultStore.AnnotateReferenceEnvelope(compact).ToString(Formatting.None)
    End Function

    ''' <summary>
    ''' Builds a compact evidence-preserving replay for structured JSON. The full result is
    ''' stored losslessly by reference; every value retained in evidence_core is copied exactly.
    ''' </summary>
    Private Function TryBuildEvidenceReplayEnvelope(resp As ToolResponse, rawContent As System.String) As System.String
        If resp Is Nothing OrElse Not resp.Success Then Return Nothing

        Dim raw As System.String = If(rawContent, System.String.Empty)
        If raw = System.String.Empty Then Return Nothing
        If MustPreserveFullResponseForReplay(resp, raw) Then Return Nothing

        Dim evidenceCoreJson As System.String = System.String.Empty
        Dim omittedPropertyCount As System.Int32 = 0
        Dim exactScalarCount As System.Int32 = 0
        Dim arrayItemPropertyLimit As System.Int32 = 0

        If Not SharedLibrary.Agents.ToolingRuntimePrimitives.TryBuildEvidenceCore(
                raw,
                INI_EvidenceReplayCoreMaxChars,
                evidenceCoreJson,
                omittedPropertyCount,
                exactScalarCount,
                arrayItemPropertyLimit,
                INI_EvidenceReplayPreferredArrayItemProperties,
                INI_EvidenceReplayMaxExactStringChars) Then
            Return Nothing
        End If

        Dim stored As SharedLibrary.Agents.ToolResultStore.StoredResult = Nothing
        If Not TryResolveReusableReplayStoredResult(resp, raw, stored) Then
            stored = SharedLibrary.Agents.ToolResultStore.Put(
                SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId,
                If(resp.ToolName, System.String.Empty),
                raw)
        End If

        resp.PreservedResultRef = stored.Ref
        If Not stored.IsDurable Then Return Nothing

        Dim evidenceCore As JToken
        Try
            evidenceCore = JToken.Parse(evidenceCoreJson)
        Catch ex As System.Exception
            Return Nothing
        End Try

        Dim compact As New JObject(
            New JProperty("ok", True),
            New JProperty("tool", If(resp.ToolName, System.String.Empty)),
            New JProperty("summary", BuildToolReplaySummary(resp)),
            New JProperty("result_ref", stored.Ref),
            New JProperty("total_chars", raw.Length),
            New JProperty("compacted_for_model_replay", True),
            New JProperty("evidence_core_exact_values", True),
            New JProperty("evidence_core_omitted_property_count", omittedPropertyCount),
            New JProperty("evidence_core_exact_scalar_count", exactScalarCount),
            New JProperty("evidence_core_array_item_property_limit", arrayItemPropertyLimit),
            New JProperty("evidence_core", evidenceCore),
            New JProperty("evidence_contract",
                "Every scalar value present in evidence_core is verbatim from the original tool result and is authoritative for that value. Omitted properties/text are not evidence. If a required fact is omitted, call context_expand with result_ref before relying on it. Never reconstruct or alter exact factual values."),
            New JProperty("continuation",
                "The full original result is stored losslessly. Use context_expand with result_ref only for facts or text omitted from evidence_core."))

        Return SharedLibrary.Agents.ToolResultStore.AnnotateReferenceEnvelope(compact).ToString(Formatting.None)
    End Function

    Private Function TryResolveReusableReplayStoredResult(resp As ToolResponse,
                                                           rawContent As System.String,
                                                           ByRef stored As SharedLibrary.Agents.ToolResultStore.StoredResult) As System.Boolean
        stored = Nothing
        If resp Is Nothing Then Return False
        If SharedLibrary.Agents.ToolResultStore.TryReuseReference(
            resp.PreservedResultRef, SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId,
            If(resp.ToolName, System.String.Empty), If(rawContent, System.String.Empty), stored) Then Return True
        If Not resp.WasCompactedForModelReplay OrElse
           System.String.IsNullOrWhiteSpace(resp.ModelReplayContent) Then
            Return False
        End If

        Dim existingRef As System.String = System.String.Empty
        Try
            Dim existingEnvelope As Newtonsoft.Json.Linq.JObject =
                Newtonsoft.Json.Linq.JObject.Parse(resp.ModelReplayContent)
            existingRef = If(existingEnvelope.Value(Of System.String)("result_ref"), System.String.Empty).Trim()
        Catch ex As System.Exception
            Return False
        End Try

        If existingRef = System.String.Empty Then Return False

        Return SharedLibrary.Agents.ToolResultStore.TryReuseReference(
            existingRef,
            SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId,
            If(resp.ToolName, System.String.Empty),
            If(rawContent, System.String.Empty),
            stored)
    End Function

    Private Function TryBuildLargeResultReferenceReplay(resp As ToolResponse, rawContent As System.String,
                                                        Optional omitPreview As System.Boolean = False) As System.String
        If MustPreserveFullResponseForReplay(resp, rawContent) Then
            Dim safeEnvelope As System.String = TryBuildDeliverableSafeReplayEnvelope(resp, rawContent)
            Return If(safeEnvelope IsNot Nothing AndAlso safeEnvelope.Length < rawContent.Length, safeEnvelope, Nothing)
        End If
        Dim stored As SharedLibrary.Agents.ToolResultStore.StoredResult = Nothing
        If Not TryResolveReusableReplayStoredResult(resp, rawContent, stored) Then
            stored = SharedLibrary.Agents.ToolResultStore.Put(
                SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId, resp.ToolName, rawContent)
        End If
        resp.PreservedResultRef = stored.Ref
        If Not stored.IsDurable Then Return Nothing
        Dim previewLength As System.Int32 = SharedLibrary.Agents.ToolResultStore.GetUnicodeSafePrefixLength(rawContent, If(omitPreview, 0, INI_ToolResultReferencePreviewChars))
        Dim envelope As Newtonsoft.Json.Linq.JObject = SharedLibrary.Agents.ToolResultStore.DescribeReference(stored)
        envelope("tool") = resp.ToolName
        envelope("execution_succeeded") = resp.Success
        envelope("preview") = rawContent.Substring(0, previewLength)
        envelope("returned_chars") = previewLength
        envelope("next_offset") = previewLength
        envelope("truncated") = previewLength < rawContent.Length
        envelope("context_handling_reason") = "Large-result reference replay, not semantic compaction. Prefer a complete source file and isolated file analysis; otherwise load every task-required range through context_expand."
        Dim serialized As System.String = envelope.ToString(Newtonsoft.Json.Formatting.None)
        Return If(serialized.Length < rawContent.Length, serialized, Nothing)
    End Function

    Private Function CompactToolResponseContentForSubAgent(resp As ToolResponse, rawContent As String,
                                                           Optional overrideThresholdChars As Integer = -1,
                                                           Optional overridePreviewChars As Integer = -1) As String
        If resp Is Nothing Then Return If(rawContent, "")

        Dim raw As String = If(rawContent, "")

        Dim thresholdChars As Integer =
            If(overrideThresholdChars > 0, overrideThresholdChars, INI_SubAgentLargeToolResponseThresholdChars)
        Dim previewChars As Integer =
            If(overridePreviewChars >= 0, overridePreviewChars, INI_SubAgentLargeToolResponseExcerptChars)

        Dim windowStub As String = TryBuildReferencedWindowStub(raw)
        If windowStub IsNot Nothing AndAlso windowStub.Length < raw.Length Then
            resp.ModelReplayContent = windowStub
            resp.ModelReplaySummary = BuildToolReplaySummary(resp)
            resp.WasCompactedForModelReplay = True
            Return windowStub
        End If

        If raw.Length <= thresholdChars Then
            resp.ModelReplayContent = raw
            resp.ModelReplaySummary = BuildToolReplaySummary(resp)
            resp.WasCompactedForModelReplay = False
            Return raw
        End If

        Dim deliverableSafeEnvelope As String = TryBuildDeliverableSafeReplayEnvelope(resp, raw)
        If deliverableSafeEnvelope IsNot Nothing AndAlso deliverableSafeEnvelope.Length < raw.Length Then
            resp.ModelReplayContent = deliverableSafeEnvelope
            resp.ModelReplaySummary = BuildToolReplaySummary(resp)
            resp.WasCompactedForModelReplay = True
            Return deliverableSafeEnvelope
        End If

        If MustPreserveFullResponseForReplay(resp, raw) Then
            resp.ModelReplayContent = raw
            resp.ModelReplaySummary = BuildToolReplaySummary(resp)
            resp.WasCompactedForModelReplay = False
            Return raw
        End If

        ' Prefer deterministic structured evidence replay over a positional text preview.
        ' This preserves exact scalar facts across all array items whenever the result is JSON.
        Dim evidenceEnvelope As String = TryBuildEvidenceReplayEnvelope(resp, raw)
        If evidenceEnvelope IsNot Nothing AndAlso evidenceEnvelope.Length < raw.Length Then
            resp.ModelReplayContent = evidenceEnvelope
            resp.ModelReplaySummary = BuildToolReplaySummary(resp)
            resp.WasCompactedForModelReplay = True
            Return evidenceEnvelope
        End If

        Dim excerptLength As System.Int32 = SharedLibrary.Agents.ToolResultStore.GetUnicodeSafePrefixLength(raw, previewChars)
        Dim excerpt As String = raw.Substring(0, excerptLength)
        Dim summary As String = BuildToolReplaySummary(resp)

        Dim stored As SharedLibrary.Agents.ToolResultStore.StoredResult = Nothing
        If Not TryResolveReusableReplayStoredResult(resp, raw, stored) Then
            stored = SharedLibrary.Agents.ToolResultStore.Put(
                SharedLibrary.Agents.WorkflowContinuity.CurrentWorkflowId,
                If(resp.ToolName, ""),
                raw)
        End If

        resp.PreservedResultRef = stored.Ref
        If Not stored.IsDurable Then
            resp.ModelReplayContent = raw
            resp.WasCompactedForModelReplay = False
            Return raw
        End If

        Dim compactObj As New JObject(
        New JProperty("ok", resp.Success),
        New JProperty("tool", If(resp.ToolName, "")),
        New JProperty("summary", summary),
        New JProperty("result_ref", stored.Ref),
        New JProperty("preview", excerpt),
        New JProperty("total_chars", raw.Length),
        New JProperty("returned_chars", excerptLength),
        New JProperty("truncated", True),
        New JProperty("next_offset", excerptLength),
        New JProperty("continuation", "The full result is stored. To read more, call context_expand with this result_ref, using start_char and max_chars to page through the full content."))

        Dim serializedPreview As System.String = SharedLibrary.Agents.ToolResultStore.AnnotateReferenceEnvelope(compactObj).ToString(Formatting.None)
        If serializedPreview.Length >= raw.Length Then
            resp.ModelReplayContent = raw
            resp.WasCompactedForModelReplay = False
            Return raw
        End If
        resp.ModelReplayContent = serializedPreview
        resp.ModelReplaySummary = summary
        resp.WasCompactedForModelReplay = True
        Return resp.ModelReplayContent
    End Function

    Private Function BuildToolReplaySummary(resp As ToolResponse) As String
        If resp Is Nothing Then Return ""

        If Not String.IsNullOrWhiteSpace(resp.ModelReplaySummary) Then
            Return resp.ModelReplaySummary
        End If

        Dim summary As String = ""

        If Not String.IsNullOrWhiteSpace(resp.Response) Then
            Try
                Dim tok As JToken = JToken.Parse(resp.Response)
                If TypeOf tok Is JObject Then
                    summary = DirectCast(tok, JObject).Value(Of String)("summary")
                End If
            Catch
            End Try
        End If

        If String.IsNullOrWhiteSpace(summary) Then
            summary = $"{If(resp.ToolName, "tool")} {If(resp.Success, "succeeded", "failed")}. Incomplete display excerpt: {BuildResultExcerpt(If(resp.Response, ""), 280)}"
        End If

        resp.ModelReplaySummary = summary
        Return summary
    End Function



    ''' <summary>
    ''' Builds a brief excerpt of the tool result for display in the log window.
    ''' </summary>
    ''' <param name="result">Full tool response text.</param>
    ''' <param name="maxExcerptLength">Maximum length for the excerpt portion.</param>
    ''' <returns>Formatted string like "12,345 chars: 'The quick brown fox...'".</returns>
    Private Function BuildResultExcerpt(result As String, Optional maxExcerptLength As Integer = 80) As String
        If String.IsNullOrEmpty(result) Then
            Return "0 chars (empty)"
        End If

        Dim charCount As Integer = result.Length
        Dim formattedCount As String = charCount.ToString("N0")

        ' Clean up the result for excerpt (remove excessive whitespace/newlines)
        Dim cleaned As String = Regex.Replace(result, "\s+", " ").Trim()

        If cleaned.Length <= maxExcerptLength Then
            Return $"{formattedCount} chars: '{cleaned}'"
        End If

        ' Truncate and add ellipsis
        Dim excerpt As String = cleaned.Substring(0, maxExcerptLength - 3) & "..."
        Return $"{formattedCount} chars: '{excerpt}'"
    End Function

    ''' <summary>
    ''' Builds a condensed parameter summary for display in the log window.
    ''' </summary>
    ''' <param name="arguments">Tool call arguments dictionary.</param>
    ''' <param name="maxLength">Maximum length for each parameter value display.</param>
    ''' <returns>Formatted parameter string like " (query: 'search term', count: 10)".</returns>
    Private Function BuildCondensedParamSummary(arguments As Dictionary(Of String, Object), Optional maxLength As Integer = 50) As String
        If arguments Is Nothing OrElse arguments.Count = 0 Then
            Return ""
        End If

        Dim parts As New List(Of String)()

        For Each kvp In arguments
            Dim valueStr As String = ""
            If kvp.Value IsNot Nothing Then
                If TypeOf kvp.Value Is JArray Then
                    Dim arr = DirectCast(kvp.Value, JArray)
                    valueStr = $"[{arr.Count} items]"
                ElseIf TypeOf kvp.Value Is IEnumerable(Of Object) AndAlso Not TypeOf kvp.Value Is String Then
                    valueStr = $"[{DirectCast(kvp.Value, IEnumerable(Of Object)).Count()} items]"
                Else
                    valueStr = kvp.Value.ToString()
                    ' Use shorter limit for long text parameters like "instruction"
                    Dim effectiveMax = If(valueStr.Length > 200, Math.Min(maxLength, 80), maxLength)
                    If valueStr.Length > effectiveMax Then
                        valueStr = valueStr.Substring(0, effectiveMax - 3) & "..."
                    End If
                End If
            End If

            parts.Add($"{kvp.Key}: '{valueStr}'")
        Next

        Return $" ({String.Join(", ", parts)})"
    End Function


    ''' <summary>
    ''' Schedules one bounded evidence-grounding review after the latest set of tool
    ''' responses whenever source evidence is currently compacted by reference.
    ''' </summary>
    Private Function TryScheduleEvidenceFinalizationReview(context As ToolExecutionContext,
                                                           proposedFinalResponse As System.String) As System.Boolean
        If context Is Nothing OrElse context.AllToolResponses Is Nothing Then Return False

        Dim responseCount As System.Int32 = context.AllToolResponses.Count
        If context.EvidenceFinalizationReviewResponseCount = responseCount Then Return False

        Dim compactedEvidenceCount As System.Int32 = 0
        For Each response As ToolResponse In context.AllToolResponses
            If response Is Nothing OrElse Not response.Success Then Continue For
            Dim visibleResult As System.String = If(System.String.IsNullOrEmpty(response.ModelReplayContent), response.Response, response.ModelReplayContent)
            If SharedLibrary.Agents.ToolingRuntimePrimitives.IsEvidenceCompactedReplay(visibleResult) Then
                compactedEvidenceCount += 1
            End If
        Next

        If compactedEvidenceCount = 0 Then Return False

        context.EvidenceFinalizationReviewResponseCount = responseCount
        context.PendingContinuationGuardPrompt = SharedLibrary.Agents.ToolCallSequencing.EvidenceFinalizationReviewInstruction
        context.PendingGuardTitle = "HOST EVIDENCE FINALIZATION REVIEW"
        context.PendingRejectedTurnExplanation =
            $"The draft final response must be re-checked against {compactedEvidenceCount} compacted evidence result(s) before acceptance."
        context.PendingRejectedAssistantTurn = If(proposedFinalResponse, System.String.Empty)
        context.LogWarn(
            "Final response deferred for evidence-grounding review.",
            details:=$"compactedEvidenceResults={compactedEvidenceCount}; toolResponseCount={responseCount}")
        Return True
    End Function

    Private Function PreserveSuccessfulToolResults(context As ToolExecutionContext) As Newtonsoft.Json.Linq.JArray
        Dim results As New Newtonsoft.Json.Linq.JArray()
        If context Is Nothing OrElse context.AllToolResponses Is Nothing Then Return results
        For Each response As ToolResponse In context.AllToolResponses
            If response Is Nothing Then Continue For
            Dim retainedBody As System.String = If(response.Response, "")
            If Not response.Success Then
                retainedBody = New Newtonsoft.Json.Linq.JObject(
                    New Newtonsoft.Json.Linq.JProperty("execution_succeeded", False),
                    New Newtonsoft.Json.Linq.JProperty("raw_result", retainedBody),
                    New Newtonsoft.Json.Linq.JProperty("error", If(response.ErrorMessage, "Tool failed."))
                ).ToString(Newtonsoft.Json.Formatting.None)
            End If
            Dim stored As SharedLibrary.Agents.ToolResultStore.StoredResult = Nothing
            If Not SharedLibrary.Agents.ToolResultStore.TryReuseReference(
                response.PreservedResultRef, context.WorkflowId, response.ToolName, retainedBody, stored) OrElse Not stored.IsDurable Then
                stored = SharedLibrary.Agents.ToolResultStore.Put(context.WorkflowId, response.ToolName, retainedBody)
                response.PreservedResultRef = stored.Ref
            End If
            ' Failed outputs stay in the continuation archive, never in the success manifest.
            If Not response.Success Then Continue For
            Dim item As Newtonsoft.Json.Linq.JObject = SharedLibrary.Agents.ToolResultStore.DescribeReference(stored)
            item("tool") = response.ToolName
            item("call_id") = response.CallId
            item("execution_succeeded") = True
            If Not stored.IsDurable Then
                item("content_complete") = True
                item("representation") = "full_tool_result"
                item("content") = response.Response
            End If
            results.Add(item)
        Next
        Return results
    End Function

    Private Function GetLastSuccessfulToolResponse(context As ToolExecutionContext) As ToolResponse
        If context Is Nothing OrElse context.AllToolResponses Is Nothing Then Return Nothing

        For i As Integer = context.AllToolResponses.Count - 1 To 0 Step -1
            Dim resp = context.AllToolResponses(i)
            If resp IsNot Nothing AndAlso resp.Success Then
                Return resp
            End If
        Next

        Return Nothing
    End Function



End Class
