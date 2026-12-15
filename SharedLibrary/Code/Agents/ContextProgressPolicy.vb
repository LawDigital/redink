' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ContextProgressPolicy.vb
' Purpose:
'   Detects repeated context-management reads without new coverage and bounds recovery.
'
' Architecture:
'   - State: Tracks covered context ranges and repeated reads within one execution.
'   - Recovery: Bounds stagnation without treating delivered ranges as verified analysis.
' =============================================================================

' Per-execution context-management progress; coverage is delivery history, NOT proof of
' active visibility or semantic analysis. Original evidence and normal rereads remain available.
Option Explicit On
Option Strict On

Namespace Agents
    Public NotInheritable Class ContextProgressPolicy
        Public Const StalledCode As System.String = "context_progress_stalled"
        Public Const RecoveryPrompt As System.String =
            "HOST CONTEXT PROGRESS GUARD: Repeated context management is revisiting substantially the same source ranges without new coverage. " &
            "Stop the compact/expand cycle and change strategy. Preserve verified findings, artifacts, exact evidence and unresolved scope. " &
            "Prefer an exposed complete-source analysis capability accepting a stored result reference or exported file; pass the reference/path directly, not a copied source dump. " &
            "Use only available capabilities, or load missing ranges and finish the analysis. A delivered range is not proof of current visibility or semantic review. " &
            "Do not invent omitted evidence, repeat completed mutations, or claim completion while required scope remains unread. If no safe route exists, report blocked with the remaining scope."

        Private NotInheritable Class Span
            Public Start As System.Int32
            Public Finish As System.Int32
        End Class
        ' Keep delivery history independent of the current prompt and the churn budget.
        Private ReadOnly _required As New System.Collections.Generic.Dictionary(Of System.String, System.Int32)(System.StringComparer.Ordinal)
        Private ReadOnly _delivered As New System.Collections.Generic.Dictionary(Of System.String, System.Collections.Generic.List(Of Span))(System.StringComparer.Ordinal)
        Private ReadOnly _analyzed As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
        Private ReadOnly _hashes As New System.Collections.Generic.Dictionary(Of System.String, System.String)(System.StringComparer.Ordinal)

        Private ReadOnly _fullHashes As New System.Runtime.CompilerServices.ConditionalWeakTable(Of System.String, System.String)()

        Public Sub RecordFullAnalysis(contentHash As System.String, fileHash As System.String)
            If System.String.IsNullOrEmpty(contentHash) Then Return
            _analyzed.Add(contentHash)
            If Not System.String.IsNullOrEmpty(fileHash) Then _analyzed.Add("file:" & fileHash)
        End Sub

        Public Sub ObserveSourceReplay(toolName As System.String, raw As System.String, visible As System.String, preservedRef As System.String)
            If System.String.IsNullOrEmpty(visible) Then Return
            Dim expansion = ContextExpandTool.IsContextExpandTool(toolName)
            If Not expansion AndAlso Not ToolCallSequencing.IsSourceRead(toolName) Then Return
            Dim intact = System.String.Equals(raw, visible, System.StringComparison.Ordinal)
            Try
                Dim stored As ToolResultStore.StoredResult = Nothing
                If intact AndAlso Not expansion Then
                    _analyzed.Add(_fullHashes.GetValue(raw, AddressOf ToolResultStore.ComputeContentHash))
                End If
                ' A compacted window is still only a window. Bind the obligation to
                ' its underlying snapshot even if the model sees a reference wrapper.
                If Not expansion AndAlso Not System.String.IsNullOrEmpty(raw) AndAlso raw.TrimStart().StartsWith("{", System.StringComparison.Ordinal) Then
                    Dim fileWindow = System.String.Equals(toolName, TextTools.ToolRead, System.StringComparison.OrdinalIgnoreCase)
                    If fileWindow OrElse raw.IndexOf("""source_preview""", System.StringComparison.Ordinal) >= 0 Then
                        Dim body = Newtonsoft.Json.Linq.JObject.Parse(raw)
                        If fileWindow Then
                            Dim digest = If(body.Value(Of System.String)("snapshot_sha256"), "").ToLowerInvariant()
                            If digest.Length <> 64 Then Return
                            Dim key = "file:" & digest
                            Dim total = body.Value(Of System.Int32)("total_chars")
                            Dim offset = body.Value(Of System.Int32)("start_char")
                            Dim length = If(body.Value(Of System.String)("text"), "").Length
                            If total > 0 AndAlso offset >= 0 AndAlso length <= total - offset AndAlso length = body.Value(Of System.Int32)("returned_chars") Then
                                _required(key) = total
                                _hashes(key) = key
                                If intact Then AddSpan(_delivered, key, offset, offset + length)
                            End If
                            Return
                        End If
                        If Not intact AndAlso body.Value(Of System.String)("representation") = "source_preview" Then
                            Dim inner = body.Value(Of System.String)("result_ref")
                            If ToolResultStore.TryGetForWorkflow(inner, WorkflowContinuity.CurrentWorkflowId, stored) AndAlso stored IsNot Nothing AndAlso
                               System.String.Equals(stored.ToolName, toolName, System.StringComparison.OrdinalIgnoreCase) Then
                                _required(inner) = stored.TotalChars
                                _hashes(inner) = stored.ContentHash
                                Return
                            End If
                        End If
                    End If
                End If
                If Not visible.TrimStart().StartsWith("{", System.StringComparison.Ordinal) OrElse
                   visible.IndexOf("""result_ref""", System.StringComparison.Ordinal) < 0 Then Return
                Dim obj = Newtonsoft.Json.Linq.JObject.Parse(visible)
                Dim reference = obj.Value(Of System.String)("result_ref")
                If System.String.IsNullOrEmpty(reference) Then Return
                If expansion Then
                    If Not intact OrElse obj.Value(Of System.String)("representation") <> "source_window" Then Return
                ElseIf intact Then
                    If obj.Value(Of System.String)("representation") <> "source_preview" Then Return
                ElseIf Not System.String.Equals(preservedRef, reference, System.StringComparison.Ordinal) Then
                    Return
                End If
                If Not ToolResultStore.TryGetForWorkflow(reference, WorkflowContinuity.CurrentWorkflowId, stored) OrElse stored Is Nothing Then Return
                If Not expansion Then
                    If Not System.String.Equals(stored.ToolName, toolName, System.StringComparison.OrdinalIgnoreCase) Then Return
                    _required(reference) = stored.TotalChars
                    _hashes(reference) = stored.ContentHash
                End If
                Dim start = If(expansion, obj.Value(Of System.Int32)("start_char"), 0)
                Dim fragment = obj.Value(Of System.String)(If(expansion, "content_window", If(intact, "text", "preview")))
                If System.String.IsNullOrEmpty(fragment) OrElse start < 0 OrElse fragment.Length > stored.TotalChars - start Then Return
                If System.String.CompareOrdinal(stored.FullContent, start, fragment, 0, fragment.Length) = 0 Then
                    If expansion Then
                        Dim prior As System.String = Nothing
                        If _hashes.TryGetValue(reference, prior) AndAlso Not System.String.Equals(prior, stored.ContentHash, System.StringComparison.Ordinal) Then Return
                        _hashes(reference) = stored.ContentHash
                    End If
                    AddSpan(_delivered, reference, start, start + fragment.Length)
                End If
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("Cannot verify source window: " & ex.GetType().Name)
            End Try
        End Sub

        ' Only replayed windows from a completed child may add evidence. The parent
        ' keeps its own obligations, churn budget and visibility history.
        Public Function MergeCompletedWindows(child As ContextProgressPolicy, workflowId As System.String,
                                               result As Newtonsoft.Json.Linq.JToken) As System.Int64
            If child Is Nothing OrElse child Is Me OrElse result Is Nothing OrElse result.Type = Newtonsoft.Json.Linq.JTokenType.Null OrElse
                System.String.IsNullOrEmpty(workflowId) OrElse Not System.String.Equals(workflowId, WorkflowContinuity.CurrentWorkflowId, System.StringComparison.Ordinal) Then Return 0
            Dim outcome = TryCast(result, Newtonsoft.Json.Linq.JObject)
            If outcome IsNot Nothing Then
                Dim state = If(outcome("status")?.ToString(), "").Trim().ToLowerInvariant()
                If state = "partial" OrElse state = "blocked" OrElse state = "failed" OrElse state = "error" OrElse
                    If(outcome("unresolved_operations")?.HasValues, False) Then Return 0
            End If
            Dim added As System.Int64 = 0
            For Each source In _required
                Dim spans As System.Collections.Generic.List(Of Span) = Nothing
                Dim hash As System.String = Nothing
                Dim stored As ToolResultStore.StoredResult = Nothing
                If Not child._delivered.TryGetValue(source.Key, spans) OrElse Not child._hashes.TryGetValue(source.Key, hash) OrElse
                    System.String.IsNullOrEmpty(hash) OrElse Not System.String.Equals(hash, _hashes(source.Key), System.StringComparison.Ordinal) OrElse
                    Not ToolResultStore.TryGetForWorkflow(source.Key, workflowId, stored) OrElse stored Is Nothing OrElse
                    Not System.String.Equals(hash, stored.ContentHash, System.StringComparison.Ordinal) OrElse stored.TotalChars <> source.Value Then Continue For
                For Each part In spans
                    If part.Start < 0 OrElse part.Finish > source.Value OrElse part.Start >= part.Finish Then Continue For
                    added += CountNewCharacters(_delivered, source.Key, part.Start, part.Finish)
                    AddSpan(_delivered, source.Key, part.Start, part.Finish)
                Next
            Next
            Return added
        End Function

        Public Function MissingRanges() As System.String
            Dim gaps As New System.Collections.Generic.List(Of System.String)()
            For Each source In _required
                If _analyzed.Contains(_hashes(source.Key)) Then Continue For
                Dim missing = CountNewCharacters(_delivered, source.Key, 0, source.Value)
                If missing <= 0 Then Continue For
                Dim first As System.Int32 = 0
                Dim limit As System.Int32 = source.Value
                Dim spans As System.Collections.Generic.List(Of Span) = Nothing
                If _delivered.TryGetValue(source.Key, spans) Then
                    For Each segment In spans
                        If segment.Start > first Then
                            limit = segment.Start
                            Exit For
                        End If
                        first = segment.Finish
                    Next
                End If
                gaps.Add($"{source.Key} start_char={first} end={limit} missing={missing} total={source.Value}")
                If gaps.Count >= 8 Then Exit For
            Next
            Return System.String.Join(" | ", gaps)
        End Function

        Private ReadOnly _coverage As New System.Collections.Generic.Dictionary(Of System.String, System.Collections.Generic.List(Of Span))(System.StringComparer.OrdinalIgnoreCase)
        ' One complete verification pass over already delivered ranges is legitimate,
        ' regardless of page size. Attempts consume this allowance even if visibility
        ' suppression avoids dispatch; otherwise identical visible reads could loop forever.
        Private ReadOnly _verificationAttempts As New System.Collections.Generic.Dictionary(Of System.String, System.Collections.Generic.List(Of Span))(System.StringComparer.OrdinalIgnoreCase)
        Private ReadOnly _completedCalls As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
        Private _redundantReads As System.Int32
        Private _compactionsWithoutRead As System.Int32
        Private _recoveryIssued As System.Boolean
        Public Property LastDiagnostic As System.String = System.String.Empty

        ' Called before dispatch, including attempts suppressed by the visibility guard.
        ' 0 = continue, 1 = one strategy-recovery turn, 2 = controlled blocked result.
        Public Function Evaluate(toolName As System.String, canonicalWindowKey As System.String) As System.Int32
            If ContextCompactTool.IsContextCompactTool(toolName) Then
                _compactionsWithoutRead += 1
            ElseIf ContextExpandTool.IsContextExpandTool(toolName) Then
                Dim resultRef As System.String = System.String.Empty
                Dim start As System.Int32
                Dim finish As System.Int32
                If Not TryParseWindowKey(canonicalWindowKey, resultRef, start, finish) Then Return 0
                Dim length As System.Int64 = CLng(finish) - start
                Dim newChars As System.Int64 = CountNewCharacters(_coverage, resultRef, start, finish)
                ' A small boundary drift must not defeat the guard. First reads, including
                ' short last pages, always count as progress; overlap <= 95% also progresses.
                If length > 0 AndAlso newChars * 100L > length * 5L Then
                    LastDiagnostic = "new_coverage; ref=" & resultRef & "; newChars=" & newChars.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    Return 0
                End If
                Dim newVerificationChars As System.Int64 = CountNewCharacters(_verificationAttempts, resultRef, start, finish)
                AddSpan(_verificationAttempts, resultRef, start, finish)
                If length > 0 AndAlso newVerificationChars * 100L > length * 5L Then
                    _redundantReads = 0
                    _compactionsWithoutRead = 0
                    LastDiagnostic = "verification_pass; window=" & canonicalWindowKey
                    Return 0
                End If
                _redundantReads += 1
                LastDiagnostic = "revisited_coverage; ref=" & resultRef & "; window=" & canonicalWindowKey & "; newChars=" & newChars.ToString(System.Globalization.CultureInfo.InvariantCulture)
            Else
                Return 0
            End If
            Dim limit As System.Int32 = If(_recoveryIssued, ToolingConstants.ContextChurnRecoveryAttempts, ToolingConstants.ContextChurnInitialAttempts)
            If _redundantReads < limit AndAlso _compactionsWithoutRead < limit Then Return 0
            LastDiagnostic &= "; redundantReads=" & _redundantReads.ToString(System.Globalization.CultureInfo.InvariantCulture) & "; compactionsWithoutRead=" & _compactionsWithoutRead.ToString(System.Globalization.CultureInfo.InvariantCulture)
            If _recoveryIssued Then Return 2
            _recoveryIssued = True
            _redundantReads = 0
            _compactionsWithoutRead = 0
            Return 1
        End Function

        Public Sub RecordSuccess(toolName As System.String, responseText As System.String, callSignature As System.String)
            If ContextCompactTool.IsContextCompactTool(toolName) Then Return
            If ContextExpandTool.IsContextExpandTool(toolName) Then
                Dim key As System.String = System.String.Empty
                If Not ContextExpandTool.TryBuildCanonicalWindowKeyFromResponse(responseText, key) Then Return
                Dim resultRef As System.String = System.String.Empty
                Dim start As System.Int32
                Dim finish As System.Int32
                If Not TryParseWindowKey(key, resultRef, start, finish) Then Return
                Dim length As System.Int64 = CLng(finish) - start
                Dim newChars As System.Int64 = CountNewCharacters(_coverage, resultRef, start, finish)
                If length > 0 AndAlso newChars * 100L > length * 5L Then ResetEpisode()
                _compactionsWithoutRead = 0
                AddSpan(_coverage, resultRef, start, finish)
            ElseIf Not System.String.IsNullOrWhiteSpace(callSignature) AndAlso _completedCalls.Add(callSignature) Then
                ' A new successful work step permits later deliberate verification of old
                ' sources. Replaying an identical successful call does not reset the guard.
                ResetEpisode()
                _verificationAttempts.Clear()
            End If
        End Sub

        Private Sub ResetEpisode()
            _redundantReads = 0
            _compactionsWithoutRead = 0
            _recoveryIssued = False
        End Sub

        Private Shared Function TryParseWindowKey(key As System.String, ByRef resultRef As System.String, ByRef start As System.Int32, ByRef finish As System.Int32) As System.Boolean
            Dim parts As System.String() = If(key, System.String.Empty).Split("|"c)
            If parts.Length <> 3 OrElse System.String.IsNullOrWhiteSpace(parts(0)) Then Return False
            resultRef = parts(0)
            Return System.Int32.TryParse(parts(1), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, start) AndAlso
                   System.Int32.TryParse(parts(2), System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, finish) AndAlso
                   start >= 0 AndAlso finish >= start
        End Function

        Private Shared Function CountNewCharacters(coverage As System.Collections.Generic.Dictionary(Of System.String, System.Collections.Generic.List(Of Span)), resultRef As System.String, start As System.Int32, finish As System.Int32) As System.Int64
            Dim count As System.Int64 = CLng(finish) - start
            Dim spans As System.Collections.Generic.List(Of Span) = Nothing
            If coverage.TryGetValue(resultRef, spans) Then
                For Each item As Span In spans
                    count -= System.Math.Max(0L, CLng(System.Math.Min(finish, item.Finish)) - System.Math.Max(start, item.Start))
                Next
            End If
            Return count
        End Function

        Private Shared Sub AddSpan(coverage As System.Collections.Generic.Dictionary(Of System.String, System.Collections.Generic.List(Of Span)), resultRef As System.String, start As System.Int32, finish As System.Int32)
            If finish <= start Then Return
            Dim spans As System.Collections.Generic.List(Of Span) = Nothing
            If Not coverage.TryGetValue(resultRef, spans) Then
                spans = New System.Collections.Generic.List(Of Span)()
                coverage.Add(resultRef, spans)
            End If
            Dim index As System.Int32 = 0
            While index < spans.Count AndAlso spans(index).Finish < start
                index += 1
            End While
            While index < spans.Count AndAlso spans(index).Start <= finish
                start = System.Math.Min(start, spans(index).Start)
                finish = System.Math.Max(finish, spans(index).Finish)
                spans.RemoveAt(index)
            End While
            spans.Insert(index, New Span With {.Start = start, .Finish = finish})
        End Sub

        ' One-shot compaction must not resurrect shelved history on the next rebuild.
        ' Validate availability before keeping a stub; failed storage retains full evidence.
        Public Shared Function CanRetainHistoricalReplay(replayContent As System.String) As System.Boolean
            If System.String.IsNullOrWhiteSpace(replayContent) Then Return False
            Try
                Dim obj As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(replayContent)
                Dim stored As ToolResultStore.StoredResult = Nothing
                Return ToolResultStore.TryGetForWorkflow(obj.Value(Of System.String)("result_ref"), WorkflowContinuity.CurrentWorkflowId, stored) AndAlso
                       stored IsNot Nothing AndAlso stored.IsDurable
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("Historical replay cannot be retained; restoring full result: " & ex.Message)
                Return False
            End Try
        End Function
    End Class
End Namespace
