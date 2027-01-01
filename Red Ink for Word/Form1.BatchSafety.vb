' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: Form1.BatchSafety.vb
' Purpose:
'   Keep independent Word chat edits available after a local write failure.
' Architecture:
'   Capture original matches once before mutation. Keep their original spans
'   and live Word ranges together. Recheck identity, scope and source before
'   each write. Never search again for a failed write or its dependents.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Public Class frmAIChat
    Private Const WordUnconfirmedEdit As System.String = "Word could not confirm the exact text, formatting or native references after writing. Check this passage for partial changes before retrying. Word did not repeat the edit."
    Private Const WordStaleHit As System.String = "Word could not bind the planned change to its original text."
    Private Const WordChangedHit As System.String = "Word found the original text, but it changed before this action. Word left this occurrence untouched."
    Private Const WordOutsideHit As System.String = "The original range is now outside the permitted document or selection."
    Private Const WordOtherStory As System.String = "The target is no longer in the main text of the original document."
    Private Const WordObjectHit As System.String = "The target includes an inline Word object. Use a text-only anchor."
    Private Const WordTocHit As System.String = "The target belongs to a generated table of contents."
    Private Const WordFormatHit As System.String = "The text was found, but its formatting does not match the requested formatting."
    Private Const WordInsertionFailed As System.String = "Word could not verify the insertion point. No insertion was attempted at this location."
    Private _insertionIssue As System.String = System.String.Empty
    Private Const WordUnboundHit As System.String = "After an uncertain write, Word could not verify an independent original target for this action."
    Private Const WordLinkedHit As System.String = "This target overlaps an unconfirmed edit. Check that passage first."
    Private Const WordFailedHit As System.String = "Word could not safely edit this occurrence. Check its text and formatting."
    Private _chatBatchCancelled As System.Boolean

    Private NotInheritable Class WordBatchHit
        Friend First As System.Int32
        Friend Finish As System.Int32
        Friend Occurrence As System.Int32
        Friend Original As System.String
        Friend Live As Microsoft.Office.Interop.Word.Range
        ' A second, internal range tracks the original characters independently
        ' when Word expands a boundary to include a neighbouring edit.
        Friend Interior As Microsoft.Office.Interop.Word.Range
    End Class

    Private NotInheritable Class WordBatchState
        Friend ReadOnly Targets As New System.Collections.Generic.Dictionary(Of ParsedCommand, System.Collections.Generic.List(Of WordBatchHit))()
        Friend ReadOnly Uncertain As New System.Collections.Generic.List(Of WordBatchHit)()
        Friend InitialSerial As System.Int32
        Friend Restricted As System.Boolean
        Friend LostDependency As System.Boolean

        Friend Sub Release()
            For Each group As System.Collections.Generic.List(Of WordBatchHit) In Targets.Values
                For Each hit As WordBatchHit In group
                    ReleaseWordRange(hit.Interior)
                    ReleaseWordRange(hit.Live)
                Next
            Next
            Targets.Clear()
        End Sub
    End Class

    ' Resolve the same native hits as the execution pass, including original
    ' occurrences and note tokens. No native range survives this preparation.
    Private Sub CollectWordFormats(commands As System.Collections.Generic.List(Of ParsedCommand),
        doc As Microsoft.Office.Interop.Word.Document, onlySelection As System.Boolean, first As System.Int32, finish As System.Int32,
        expected As System.String, batch As InkyChatFormatting, invalid As System.Collections.Generic.Dictionary(Of ParsedCommand, System.String))
        Dim state As New WordBatchState()
        Dim merged As New System.Collections.Generic.Dictionary(Of ParsedCommand, Microsoft.Office.Interop.Word.Range)()
        Try
            CaptureBatchTargets(state, commands, doc, onlySelection, first, finish, merged, expected, forFormatting:=True)
            For Each pc As ParsedCommand In commands
                If Not state.Targets.ContainsKey(pc) Then Continue For
                For Each hit As WordBatchHit In state.Targets(pc)
                    Try
                        Dim desired = If(pc.ConsolidatedSnapshot IsNot Nothing OrElse HasNoteSyntax(hit.Original) OrElse chkConvertMarkdown.Checked,
                            NormalizeWordReplacementPlanText(pc.Argument2), ThisAddIn.PrepareChatPlainTarget(hit.Original, pc.Argument2))
                        If chkConvertMarkdown.Checked AndAlso pc.ConsolidatedSnapshot Is Nothing AndAlso Not HasNoteSyntax(hit.Original) AndAlso
                            Not IsPlainChatReplacement(desired) Then
                            Dim plain As System.String = Nothing
                            Dim emphasis As New System.Collections.Generic.List(Of ThisAddIn.ChatEmphasis)()
                            If Not ReadControlText(desired, plain, emphasis) Then Continue For
                            desired = plain
                        End If
                        If ThisAddIn.TouchesReferenceField(hit.Live) OrElse ThisAddIn.HasChatInlineObject(hit.Live) Then Continue For
                        Dim map = ThisAddIn.ReadChatNoteProjection(hit.Live)
                        If Not System.String.Equals(map.Text, hit.Original, System.StringComparison.Ordinal) Then Throw New System.InvalidOperationException()
                        Dim info As New InkyChatFormatting.Transfer(New InkyChatFormatting.TextRange(hit.Live, map.Text, map.Starts, map.Finishes), desired)
                        batch.Add(info)
                        If info.Passages.Count > 0 Then pc.InlineFormats = batch
                    Catch ex As System.Exception
                        TraceWordPlan("Inline source formatting unavailable for #" & pc.PlanNumber.ToString() & " " & ex.GetType().Name)
                        invalid(pc) = InkyChatFormatting.Unresolved
                        Exit For
                    End Try
                Next
            Next
        Finally
            state.Release()
            For Each original As Microsoft.Office.Interop.Word.Range In merged.Values
                ReleaseWordRange(original)
            Next
        End Try
    End Sub

    Private Async Function PrepareInlineFormatsAsync(commands As System.Collections.Generic.List(Of ParsedCommand),
        doc As Microsoft.Office.Interop.Word.Document, onlySelection As System.Boolean, first As System.Int32, finish As System.Int32,
        report As WordPlanReport, token As System.Threading.CancellationToken) As System.Threading.Tasks.Task
        Dim changes = commands.FindAll(Function(pc) pc.Command = "replace" AndAlso Not System.String.IsNullOrEmpty(pc.Argument1) AndAlso
            Not System.String.IsNullOrEmpty(pc.Argument2) AndAlso Not System.String.Equals(pc.Argument1, pc.Argument2, System.StringComparison.Ordinal))
        If changes.Count = 0 Then Return
        Dim batch As New InkyChatFormatting()
        Dim invalid As New System.Collections.Generic.Dictionary(Of ParsedCommand, System.String)()
        CollectWordFormats(changes, doc, onlySelection, first, finish, report.ExpectedSource, batch, invalid)
        token.ThrowIfCancellationRequested()
        If batch.Required Then
            UpdateAssistantThinking("Matching formatting…")
            Await ChatToolGate.WaitAsync(token)
            Try
                Dim response = Await CallLlmWithSelectedModelAsync(InkyChatFormatting.Instructions, batch.Payload(), token)
                token.ThrowIfCancellationRequested()
                batch.Bind(response)
            Catch ex As System.Exception When Not TypeOf ex Is System.OperationCanceledException
                token.ThrowIfCancellationRequested()
                TraceWordPlan("Inline alignment rejected before writing: " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
                For Each pc As ParsedCommand In changes
                    If pc.InlineFormats Is batch Then invalid(pc) = InkyChatFormatting.Unresolved
                Next
            Finally
                ChatToolGate.Release()
            End Try
        End If
        If invalid.Count > 0 Then RemoveUnsafeWordItems(commands, invalid, report)
    End Function

    Private Sub CaptureBatchTargets(state As WordBatchState, commands As System.Collections.Generic.List(Of ParsedCommand),
        doc As Microsoft.Office.Interop.Word.Document, onlySelection As System.Boolean, first As System.Int32, finish As System.Int32,
        consolidated As System.Collections.Generic.Dictionary(Of ParsedCommand, Microsoft.Office.Interop.Word.Range),
        expectedSource As System.String, Optional forFormatting As System.Boolean = False)
        state.InitialSerial = _lastActionSerial
        If Not forFormatting AndAlso commands.Count < 2 AndAlso Not commands.Exists(Function(pc) pc.RequireOriginalHit) Then Return
        If Not commands.Exists(Function(pc) pc.Command = "replace" OrElse
            pc.Command = "insertbefore" OrElse pc.Command = "insertafter") Then Return
        Dim scope As Microsoft.Office.Interop.Word.Range = Nothing
        Try
            scope = If(onlySelection, doc.Range((first), (finish)), doc.Content)
            Dim projection As ThisAddIn.ChatNoteProjection = ThisAddIn.ReadChatNoteProjection(scope)
            Dim search As New WordSearchHelper.ChatTextSearch(projection)
            If forFormatting AndAlso commands.Exists(Function(pc) pc.ConsolidatedSnapshot IsNot Nothing) Then
                Dim issue = BindConsolidatedWordTargets(commands, doc, projection, consolidated, Nothing)
                If issue <> "" Then Throw New System.InvalidOperationException(issue)
            End If
            ' The original projection is authoritative even for a single
            ' anchored insertion, which has no replacement overlap check.
            Dim sameSource As System.Boolean = expectedSource IsNot Nothing AndAlso
                System.String.Equals(expectedSource, NormalizeWordReplacementPlanText(projection.Text), System.StringComparison.Ordinal)
            For Each pc As ParsedCommand In commands
                If pc.RequireOriginalHit AndAlso Not sameSource Then
                    TraceWordPlan($"Source changed before binding #{pc.PlanNumber}.")
                    Continue For
                End If
                If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And &H8000) <> 0 Then
                    _chatBatchCancelled = True
                    Exit For
                End If
                If pc.Command <> "replace" AndAlso pc.Command <> "insertafter" AndAlso pc.Command <> "insertbefore" Then Continue For
                Dim hits As New System.Collections.Generic.List(Of WordBatchHit)()
                Dim area As Microsoft.Office.Interop.Word.Range = Nothing
                Try
                    Dim merged As Microsoft.Office.Interop.Word.Range = Nothing
                    If consolidated.TryGetValue(pc, merged) Then
                        hits.Add(New WordBatchHit With {.First = merged.Start, .Finish = merged.End, .Original = pc.Argument1, .Live = merged.Duplicate})
                    ElseIf HasNoteSyntax(pc.Argument1) Then
                        Dim native As Microsoft.Office.Interop.Word.Range = ResolveNoteTarget(doc, projection, pc)
                        If native Is Nothing Then Continue For
                        hits.Add(New WordBatchHit With {.First = native.Start, .Finish = native.End, .Original = pc.Argument1, .Live = native})
                    Else
                        ' Leave structural paragraphs on the existing native path.
                        If ThisAddIn.ContainsChatWordStructure(pc.Argument1) OrElse
                           (Not forFormatting AndAlso pc.Argument1.EndsWith(Microsoft.VisualBasic.vbCr, System.StringComparison.Ordinal)) Then Continue For
                        area = scope.Duplicate
                        Dim exact As System.Boolean = projection.Text.IndexOf(pc.Argument1, System.StringComparison.OrdinalIgnoreCase) >= 0
                        Dim ordinal As System.Int32 = 0
                        While area.Start < area.End
                            If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And &H8000) <> 0 Then
                                _chatBatchCancelled = True
                                Exit While
                            End If
                            Dim candidate As Microsoft.Office.Interop.Word.Range = search.FindRange(area, pc.Argument1, literalOnly:=exact)
                            If candidate Is Nothing Then Exit While
                            Try
                                Dim a As System.Int32 = candidate.Start
                                Dim b As System.Int32 = candidate.End
                                If a < area.Start OrElse a >= b OrElse b > area.End Then Throw New System.IO.InvalidDataException()
                                area.SetRange(b, area.End)
                                If IsInsideToc(candidate, doc) OrElse Not RangeMatchesFormatSpec(candidate, pc.MatchFormatSpec) OrElse
                                   Not MatchesInsertionScope(candidate, pc) Then Continue While
                                ordinal += 1
                                If ordinal > 5000 Then Throw New System.IO.InvalidDataException("Original hit limit exceeded.")
                                If Not IsMatchOrdinalSelected(ordinal, pc.MatchSpec, System.Int32.MaxValue) Then Continue While
                                Dim literal As System.String = ThisAddIn.GetChatVisibleText(candidate)
                                If candidate.Fields.Count > 0 OrElse HasNativeNote(candidate) OrElse ThisAddIn.ContainsChatWordStructure(literal) Then Throw New System.IO.InvalidDataException()
                                Dim pinned As New WordBatchHit With {.First = a, .Finish = b, .Original = literal, .Occurrence = ordinal, .Live = candidate}
                                hits.Add(pinned)
                                candidate = Nothing
                                If pc.Command <> "replace" Then PinInsertionInterior(pinned)
                                If HasReachedSelectedMatchLimit(hits.Count, pc.MatchSpec, System.Int32.MaxValue) Then Exit While
                            Finally
                                ReleaseWordRange(candidate)
                            End Try
                        End While
                        ' A preceding change must never manufacture an additional
                        ' occurrence for a selector that originally had no target.
                        If pc.MatchSpec IsNot Nothing AndAlso ordinal > 0 AndAlso hits.Count = 0 Then
                            state.Targets.Add(pc, hits)
                            Continue For
                        End If
                    End If
                    If hits.Count > 0 Then state.Targets.Add(pc, hits)
                Catch ex As System.Exception
                    For Each hit As WordBatchHit In hits
                        ReleaseWordRange(hit.Interior)
                        ReleaseWordRange(hit.Live)
                    Next
                    TraceWordPlan($"Cannot pin #{pc.PlanNumber} ({ex.GetType().Name}).")
                Finally
                    ReleaseWordRange(area)
                End Try
            Next
            TraceWordPlan($"Bound original targets for {state.Targets.Count}/{commands.Count} commands.")
        Catch ex As System.Exception
            TraceWordPlan("Batch target capture unavailable - " & ex.GetType().Name)
        Finally
            ReleaseWordRange(scope)
        End Try
    End Sub

    Private Shared Sub PinInsertionInterior(hit As WordBatchHit)
        Dim length As System.Int32 = hit.Original.Length
        If length < 3 OrElse hit.Finish - hit.First <> length OrElse System.Char.IsSurrogatePair(hit.Original, 0) OrElse
           System.Char.IsSurrogatePair(hit.Original, length - 2) Then Return
        Dim inner As Microsoft.Office.Interop.Word.Range = Nothing
        Try
            inner = hit.Live.Duplicate
            inner.SetRange(hit.First + 1, hit.Finish - 1)
            If inner.Start <> hit.First + 1 OrElse inner.End <> hit.Finish - 1 OrElse
               Not System.String.Equals(ThisAddIn.GetChatVisibleText(inner), hit.Original.Substring(1, length - 2), System.StringComparison.Ordinal) Then Return
            hit.Interior = inner
            inner = Nothing
        Catch ex As System.Exception
            TraceWordPlan($"Cannot pin insertion interior [{hit.First}..{hit.Finish}) hresult={ex.HResult:X8}. Retaining the original full range.")
        Finally
            ReleaseWordRange(inner)
        End Try
    End Sub

    Private Function NarrowInsertionAnchor(hit As WordBatchHit, doc As Microsoft.Office.Interop.Word.Document,
        current As ThisAddIn.ChatNoteProjection) As System.Boolean
        ' Never search the document again or silently choose a different occurrence.
        ' Accept only a unique unchanged subrange containing the same native interior.
        Dim core As Microsoft.Office.Interop.Word.Range = hit.Interior
        Dim outer As Microsoft.Office.Interop.Word.Range = hit.Live
        If core Is Nothing OrElse outer.End - outer.Start <= hit.Finish - hit.First OrElse
           Not IsSameChatWordDocument(core.Document, doc) OrElse Not core.InStory(outer) OrElse
           current.References.Count > 0 OrElse current.Starts.Count <> current.Text.Length OrElse
           current.Finishes.Count <> current.Text.Length Then Return False
        Dim offset As System.Int32 = current.Text.IndexOf(hit.Original, System.StringComparison.Ordinal)
        If offset < 0 OrElse offset <> current.Text.LastIndexOf(hit.Original, System.StringComparison.Ordinal) Then Return False
        Dim first As System.Int32 = current.Starts(offset)
        Dim finish As System.Int32 = current.Finishes(offset + hit.Original.Length - 1)
        If first < outer.Start OrElse finish > outer.End OrElse finish - first <> hit.Finish - hit.First OrElse
           core.Start <> first + 1 OrElse core.End <> finish - 1 Then Return False
        For i As System.Int32 = 0 To hit.Original.Length - 1
            If current.Starts(offset + i) <> first + i OrElse current.Finishes(offset + i) <> first + i + 1 Then Return False
        Next
        outer.SetRange(first, finish)
        If outer.Start <> first OrElse outer.End <> finish OrElse HasNativeNote(outer) OrElse
           Not System.String.Equals(ThisAddIn.GetChatVisibleText(outer), hit.Original, System.StringComparison.Ordinal) Then Return False
        TraceWordPlan($"Verified shifted insertion anchor [{hit.First}..{hit.Finish}) at [{first}..{finish}).")
        Return True
    End Function

    Private Function CheckBatchHit(state As WordBatchState, hit As WordBatchHit, pc As ParsedCommand,
        doc As Microsoft.Office.Interop.Word.Document, lower As System.Int32, upper As System.Int32) As System.String
        Dim r As Microsoft.Office.Interop.Word.Range = hit.Live
        If Not IsSameChatWordDocument(doc.Application.ActiveDocument, doc) OrElse Not IsSameChatWordDocument(r.Document, doc) OrElse
           r.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory Then Return WordOtherStory
        If r.Start < lower OrElse r.End > upper Then Return WordOutsideHit
        If r.Start >= r.End Then Return "The original text range collapsed before Word could use it."
        For Each prior As WordBatchHit In state.Uncertain
            If (hit.First < prior.Finish AndAlso prior.First < hit.Finish) OrElse
               (r.Start < prior.Live.End AndAlso prior.Live.Start < r.End) Then Return WordLinkedHit
        Next
        If ThisAddIn.TouchesReferenceField(r) OrElse (pc.Command = "replace" AndAlso ThisAddIn.ChatBookmarkAtRisk(r)) Then
            Return "The target contains a protected field or bookmark. Use an anchor outside it."
        End If
        If ThisAddIn.HasChatInlineObject(r) Then Return WordObjectHit
        If IsInsideToc(r, doc) Then Return WordTocHit
        Dim current As ThisAddIn.ChatNoteProjection = ThisAddIn.ReadChatNoteProjection(r)
        If Not System.String.Equals(current.Text, hit.Original, System.StringComparison.Ordinal) Then
            TraceWordPlan($"Anchor #{pc.PlanNumber} original=[{hit.First}..{hit.Finish}) live=[{r.Start}..{r.End}) visible={hit.Original.Length}/{current.Text.Length}.")
            If pc.Command = "replace" OrElse state.Restricted OrElse _lastActionSerial = state.InitialSerial Then Return WordChangedHit
            Dim offset As System.Int32 = current.Text.IndexOf(hit.Original, System.StringComparison.Ordinal)
            If offset < 0 Then Return WordChangedHit
            If offset <> current.Text.LastIndexOf(hit.Original, System.StringComparison.Ordinal) Then Return "The original range now contains more than one matching anchor."
            If Not NarrowInsertionAnchor(hit, doc, current) Then Return "The range expanded and Word could not verify the original insertion anchor inside it."
        End If
        If Not RangeMatchesFormatSpec(r, pc.MatchFormatSpec) OrElse Not MatchesInsertionScope(r, pc) Then Return WordFormatHit
        Return System.String.Empty
    End Function

    Private Function RunBoundEdits(state As WordBatchState, pc As ParsedCommand, doc As Microsoft.Office.Interop.Word.Document,
        onlySelection As System.Boolean, first As System.Int32, finish As System.Int32, report As WordPlanReport) As System.Boolean
        Dim hits As System.Collections.Generic.List(Of WordBatchHit) = state.Targets(pc)
        If hits.Count = 0 Then
            report.Skip(pc, "The requested occurrence did not exist in the original text.")
            Return False
        End If
        Dim initialEnd As System.Int32 = doc.Content.End
        Dim allDone As System.Boolean = True
        ' The live ranges move with prior edits. Descending writes also keep all
        ' earlier occurrences stable if the replacement contains its own anchor.
        For i As System.Int32 = hits.Count - 1 To 0 Step -1
            Dim hit As WordBatchHit = hits(i)
            Dim issue As System.String = System.String.Empty
            _lastReplaceMayHavePartialChanges = False
            _lastChatControlIssue = System.String.Empty
            _chatInsertWriteAttempted = False
            _insertionIssue = System.String.Empty
            Try
                If (GetAsyncKeyState(System.Windows.Forms.Keys.Escape) And &H8000) <> 0 Then _chatBatchCancelled = True
                Dim lower As System.Int32 = If(onlySelection, first, doc.Content.Start)
                Dim upper As System.Int32 = If(onlySelection, finish + (doc.Content.End - initialEnd), doc.Content.End)
                If _chatBatchCancelled Then
                    issue = "You stopped the batch before Word could start this action."
                Else
                    issue = CheckBatchHit(state, hit, pc, doc, lower, upper)
                End If
                If issue.Length = 0 Then
                    If pc.Command = "replace" Then
                        Dim desired As System.String = If(pc.ConsolidatedSnapshot IsNot Nothing OrElse HasNoteSyntax(pc.Argument1) OrElse chkConvertMarkdown.Checked,
                            NormalizeWordReplacementPlanText(pc.Argument2), ThisAddIn.PrepareChatPlainTarget(hit.Original, pc.Argument2))
                        Dim scope As Microsoft.Office.Interop.Word.Range = Nothing
                        Try
                            ' Keep the existing Markdown renderer inside this exact
                            ' original hit. Never send markup through the plain writer.
                            If chkConvertMarkdown.Checked AndAlso desired.Length > 0 AndAlso Not HasNoteSyntax(hit.Original) AndAlso
                               pc.ConsolidatedSnapshot Is Nothing AndAlso Not IsPlainChatReplacement(desired) Then
                                scope = hit.Live.Duplicate
                                If Not ExecuteReplaceCommand(hit.Original, desired, True, MarkerChar, Nothing, Nothing, scope, inlineFormats:=pc.InlineFormats) Then issue = WordFailedHit
                            Else
                                If onlySelection Then scope = doc.Range((lower), (upper))
                                If Not ExecuteReplaceCommand(hit.Original, desired, onlySelection, MarkerChar, Nothing, Nothing, scope, hit.Live, pc.InlineFormats) Then issue = WordFailedHit
                            End If
                        Finally
                            ReleaseWordRange(scope)
                        End Try
                    Else
                        Dim tracked As System.Boolean = doc.TrackRevisions
                        Try
                            doc.TrackRevisions = True
                            Using ThisAddIn.BeginMarkupAuthorScope(doc.Application)
                                Dim afterBoundary As System.Int32
                                WriteChatAnchoredInsertion(doc, If(pc.Command = "insertbefore", hit.Live.Start, hit.Live.End),
                                    pc.Argument2, pc.JoinBefore, pc.JoinAfter, lower, upper, afterBoundary, pc, hit.Live)
                            End Using
                        Finally
                            doc.TrackRevisions = tracked
                        End Try
                    End If
                End If
            Catch ex As System.Exception
                If TypeOf ex Is System.OperationCanceledException Then _chatBatchCancelled = True
                issue = If(pc.Command = "replace", WordFailedHit, If(_insertionIssue.Length > 0, _insertionIssue, WordInsertionFailed))
                TraceWordPlan($"Bound edit #{pc.PlanNumber} failed ({ex.GetType().Name}, hresult={ex.HResult:X8}). " & ex.Message)
            End Try
            If issue.Length = 0 Then Continue For
            If _lastReplaceMayHavePartialChanges OrElse _chatInsertWriteAttempted Then
                issue = WordUnconfirmedEdit
                state.Restricted = True
                state.Uncertain.Add(hit)
                TraceWordPlan($"Unverified #{pc.PlanNumber} [{hit.First}..{hit.Finish}). Continue only at independent original targets.")
            End If
            If pc.Command = "replace" Then issue = ChatEditReason(issue)
            report.Skip(pc, issue, hit.First, hit.Finish, hit.Occurrence, soughtText:=hit.Original)
            allDone = False
        Next
        Return allDone
    End Function

    Private Function WriteChatAnchoredInsertion(doc As Microsoft.Office.Interop.Word.Document, insertPosition As System.Int32,
        newText As System.String, joinBefore As System.String, joinAfter As System.String, lower As System.Int32, upper As System.Int32,
        ByRef replacementEnd As System.Int32, command As ParsedCommand, anchor As Microsoft.Office.Interop.Word.Range) As System.Int32
        Dim paragraph As InsertionParagraph = ResolveInsertionParagraph(doc, anchor, command, insertPosition, lower, upper)
        Dim docContentEnd As System.Int32 = doc.Content.End
        insertPosition = System.Math.Max(doc.Content.Start, System.Math.Min(insertPosition, docContentEnd - 1))

        Dim replacementStart As System.Int32 = insertPosition
        replacementEnd = insertPosition
        Dim actualText As System.String = PrepareWordInsertionText(
            doc, insertPosition, newText, joinBefore, joinAfter,
            replacementStart, replacementEnd)
        If replacementStart < lower OrElse replacementEnd > upper Then
            _insertionIssue = WordOutsideHit
            Throw New System.InvalidOperationException(_insertionIssue)
        End If
        If paragraph IsNot Nothing AndAlso (replacementStart <> insertPosition OrElse replacementEnd <> insertPosition OrElse
            System.String.IsNullOrWhiteSpace(actualText)) Then
            _insertionIssue = "Word cannot keep the original paragraph intact at this boundary."
            Throw New System.InvalidOperationException(_insertionIssue)
        End If
        ValidateNativeInsertion(doc, command, actualText)
        Dim beforeInsertDocEnd As System.Int32 = doc.Content.End
        Dim insertRange As Microsoft.Office.Interop.Word.Range = Nothing
        Dim selectionFallback As Microsoft.Office.Interop.Word.Selection = Nothing
        Try
            Try
                insertRange = doc.Range((replacementStart), (replacementEnd))
            Catch rangeEx As System.Runtime.InteropServices.COMException
                ' Recover only before a write was attempted. A Word setter
                ' can commit an insertion before returning a COM error.
                SharedLibrary.SharedLibrary.RiCrashLogger.Breadcrumb("WordChat", "Range lookup failed; verifying insertion selection: " & rangeEx.Message)
                selectionFallback = doc.Application.Selection
                selectionFallback.SetRange(replacementStart, replacementEnd)
                insertRange = selectionFallback.Range
            End Try
            If insertRange.Start <> replacementStart OrElse insertRange.End <> replacementEnd OrElse
               Not IsSameChatWordDocument(insertRange.Document, doc) OrElse insertRange.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse
               ThisAddIn.HasChatInlineObject(insertRange) Then Throw New System.InvalidOperationException("Word changed the insertion range at a protected object.")
            If doc.ContentControls.Count > 0 Then
                Dim parent As Microsoft.Office.Interop.Word.ContentControl = insertRange.ParentContentControl
                If parent IsNot Nothing AndAlso parent.LockContents Then
                    _insertionIssue = "The insertion point is inside a content control whose text is locked."
                    Throw New System.InvalidOperationException(_insertionIssue)
                End If
            End If
            If ThisAddIn.TouchesReferenceField(insertRange) OrElse ThisAddIn.ChatBookmarkAtRisk(insertRange) Then
                _insertionIssue = "Word cannot insert inside a protected field or replace a bookmark."
                Throw New System.InvalidOperationException(_insertionIssue)
            End If
            _chatInsertWriteAttempted = True
            If selectionFallback Is Nothing Then
                insertRange.Text = actualText
            Else
                selectionFallback.Text = actualText
            End If
        Finally
            ReleaseWordRange(insertRange)
        End Try

        Dim insertedEnd As System.Int32 = replacementEnd + (doc.Content.End - beforeInsertDocEnd)
        Dim inserted As Microsoft.Office.Interop.Word.Range = Nothing
        Try
            inserted = doc.Range((replacementStart), (insertedEnd))
            If inserted.Start <> replacementStart OrElse inserted.End <> insertedEnd OrElse
               Not System.String.Equals(ThisAddIn.GetChatVisibleText(inserted), NormalizeWordReplacementPlanText(actualText), System.StringComparison.Ordinal) Then
                Throw New System.IO.InvalidDataException("Word could not confirm the inserted text.")
            End If
        Finally
            ReleaseWordRange(inserted)
        End Try
        FinishChatInsertion(doc, replacementStart, insertedEnd, actualText, command, paragraph)
        Return doc.Content.End - beforeInsertDocEnd
    End Function
End Class
