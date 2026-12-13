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
    Private Const WordUnconfirmedEdit As System.String = "Word could not confirm the exact text and native references after writing. Check this passage for partial changes before retrying. Word did not repeat the edit."
    Private Const WordStaleHit As System.String = "The original target changed or contains protected content. Word left this occurrence untouched."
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
    End Class

    Private NotInheritable Class WordBatchState
        Friend ReadOnly Targets As New System.Collections.Generic.Dictionary(Of ParsedCommand, System.Collections.Generic.List(Of WordBatchHit))()
        Friend ReadOnly Uncertain As New System.Collections.Generic.List(Of WordBatchHit)()
        Friend Restricted As System.Boolean
        Friend LostDependency As System.Boolean

        Friend Sub Release()
            For Each group As System.Collections.Generic.List(Of WordBatchHit) In Targets.Values
                For Each hit As WordBatchHit In group
                    ReleaseWordRange(hit.Live)
                Next
            Next
            Targets.Clear()
        End Sub
    End Class

    Private Sub CaptureBatchTargets(state As WordBatchState, commands As System.Collections.Generic.List(Of ParsedCommand),
        doc As Microsoft.Office.Interop.Word.Document, onlySelection As System.Boolean, first As System.Int32, finish As System.Int32,
        consolidated As System.Collections.Generic.Dictionary(Of ParsedCommand, Microsoft.Office.Interop.Word.Range))
        If commands.Count < 2 OrElse Not commands.Exists(Function(pc) pc.Command = "replace" OrElse
            pc.Command = "insertbefore" OrElse pc.Command = "insertafter") Then Return
        Dim scope As Microsoft.Office.Interop.Word.Range = Nothing
        Try
            scope = If(onlySelection, doc.Range((first), (finish)), doc.Content)
            Dim projection As ThisAddIn.ChatNoteProjection = ThisAddIn.ReadChatNoteProjection(scope)
            Dim search As New WordSearchHelper.ChatTextSearch(projection)
            For Each pc As ParsedCommand In commands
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
                           pc.Argument1.EndsWith(Microsoft.VisualBasic.vbCr, System.StringComparison.Ordinal) Then Continue For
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
                                If IsInsideToc(candidate, doc) OrElse Not RangeMatchesFormatSpec(candidate, pc.MatchFormatSpec) Then Continue While
                                ordinal += 1
                                If ordinal > 5000 Then Throw New System.IO.InvalidDataException("Original hit limit exceeded.")
                                If Not IsMatchOrdinalSelected(ordinal, pc.MatchSpec, System.Int32.MaxValue) Then Continue While
                                Dim literal As System.String = ThisAddIn.GetChatVisibleText(candidate)
                                If candidate.Fields.Count > 0 OrElse HasNativeNote(candidate) OrElse ThisAddIn.ContainsChatWordStructure(literal) Then Throw New System.IO.InvalidDataException()
                                hits.Add(New WordBatchHit With {.First = a, .Finish = b, .Original = literal, .Occurrence = ordinal, .Live = candidate})
                                candidate = Nothing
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

    Private Function CheckBatchHit(state As WordBatchState, hit As WordBatchHit, pc As ParsedCommand,
        doc As Microsoft.Office.Interop.Word.Document, lower As System.Int32, upper As System.Int32) As System.String
        Dim r As Microsoft.Office.Interop.Word.Range = hit.Live
        If Not IsSameChatWordDocument(doc.Application.ActiveDocument, doc) OrElse Not IsSameChatWordDocument(r.Document, doc) OrElse
           r.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory OrElse
           r.Start < lower OrElse r.End > upper OrElse r.Start >= r.End Then Return WordStaleHit
        For Each prior As WordBatchHit In state.Uncertain
            If (hit.First < prior.Finish AndAlso prior.First < hit.Finish) OrElse
               (r.Start < prior.Live.End AndAlso prior.Live.Start < r.End) Then Return WordLinkedHit
        Next
        If r.Fields.Count > 0 OrElse ThisAddIn.HasChatInlineObject(r) OrElse IsInsideToc(r, doc) OrElse
           Not RangeMatchesFormatSpec(r, pc.MatchFormatSpec) OrElse
           Not System.String.Equals(ThisAddIn.ReadChatNoteProjection(r).Text, hit.Original, System.StringComparison.Ordinal) Then Return WordStaleHit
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
            _chatInsertWriteAttempted = False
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
                                If Not ExecuteReplaceCommand(hit.Original, desired, True, MarkerChar, Nothing, Nothing, scope) Then issue = WordFailedHit
                            Else
                                If onlySelection Then scope = doc.Range((lower), (upper))
                                If Not ExecuteReplaceCommand(hit.Original, desired, onlySelection, MarkerChar, Nothing, Nothing, scope, hit.Live) Then issue = WordFailedHit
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
                                    pc.Argument2, pc.JoinBefore, pc.JoinAfter, lower, upper, afterBoundary)
                            End Using
                        Finally
                            doc.TrackRevisions = tracked
                        End Try
                    End If
                End If
            Catch ex As System.Exception
                If TypeOf ex Is System.OperationCanceledException Then _chatBatchCancelled = True
                issue = WordFailedHit
                TraceWordPlan($"Bound edit #{pc.PlanNumber} failed ({ex.GetType().Name}).")
            End Try
            If issue.Length = 0 Then Continue For
            If _lastReplaceMayHavePartialChanges OrElse _chatInsertWriteAttempted Then
                issue = WordUnconfirmedEdit
                state.Restricted = True
                state.Uncertain.Add(hit)
                TraceWordPlan($"Unverified #{pc.PlanNumber} [{hit.First}..{hit.Finish}). Continue only at independent original targets.")
            End If
            report.Skip(pc, issue, hit.First, hit.Finish, hit.Occurrence)
            allDone = False
        Next
        Return allDone
    End Function

    Private Function WriteChatAnchoredInsertion(doc As Microsoft.Office.Interop.Word.Document, insertPosition As System.Int32,
        newText As System.String, joinBefore As System.String, joinAfter As System.String, lower As System.Int32, upper As System.Int32,
        ByRef replacementEnd As System.Int32) As System.Int32
        Dim docContentEnd As System.Int32 = doc.Content.End
        insertPosition = System.Math.Max(doc.Content.Start, System.Math.Min(insertPosition, docContentEnd - 1))

        Dim replacementStart As System.Int32 = insertPosition
        replacementEnd = insertPosition
        Dim actualText As System.String = PrepareWordInsertionText(
            doc, insertPosition, newText, joinBefore, joinAfter,
            replacementStart, replacementEnd)
        If replacementStart < lower OrElse replacementEnd > upper Then Throw New System.InvalidOperationException("Insertion would leave the original scope.")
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
        RememberLastActionRange(replacementStart, insertedEnd)
        If chkConvertMarkdown.Checked AndAlso actualText.Length > 0 Then
            ConvertChatMarkdown(doc, replacementStart, insertedEnd, actualText)
        End If
        Return doc.Content.End - beforeInsertDocEnd
    End Function
End Class
