' Part of "Red Ink for Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

Option Strict On
Option Explicit On
Option Infer On

' Immutable data only. The worker never owns a pane, an editor or a live selection.
' Compare to the opening text, not to the previous keystroke. Undo therefore
' removes an automatic area while an explicitly included selection stays in scope.
Friend NotInheritable Class MailParagraphChanges
    Friend ReadOnly Current As System.String
    Friend ReadOnly Spans As New System.Collections.Generic.List(Of (First As System.Int32, Finish As System.Int32))()
    Friend ReadOnly Failure As System.String

    Private Shared Function Paragraphs(value As System.String) As System.String()
        ' Preserve every position, including both halves of CR/LF and Word's end
        ' of cell. A soft line break is part of the same native paragraph.
        Return value.Split(New System.Char() {Microsoft.VisualBasic.ChrW(13), Microsoft.VisualBasic.ChrW(10),
            Microsoft.VisualBasic.ChrW(7)}, System.StringSplitOptions.None)
    End Function

    Friend Sub New(original As System.String, value As System.String)
        Current = value
        Try
            Dim changes = New DiffPlex.Differ().CreateCustomDiffs(original, value, False, False, AddressOf Paragraphs)
            Dim lines = changes.PiecesNew.ToArray()
            Dim position As System.Int32 = 0
            Dim index As System.Int32 = 0
            For Each change In changes.DiffBlocks
                While index < change.InsertStartB
                    position += lines(index).Length + 1
                    index += 1
                End While
                ' A multi-paragraph paste needs only one native anchor per
                ' contiguous insertion. Never combine separate diff blocks.
                Dim first As System.Int32 = -1
                Dim finish As System.Int32 = -1
                For n As System.Int32 = 1 To change.InsertCountB
                    Dim line = lines(index)
                    If Not System.String.IsNullOrWhiteSpace(line) Then
                        If first < 0 Then first = position
                        finish = position + line.Length
                    End If
                    position += line.Length + 1
                    index += 1
                Next
                If first >= 0 Then Spans.Add((first, finish))
            Next
        Catch ex As System.Exception
            Failure = ex.GetType().Name & " " & ex.HResult.ToString("X8")
        End Try
    End Sub
End Class

Partial Friend NotInheritable Class WordAutoPane
    ' These are review permissions for this one editor, never draft boundaries.
    ' No bookmark, persisted mail property, selection listener or activation.
    Private ReadOnly _addedAreas As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Word.Range)()
    Private ReadOnly _changedAreas As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Word.Range)()
    Private _historyBaseline As System.String
    Private _historySample As System.String
    Private _historyStamp As System.Nullable(Of System.UInt32)
    Private _historyWork As System.Threading.Tasks.Task(Of MailParagraphChanges)
    Private _historyDetected As System.Boolean
    Private _historyAt As System.Int32 = -1
    Private _historyWarning As System.String = ""
    Private _areaMessage As System.String = ""
    Private _areaError As System.Boolean
    Private ReadOnly _addArea As System.Windows.Forms.Button = ActionButton("+ Selection", AddressOf AddReviewSelection)
    Private ReadOnly _clearAreas As System.Windows.Forms.Button = ActionButton("Clear added selections", AddressOf ClearReviewSelections)

    Private Sub ClearHistoryWatch()
        _historyWork = Nothing
        _historyStamp = Nothing
        _historyBaseline = Nothing
        _historyAt = -1
        _historySample = Nothing
        _historyWarning = ""
        _changedAreas.Clear()
    End Sub

    Private Function LowerText(replyEnd As System.Int32) As Microsoft.Office.Interop.Word.Range
        Dim last = Document.Content.End
        If last <= replyEnd Then Return Nothing
        ' A signature on an otherwise new message is not a conversation.
        If _incoming Is Nothing AndAlso _composeKind = ThisAddIn.ComposeKind.NewMail AndAlso _replyLimit Is Nothing Then Return Nothing
        Dim area = Document.Range((replyEnd), (last))
        If area.Document IsNot Document OrElse area.Start <> replyEnd OrElse area.End <> last OrElse
            area.TextRetrievalMode.IncludeFieldCodes Then Throw New System.IO.InvalidDataException()
        Return area
    End Function

    Private Sub HistoryWatchFailed(detail As System.String)
        _changedAreas.Clear()
        _historyWork = Nothing
        _historySample = Nothing
        _historyWarning = "Could not compare the mail history. Select the text and use + Selection."
        ReviewTrace("Mail history comparison unavailable " & detail)
    End Sub

    Private Sub StartHistoryWatch()
        ClearHistoryWatch()
        Try
            Dim area = LowerText(ReviewEnd())
            If area Is Nothing Then Return
            _historyDetected = _incoming IsNot Nothing
            _historyAt = area.Start
            _historyBaseline = If(area.Text, "")
            _historySample = _historyBaseline
        Catch ex As System.Exception
            HistoryWatchFailed(ex.GetType().Name & " " & ex.HResult.ToString("X8"))
        End Try
    End Sub

    Private Function HistoryProbeDue(stamp As System.UInt32) As System.Boolean
        If _historyWork IsNot Nothing AndAlso Not _historyWork.IsCompleted Then Return False
        If _manualScan AndAlso Not _baselineReady Then Return True
        If _historyWork Is Nothing AndAlso _historyStamp.HasValue AndAlso _historyStamp.Value = stamp Then Return False
        Dim idle As System.Int64 = (CLng(System.Environment.TickCount) - CLng(stamp)) And &HFFFFFFFFL
        Return idle >= CLng(_idleSeconds) * 1000L
    End Function

    ' At most one background comparison at a time. Re-read after completion
    ' and map only an exact match against the CURRENT physical Word range.
    Private Function RefreshHistoryAreas(replyEnd As System.Int32, stamp As System.UInt32) As System.Boolean
        If Not HistoryProbeDue(stamp) Then Return _historyWork Is Nothing
        Try
            Dim pending = _historyWork
            Dim area = LowerText(replyEnd)
            If area Is Nothing Then
                ClearHistoryWatch()
                _historyStamp = stamp
                Return True
            End If
            Dim value As System.String = If(area.Text, "")
            If _closing OrElse pending IsNot _historyWork OrElse InputChanged(stamp) Then Return False
            Dim completed As MailParagraphChanges = Nothing
            If pending IsNot Nothing Then
                If Not pending.IsCompleted Then Return False
                completed = pending.GetAwaiter().GetResult()
                _historyWork = Nothing
            End If
            ' Outlook can finish attaching the original after the pane opens.
            ' Its first appearance is a baseline, never a user insertion.
            If _historyBaseline Is Nothing OrElse _historyDetected <> (_incoming IsNot Nothing) Then
                _historyDetected = _incoming IsNot Nothing
                _historyBaseline = value
                _historySample = Nothing
            End If
            If Not System.String.Equals(value, _historySample, System.StringComparison.Ordinal) Then
                If System.String.Equals(value, _historyBaseline, System.StringComparison.Ordinal) Then
                    _changedAreas.Clear()
                Else
                    If completed Is Nothing OrElse Not System.String.Equals(value, completed.Current, System.StringComparison.Ordinal) Then
                        Dim original As System.String = _historyBaseline
                        _historyWork = System.Threading.Tasks.Task.Run(Function() New MailParagraphChanges(original, value))
                        Return False
                    End If
                    If completed.Failure IsNot Nothing Then
                        HistoryWatchFailed(completed.Failure)
                        _historyStamp = stamp
                        Return True
                    End If
                    Dim areas As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Word.Range)()
                    For Each span In completed.Spans
                        If _closing OrElse InputChanged(stamp) Then Return False
                        Dim first = ThisAddIn.MailOffset(area, value, span.First)
                        Dim last = ThisAddIn.MailOffset(area, value, span.Finish)
                        Dim part = Document.Range((first), (last))
                        If part.Document IsNot Document OrElse first < replyEnd OrElse last > area.End OrElse
                            part.Start <> first OrElse part.End <> last OrElse
                            Not System.String.Equals(part.Text, value.Substring(span.First, span.Finish - span.First), System.StringComparison.Ordinal) Then
                            Throw New System.IO.InvalidDataException()
                        End If
                        areas.Add(part)
                    Next
                    If _closing OrElse InputChanged(stamp) OrElse area.Start <> replyEnd OrElse area.End <> Document.Content.End OrElse
                        Not System.String.Equals(value, area.Text, System.StringComparison.Ordinal) Then Return False
                    _changedAreas.Clear()
                    _changedAreas.AddRange(areas)
                End If
                _historySample = value
                ' A replacement of equal length also needs a fresh sweep.
                _restAt = 0
                _sweepAfter = System.DateTime.MinValue
                _probeAfter = System.DateTime.MinValue
            End If
            _historyAt = replyEnd
            _historyStamp = stamp
            _historyWarning = ""
        Catch ex As System.Exception
            HistoryWatchFailed(ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            _historyStamp = stamp
        End Try
        Return True
    End Function

    Private Function ValidReviewArea(area As Microsoft.Office.Interop.Word.Range) As System.Boolean
        Try
            Return area IsNot Nothing AndAlso area.Document Is Document AndAlso
                area.StoryType = Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory AndAlso
                area.Start >= 0 AndAlso area.End > area.Start AndAlso area.End <= Document.Content.End
        Catch ex As System.Runtime.InteropServices.COMException
            ReviewTrace("Review area unavailable " & ex.HResult.ToString("X8"))
            Return False
        End Try
    End Function

    ' Keep the draft distinct even if an extra range starts exactly at its
    ' end. Merge overlapping additions, without bridging a single omitted word.
    Private Function MailReviewWindows(replyEnd As System.Int32) As (First As System.Int32, Finish As System.Int32)()
        If _addedAreas.Count = 0 AndAlso _changedAreas.Count = 0 Then Return Nothing
        Dim additions As New System.Collections.Generic.List(Of (First As System.Int32, Finish As System.Int32))()
        For Each area In _addedAreas.Concat(_changedAreas)
            If Not ValidReviewArea(area) Then Continue For
            Dim first = System.Math.Max(replyEnd, area.Start)
            If first < area.End Then additions.Add((first, area.End))
        Next
        If additions.Count = 0 Then Return Nothing
        Dim windows As New System.Collections.Generic.List(Of (First As System.Int32, Finish As System.Int32))()
        If replyEnd > 0 Then windows.Add((0, replyEnd))
        For Each part In additions.OrderBy(Function(item) item.First)
            Dim index = windows.Count - 1
            If index >= 0 AndAlso windows(index).Finish > replyEnd AndAlso part.First <= windows(index).Finish Then
                windows(index) = (windows(index).First, System.Math.Max(windows(index).Finish, part.Finish))
            Else
                windows.Add(part)
            End If
        Next
        Return windows.ToArray()
    End Function

    Private Sub RefreshReviewWindows(replyEnd As System.Int32)
        Dim removed = _addedAreas.RemoveAll(Function(area) Not ValidReviewArea(area))
        If removed > 0 Then
            _areaError = True
            _areaMessage = "An added selection is no longer available. Select it again if needed."
            UpdateAreaOptions()
        End If
        Dim current = MailReviewWindows(replyEnd)
        If _reviewWindows Is Nothing AndAlso current Is Nothing Then Return
        If _reviewWindows IsNot Nothing AndAlso current IsNot Nothing AndAlso _reviewWindows.SequenceEqual(current) Then Return
        Dim previous = _reviewWindows
        _reviewWindows = current
        _proof.ClearRequest()
        _deep.ClearRequest()
        _pendingReviewPosition = -1
        _editorFirst = -1
        _probeAfter = System.DateTime.MinValue
        _restAt = 0
        _sweepAfter = System.DateTime.MinValue
        _changeRevision += 1
        For Each block As Passage In _blocks.Values.ToArray()
            Dim first As System.Int32 = 0
            Dim last As System.Int32 = If(current Is Nothing, replyEnd, current(current.Length - 1).Finish)
            ' Changing an endpoint also changes how a partial paragraph is
            ' segmented. A surviving substring must not become a second card.
            If Not ReviewWindow(block.Sample.First, first, last) OrElse block.Sample.Finish > last OrElse
                (block.Sample.First >= replyEnd AndAlso (previous Is Nothing OrElse Not previous.Contains((first, last)))) Then
                Forget(block.Sample)
            End If
        Next
        ResetComparisons()
        RequestCardRefresh()
    End Sub

    ' The scan plan is a scheduling aid, never authority to navigate or write.
    ' Recheck live native bounds for every citation, including batch corrections.
    Private Function InsideReview(area As Microsoft.Office.Interop.Word.Range) As System.Boolean
        If area Is Nothing OrElse area.Document IsNot Document OrElse
            area.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory Then Return False
        Dim first = area.Start
        Dim last = area.End
        If first < 0 OrElse last < first Then Return False
        Dim limit = ReviewEnd()
        If last <= limit Then Return True
        If first < limit Then Return False
        ' In the timer's input-guarded read pass use the current plan.
        ' Actions always resolve against the moving native anchors.
        If _inTick AndAlso Not _acting Then
            If _reviewWindows Is Nothing Then Return False
            Dim lower As System.Int32 = 0
            Dim upper As System.Int32 = Document.Content.End
            Return ReviewWindow(first, lower, upper) AndAlso lower >= limit AndAlso last <= upper
        End If
        Dim windows = MailReviewWindows(limit)
        Return windows IsNot Nothing AndAlso windows.Any(Function(part) first >= part.First AndAlso last <= part.Finish)
    End Function

    ' Word may move an endpoint past replacement text when the edit is
    ' exactly at the edge of a live range. Re-pin only after verifying the
    ' edited passage. Use the physical story delta, never a string length.
    Private Function ReviewEditAnchors(first As System.Int32, last As System.Int32) As System.Collections.Generic.List(Of
            (Area As Microsoft.Office.Interop.Word.Range, First As System.Int32, Finish As System.Int32))
        Dim pins As New System.Collections.Generic.List(Of (Area As Microsoft.Office.Interop.Word.Range, First As System.Int32, Finish As System.Int32))()
        For Each area In _addedAreas.Concat(_changedAreas)
            If Not ValidReviewArea(area) Then Continue For
            If area.Start <= first AndAlso area.End >= last Then pins.Add((area, area.Start, area.End))
        Next
        Return pins
    End Function

    Private Const AreaTip As System.String = "Select text below your message and click here to include it in Inky Auto. Repeat for more selections. Manage them in Settings."

    Private Sub UpdateAreaOptions()
        Dim count = _addedAreas.Count
        _addArea.Text = If(count > 0, "+ Selection (" & count.ToString() & ")", "+ Selection")
        _clearAreas.Enabled = count > 0
        _scopeNote.Text = If(Not _areaError AndAlso _isReply AndAlso _answerCheck.Checked AndAlso Not _rest.Checked,
            "Open points paused. Enable 'Check entire reply' below.", _areaMessage)
        _scopeNote.Visible = _scopeNote.Text <> ""
    End Sub

    Private Sub AreaNotice(message As System.String, Optional failed As System.Boolean = True)
        _areaError = failed
        _areaMessage = message
        _status.Text = message
        UpdateAreaOptions()
        If _reviewView IsNot Nothing Then
            If Not failed AndAlso Not _configuring AndAlso _reviewView.Active Then _reviewView.Post(New With {.toast = message})
            _reviewView.RefreshView()
        End If
    End Sub

    ' Explicit review-area and chat commands only. A WebView or
    ' WinForms button can take keyboard focus before the command reaches
    ' Outlook. Bind to the pane's draft, never to Application.Selection.
    Private Function RequestedMailRange(ByRef issue As System.String, Optional allowCaret As System.Boolean = False,
                                        Optional chat As System.Boolean = False) As Microsoft.Office.Interop.Word.Range
        issue = "Return to the original editable draft and try again."
        If _closing OrElse _acting OrElse _inTick OrElse _disconnected OrElse (Not chat AndAlso Not ReviewHostVisible()) Then Return Nothing
        If Document Is Nothing Then
            Dim unavailable As System.Boolean
            Dim pending = Globals.ThisAddIn.PinnedDraftEditor(MailOwner, MailDraft, unavailable)
            If pending Is Nothing OrElse Not BindMailEditor(pending) Then Return Nothing
        End If
        If Not ReplyOwnerMatches(chat) Then Return Nothing
        Dim editor = Document
        If editor Is Nothing Then Return Nothing

        ' Word maintains the predefined \Sel bookmark. It requires neither
        ' activation nor a user bookmark. Some Outlook editors expose only
        ' the window selection, so try that same document independently.
        Dim sawCaret As System.Boolean = False
        Dim active As Microsoft.Office.Interop.Word.Window = Nothing
        For source As System.Int32 = 0 To 2
            Try
                Dim area As Microsoft.Office.Interop.Word.Range
                If source = 0 Then
                    Dim name As System.Object = "\Sel"
                    Dim marker = editor.Bookmarks.Item(name)
                    If marker Is Nothing Then Continue For
                    area = marker.Range.Duplicate
                Else
                    ' The embedded editor may temporarily have no ActiveWindow.
                    ' Never use another window after a confirmed empty selection.
                    If source = 1 Then active = editor.ActiveWindow
                    Dim candidate = If(source = 1, active, _window)
                    If candidate Is Nothing OrElse (source = 2 AndAlso (candidate Is active OrElse sawCaret)) OrElse
                        candidate.Document IsNot editor Then Continue For
                    Dim selected = candidate.Selection
                    If selected Is Nothing OrElse selected.Document IsNot editor Then Continue For
                    area = selected.Range.Duplicate
                End If
                If area Is Nothing OrElse area.Document IsNot editor Then Continue For
                If area.StoryType <> Microsoft.Office.Interop.Word.WdStoryType.wdMainTextStory Then
                    issue = "Select text in the body of this mail."
                    Return Nothing
                End If
                If area.Start < 0 OrElse area.End < area.Start OrElse area.End > editor.Content.End Then Continue For
                If area.Start = area.End AndAlso Not allowCaret Then
                    sawCaret = True
                    Continue For
                End If
                If _closing OrElse _acting OrElse Document IsNot editor OrElse Not ReplyOwnerMatches(chat) Then Return Nothing
                issue = ""
                Return area
            Catch ex As System.Runtime.InteropServices.COMException
                ReviewTrace("Mail selection source " & source.ToString() & " unavailable " & ex.HResult.ToString("X8"))
            End Try
        Next
        issue = If(sawCaret, "Outlook reports an insertion point. Select text in the mail body and try again.",
            "Inky could not read the selection in this Outlook editor. Return to the draft and try again.")
        Return Nothing
    End Function

    Private Sub AddReviewSelection(sender As System.Object, e As System.EventArgs)
        If _acting OrElse _closing OrElse _inTick OrElse _disconnected Then Return
        Try
            Dim issue As System.String = ""
            Dim area = RequestedMailRange(issue)
            If area Is Nothing Then
                AreaNotice(issue)
                Return
            End If
            Dim limit = ReviewEnd()
            If Not ValidReviewArea(area) OrElse area.TextRetrievalMode.IncludeFieldCodes Then
                AreaNotice("Select readable text in this draft.")
                Return
            End If
            If area.End <= limit Then
                If Not _rest.Checked Then _rest.Checked = True
                AreaNotice("Your message is already in the review area.", False)
                Return
            End If
            If area.Start < limit Then area.SetRange(limit, area.End)
            If System.String.IsNullOrWhiteSpace(If(area.Text, "").Replace(Microsoft.VisualBasic.ChrW(7), " "c)) Then
                AreaNotice("Select the text to include below your message.")
                Return
            End If
            If _closing OrElse _acting OrElse Not ReplyOwnerMatches(chat:=False) OrElse Not ValidReviewArea(area) Then
                AreaNotice("The draft or selected range changed. Select the text again.")
                Return
            End If
            Dim included = _addedAreas.Any(Function(item) ValidReviewArea(item) AndAlso item.Start <= area.Start AndAlso item.End >= area.End)
            If Not included Then
                _addedAreas.RemoveAll(Function(item) ValidReviewArea(item) AndAlso item.Start >= area.Start AndAlso item.End <= area.End)
                _addedAreas.Add(area)
            End If
            If Not _rest.Checked Then _rest.Checked = True
            RefreshReviewWindows(limit)
            RenderAfterBoundary()
            AreaNotice(If(included, "This selection is already included.", "Selection added to the review."), False)
        Catch ex As System.Exception
            AreaNotice("Cannot include this selection. Select the text in this draft again.")
            ReviewTrace("Mail review selection unavailable " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
        End Try
    End Sub

    Private Sub ClearReviewSelections(sender As System.Object, e As System.EventArgs)
        If _acting OrElse _closing OrElse Not _configuring OrElse Not IsTarget() Then Return
        _addedAreas.Clear()
        StopReading()
        ResetReview()
        _reviewWindows = Nothing
        _lastReplyEnd = -1
        RenderAfterBoundary()
        AreaNotice("Added selections cleared. Edited paragraphs are still checked.", False)
    End Sub
End Class
