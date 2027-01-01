' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ReplaceRule.vb
' Purpose: The one decision about "Ersetzen": when the button is offered and when the answer is written.
' Architecture: pure functions, no window, no keys, no clipboard. The Mac has the same rule (enum ReplaceRule in AskInky.swift).
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' 2.1.30 (W1040 check round 8). THE RULE:
'  1. "Ersetzen" knows two targets and nothing else.
'     Text: the PROGRAM ITSELF tells that text is marked, and where (neighbours, position, length).
'     Cell: a cell of a table calculation has the focus and has an identity.
'     A marked text that only the copy command knows has no target: the program then says "nothing marked" and always names
'     the same place, whatever the person marked. No marked text = no target.
'  2. Offered: the target is known and the source is not read-only.
'  3. Written: a second reading right before gives the same window, field, target and text. A cell takes one line and only
'     when exactly one cell was marked (rows can be hidden and a selection can have several parts, which nobody tells).
'  4. In every other case nothing is written, the answer is on the clipboard and the person is told why.
'     Nothing beside the marked text (only spaces or line breaks): the reading looks the same for every place in an editor
'     that keeps a hidden copy for the clipboard. So it is written only when it is proven that the source program was not in front
'     again since the first reading and nobody used a key or a mouse button while Ask Inky read or writes (SourceWatch.vb).
'     2.1.43: the same proof when the position is not known or when the field does not show the marked text itself.
' SelectionService does the two readings and, directly before the paste command, asks once more for the element and, after an input, for the mark.
' "Replaced" is said only when a third reading after the paste shows the new text there (Holds).
Friend Module ReplaceRule
    ' 2.1.34: nothing beside the marked text.
    Friend Function StandsAlone(before As String, after As String) As Boolean
        Return String.IsNullOrWhiteSpace(before) AndAlso String.IsNullOrWhiteSpace(after)
    End Function

    ' Why a reading has no target, "" = it has one. A word for the log, never a text of the person.
    Friend Function Missing(reading As SelectionResult) As String
        If reading Is Nothing Then Return "no-source"
        If reading.SourceWindow = System.IntPtr.Zero Then Return "no-window"
        If reading.Field.Length = 0 Then Return "no-field"
        If reading.Text.Length = 0 Then Return "no-text"
        If reading.InCell Then Return If(reading.ElementId.Length = 0, "cell-without-identity", If(reading.Method = "clipboard", "", "cell-not-copied"))
        If reading.NothingSelected Then Return "nothing-marked"
        If reading.Place.Length = 0 Then Return "no-place"
        ' No identity: only a control with a window of its own is known (all fields of a web page share one).
        If reading.ElementId.Length = 0 AndAlso DictationTyper.ControlUnknown(reading.Field) Then Return "no-identity"
        Return ""
    End Function

    ' Why the button is not offered, "" = it is.
    Friend Function NotOffered(source As SelectionResult) As String
        Dim why As String = Missing(source)
        Return If(why.Length = 0 AndAlso source.Editable.HasValue AndAlso Not source.Editable.Value, "read-only", why)
    End Function

    ' The sentence for the person. 2.1.35: none when the question was asked without marked text, because nobody expects "Ersetzen" then.
    ' placeLost = the marked text came back after an update, its place did not.
    Friend Function MissingTextKey(source As SelectionResult, Optional placeLost As Boolean = False) As String
        If source Is Nothing Then Return If(placeLost, "desktop.replacePlaceLost", "")
        If source.Text.Length = 0 Then
            Return If(source.NothingSelected OrElse source.Reason.Length = 0 OrElse source.Reason = SelectionService.ReasonNone, "", "desktop.replaceNoText")
        End If
        Select Case NotOffered(source)
            Case "" : Return ""
            Case "read-only" : Return "desktop.replaceReadOnly"
            Case Else : Return "desktop.replaceNoPlace"
        End Select
    End Function

    ' The target of a reading, "" = unknown.
    Friend Function Target(reading As SelectionResult) As String
        If Missing(reading).Length > 0 Then Return ""
        Return If(reading.InCell, "cell:" & reading.ElementId, "text:" & reading.ElementId & ":" & reading.Place)
    End Function

    Friend Function Offered(source As SelectionResult) As Boolean
        Return NotOffered(source).Length = 0
    End Function

    ' 2.1.43: the middle part of the place (UiaCom.PlaceText) is a number. "" = not told in time, "far" = beyond what is counted: then identical
    ' neighbours look like the same place.
    Friend Function KnowsPosition(place As String) As Boolean
        Dim parts As String() = place.Split("/"c), position As Integer
        Return parts.Length = 3 AndAlso Integer.TryParse(parts(1), position)
    End Function

    ' The place alone does not tell whether it is still the same one (SelectionResult.Alone).
    Friend Function NeedsProof(original As SelectionResult, now As SelectionResult) As Boolean
        Return Not original.InCell AndAlso (original.Alone OrElse now.Alone)
    End Function

    ' The mark of the check, read again right before the paste. When Ask Inky took the line breaks at the end out of the selection, it starts at the
    ' same known position and is shorter by just these.
    Friend Function SameMark(checked As SelectionResult, again As SelectionResult) As Boolean
        If again.ElementId <> checked.ElementId OrElse again.InCell <> checked.InCell Then Return False
        If checked.InCell Then Return again.ToldText = checked.ToldText
        If again.Place.Length = 0 OrElse Lines(again.ToldText).TrimEnd(ChrW(10)) <> Lines(checked.ToldText).TrimEnd(ChrW(10)) Then Return False
        If again.Place = checked.Place Then Return True
        Dim a As String() = checked.Place.Split("/"c), b As String() = again.Place.Split("/"c)
        Dim before As Integer, now As Integer
        If Not LeavesBreaks(checked) OrElse a.Length <> 3 OrElse b.Length <> 3 OrElse a(1).Length = 0 OrElse a(1) <> b(1) Then Return False
        If Not Integer.TryParse(a(2), before) OrElse Not Integer.TryParse(b(2), now) Then Return False
        Return before - now = checked.LastBreaks OrElse before - now = 2 * checked.LastBreaks      ' a break is one or two characters
    End Function

    ' Replaced = may be written now.
    Friend Function Decide(original As SelectionResult, now As SelectionResult, answer As String) As PasteOutcome
        If now Is Nothing OrElse Not Offered(original) Then Return PasteOutcome.Unproven
        If original.SourceWindow <> now.SourceWindow OrElse original.Field <> now.Field OrElse Not SameText(original.Text, now.Text) Then Return PasteOutcome.Changed
        Dim place As String = Target(now)
        If place.Length = 0 Then Return PasteOutcome.Unproven
        If place <> Target(original) Then Return PasteOutcome.Changed
        If NeedsProof(original, now) AndAlso now.Visited Then Return PasteOutcome.Visited
        If original.InCell AndAlso Not (IsOneCell(original.Text) AndAlso IsOneLine(answer)) Then Return PasteOutcome.Cells
        Return PasteOutcome.Replaced
    End Function

    ' What is pasted after Decide said "Replaced". A cell takes the bare line. LeavesBreaks: the breaks stay in the document, so
    ' the answer has none. Otherwise breaks at the end of the marked text that are missing in the answer are added.
    Friend Function TextFor(now As SelectionResult, answer As String) As String
        If now.InCell OrElse LeavesBreaks(now) Then Return answer.TrimEnd(ChrW(13), ChrW(10))
        Dim missing As Integer = BreaksAtEnd(now.Text) - BreaksAtEnd(answer)
        Return If(missing > 0, answer & String.Concat(System.Linq.Enumerable.Repeat(vbCrLf, missing)), answer)
    End Function

    ' The program tells that the marked text ends with line breaks (Word: paragraph marks), whether or not the copied text has
    ' them. They are taken out of the selection before the paste, otherwise the next paragraph moves up: Word drops the
    ' closing line break of a pasted text. The end of the document has no next paragraph.
    Friend Function LeavesBreaks(now As SelectionResult) As Boolean
        Return Not now.InCell AndAlso Not now.AtEnd AndAlso now.LastBreaks > 0
    End Function

    Friend Function BreaksAtEnd(value As String) As Integer
        Dim all As String = Lines(value)
        Return all.Length - all.TrimEnd(ChrW(10)).Length
    End Function

    ' Text as a table calculation copies it: tab between cells, line break after each row, a cell with own line breaks in
    ' quotation marks (a doubled mark inside).
    Friend Function IsOneCell(copied As String) As Boolean
        Dim cells As String = Lines(copied)
        If cells.EndsWith(ChrW(10)) Then cells = cells.Substring(0, cells.Length - 1)      ' the end of the only row
        Dim quoted As Boolean = False
        Dim inMarks As Boolean = cells.StartsWith(""""c)
        For Each c As Char In cells
            If c = """"c AndAlso inMarks Then quoted = Not quoted
            If Not quoted AndAlso (c = ChrW(9) OrElse c = ChrW(10)) Then Return False
        Next
        Return True
    End Function

    ' After the paste command: another window of the same program came to the front.
    Friend Function IsQuestion(target As System.IntPtr, front As System.IntPtr, processOf As System.Func(Of System.IntPtr, UInteger)) As Boolean
        If front = System.IntPtr.Zero OrElse front = target Then Return False
        Dim program As UInteger = processOf(target)
        Return program <> 0UI AndAlso processOf(front) = program
    End Function

    ' seen = the text directly before the cursor (after a paste the cursor is behind the new text), or the content of the cell.
    ' A long answer is compared by its end. Spaces and line breaks at the end do not count.
    Friend Function Holds(seen As String, pasted As String, cell As Boolean) As Boolean
        Dim there As String = Lines(seen).TrimEnd(), wanted As String = Lines(pasted).TrimEnd()
        If wanted.Length = 0 Then Return False
        If cell Then Return String.Equals(there, wanted, System.StringComparison.Ordinal)
        If wanted.Length > 1000 Then wanted = wanted.Substring(wanted.Length - 1000)
        Return there.EndsWith(wanted, System.StringComparison.Ordinal)
    End Function

    ' The same cell after the paste: the new text, or another content than right before the paste. A cell keeps a value in its own
    ' form (45% as 0.45, a date, a formula), so the text can differ. before = "" is not known and proves nothing.
    Friend Function CellTook(before As String, after As String, pasted As String) As Boolean
        If Holds(after, pasted, True) Then Return True
        Return before.Length > 0 AndAlso after.Length > 0 AndAlso Not String.Equals(before, after, System.StringComparison.Ordinal)
    End Function

    Friend Function IsOneLine(answer As String) As Boolean
        Return Lines(answer).TrimEnd(ChrW(10)).IndexOfAny({ChrW(9), ChrW(10)}) < 0
    End Function

    Private Function SameText(a As String, b As String) As Boolean
        Return String.Equals(Lines(a), Lines(b), System.StringComparison.Ordinal)
    End Function

    Private Function Lines(value As String) As String
        Return value.Replace(vbCrLf, vbLf).Replace(vbCr, vbLf)
    End Function
End Module
