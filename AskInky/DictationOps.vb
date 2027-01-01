' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: DictationOps.vb
' Purpose: 2.1.22 W978 (BUG-16490, user instruction 24.12. ~00:40, contract docs\bugs\BUG-16490-dictation-spoken-
'          format\receiver-ops.md "ops-v1"): AI dictation steps - text plus a CLOSED list of operations (line break,
'          paragraph, delete/undo/case of what this receiver typed, cursor moves, selection).
' Architecture: pure planning (testable, no keystroke): steps from the poll answer -> DictationPlan (backspaces, fixed
'          key chords, text) + the bookkeeping of what this receiver typed. DictationReceiver sends the plans.
' Notes: The Helper decides what a spoken request means; this file never interprets words. Key codes never come from
'          the Helper: op names map to fixed chords here (DictationKeys.ChordKeys). No text in any log line.
' =============================================================================

' One step of a final AI segment: {"t":"text","v":"…"} or {"t":"op","op":"<name>","n":<count>}.
Friend NotInheritable Class DictationStep
    Public Kind As String = ""          ' text | op
    Public Text As String = ""
    Public Op As String = ""
    Public N As Integer = 1
End Class

' What this receiver typed in the CURRENT dictation into the CURRENT field (contract section 4). Destructive operations
' only ever act on this text; anything else in the field is never deleted or selected.
Friend NotInheritable Class DictationLedger
    Friend NotInheritable Class Piece
        Public Text As String = ""
        Public Seg As Integer
    End Class

    Public ReadOnly Pieces As New System.Collections.Generic.List(Of Piece)()
    Public Session As String = ""
    Public FieldKey As String = ""          ' full focus key right after our last keystroke ("" = none yet)
    Public Moved As Boolean                 ' the cursor is not at the end of our text (cursor op or selection)
    Public OffsetFromEnd As Integer         ' code points between the cursor and the end of our text; -1 = unknown
    Public TypedWhileMoved As Boolean       ' text was inserted while Moved (the end bookkeeping no longer matches)

    Public Function Text() As String
        Dim sb As New System.Text.StringBuilder()
        For Each p As Piece In Pieces
            sb.Append(p.Text)
        Next
        Return sb.ToString()
    End Function

    Public Sub Clear()
        Pieces.Clear()
        Moved = False
        OffsetFromEnd = 0
        TypedWhileMoved = False
    End Sub

    Public Function Clone() As DictationLedger
        Dim c As New DictationLedger With {.Session = Session, .FieldKey = FieldKey, .Moved = Moved,
                                            .OffsetFromEnd = OffsetFromEnd, .TypedWhileMoved = TypedWhileMoved}
        For Each p As Piece In Pieces
            c.Pieces.Add(New Piece With {.Text = p.Text, .Seg = p.Seg})
        Next
        Return c
    End Function

    ' Removes the last k UTF-16 units (never splits a surrogate pair: callers pass whole code points).
    Public Sub TrimEnd(k As Integer)
        While k > 0 AndAlso Pieces.Count > 0
            Dim last As Piece = Pieces(Pieces.Count - 1)
            If last.Text.Length <= k Then
                k -= last.Text.Length
                Pieces.RemoveAt(Pieces.Count - 1)
            Else
                last.Text = last.Text.Substring(0, last.Text.Length - k)
                k = 0
            End If
        End While
    End Sub

    Public Sub AddPiece(value As String, seg As Integer)
        If String.IsNullOrEmpty(value) Then Return
        Pieces.Add(New Piece With {.Text = value, .Seg = seg})
    End Sub

    ' Case changes rewrite the end of the last insertion (no new insertion for undo).
    Public Sub AppendToLast(value As String, seg As Integer)
        If String.IsNullOrEmpty(value) Then Return
        If Pieces.Count = 0 Then
            AddPiece(value, seg)
        Else
            Pieces(Pieces.Count - 1).Text &= value
        End If
    End Sub
End Class

Friend Module DictationOps
    Public Const MaxSteps As Integer = 40               ' contract section 5.6 (the Helper sends at most this)
    Public Const MaxOps As Integer = 20
    Public Const MaxCursorMoves As Integer = 2000       ' cursorDictationStart/End and selections by character count
    Public Const ChordEnter As String = "enter"         ' plain Enter (only with "Enter sends")
    Public Const ChordSoftBreak As String = "softBreak" ' line break without sending: Shift+Enter (Mac Shift+Return)
    Public Const ChordWordLeft As String = "wordLeft"
    Public Const ChordWordRight As String = "wordRight"
    Public Const ChordLineStart As String = "lineStart"
    Public Const ChordLineEnd As String = "lineEnd"
    Public Const ChordLeft As String = "left"
    Public Const ChordRight As String = "right"
    Public Const ChordSelectLeft As String = "selectLeft"
    ' W978 round 2 (S2-1, decision main): line break in a spreadsheet cell = Alt+Enter (Mac Control+Option+Return).
    Public Const ChordCellBreak As String = "cellBreak"
    ' Kind of line break the focused field takes safely (DictationKeys.LineBreakKind / Mac lineBreakKind):
    Public Const LineSoft As String = "soft"     ' multi-line text (Word, Outlook body, Notepad, rich edit, document)
    Public Const LineCell As String = "cell"     ' spreadsheet cell (Excel)
    Public Const LineSpace As String = "space"   ' terminal, single-line field, address bar, Run box, unknown: a space

    ' op name -> highest n (0 = the op takes no count). Closed vocabulary v1 (contract section 4).
    Friend ReadOnly OpMaxN As New System.Collections.Generic.Dictionary(Of String, Integer)(System.StringComparer.Ordinal) From {
        {"newLine", 20}, {"paragraph", 5}, {"deleteLastWord", 20}, {"deleteLastSentence", 5}, {"deleteLastSegment", 5},
        {"undoLast", 5}, {"capitalizeLastWord", 0}, {"lowercaseLastWord", 0}, {"uppercaseLastWord", 0},
        {"cursorWordLeft", 20}, {"cursorWordRight", 20}, {"cursorLineStart", 0}, {"cursorLineEnd", 0},
        {"cursorDictationStart", 0}, {"cursorDictationEnd", 0}, {"selectLastWord", 0}, {"selectLastSentence", 0}}

    ' Destructive = acts on text already typed (contract: only in the same field, cursor at the end, no input since).
    Friend ReadOnly Destructive As New System.Collections.Generic.HashSet(Of String)(System.StringComparer.Ordinal) From {
        "deleteLastWord", "deleteLastSentence", "deleteLastSegment", "undoLast", "capitalizeLastWord", "lowercaseLastWord",
        "uppercaseLastWord", "selectLastWord", "selectLastSentence"}

    ' Reads the "steps" array of one segment. Unknown op, a count out of range or a bad entry: that single step is left
    ' out (logged by name only). A text step with a line break becomes text / newLine / text (a line break never travels
    ' as a character). Text is NFC-normalised (S3-1). skipped = number of steps left out.
    ' 2.1.28 (P44-P031, contract W1052 section 4): the limits hold for the whole segment and are checked before the first
    ' step: MaxSteps steps after splitting, MaxOps ops including the newLine ops made from line breaks inside text, and
    ' MaxCodePoints code points (NFC, without line breaks) over all text steps. beyond = True: carry out no step at all.
    Friend Function ParseSteps(steps As System.Text.Json.JsonElement, ByRef skipped As Integer, ByRef beyond As Boolean) As System.Collections.Generic.List(Of DictationStep)
        Dim list As New System.Collections.Generic.List(Of DictationStep)()
        skipped = 0
        beyond = False
        If steps.ValueKind <> System.Text.Json.JsonValueKind.Array Then Return list
        Dim ops As Integer = 0, chars As Integer = 0
        If steps.GetArrayLength() > MaxSteps Then
            beyond = True
            ClientLog.Write("dictation.steps.limit")
            Return list
        End If
        For Each item As System.Text.Json.JsonElement In steps.EnumerateArray()
            If item.ValueKind <> System.Text.Json.JsonValueKind.Object Then
                skipped += 1
                Continue For
            End If
            Dim kind As String = HelperClient.TextValue(item, "t")
            If kind = "text" Then
                Dim v As String = HelperClient.TextValue(item, "v")
                Dim clean As String = DictationTyper.Sanitize(v, True)
                Try
                    clean = clean.Normalize(System.Text.NormalizationForm.FormC)
                Catch ex As System.ArgumentException
                    skipped += 1                                 ' not normalisable (should not happen after Sanitize)
                    Continue For
                End Try
                Dim parts As String() = clean.Split(vbLf(0))
                For i As Integer = 0 To parts.Length - 1
                    If i > 0 Then
                        ops += 1
                        list.Add(New DictationStep With {.Kind = "op", .Op = "newLine", .N = 1})
                    End If
                    If parts(i).Length > 0 Then
                        chars += DictationTyper.CodePoints(parts(i))
                        list.Add(New DictationStep With {.Kind = "text", .Text = parts(i)})
                    End If
                Next
            ElseIf kind = "op" Then
                Dim name As String = HelperClient.TextValue(item, "op")
                Dim maxN As Integer
                ops += 1
                If Not OpMaxN.TryGetValue(name, maxN) Then
                    skipped += 1
                    ClientLog.Write("dictation.op.unknown")
                    Continue For
                End If
                Dim n As Integer = 1
                Dim nValue As System.Text.Json.JsonElement
                If item.TryGetProperty("n", nValue) Then
                    If nValue.ValueKind <> System.Text.Json.JsonValueKind.Number OrElse Not nValue.TryGetInt32(n) Then n = -1
                End If
                If n < 1 OrElse n > System.Math.Max(1, maxN) Then
                    skipped += 1
                    ClientLog.Write("dictation.op." & name & ".badCount")
                    Continue For
                End If
                list.Add(New DictationStep With {.Kind = "op", .Op = name, .N = n})
            Else
                skipped += 1
            End If
        Next
        beyond = list.Count > MaxSteps OrElse ops > MaxOps OrElse chars > DictationTyper.MaxCodePoints
        If beyond Then
            ClientLog.Write("dictation.steps.limit")
            list.Clear()
        End If
        Return list
    End Function

    ' 2.1.28 (P44-P040): what is left of a plan of which only the first part went out (backspaces, then chords, then text).
    Friend Function RestOf(p As DictationPlan, result As DictationSendResult) As DictationPlan
        Dim backs As Integer = System.Math.Min(result.BackspacesDone, p.Backspaces)
        Dim rest As New DictationPlan With {.Session = p.Session, .Seg = p.Seg, .Enter = p.Enter, .NextFocus = p.NextFocus,
                                            .Backspaces = p.Backspaces - backs, .Text = p.Text.Substring(System.Math.Min(result.UnitsDone, p.Text.Length))}
        Dim chordsDone As Integer = System.Math.Min(result.BackspacesDone - backs, p.Chords.Count)
        rest.Chords.AddRange(p.Chords.GetRange(chordsDone, p.Chords.Count - chordsDone))
        Return rest
    End Function

    ' The same rest after the person typed or clicked in that field: nothing may be deleted and no cursor moved any more.
    ' Text and line breaks go on. A case change that had already taken characters back types exactly those again.
    ' Nothing = this step cannot be finished.
    Friend Function RestAfterInput(rest As DictationPlan, takenBack As Integer, s As DictationStep) As DictationPlan
        Dim breaks As Boolean = s.Op = "newLine" OrElse s.Op = "paragraph"
        If rest.Chords.Count > 0 AndAlso Not breaks Then Return Nothing
        Dim plan As New DictationPlan With {.Session = rest.Session, .Seg = rest.Seg, .Enter = rest.Enter, .Text = rest.Text}
        plan.Chords.AddRange(rest.Chords)
        If rest.Backspaces > 0 Then plan.Text = rest.Text.Substring(DictationTyper.DropCodePoints(rest.Text, takenBack).Length)
        Return If(plan.IsEmpty, Nothing, plan)
    End Function

    Private Function IsSentenceEnd(ch As Char) As Boolean
        Return ".!?…".IndexOf(ch) >= 0
    End Function

    Private Function IsSpace(ch As Char) As Boolean
        Return ch = " "c OrElse ch = ChrW(&HA0)
    End Function

    ' Units of the last n words at the end of t: trailing white space (also line breaks typed after it) and the word with
    ' its punctuation. W978 round 2 (S4-1, contract): the space in front of the last deleted word stays, so the next text
    ' never sticks to the word before it.
    Friend Function LastWordsLength(t As String, n As Integer) As Integer
        Dim i As Integer = t.Length
        For k As Integer = 1 To n
            While i > 0 AndAlso System.Char.IsWhiteSpace(t(i - 1))
                i -= 1
            End While
            If i = 0 Then Exit For
            While i > 0 AndAlso Not System.Char.IsWhiteSpace(t(i - 1))
                i -= 1
            End While
            If k < n Then
                While i > 0 AndAlso IsSpace(t(i - 1))
                    i -= 1
                End While
            End If
        Next
        Return t.Length - i
    End Function

    ' Units of the last n sentences at the end of t: trailing white space, then back to the previous sentence end
    ' (. ! ? … followed by white space) or line break. The space in front of the last deleted sentence stays (S4-1).
    Friend Function LastSentencesLength(t As String, n As Integer) As Integer
        Dim i As Integer = t.Length
        For k As Integer = 1 To n
            While i > 0 AndAlso System.Char.IsWhiteSpace(t(i - 1))
                i -= 1
            End While
            If i = 0 Then Exit For
            ' skip the end punctuation of this sentence, then go back to the previous sentence end or line break
            While i > 0 AndAlso IsSentenceEnd(t(i - 1))
                i -= 1
            End While
            While i > 0
                Dim c As Char = t(i - 1)
                If c = vbLf(0) Then Exit While
                If System.Char.IsWhiteSpace(c) AndAlso i >= 2 AndAlso IsSentenceEnd(t(i - 2)) Then Exit While
                i -= 1
            End While
            If k < n Then
                While i > 0 AndAlso IsSpace(t(i - 1))
                    i -= 1
                End While
            End If
        Next
        Return t.Length - i
    End Function

    ' The last word (letters/digits, inner ' and -) and what follows it (punctuation, spaces). (start, wordLength).
    Friend Function LastWord(t As String, ByRef start As Integer, ByRef wordLength As Integer) As Boolean
        Dim e As Integer = t.Length
        While e > 0 AndAlso Not System.Char.IsLetterOrDigit(t(e - 1))
            If t(e - 1) = vbLf(0) Then Return False          ' the last word is on an earlier line: not touched
            e -= 1
        End While
        If e = 0 Then Return False
        Dim s As Integer = e
        While s > 0 AndAlso (System.Char.IsLetterOrDigit(t(s - 1)) OrElse System.Char.IsSurrogate(t(s - 1)) OrElse
                             ((t(s - 1) = "'"c OrElse t(s - 1) = "-"c OrElse t(s - 1) = ChrW(&H2019)) AndAlso s >= 2 AndAlso System.Char.IsLetterOrDigit(t(s - 2))))
            s -= 1
        End While
        start = s
        wordLength = e - s
        Return wordLength > 0
    End Function

    Friend Function CaseOf(op As String, word As String) As String
        Select Case op
            Case "lowercaseLastWord" : Return word.ToLowerInvariant()
            Case "uppercaseLastWord" : Return word.ToUpperInvariant()
            Case Else
                If word.Length = 0 Then Return word
                Dim firstLen As Integer = If(System.Char.IsHighSurrogate(word(0)) AndAlso word.Length > 1, 2, 1)
                Return word.Substring(0, firstLen).ToUpperInvariant() & word.Substring(firstLen)
        End Select
    End Function

    Private Function Repeat(chord As String, n As Integer) As System.Collections.Generic.List(Of String)
        Dim list As New System.Collections.Generic.List(Of String)()
        For i As Integer = 1 To n
            list.Add(chord)
        Next
        Return list
    End Function

    ' Separator for a text step: a space when the text before it (ours, in this field) ends with a non-space and the
    ' text does not start with white space or punctuation. previousNeedsSpace = typer state when our ledger is empty.
    Friend Function SeparatorFor(ledger As DictationLedger, text As String, previousNeedsSpace As Boolean) As String
        If ledger.Moved Then Return ""
        Dim t As String = ledger.Text()
        If t.Length > 0 Then Return DictationTyper.SeparatorFor(Not System.Char.IsWhiteSpace(t(t.Length - 1)), text)
        Return DictationTyper.SeparatorFor(previousNeedsSpace, text)
    End Function

    ' W978 round 2 (S3-1): a range whose length on screen may differ from its code points (emoji clusters, joiners,
    ' variation selectors, combining marks, non-BMP characters) or that AutoCorrect may shorten or change ((c), ->,
    ' --, ..., :), 1/2). Backspaces, Left and Shift+Left over it could reach foreign text: skipped. Straight quotes and
    ' apostrophes are NOT in the list: smart-quote AutoCorrect replaces one character by one, so the counts stay exact.
    Private ReadOnly AutoCorrectProne As String() = {"(c)", "(r)", "(tm)", "(e)", "->", "<-", "=>", "<=", "--", "...", ":)", ":(", ";)", ":-)", ":-(", "1/2", "1/4", "3/4"}

    Friend Function IsUnsure(range As String) As Boolean
        If String.IsNullOrEmpty(range) Then Return False
        For Each ch As Char In range
            Dim code As Integer = System.Convert.ToInt32(ch)
            If System.Char.IsSurrogate(ch) OrElse code = &H200D OrElse code = &H200C OrElse (code >= &HFE00 AndAlso code <= &HFE0F) OrElse code = &H20E3 Then Return True
            Dim cat As System.Globalization.UnicodeCategory = System.Char.GetUnicodeCategory(ch)
            If cat = System.Globalization.UnicodeCategory.NonSpacingMark OrElse cat = System.Globalization.UnicodeCategory.EnclosingMark OrElse
               cat = System.Globalization.UnicodeCategory.SpacingCombiningMark Then Return True
        Next
        Dim low As String = range.ToLowerInvariant()
        For Each seq As String In AutoCorrectProne
            If low.Contains(seq) Then Return True
        Next
        Return False
    End Function

    ' Plans one step. Returns "" and fills plan + after (the bookkeeping once the keys went out), or the reason why the
    ' step is skipped (nothing is sent): notOurs (field/input changed), moved, nothing, tooLong, unsure, unknown.
    ' focusNow = the full focus key now; plan.NextFocus must already be set to it. lineBreak = ChordEnter when the
    ' person enabled "Enter sends", else the field's kind (LineSoft / LineCell / LineSpace). baseReset = True when the
    ' ledger did not match the field any more and planning started from an empty one.
    ' W978 round 2 (S1-1): at the start of EVERY step, a ledger whose focus key differs from the field now (other field,
    ' or the person typed or clicked since our last keystroke) is replaced by an empty one first. Text and line breaks
    ' then start a new bookkeeping; nothing typed before can be deleted, undone, changed or selected any more.
    Friend Function PlanStep(s As DictationStep, seg As Integer, ledger As DictationLedger, focusNow As String, lineBreak As String,
                             previousNeedsSpace As Boolean, plan As DictationPlan, ByRef after As DictationLedger,
                             Optional ByRef baseReset As Boolean = False, Optional goesOn As Boolean = False) As String
        ' goesOn (2.1.28): the segment waited and continues in the same field; its next text keeps its separator space.
        Dim base As DictationLedger = ledger
        baseReset = False
        If ledger.FieldKey.Length > 0 AndAlso focusNow <> ledger.FieldKey Then
            base = New DictationLedger With {.Session = ledger.Session}
            baseReset = True
        End If
        after = base.Clone()
        Dim t As String = base.Text()
        If s.Kind = "text" Then
            Dim sep As String = If(baseReset, If(goesOn, SeparatorFor(ledger, s.Text, previousNeedsSpace), ""), SeparatorFor(base, s.Text, previousNeedsSpace))
            plan.Text = sep & s.Text
            If base.Moved Then
                after.TypedWhileMoved = True                 ' inserted inside: the end bookkeeping stays as it was
            Else
                after.AddPiece(plan.Text, seg)
            End If
            Return If(plan.Text.Length = 0, "nothing", "")
        End If
        Dim n As Integer = s.N
        If Destructive.Contains(s.Op) Then
            ' Only on what we typed, in the same field, with no input of the person since our last keystroke.
            If base.FieldKey.Length = 0 OrElse focusNow <> base.FieldKey Then Return "notOurs"
            If base.Moved OrElse base.TypedWhileMoved Then Return "moved"
            If t.Length = 0 Then Return "nothing"
        End If
        Select Case s.Op
            Case "newLine", "paragraph"
                Dim breaks As Integer = If(s.Op = "paragraph", 2 * n, n)
                Dim inserted As String
                Select Case lineBreak
                    Case ChordEnter
                        plan.Chords.AddRange(Repeat(ChordEnter, breaks))
                        inserted = New String(vbLf(0), breaks)
                    Case LineSoft
                        plan.Chords.AddRange(Repeat(ChordSoftBreak, breaks))
                        inserted = New String(vbLf(0), breaks)
                    Case LineCell
                        plan.Chords.AddRange(Repeat(ChordCellBreak, breaks))
                        inserted = New String(vbLf(0), breaks)
                    Case Else
                        ' W978 round 2 (S2-1): where a line break could send or execute: ONE space, as before ops-v1
                        ' (none at the start or after white space).
                        Dim before As String = If(baseReset AndAlso goesOn AndAlso Not ledger.Moved, ledger.Text(), t)
                        Dim needs As Boolean = If(before.Length > 0, Not System.Char.IsWhiteSpace(before(before.Length - 1)), previousNeedsSpace AndAlso (goesOn OrElse Not baseReset))
                        If base.Moved OrElse Not needs Then Return "nothing"
                        plan.Text = " "
                        inserted = " "
                End Select
                If base.Moved Then
                    after.TypedWhileMoved = True
                Else
                    after.AddPiece(inserted, seg)
                End If
            Case "deleteLastWord", "deleteLastSentence", "deleteLastSegment", "undoLast"
                Dim units As Integer
                Select Case s.Op
                    Case "deleteLastWord" : units = LastWordsLength(t, n)
                    Case "deleteLastSentence" : units = LastSentencesLength(t, n)
                    Case "deleteLastSegment"
                        ' Contract note (round 2): "the last n segments" = the last n segment numbers that still have
                        ' text of ours in this field, counted from the end; the current segment's own earlier text counts
                        ' as the first of them.
                        Dim segs As New System.Collections.Generic.List(Of Integer)()
                        Dim k As Integer = base.Pieces.Count - 1
                        While k >= 0
                            Dim pg As Integer = base.Pieces(k).Seg
                            If Not segs.Contains(pg) Then
                                If segs.Count = n Then Exit While
                                segs.Add(pg)
                            End If
                            units += base.Pieces(k).Text.Length
                            k -= 1
                        End While
                    Case Else
                        For k As Integer = base.Pieces.Count - 1 To System.Math.Max(0, base.Pieces.Count - n) Step -1
                            units += base.Pieces(k).Text.Length
                        Next
                End Select
                If units <= 0 Then Return "nothing"
                Dim removed As String = t.Substring(t.Length - units)
                If IsUnsure(removed) Then Return "unsure"
                plan.Backspaces = DictationTyper.CodePoints(removed)
                If plan.Backspaces > DictationTyper.MaxBackspaces Then Return "tooLong"
                after.TrimEnd(units)
            Case "capitalizeLastWord", "lowercaseLastWord", "uppercaseLastWord"
                Dim start, length As Integer
                If Not LastWord(t, start, length) Then Return "nothing"
                Dim word As String = t.Substring(start, length)
                Dim tail As String = t.Substring(start + length)
                If IsUnsure(word & tail) Then Return "unsure"
                Dim changed As String = CaseOf(s.Op, word)
                If changed = word Then Return "nothing"
                plan.Backspaces = DictationTyper.CodePoints(word & tail)
                If plan.Backspaces > DictationTyper.MaxBackspaces Then Return "tooLong"
                plan.Text = changed & tail
                after.TrimEnd(word.Length + tail.Length)
                after.AppendToLast(changed & tail, seg)
            Case "cursorWordLeft", "cursorWordRight"
                plan.Chords.AddRange(Repeat(If(s.Op = "cursorWordLeft", ChordWordLeft, ChordWordRight), n))
                after.Moved = True
                after.OffsetFromEnd = -1
            Case "cursorLineStart", "cursorLineEnd"
                plan.Chords.Add(If(s.Op = "cursorLineStart", ChordLineStart, ChordLineEnd))
                after.Moved = True
                after.OffsetFromEnd = -1
            Case "cursorDictationStart"
                If base.FieldKey.Length = 0 OrElse focusNow <> base.FieldKey Then Return "notOurs"
                If base.Moved Then Return "moved"
                If IsUnsure(t) Then Return "unsure"
                Dim cp As Integer = DictationTyper.CodePoints(t)
                If cp = 0 Then Return "nothing"
                If cp > MaxCursorMoves Then Return "tooLong"
                plan.Chords.AddRange(Repeat(ChordLeft, cp))
                after.Moved = True
                after.OffsetFromEnd = cp
            Case "cursorDictationEnd"
                If Not base.Moved Then Return "nothing"
                If base.OffsetFromEnd < 0 OrElse base.FieldKey.Length = 0 OrElse focusNow <> base.FieldKey Then Return "notOurs"
                If base.OffsetFromEnd > 0 Then plan.Chords.AddRange(Repeat(ChordRight, base.OffsetFromEnd))
                If base.TypedWhileMoved Then
                    after.Clear()                            ' text went in elsewhere: new, empty bookkeeping at the end
                Else
                    after.Moved = False
                    after.OffsetFromEnd = 0
                End If
            Case "selectLastWord", "selectLastSentence"
                Dim units As Integer
                If s.Op = "selectLastWord" Then
                    Dim start, length As Integer
                    If Not LastWord(t, start, length) Then Return "nothing"
                    units = t.Length - start
                Else
                    units = LastSentencesLength(t, 1)
                    ' the selection starts at the sentence, not at the spaces in front of it
                    While units > 0 AndAlso IsSpace(t(t.Length - units))
                        units -= 1
                    End While
                End If
                Dim range As String = t.Substring(t.Length - units)
                If IsUnsure(range) Then Return "unsure"
                Dim cp As Integer = DictationTyper.CodePoints(range)
                If cp = 0 Then Return "nothing"
                If cp > MaxCursorMoves Then Return "tooLong"
                plan.Chords.AddRange(Repeat(ChordSelectLeft, cp))
                after.Moved = True                           ' the next text replaces the selection
                after.OffsetFromEnd = -1
            Case Else
                Return "unknown"
        End Select
        Return If(plan.IsEmpty, "nothing", "")
    End Function
    ' End of a segment (contract section 4): a cursor that is still away from the end of our text -> the bookkeeping
    ' starts again, empty, where the cursor is (nothing typed before can be deleted or selected afterwards).
    Friend Sub EndSegment(ledger As DictationLedger)
        If ledger.Moved OrElse ledger.TypedWhileMoved Then ledger.Clear()
    End Sub
End Module
