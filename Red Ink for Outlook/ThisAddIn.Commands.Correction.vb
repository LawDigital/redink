' Part of Red Ink for Outlook. Copyright (c) LawDigital Ltd., Switzerland.
' Proofread a captured selection without round-tripping the draft through Markdown or HTML.
Option Explicit On
Option Infer On

Imports System.Linq
Imports Word = Microsoft.Office.Interop.Word
Imports SLib = SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn

    Private Shared ReadOnly CorrectionBreak As New System.Text.RegularExpressions.Regex("\r\n|\r\x07|[\r\n\v]")

    Private NotInheritable Class CorrectionEdit
        Public Offset As System.Int32
        Public Original As System.String
        Public Replacement As System.String
    End Class

    Private Shared Function CorrectionModelText(value As System.String) As System.String
        Return CorrectionBreak.Replace(If(value, ""), vbLf)
    End Function

    Private Shared Function CorrectionElements(value As System.String) As System.String()
        Dim elements As New System.Collections.Generic.List(Of System.String)()
        Dim enumerator = System.Globalization.StringInfo.GetTextElementEnumerator(value)
        While enumerator.MoveNext()
            elements.Add(enumerator.GetTextElement())
        End While
        Return elements.ToArray()
    End Function

    Private Shared Function CorrectionPieceText(pieces As System.String(),
                                                first As System.Int32, count As System.Int32) As System.String
        If count = 0 Then Return ""
        If count = 1 Then Return pieces(first)
        Dim text As New System.Text.StringBuilder()
        For i As System.Int32 = first To first + count - 1
            text.Append(pieces(i))
        Next
        Return text.ToString()
    End Function

    ' One changed source character supplies its own native formatting. Attach a pure insertion
    ' to the adjacent word so inserting a first letter in a coloured word also takes that colour.
    Private Shared Sub PlanCorrectionLine(original As System.String, revised As System.String, offset As System.Int32,
                                          edits As System.Collections.Generic.List(Of CorrectionEdit))
        If System.String.Equals(original, revised, System.StringComparison.Ordinal) Then Return
        If original.Length = 0 Then
            edits.Add(New CorrectionEdit With {.Offset = offset, .Original = "", .Replacement = revised})
            Return
        End If
        Dim diff = New DiffPlex.Differ().CreateCustomDiffs(original, revised, False, False, AddressOf CorrectionElements)
        Dim before = diff.PiecesOld.ToArray()
        Dim after = diff.PiecesNew.ToArray()
        Dim mapped = before.ToArray()
        For Each block In diff.DiffBlocks
            Dim first = block.DeleteStartA
            Dim added = block.InsertCountB
            If block.DeleteCountA = 0 Then
                Dim extra = CorrectionPieceText(after, block.InsertStartB, added)
                If first < mapped.Length AndAlso (first = 0 OrElse System.String.IsNullOrWhiteSpace(before(first - 1))) Then
                    mapped(first) = extra & mapped(first)
                Else
                    mapped(first - 1) &= extra
                End If
            Else
                For i As System.Int32 = 0 To block.DeleteCountA - 1
                    Dim count = If(i = block.DeleteCountA - 1, System.Math.Max(0, added - i), If(i < added, 1, 0))
                    mapped(first + i) = CorrectionPieceText(after, block.InsertStartB + i, count)
                Next
            End If
        Next
        If Not System.String.Equals(System.String.Concat(mapped), revised, System.StringComparison.Ordinal) Then
            Throw New System.InvalidOperationException("The text changes could not be aligned with the original formatting.")
        End If
        For i As System.Int32 = 0 To mapped.Length - 1
            If Not System.String.Equals(before(i), mapped(i), System.StringComparison.Ordinal) Then
                edits.Add(New CorrectionEdit With {.Offset = offset, .Original = before(i), .Replacement = mapped(i)})
            End If
            offset += before(i).Length
        Next
    End Sub

    Private Shared Function PlanMailCorrection(original As System.String, revised As System.String,
                        ByRef expected As System.String) As System.Collections.Generic.List(Of CorrectionEdit)
        Dim lines = CorrectionBreak.Split(original)
        Dim revisions = revised.Split(New System.Char() {ControlChars.Lf})
        If lines.Length <> revisions.Length Then
            Throw New System.InvalidOperationException("The proposed correction changes paragraph, line or table boundaries.")
        End If
        Dim separators = CorrectionBreak.Matches(original)
        Dim edits As New System.Collections.Generic.List(Of CorrectionEdit)()
        Dim rebuilt As New System.Text.StringBuilder()
        Dim offset As System.Int32 = 0
        For i As System.Int32 = 0 To lines.Length - 1
            PlanCorrectionLine(lines(i), revisions(i), offset, edits)
            rebuilt.Append(revisions(i))
            offset += lines(i).Length
            If i < separators.Count Then
                rebuilt.Append(separators(i).Value)
                offset += separators(i).Length
            End If
        Next
        expected = rebuilt.ToString()
        Return edits
    End Function

    ' Word positions can include hidden field codes that are absent from Range.Text.
    ' Map visible offsets against this exact range and verify the text of every planned write.
    Private Shared Function CorrectionPosition(source As Word.Range, raw As System.String, offset As System.Int32) As System.Int32
        If source.End - source.Start = raw.Length Then Return source.Start + offset
        If offset = 0 Then Return source.Start
        If offset = raw.Length Then Return source.End
        Dim probe = source.Duplicate
        Dim low = source.Start
        Dim high = source.End
        While low < high
            Dim mid = low + (high - low) \ 2
            probe.SetRange(source.Start, mid)
            If If(probe.Text, "").Length < offset Then
                low = mid + 1
            Else
                high = mid
            End If
        End While
        probe.SetRange(source.Start, low)
        If Not System.String.Equals(probe.Text, raw.Substring(0, offset), System.StringComparison.Ordinal) Then
            Throw New System.InvalidOperationException("Outlook could not locate a change next to a field or embedded object.")
        End If
        Return low
    End Function

    Private Shared Function IsCorrectionFieldPosition(position As Word.Range) As System.Boolean
        Return CBool(position.Information(Word.WdInformation.wdInFieldCode)) OrElse CBool(position.Information(Word.WdInformation.wdInFieldResult))
    End Function

    Private Shared Function ResolveCorrectionEdits(source As Word.Range, raw As System.String,
                edits As System.Collections.Generic.List(Of CorrectionEdit)) As System.Collections.Generic.List(Of CorrectionEdit)
        Dim resolved As New System.Collections.Generic.List(Of CorrectionEdit)()
        Dim probe = source.Duplicate
        For Each edit In edits
            Dim first = CorrectionPosition(source, raw, edit.Offset)
            Dim last = CorrectionPosition(source, raw, edit.Offset + edit.Original.Length)
            probe.SetRange(first, last)
            If Not System.String.Equals(If(probe.Text, ""), edit.Original, System.StringComparison.Ordinal) OrElse
                    probe.Fields.Count > 0 OrElse probe.InlineShapes.Count > 0 OrElse IsCorrectionFieldPosition(probe) OrElse
                    edit.Original.Any(AddressOf System.Char.IsControl) OrElse edit.Replacement.Any(AddressOf System.Char.IsControl) Then
                Throw New System.InvalidOperationException("A proposed change touches a field, embedded object or layout character.")
            End If
            probe.Collapse(Word.WdCollapseDirection.wdCollapseStart)
            If IsCorrectionFieldPosition(probe) Then Throw New System.InvalidOperationException("A proposed change starts inside a Word field.")
            resolved.Add(New CorrectionEdit With {.Offset = first - source.Start, .Original = edit.Original, .Replacement = edit.Replacement})
            ' The stored width must be a real editable text span, including for Unicode.
            If last - first <> edit.Original.Length Then Throw New System.InvalidOperationException("Outlook reports an ambiguous character boundary.")
        Next
        Return resolved
    End Function

    Private Shared Function CorrectionTokens(value As System.String) As System.String()
        Return System.Text.RegularExpressions.Regex.Matches(value, "\s+|\S+").Cast(Of System.Text.RegularExpressions.Match)().
            Select(Function(m) m.Value).ToArray()
    End Function

    ' Word-level comparison with literal text, including strings that look like markup tags.
    ' Colour only the separately appended review text.
    Private Shared Sub InsertCorrectionDiff(destination As Word.Range, original As System.String, revised As System.String)
        Dim diff = New DiffPlex.Differ().CreateCustomDiffs(original, revised, False, False, AddressOf CorrectionTokens)
        Dim text As New System.Text.StringBuilder()
        Dim spans As New System.Collections.Generic.List(Of System.Tuple(Of System.Int32, System.Int32, System.Boolean))()
        Dim cursor As System.Int32 = 0
        For Each block In diff.DiffBlocks
            While cursor < block.DeleteStartA
                text.Append(diff.PiecesOld(cursor))
                cursor += 1
            End While
            Dim start = text.Length
            For i As System.Int32 = 0 To block.DeleteCountA - 1
                text.Append(diff.PiecesOld(cursor))
                cursor += 1
            Next
            If text.Length > start Then spans.Add(System.Tuple.Create(start, text.Length, False))
            start = text.Length
            For i As System.Int32 = 0 To block.InsertCountB - 1
                text.Append(diff.PiecesNew(block.InsertStartB + i))
            Next
            If text.Length > start Then spans.Add(System.Tuple.Create(start, text.Length, True))
        Next
        While cursor < diff.PiecesOld.Count
            text.Append(diff.PiecesOld(cursor))
            cursor += 1
        End While
        Dim first = destination.Start
        destination.Text = text.ToString().Replace(ControlChars.Lf, ControlChars.Cr)
        For Each span In spans
            Dim run = destination.Document.Range(first + span.Item1, first + span.Item2)
            If span.Item3 Then
                run.Font.Color = Word.WdColor.wdColorBlue
                run.Font.Underline = Word.WdUnderline.wdUnderlineSingle
            Else
                run.Font.Color = Word.WdColor.wdColorRed
                run.Font.StrikeThrough = True
            End If
        Next
    End Sub

    Private Shared Sub CommitMailCorrection(source As Word.Range, original As System.String, revised As System.String,
                        inPlace As System.Boolean, markup As System.Boolean, method As System.Int32,
                        comparisonFile As System.String, undoName As System.String)
        Dim document = source.Document
        If source.StoryType <> Word.WdStoryType.wdMainTextStory Then
            Throw New System.InvalidOperationException("Outlook cannot safely apply this edit outside the main message body.")
        End If
        If Not System.String.Equals(source.Text, original, System.StringComparison.Ordinal) Then
            Throw New System.InvalidOperationException("The selected text changed while the correction was being prepared.")
        End If
        Dim expected As System.String = Nothing
        Dim edits = PlanMailCorrection(original, revised, expected)
        If inPlace AndAlso edits.Count = 0 Then Return
        Dim plain = CorrectionModelText(original)
        Dim wrote As System.Boolean = False
        Dim record As WordUndoScope = Nothing
        Dim originalStoryEnd As System.Int32
        Dim originalStart As System.Int32
        Dim originalEnd As System.Int32
        Try
            Dim resolved = ResolveCorrectionEdits(source, original, edits)
            Dim first = source.Start
            Dim last = source.End
            Dim target = source.Duplicate
            originalStoryEnd = document.Content.End
            originalStart = first
            originalEnd = last
            record = New WordUndoScope(document.Application, undoName, requireOwnRecord:=True)
            Using record
                If Not inPlace Then
                    Dim destination = ResolveSafeInsertAfterRange(source)
                    Dim insertAt = destination.Start
                    destination.Text = vbCr & vbCr
                    wrote = True
                    Dim copyStart = insertAt + 2
                    Dim beforeCopy = document.Content.End
                    target = document.Range(copyStart, copyStart)
                    target.FormattedText = document.Range(first, last).FormattedText
                    first = copyStart
                    last = first + document.Content.End - beforeCopy
                    target.SetRange(first, last)
                    If Not System.String.Equals(target.Text, original, System.StringComparison.Ordinal) Then
                        Throw New System.InvalidOperationException("Outlook could not make an exact formatted copy of the selected text.")
                    End If
                    resolved = ResolveCorrectionEdits(target, original, edits)
                End If

                Dim initialEnd = document.Content.End
                For i As System.Int32 = resolved.Count - 1 To 0 Step -1
                    Dim edit = resolved(i)
                    Dim part = document.Range(first + edit.Offset, first + edit.Offset + edit.Original.Length)
                    If Not System.String.Equals(If(part.Text, ""), edit.Original, System.StringComparison.Ordinal) Then
                        Throw New System.InvalidOperationException("An edit no longer matches the original text.")
                    End If
                    ' Some Word editor builds give a replacement at a run boundary the
                    ' adjacent run's colour. Keep the native token (including theme/automatic)
                    ' and the independent highlight for this source text element only.
                    Dim foreground = part.Font.Color
                    Dim highlight = part.HighlightColorIndex
                    Dim hasSource = edit.Original.Length > 0 AndAlso edit.Replacement.Length > 0
                    If hasSource AndAlso (CInt(foreground) = CInt(Word.WdConstants.wdUndefined) OrElse
                                          CInt(highlight) = CInt(Word.WdConstants.wdUndefined)) Then
                        Throw New System.InvalidOperationException("A character in the proposed correction contains mixed colour formatting.")
                    End If
                    Dim editStart = part.Start
                    Dim previousEnd = document.Content.End
                    part.Text = edit.Replacement
                    wrote = True
                    If hasSource Then
                        Dim written = document.Range(editStart, editStart + edit.Original.Length + (document.Content.End - previousEnd))
                        If written.Font.Color <> foreground Then written.Font.Color = foreground
                        If written.HighlightColorIndex <> highlight Then written.HighlightColorIndex = highlight
                        If written.Font.Color <> foreground OrElse written.HighlightColorIndex <> highlight Then
                            Throw New System.InvalidOperationException("Outlook could not retain the original character colour or highlight.")
                        End If
                    End If
                Next
                last += document.Content.End - initialEnd
                target.SetRange(first, last)
                If Not System.String.Equals(target.Text, expected, System.StringComparison.Ordinal) Then
                    Throw New System.InvalidOperationException("Outlook could not verify the complete correction.")
                End If
                If markup AndAlso method <> 3 Then
                    Dim markupPoint = document.Range(last, last)
                    markupPoint.Text = vbCr & vbCr & "MARKUP:" & vbCr
                    wrote = True
                    markupPoint.Collapse(Word.WdCollapseDirection.wdCollapseEnd)
                    If method = 2 Then
                        InsertCorrectionDiff(markupPoint, plain, revised)
                    Else
                        markupPoint.InsertFile(comparisonFile)
                    End If
                End If
            End Using
        Catch ex As System.Exception
            If wrote Then
                Dim restored As System.Boolean = False
                Try
                    If record IsNot Nothing AndAlso record.EndedOwnedRecord AndAlso
                            Not document.Application.UndoRecord.IsRecordingCustomRecord AndAlso document.Undo(1) Then
                        restored = document.Content.End = originalStoryEnd AndAlso
                            System.String.Equals(document.Range(originalStart, originalEnd).Text, original, System.StringComparison.Ordinal)
                    End If
                Catch undoError As System.Exception
                    System.Diagnostics.Trace.TraceWarning("Outlook correction rollback failed. {0}", undoError.Message)
                End Try
                If Not restored Then Throw New System.InvalidOperationException("Check the draft before continuing. Outlook could not confirm rollback. " & ex.Message, ex)
            End If
            Throw
        End Try
    End Sub

    Private Sub ApplyMailCorrection(inspector As Microsoft.Office.Interop.Outlook.Inspector, source As Word.Range,
                        original As System.String, revised As System.String, inPlace As System.Boolean,
                        markup As System.Boolean, method As System.Int32)
        Dim document = source.Document
        Dim comparisonFile As System.String = Nothing
        Dim failure As System.String = Nothing
        Try
            Dim plain = CorrectionModelText(original)
            If System.String.Equals(plain, revised, System.StringComparison.Ordinal) AndAlso inPlace Then
                SLib.ShowCustomMessageBox("No text changes to apply.", AN)
                Return
            End If
            If markup AndAlso method <> 2 AndAlso method <> 3 Then
                comparisonFile = System.IO.Path.Combine(System.IO.Path.GetTempPath(), System.Guid.NewGuid().ToString("N") & ".rtf")
                CompareAndInsertTextCompareDocs(plain.Replace(vbLf, vbCr), revised.Replace(vbLf, vbCr), comparisonFile)
            End If
            If Globals.ThisAddIn.Application.ActiveInspector() IsNot inspector OrElse inspector.WordEditor IsNot document Then
                Throw New System.InvalidOperationException("The active message changed while the correction was being prepared.")
            End If
            CommitMailCorrection(source, original, revised, inPlace, markup, method, comparisonFile, AN & " – Correct")
        Catch ex As System.Exception
            failure = ex.Message
        Finally
            If comparisonFile IsNot Nothing Then
                Try
                    System.IO.File.Delete(comparisonFile)
                Catch ex As System.Exception When TypeOf ex Is System.IO.IOException OrElse TypeOf ex Is System.UnauthorizedAccessException
                    System.Diagnostics.Trace.TraceWarning("Could not remove the correction comparison. {0}", ex.Message)
                End Try
            End If
        End Try
        If failure IsNot Nothing Then
            System.Diagnostics.Trace.TraceWarning("Outlook correction could not be applied. {0}", failure)
            Dim copy = SLib.ShowCustomWindow(failure, revised, "You can review and copy the proposed correction here.", AN, False)
            If Not System.String.IsNullOrEmpty(copy) Then SLib.PutInClipboard(copy)
        ElseIf markup AndAlso method = 3 Then
            CompareAndInsertText(CorrectionModelText(original), revised, True, "This is the markup of the corrected text:", True)
        End If
    End Sub

End Class
