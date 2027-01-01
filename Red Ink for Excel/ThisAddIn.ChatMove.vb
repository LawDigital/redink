' Part of "Red Ink" (Red Ink for Excel)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.ChatMove.vb
' Purpose: Move worksheet blocks and preserve merged areas, edge formats and undo.
' Architecture: Validate the target and retain inverse actions before publishing highlights.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    ' Keep addresses, never a Range proxy that can follow the cut. One native
    ' cut lets Excel update dependants, including references from other sheets.
    Private NotInheritable Class ChatMove
        Friend ReadOnly Source, Anchor As System.String
        Private _destination As System.String
        Private _before, _after As System.Collections.Generic.HashSet(Of System.String)
        Private ReadOnly _undoEdge As New System.Collections.Generic.Stack(Of System.Action)()

        Friend Sub New(address As System.String, target As System.String)
            Source = address
            Anchor = target
        End Sub

        Private Shared Sub CheckArea(area As Microsoft.Office.Interop.Excel.Range)
            For Each table As Microsoft.Office.Interop.Excel.ListObject In area.Worksheet.ListObjects
                If area.Application.Intersect(area, table.Range) IsNot Nothing Then
                    Throw New System.InvalidOperationException("Moving part of an Excel table would change its structure.")
                End If
            Next
        End Sub

        ' Store addresses instead of Range proxies. Excel can retarget proxies
        ' during Cut. Membership is rechecked before a user Undo.
        Private Shared Function Merges(area As Microsoft.Office.Interop.Excel.Range) As System.Collections.Generic.HashSet(Of System.String)
            Dim groups As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
            For Each group In ChatLayout.MergedAreas(area, True)
                groups.Add(group.Address(False, False))
            Next
            Return groups
        End Function

        Private Shared Function Translate(region As Microsoft.Office.Interop.Excel.Range, original As Microsoft.Office.Interop.Excel.Range,
                                          target As Microsoft.Office.Interop.Excel.Range) As Microsoft.Office.Interop.Excel.Range
            Dim row = target.Row + (region.Row - original.Row)
            Dim column = target.Column + (region.Column - original.Column)
            Dim first = DirectCast(region.Worksheet.Cells.Item(row, column), Microsoft.Office.Interop.Excel.Range)
            Return first.Resize(region.Rows.Count, region.Columns.Count)
        End Function

        ' Return the cell supplying the post-move geometry. Nothing means the
        ' address becomes free. Within the overlap the destination takes priority.
        Friend Function Project(cell As Microsoft.Office.Interop.Excel.Range) As Microsoft.Office.Interop.Excel.Range
            Dim sheet = cell.Worksheet
            Dim target = sheet.Range(_destination)
            Dim original = sheet.Range(Source)
            If sheet.Application.Intersect(cell, target) IsNot Nothing Then Return Translate(cell, target, original)
            If sheet.Application.Intersect(cell, original) IsNot Nothing Then Return Nothing
            Return cell
        End Function

        Private Shared Sub Separate(sheet As Microsoft.Office.Interop.Excel.Worksheet, groups As System.Collections.Generic.HashSet(Of System.String))
            For Each address In groups
                Dim area = sheet.Range(address)
                Dim first = DirectCast(area.Cells.Item(1, 1), Microsoft.Office.Interop.Excel.Range)
                If CBool(first.MergeCells) AndAlso first.MergeArea.Address(False, False) = address Then area.UnMerge()
            Next
        End Sub

        Private Shared Sub JoinGroups(sheet As Microsoft.Office.Interop.Excel.Worksheet, groups As System.Collections.Generic.HashSet(Of System.String))
            For Each address In groups
                Dim area = sheet.Range(address)
                If ChatLayout.CheckMerge(area) Then area.Merge()
                Dim first = DirectCast(area.Cells.Item(1, 1), Microsoft.Office.Interop.Excel.Range)
                If Not CBool(first.MergeCells) OrElse first.MergeArea.Address(False, False) <> address Then
                    Throw New System.InvalidOperationException("Excel could not confirm the merge at " & address & ".")
                End If
            Next
        End Sub

        Friend Sub Check(sheet As Microsoft.Office.Interop.Excel.Worksheet, others As System.Collections.Generic.List(Of ChatMove))
            If sheet.ProtectContents Then Throw New System.InvalidOperationException("The worksheet is protected.")
            Dim original = sheet.Range(Source)
            Dim first = sheet.Range(Anchor)
            Dim nr = original.Rows.Count
            Dim nc = original.Columns.Count
            If first.Row + nr - 1 > sheet.Rows.Count OrElse first.Column + nc - 1 > sheet.Columns.Count OrElse
                (first.Row = original.Row AndAlso first.Column = original.Column) Then Throw New System.InvalidOperationException("Invalid move destination " & Anchor & ".")
            Dim target = first.Resize(nr, nc)
            _destination = target.Address(False, False)
            _before = Merges(original)
            _after = New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
            For Each address In _before
                _after.Add(Translate(sheet.Range(address), original, target).Address(False, False))
            Next
            For Each area As Microsoft.Office.Interop.Excel.Range In {original, target}
                CheckArea(area)
                For Each other As ChatMove In others
                    If sheet.Application.Intersect(area, sheet.Range(other.Source)) IsNot Nothing OrElse
                       sheet.Application.Intersect(area, sheet.Range(other._destination)) IsNot Nothing Then
                        Throw New System.InvalidOperationException("Use disjoint moves or a single larger block.")
                    End If
                Next
            Next
            For Each edge As Microsoft.Office.Interop.Excel.Range In Difference(target, original)
                RequireFree(edge)
            Next
        End Sub

        ' Rectangle subtraction. Only the incoming edge needs an empty-target
        ' check. The overlapping portion belongs to the original range.
        Private Shared Iterator Function Difference(area As Microsoft.Office.Interop.Excel.Range, exclude As Microsoft.Office.Interop.Excel.Range) As System.Collections.Generic.IEnumerable(Of Microsoft.Office.Interop.Excel.Range)
            Dim common = area.Application.Intersect(area, exclude)
            If common Is Nothing Then
                Yield area
                Return
            End If
            Dim dr = common.Row - area.Row
            Dim dc = common.Column - area.Column
            Dim nr = common.Rows.Count
            Dim nc = common.Columns.Count
            Dim rows = area.Rows.Count
            Dim cols = area.Columns.Count
            If dr > 0 Then Yield area.Resize(dr, cols)
            If rows > dr + nr Then Yield DirectCast(area.Cells.Item(dr + nr + 1, 1), Microsoft.Office.Interop.Excel.Range).Resize(rows - dr - nr, cols)
            If dc > 0 Then Yield DirectCast(area.Cells.Item(dr + 1, 1), Microsoft.Office.Interop.Excel.Range).Resize(nr, dc)
            If cols > dc + nc Then Yield DirectCast(area.Cells.Item(dr + 1, dc + nc + 1), Microsoft.Office.Interop.Excel.Range).Resize(nr, cols - dc - nc)
        End Function

        Private Shared Sub RequireFree(edge As Microsoft.Office.Interop.Excel.Range)
            Dim merged As System.Object = edge.MergeCells
            If merged Is Nothing OrElse System.Convert.IsDBNull(merged) OrElse CBool(merged) Then
                Throw New System.InvalidOperationException("Another merged area occupies the move destination at " & edge.Address & ".")
            End If
            If edge.Application.WorksheetFunction.CountA(edge) <> 0 OrElse edge.Hyperlinks.Count > 0 Then
                Throw New System.InvalidOperationException("Moving would overwrite " & edge.Address & ". Clear space first.")
            End If
            For Each cell As Microsoft.Office.Interop.Excel.Range In edge.Cells
                Dim threaded As System.Object = Nothing
                Try
                    threaded = Microsoft.VisualBasic.Interaction.CallByName(cell, "CommentThreaded", Microsoft.VisualBasic.CallType.Get)
                Catch ex As System.Exception When TypeOf ex Is System.MissingMemberException OrElse ex.HResult = &H80020003 OrElse ex.HResult = &H80020006
                    ' Excel versions without threaded comments.
                End Try
                Dim hasRule As System.Boolean
                Try
                    Dim rule = cell.Validation.Type
                    hasRule = True
                Catch ex As System.Runtime.InteropServices.COMException When ex.ErrorCode = &H800A03EC
                    hasRule = False
                End Try
                If threaded IsNot Nothing OrElse cell.Comment IsNot Nothing OrElse hasRule Then
                    Throw New System.InvalidOperationException("Moving would overwrite a comment or validation at " & cell.Address & ".")
                End If
            Next
        End Sub

        ' Restore the original formatting of previously empty destination cells
        ' after cutting the block back. Never keep Excel's clipboard in cut mode.
        Private Sub SaveEdge(cell As Microsoft.Office.Interop.Excel.Range)
            Dim sheet = cell.Worksheet
            Dim address = cell.Address
            Dim savedStyle As System.Object = cell.Style
            Dim number = cell.NumberFormat, h = cell.HorizontalAlignment, v = cell.VerticalAlignment
            Dim wrap = cell.WrapText, shrink = cell.ShrinkToFit, orientation = cell.Orientation, indent = cell.IndentLevel
            Dim locked = cell.Locked, hidden = cell.FormulaHidden
            Dim face = cell.Font
            Dim name = face.Name, size = face.Size, bold = face.Bold, italic = face.Italic, line = face.Underline, strike = face.Strikethrough
            Dim fontIndex = face.ColorIndex, fontRGB = face.Color, fontTint = face.TintAndShade
            Dim fontTheme = ChatLayout.ReadTheme(Function() face.ThemeColor, fontIndex)
            Dim fill = cell.Interior
            Dim pattern = fill.Pattern, fillIndex = fill.ColorIndex, fillRGB = fill.Color, fillTint = fill.TintAndShade
            Dim fillTheme = ChatLayout.ReadTheme(Function() fill.ThemeColor, fillIndex)
            Dim borders As New System.Collections.Generic.List(Of System.Action(Of Microsoft.Office.Interop.Excel.Range))()
            For Each side As Microsoft.Office.Interop.Excel.XlBordersIndex In {
                Microsoft.Office.Interop.Excel.XlBordersIndex.xlEdgeTop, Microsoft.Office.Interop.Excel.XlBordersIndex.xlEdgeLeft,
                Microsoft.Office.Interop.Excel.XlBordersIndex.xlEdgeRight, Microsoft.Office.Interop.Excel.XlBordersIndex.xlEdgeBottom,
                Microsoft.Office.Interop.Excel.XlBordersIndex.xlDiagonalDown, Microsoft.Office.Interop.Excel.XlBordersIndex.xlDiagonalUp}
                Dim border = cell.Borders.Item(side)
                Dim kind = border.LineStyle
                Dim weight = border.Weight, rgb = border.Color, idx = border.ColorIndex
                Dim theme = ChatLayout.ReadTheme(Function() border.ThemeColor, idx)
                Dim tint = border.TintAndShade
                borders.Add(Sub(target)
                                Dim edge = target.Borders.Item(side)
                                If CInt(kind) <> CInt(Microsoft.Office.Interop.Excel.XlLineStyle.xlLineStyleNone) Then
                                    edge.Weight = weight
                                    RestoreColor(Sub(x) edge.ColorIndex = x, Sub(x) edge.ThemeColor = x, Sub(x) edge.Color = x, idx, theme, rgb)
                                    edge.TintAndShade = tint
                                End If
                                edge.LineStyle = kind
                            End Sub)
            Next
            _undoEdge.Push(Sub()
                               Dim target = sheet.Range(address)
                               target.Style = savedStyle
                               target.NumberFormat = number
                               target.HorizontalAlignment = h
                               target.VerticalAlignment = v
                               target.WrapText = wrap
                               target.ShrinkToFit = shrink
                               target.Orientation = orientation
                               If CInt(indent) > 0 Then target.IndentLevel = indent
                               target.Locked = locked
                               target.FormulaHidden = hidden
                               Dim font = target.Font
                               font.Name = name
                               font.Size = size
                               font.Bold = bold
                               font.Italic = italic
                               font.Underline = line
                               font.Strikethrough = strike
                               RestoreColor(Sub(x) font.ColorIndex = x, Sub(x) font.ThemeColor = x, Sub(x) font.Color = x, fontIndex, fontTheme, fontRGB)
                               If CInt(fontIndex) > 0 Then font.TintAndShade = fontTint
                               Dim paint = target.Interior
                               RestoreColor(Sub(x) paint.ColorIndex = x, Sub(x) paint.ThemeColor = x, Sub(x) paint.Color = x, fillIndex, fillTheme, fillRGB)
                               If CInt(fillIndex) > 0 Then paint.TintAndShade = fillTint
                               paint.Pattern = pattern
                               For Each restore In borders
                                   restore.Invoke(target)
                               Next
                           End Sub)
        End Sub

        Private Shared Sub RestoreColor(setIndex As System.Action(Of System.Object), setTheme As System.Action(Of System.Object),
                                        setRgb As System.Action(Of System.Object), index As System.Object, theme As System.Object, rgb As System.Object)
            If CInt(index) < 0 Then
                setIndex.Invoke(index)
            ElseIf theme IsNot Nothing AndAlso Not System.Convert.IsDBNull(theme) AndAlso CInt(theme) > 0 Then
                setTheme.Invoke(theme)
            Else
                setRgb.Invoke(rgb)
            End If
        End Sub

        Private Shared Function Contents(area As Microsoft.Office.Interop.Excel.Range) As System.String
            ' One bulk read. Formula text, not volatile calculated results.
            Return Newtonsoft.Json.JsonConvert.SerializeObject(area.Formula)
        End Function

        Friend Sub Apply(batch As ChatUndoStep)
            Dim sheet = batch.Sheet
            Dim original = sheet.Range(Source)
            Dim target = sheet.Range(_destination)
            If Not _before.SetEquals(Merges(original)) Then Throw New System.InvalidOperationException("The merged areas changed before the move.")
            For Each edge In Difference(target, original)
                RequireFree(edge)
                For Each cell As Microsoft.Office.Interop.Excel.Range In edge.Cells
                    SaveEdge(cell)
                Next
            Next
            Dim count = sheet.Application.WorksheetFunction.CountA(original)
            Dim expected As System.String = Nothing
            Dim moved As System.Boolean = False
            Dim changedEdge As System.Boolean = False
            ' A destination crossing a source merge can make Excel reject the
            ' cut. Separate only for self-overlap, never for a disjoint move.
            Dim overlap = _before.Count > 0 AndAlso sheet.Application.Intersect(original, target) IsNot Nothing
            batch.Actions.Push(Sub()
                                   If moved Then
                                       Dim current = sheet.Range(_destination)
                                       Dim previous = sheet.Range(Source)
                                       If expected IsNot Nothing AndAlso (Contents(current) <> expected OrElse Not _after.SetEquals(Merges(current))) Then
                                           Throw New System.InvalidOperationException("The moved cells or merges have changed. They were preserved.")
                                       End If
                                       CheckArea(previous)
                                       CheckArea(current)
                                       For Each edge In Difference(previous, current)
                                           RequireFree(edge)
                                       Next
                                       Try
                                           If overlap Then Separate(sheet, _after)
                                           sheet.Range(_destination).Cut(Destination:=sheet.Range(Source))
                                           moved = False
                                       Finally
                                           If moved AndAlso overlap Then JoinGroups(sheet, _after)
                                       End Try
                                   End If
                                   JoinGroups(sheet, _before)
                                   If changedEdge Then
                                       While _undoEdge.Count > 0
                                           _undoEdge.Peek().Invoke()
                                           _undoEdge.Pop()
                                       End While
                                   End If
                               End Sub)
            Dim compareMove As System.Action = batch.Glow?.CaptureMove(Source, _destination)
            If overlap Then Separate(sheet, _before)
            sheet.Range(Source).Cut(Destination:=sheet.Range(_destination))
            moved = True
            changedEdge = True
            If overlap Then JoinGroups(sheet, _after)
            If Not _after.SetEquals(Merges(sheet.Range(_destination))) OrElse count <> sheet.Application.WorksheetFunction.CountA(sheet.Range(_destination)) Then
                Throw New System.InvalidOperationException("Excel did not move the complete block and its merged areas.")
            End If
            expected = Contents(sheet.Range(_destination))
            For Each edge In Difference(sheet.Range(Source), sheet.Range(_destination))
                If sheet.Application.WorksheetFunction.CountA(edge) > 0 Then Throw New System.InvalidOperationException("Excel did not clear the original cells.")
            Next
            ' Resolve both addresses again. Cut can retarget previously captured Ranges.
            batch.Glow?.AddAddress(Source)
            batch.Glow?.AddAddress(_destination)
            compareMove?.Invoke()
        End Sub
    End Class
End Class
