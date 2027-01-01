' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.CellGlow.vb
' Purpose: Show the last confirmed Excel Chat or Inky Auto edit for four seconds.
' Architecture: Compare confirmed values locally. Centre once and project only the
' visible parts on Excel's UI thread and paint a transient click-through window.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    ' Keep only the latest receipt in memory. Never put it into chat history or a prompt.
    Private _cellGlow As CellGlow
    Private _glowClock As System.Windows.Forms.Timer
    Private _paintingGlow As System.Boolean

    Private Shared Sub GlowTrace(stage As System.String, ex As System.Exception)
        System.Diagnostics.Trace.WriteLine("Excel.CellGlow." & stage & " " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
    End Sub

    Private Sub CommitCellGlow(batch As ChatUndoStep)
        Dim current = batch.Glow
        batch.Glow = Nothing
        Try
            ForgetCellGlow()
            If current Is Nothing OrElse Not My.Settings.ExcelCellGlow OrElse HostWindowLifetimeToken.IsCancellationRequested Then Return
            If Not current.Prepare() Then Return
            _cellGlow = current
            ScheduleGlow()
        Catch ex As System.Exception
            ' Display errors must never change a successful receipt or its undo step.
            GlowTrace("Commit", ex)
            ForgetCellGlow()
        End Try
    End Sub

    Private Sub ScheduleGlow()
        StopGlowClock()
        If HostWindowLifetimeToken.IsCancellationRequested Then Return
        _glowClock = New System.Windows.Forms.Timer With {.Interval = 40}
        AddHandler _glowClock.Tick, AddressOf PaintGlow
        _glowClock.Start()
    End Sub

    Private Sub StopGlowClock()
        Dim clock = _glowClock
        _glowClock = Nothing
        If clock Is Nothing Then Return
        clock.Stop()
        RemoveHandler clock.Tick, AddressOf PaintGlow
        clock.Dispose()
    End Sub

    Private Sub PaintGlow(sender As System.Object, args As System.EventArgs)
        If _paintingGlow OrElse sender IsNot _glowClock Then Return
        _paintingGlow = True
        Dim item = _cellGlow
        Try
            If HostWindowLifetimeToken.IsCancellationRequested Then
                CloseGlow()
                Return
            End If
            If item Is Nothing Then
                StopGlowClock()
                RefreshGlowViews()
                Return
            End If
            Dim changed As System.Boolean = False
            Dim more = item.Tick(Application, changed)
            If sender IsNot _glowClock OrElse item IsNot _cellGlow Then
                item.StopPainting()
                Return
            End If
            If Not more Then
                StopGlowClock()
                item.StopPainting()
            End If
            If changed Then RefreshGlowViews()
        Catch ex As System.Exception
            GlowTrace("Paint", ex)
            item?.StopPainting()
            If sender Is _glowClock Then
                StopGlowClock()
                item?.Unavailable()
                RefreshGlowViews()
            End If
        Finally
            _paintingGlow = False
        End Try
    End Sub

    Private Sub RefreshGlowViews()
        Try
            If chatForm IsNot Nothing AndAlso Not chatForm.IsDisposed Then chatForm.RefreshGlow()
            For Each panel In _sheetReviews.ToArray()
                If Not panel.IsDisposed Then panel.RefreshGlow()
            Next
        Catch ex As System.Exception
            GlowTrace("Views", ex)
        End Try
    End Sub

    Friend Sub ForgetCellGlow(Optional sheet As System.Object = Nothing)
        If _cellGlow Is Nothing OrElse (sheet IsNot Nothing AndAlso Not SameExcelObject(sheet, _cellGlow.Sheet)) Then Return
        Try
            CloseGlow()
            ' Defer presentation. Never read a worksheet from a SheetChange callback.
            ScheduleGlow()
        Catch ex As System.Exception
            GlowTrace("Clear", ex)
        End Try
    End Sub

    Private Sub CloseGlow() Handles Me.Shutdown
        Dim previous = _cellGlow
        _cellGlow = Nothing
        StopGlowClock()
        previous?.StopPainting()
    End Sub

    Private Sub GlowLeavingSheet(sheet As System.Object) Handles Application.SheetDeactivate
        ForgetCellGlow(sheet)
    End Sub

    Private Sub GlowLeavingWindow(book As Microsoft.Office.Interop.Excel.Workbook, window As Microsoft.Office.Interop.Excel.Window) Handles Application.WindowDeactivate
        If _cellGlow IsNot Nothing AndAlso SameExcelWindow(window, _cellGlow.Owner) Then ForgetCellGlow()
    End Sub

    Private Sub GlowClosingBook(book As Microsoft.Office.Interop.Excel.Workbook, ByRef cancel As System.Boolean) Handles Application.WorkbookBeforeClose
        If Not cancel AndAlso _cellGlow IsNot Nothing AndAlso SameExcelObject(book, _cellGlow.Book) Then ForgetCellGlow()
    End Sub

    Friend Function GlowFor(window As Microsoft.Office.Interop.Excel.Window) As GlowNotice
        Try
            Dim item = _cellGlow
            If item IsNot Nothing AndAlso SameExcelWindow(item.Owner, window) AndAlso item.Current(Application) Then Return item.Notice
        Catch ex As System.Exception
            GlowTrace("Notice", ex)
        End Try
        Return Nothing
    End Function

    ' Coalesce selection changes and resolve the active cell after Excel has
    ' finished dispatching the event. A click only updates the local comparison.
    Private _glowSelectionQueued As System.Boolean

    Private Sub CompareSelectedCell(sheet As System.Object, target As Microsoft.Office.Interop.Excel.Range) Handles Application.SheetSelectionChange
        Dim item = _cellGlow
        If item Is Nothing OrElse _glowSelectionQueued OrElse item.Notice Is Nothing OrElse
           Not SameExcelObject(sheet, item.Sheet) OrElse HostWindowLifetimeToken.IsCancellationRequested Then Return
        Try
            _glowSelectionQueued = True
            mainThreadControl.BeginInvoke(New System.Action(
                Sub()
                    _glowSelectionQueued = False
                    If item IsNot _cellGlow OrElse _paintingGlow OrElse HostWindowLifetimeToken.IsCancellationRequested Then Return
                    Try
                        If item.CompareSelection(Application) Then RefreshGlowViews()
                    Catch ex As System.Exception
                        GlowTrace("Selection", ex)
                    End Try
                End Sub))
        Catch ex As System.Exception
            _glowSelectionQueued = False
            GlowTrace("QueueSelection", ex)
        End Try
    End Sub

    Friend Sub ShowCellGlow(window As Microsoft.Office.Interop.Excel.Window, command As System.String)
        Dim item = _cellGlow
        Try
            If _paintingGlow OrElse item Is Nothing OrElse GlowFor(window) Is Nothing OrElse Not Application.Ready Then Return
            StopGlowClock()
            item.StopPainting()
            Select Case command
                Case "nextGlow"
                    item.Advance(Application)
                Case "replayGlow"
                    item.RestartVisit()
                Case "previousGlowValue", "nextGlowValue"
                    item.ChooseValue(If(command = "nextGlowValue", 1, -1))
                Case Else
                    Return
            End Select
            If item IsNot _cellGlow OrElse Not item.Current(Application) Then Return
            ScheduleGlow()
        Catch ex As System.Exception
            GlowTrace("Replay", ex)
            item?.Unavailable()
            RefreshGlowViews()
        End Try
    End Sub

    ' Send only the current comparison to the local view. Commands never specify a range.
    Friend NotInheritable Class GlowNotice
        Public Property summary As System.String
        Public Property nextLabel As System.String
        Public Property valueLabel As System.String
        Public Property oldValue As System.String
        Public Property newValue As System.String
        Public Property moreValues As System.Boolean
    End Class

    Friend NotInheritable Class GlowButtons
        Inherits System.Windows.Forms.FlowLayoutPanel

        Private ReadOnly _summary As New System.Windows.Forms.Label With {.AutoSize = True, .UseMnemonic = False, .Anchor = System.Windows.Forms.AnchorStyles.Left}
        Private ReadOnly _again As New System.Windows.Forms.Button With {.AutoSize = True, .Text = "Show again"}
        Private ReadOnly _advance As New System.Windows.Forms.Button With {.AutoSize = True}

        Private ReadOnly _comparison As New System.Windows.Forms.FlowLayoutPanel With {
            .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
            .MaximumSize = New System.Drawing.Size(280, 0), .Visible = False}
        Private ReadOnly _address As New System.Windows.Forms.Label With {.AutoSize = True, .UseMnemonic = False, .Anchor = System.Windows.Forms.AnchorStyles.Left}
        Private ReadOnly _back As New System.Windows.Forms.Button With {.Width = 30, .Text = "‹", .AccessibleName = "Previous changed value"}
        Private ReadOnly _forward As New System.Windows.Forms.Button With {.Width = 30, .Text = "›", .AccessibleName = "Next changed value"}
        Private ReadOnly _before As System.Windows.Forms.TextBox = ComparisonBox("Before")
        Private ReadOnly _after As System.Windows.Forms.TextBox = ComparisonBox("After")

        Private Shared Function ComparisonBox(title As System.String) As System.Windows.Forms.TextBox
            Return New System.Windows.Forms.TextBox With {
                .AccessibleName = title, .Width = 262, .Height = 40, .Multiline = True, .ReadOnly = True,
                .ScrollBars = System.Windows.Forms.ScrollBars.Vertical, .WordWrap = True}
        End Function

        Friend Sub New(command As System.Action(Of System.String))
            AutoSize = True
            AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
            MaximumSize = New System.Drawing.Size(300, 0)
            Visible = False
            Controls.AddRange(New System.Windows.Forms.Control() {_summary, _again, _advance, _comparison})
            _comparison.Controls.AddRange(New System.Windows.Forms.Control() {_back, _address, _forward, _before, _after})
            AddHandler _back.Click, Sub() command.Invoke("previousGlowValue")
            AddHandler _forward.Click, Sub() command.Invoke("nextGlowValue")
            AddHandler _again.Click, Sub() command.Invoke("replayGlow")
            AddHandler _advance.Click, Sub() command.Invoke("nextGlow")
        End Sub

        Friend Sub Display(info As GlowNotice, available As System.Boolean)
            Visible = info IsNot Nothing
            Dim showValues = info IsNot Nothing AndAlso Not System.String.IsNullOrEmpty(info.valueLabel)
            _comparison.Visible = showValues
            _address.Text = If(showValues, info.valueLabel, "")
            _back.Visible = showValues AndAlso info.moreValues
            _forward.Visible = showValues AndAlso info.moreValues
            _before.Text = If(showValues, "Before  " & info.oldValue, "")
            _after.Text = If(showValues, "After  " & info.newValue, "")
            If info Is Nothing Then Return
            Enabled = available
            _summary.Text = info.summary
            _advance.Text = info.nextLabel
            _advance.Visible = Not System.String.IsNullOrEmpty(info.nextLabel)
        End Sub
    End Class

    Friend NotInheritable Class CellGlow
        Friend ReadOnly Sheet As Microsoft.Office.Interop.Excel.Worksheet
        Friend ReadOnly Book As Microsoft.Office.Interop.Excel.Workbook
        Friend ReadOnly Owner As Microsoft.Office.Interop.Excel.Window
        Friend Notice As GlowNotice

        ' X/Y are one-based Excel columns/rows. Right and Bottom are exclusive.
        Private _areas As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
        Private _pending As System.Collections.Generic.List(Of System.Drawing.Rectangle)
        Private _nextArea As System.Drawing.Rectangle
        Private _count As System.Int64
        Private _lost As System.Boolean
        Private _layer As GlowLayer
        Private ReadOnly _elapsed As New System.Diagnostics.Stopwatch()
        Private _checkAt As System.Int64
        Private _viewKey As System.String

        ' The receipt owns only strings and coordinates. Keep a single copy
        ' per address even when a write follows an overlapping block move.
        Private NotInheritable Class ValueChange
            Friend Location As System.Drawing.Point
            Friend OldText, NewText As System.String
            Friend Index As System.Int32
        End Class

        Private ReadOnly _byCell As New System.Collections.Generic.Dictionary(Of System.Drawing.Point, ValueChange)()
        Private _ordered As ValueChange()
        Private _compared As ValueChange
        Private _firstArea As System.Int32 = -1
        Private _moveBudget As System.Int64 = 100000
        Private _partialValues As System.Boolean

        Friend Shared Function LiteralText(value As System.Object) As System.String
            Try
                If value Is Nothing OrElse System.Convert.IsDBNull(value) Then Return "(empty)"
                If TypeOf value Is System.Double Then Return CDbl(value).ToString("R", System.Globalization.CultureInfo.CurrentCulture)
                If TypeOf value Is System.Int32 AndAlso (CInt(value) And &HFFFF0000) = &H800A0000 Then
                    Return "Excel error (CVErr " & (CInt(value) And &HFFFF).ToString(System.Globalization.CultureInfo.InvariantCulture) & ")"
                ElseIf TypeOf value Is System.Runtime.InteropServices.ErrorWrapper Then
                    Return "Excel error " & DirectCast(value, System.Runtime.InteropServices.ErrorWrapper).ErrorCode.ToString(System.Globalization.CultureInfo.InvariantCulture)
                End If
                Dim text = System.Convert.ToString(value, System.Globalization.CultureInfo.CurrentCulture)
                Return If(text.Length = 0, "(empty)", text)
            Catch ex As System.Exception
                GlowTrace("ValueText", ex)
                Return "(unavailable)"
            End Try
        End Function

        Friend Shared Sub LiteralPair(original As System.Object, updated As System.Object,
                                      ByRef oldText As System.String, ByRef newText As System.String)
            oldText = LiteralText(original)
            newText = LiteralText(updated)
            If Not System.String.Equals(oldText, newText, System.StringComparison.Ordinal) Then Return
            If TypeOf original Is System.String Then oldText = "(text) " & oldText
            If TypeOf updated Is System.String Then newText = "(text) " & newText
        End Sub

        Private Sub Remember(position As System.Drawing.Point, oldText As System.String, newText As System.String)
            Dim item As ValueChange = Nothing
            If Not _byCell.TryGetValue(position, item) Then
                item = New ValueChange With {.Location = position, .OldText = oldText}
                _byCell.Add(position, item)
            End If
            ' A later write can restore the original content of a moved cell.
            If System.String.Equals(item.OldText, newText, System.StringComparison.Ordinal) Then
                _byCell.Remove(position)
                Return
            End If
            item.NewText = newText
        End Sub

        ' A verified cut can change both the source and destination. Read only
        ' these rectangles in bulk on either side of the cut, never the gap.
        Friend Function CaptureMove(source As System.String, destination As System.String) As System.Action
            Try
                If Sheet.ProtectContents Then
                    _partialValues = True
                    Return Nothing
                End If
                Dim fromArea = Sheet.Range(source)
                Dim toArea = Sheet.Range(destination)
                Dim first = Bounds(fromArea), second = Bounds(toArea)
                Dim cost = CLng(first.Width) * first.Height + CLng(second.Width) * second.Height
                If cost > _moveBudget Then
                    _partialValues = True
                    System.Diagnostics.Trace.WriteLine("Excel.CellGlow.Move comparison limit")
                    Return Nothing
                End If
                _moveBudget -= cost
                Dim beforeSource As System.Object = fromArea.Formula
                Dim beforeDestination As System.Object = toArea.Formula
                Return Sub()
                           Try
                               CompareBlock(first, beforeSource, Sheet.Range(source).Formula)
                               CompareBlock(second, beforeDestination, Sheet.Range(destination).Formula)
                           Catch ex As System.Exception
                               _partialValues = True
                               GlowTrace("MoveResult", ex)
                           End Try
                       End Sub
            Catch ex As System.Exception
                _partialValues = True
                GlowTrace("MoveSource", ex)
                Return Nothing
            End Try
        End Function

        Private Shared Function BlockElement(values As System.Object, row As System.Int32, column As System.Int32) As System.Object
            Dim grid = TryCast(values, System.Array)
            If grid Is Nothing Then Return values
            Return grid.GetValue(grid.GetLowerBound(0) + row, grid.GetLowerBound(1) + column)
        End Function

        Private Sub CompareBlock(box As System.Drawing.Rectangle, previous As System.Object, written As System.Object)
            If (box.Width > 1 OrElse box.Height > 1) AndAlso
               (Not TypeOf previous Is System.Array OrElse Not TypeOf written Is System.Array) Then
                _partialValues = True
                Return
            End If
            For row As System.Int32 = 0 To box.Height - 1
                For column As System.Int32 = 0 To box.Width - 1
                    Dim original = BlockElement(previous, row, column)
                    Dim updated = BlockElement(written, row, column)
                    If System.Object.Equals(original, updated) Then Continue For
                    Dim oldText As System.String = Nothing, newText As System.String = Nothing
                    LiteralPair(original, updated, oldText, newText)
                    Remember(New System.Drawing.Point(box.Left + column, box.Top + row), oldText, newText)
                Next
            Next
        End Sub

        Private Sub DescribeValue()
            If Notice Is Nothing OrElse _ordered Is Nothing OrElse _ordered.Length = 0 Then Return
            If _compared Is Nothing Then _compared = _ordered(0)
            Dim position = _compared.Location
            Notice.valueLabel = ExcelReviewCell.A1(position.Y, position.X) & " · " &
                (_compared.Index + 1).ToString("N0") & " / " & _ordered.Length.ToString("N0")
            Notice.oldValue = _compared.OldText
            Notice.newValue = _compared.NewText
            Notice.moreValues = _ordered.Length > 1
        End Sub

        Friend Function CompareSelection(app As Microsoft.Office.Interop.Excel.Application) As System.Boolean
            If Notice Is Nothing OrElse _byCell.Count = 0 OrElse Not Current(app) OrElse Not app.Ready Then Return False
            Dim cell = Owner.ActiveCell
            If cell Is Nothing Then Return False
            Dim match As ValueChange = Nothing
            If Not _byCell.TryGetValue(New System.Drawing.Point(cell.Column, cell.Row), match) OrElse match Is _compared Then Return False
            _compared = match
            DescribeValue()
            Return True
        End Function

        Friend Sub ChooseValue(direction As System.Int32)
            If _ordered.Length = 0 Then Return
            Dim previous = If(_compared Is Nothing, If(direction > 0, -1, 0), _compared.Index)
            _compared = _ordered((previous + direction + _ordered.Length) Mod _ordered.Length)
            _firstArea = -1
            _centreValue = True
        End Sub

        Private _centreValue As System.Boolean
        Private _waitForExcel As System.Int32

        Private Sub New(target As Microsoft.Office.Interop.Excel.Worksheet)
            Sheet = target
            Book = DirectCast(target.Parent, Microsoft.Office.Interop.Excel.Workbook)
            Owner = target.Application.ActiveWindow
        End Sub

        Friend Shared Function BeginBatch(target As Microsoft.Office.Interop.Excel.Worksheet) As CellGlow
            Try
                If My.Settings.ExcelCellGlow Then Return New CellGlow(target)
            Catch ex As System.Exception
                GlowTrace("Begin", ex)
            End Try
            Return Nothing
        End Function

        Friend Function Current(app As Microsoft.Office.Interop.Excel.Application) As System.Boolean
            Return My.Settings.ExcelCellGlow AndAlso SameExcelWindow(Owner, app.ActiveWindow) AndAlso
                SameExcelObject(Book, app.ActiveWorkbook) AndAlso SameExcelObject(Sheet, Owner.ActiveSheet) AndAlso
                SameExcelObject(Sheet, app.ActiveSheet) AndAlso Owner.SelectedSheets.Count = 1
        End Function

        Friend Sub AddAddress(address As System.String)
            Try
                AddArea(Sheet.Range(address))
            Catch ex As System.Exception
                _lost = True
                GlowTrace("Address", ex)
            End Try
        End Sub

        Friend Sub AddCell(cell As Microsoft.Office.Interop.Excel.Range, Optional oldText As System.String = Nothing,
                           Optional newText As System.String = Nothing)
            Try
                Dim position As New System.Drawing.Point(cell.Column, cell.Row)
                _areas.Add(New System.Drawing.Rectangle(position.X, position.Y, 1, 1))
                If oldText IsNot Nothing AndAlso newText IsNot Nothing Then
                    Remember(position, If(oldText.Length = 0, "(empty)", oldText), If(newText.Length = 0, "(empty)", newText))
                End If
            Catch ex As System.Exception
                _lost = True
                GlowTrace("Cell", ex)
            End Try
        End Sub

        Private Shared Function Bounds(area As Microsoft.Office.Interop.Excel.Range) As System.Drawing.Rectangle
            Return New System.Drawing.Rectangle(area.Column, area.Row, area.Columns.Count, area.Rows.Count)
        End Function

        Friend Sub AddArea(area As Microsoft.Office.Interop.Excel.Range)
            Try
                _areas.Add(Bounds(area))
            Catch ex As System.Exception
                _lost = True
                GlowTrace("Area", ex)
            End Try
        End Sub

        ' Sweep row boundaries. Join only identical adjacent runs, never the
        ' bounding box of a sparse edit. A full column costs two events.
        Private Shared Function Combine(areas As System.Collections.Generic.IEnumerable(Of System.Drawing.Rectangle)) As System.Collections.Generic.List(Of System.Drawing.Rectangle)
            Dim edges As New System.Collections.Generic.SortedDictionary(Of System.Int32, System.Collections.Generic.List(Of System.Drawing.Rectangle))()
            For Each box In areas.Distinct()
                If box.Width <= 0 OrElse box.Height <= 0 Then Continue For
                For Each y As System.Int32 In {box.Top, box.Bottom}
                    If Not edges.ContainsKey(y) Then edges.Add(y, New System.Collections.Generic.List(Of System.Drawing.Rectangle)())
                    edges(y).Add(box)
                Next
            Next
            Dim result As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
            Dim active As New System.Collections.Generic.HashSet(Of System.Drawing.Rectangle)()
            Dim last As New System.Collections.Generic.Dictionary(Of System.Int32, System.Int32)()
            Dim top As System.Int32 = 0
            For Each boundary In edges
                Dim x As System.Int32 = 0, rightEdge As System.Int32 = 0
                For Each box In active.OrderBy(Function(b) b.Left)
                    If box.Left > rightEdge Then
                        If x > 0 Then JoinRun(result, last, x, top, rightEdge, boundary.Key)
                        x = box.Left
                    End If
                    rightEdge = System.Math.Max(rightEdge, box.Right)
                Next
                If x > 0 Then JoinRun(result, last, x, top, rightEdge, boundary.Key)
                top = boundary.Key
                For Each box In boundary.Value
                    If box.Bottom = top Then
                        active.Remove(box)
                    Else
                        active.Add(box)
                    End If
                Next
            Next
            Return result
        End Function

        Private Shared Sub JoinRun(result As System.Collections.Generic.List(Of System.Drawing.Rectangle),
                                   last As System.Collections.Generic.Dictionary(Of System.Int32, System.Int32),
                                   x As System.Int32, y As System.Int32, endX As System.Int32, endY As System.Int32)
            Dim index As System.Int32
            If last.TryGetValue(x, index) Then
                Dim previous = result(index)
                If previous.Bottom = y AndAlso previous.Right = endX Then
                    result(index) = System.Drawing.Rectangle.FromLTRB(x, previous.Top, endX, endY)
                    Return
                End If
            End If
            last(x) = result.Count
            result.Add(System.Drawing.Rectangle.FromLTRB(x, y, endX, endY))
        End Sub

        Private Shared Function SizeOfAreas(boxes As System.Collections.Generic.IEnumerable(Of System.Drawing.Rectangle)) As System.Int64
            Return boxes.Sum(Function(box) CLng(box.Width) * box.Height)
        End Function

        Friend Function Prepare() As System.Boolean
            If _lost OrElse _areas.Count = 0 Then Return False
            _areas = Combine(_areas).OrderBy(Function(box) box.Top).ThenBy(Function(box) box.Left).ToList()
            _count = SizeOfAreas(_areas)
            _ordered = _byCell.Values.OrderBy(Function(item) item.Location.Y).ThenBy(Function(item) item.Location.X).ToArray()
            For i As System.Int32 = 0 To _ordered.Length - 1
                _ordered(i).Index = i
            Next
            RestartVisit()
            Return _count > 0
        End Function

        Private Shared Function Caption(box As System.Drawing.Rectangle) As System.String
            Dim start = ExcelReviewCell.A1(box.Top, box.Left)
            If box.Width = 1 AndAlso box.Height = 1 Then Return start
            Return start & ":" & ExcelReviewCell.A1(box.Bottom - 1, box.Right - 1)
        End Function

        ' Remove the complete viewport from the tour, even when only a slice
        ' of a large changed rectangle fits. Keep the original areas for replay.
        Private Shared Function Outside(source As System.Collections.Generic.List(Of System.Drawing.Rectangle),
                                        view As System.Drawing.Rectangle) As System.Collections.Generic.List(Of System.Drawing.Rectangle)
            Dim result As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
            For Each box In source
                If Not box.IntersectsWith(view) Then
                    result.Add(box)
                    Continue For
                End If
                Dim hit = System.Drawing.Rectangle.Intersect(box, view)
                If box.Top < hit.Top Then result.Add(System.Drawing.Rectangle.FromLTRB(box.Left, box.Top, box.Right, hit.Top))
                If box.Left < hit.Left Then result.Add(System.Drawing.Rectangle.FromLTRB(box.Left, hit.Top, hit.Left, hit.Bottom))
                If hit.Right < box.Right Then result.Add(System.Drawing.Rectangle.FromLTRB(hit.Right, hit.Top, box.Right, hit.Bottom))
                If hit.Bottom < box.Bottom Then result.Add(System.Drawing.Rectangle.FromLTRB(box.Left, hit.Bottom, box.Right, box.Bottom))
            Next
            Return result
        End Function

        Friend Sub RestartVisit()
            _firstArea = 0
            _waitForExcel = 0
            _centreValue = False
            _compared = Nothing
            _skippedHidden = False
            _pending = _areas
        End Sub

        Private Sub PlanVisit(views As System.Collections.Generic.List(Of System.Drawing.Rectangle))
            For attempt As System.Int32 = 1 To 2
                For Each view In views
                    _pending = Outside(_pending, view)
                Next
                If _pending.Count > 0 OrElse _skippedHidden OrElse attempt = 2 Then Exit For
                _pending = _areas
            Next
            _nextArea = _pending.OrderBy(Function(b) b.Top).ThenBy(Function(b) b.Left).FirstOrDefault()
        End Sub

        Private Function TotalText() As System.String
            Return _count.ToString("N0") & If(_count = 1, " cell changed", " cells changed")
        End Function

        Friend Sub Unavailable()
            Notice = New GlowNotice With {.summary = TotalText() & " · Check the Excel window and try again."}
            DescribeValue()
        End Sub

        ' A filtered block can begin with hidden rows. Seek a visible column
        ' and row without altering filters or scanning the whole rectangle.
        Private Function FirstAxis(box As System.Drawing.Rectangle, vertical As System.Boolean) As System.Int32
            Dim low = If(vertical, box.Top, box.Left)
            Dim high = If(vertical, box.Bottom, box.Right) - 1
            If high = low Then Return low
            Dim first = Sheet.Range(ExcelReviewCell.A1(box.Top, box.Left))
            If CDbl(If(vertical, first.Height, first.Width)) > 0 Then Return low
            While low < high
                Dim middle = low + (high - low) \ 2
                Dim sample = Sheet.Range(ExcelReviewCell.A1(box.Top, box.Left),
                    ExcelReviewCell.A1(If(vertical, middle, box.Top), If(vertical, box.Left, middle)))
                If CDbl(If(vertical, sample.Height, sample.Width)) > 0 Then
                    high = middle
                Else
                    low = middle + 1
                End If
            End While
            Return low
        End Function

        ' Continue the existing tour of off-screen ranges independently
        ' of the individual value comparison arrows.
        Friend Sub Advance(app As Microsoft.Office.Interop.Excel.Application)
            If _nextArea.IsEmpty OrElse Not Current(app) Then Return
            ' A manual scroll between clicks can overtake the previous target.
            Dim views As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
            Dim windowPanes As Microsoft.Office.Interop.Excel.Panes = Owner.Panes
            For paneIndex As System.Int32 = 1 To windowPanes.Count
                Dim part As Microsoft.Office.Interop.Excel.Pane = windowPanes.Item(paneIndex)
                views.Add(Bounds(part.VisibleRange))
            Next
            PlanVisit(views)
            If _nextArea.IsEmpty Then Return
            _firstArea = -1
            _centreValue = False
            If Not Centre(app, _nextArea) Then
                _pending.Remove(_nextArea)
                _skippedHidden = True
            End If
        End Sub

        ' Schedule the first jump once per receipt or replay, after Excel has
        ' closed the progress UI. Never recenter merely because the view changed.
        Private Function PositionView(app As Microsoft.Office.Interop.Excel.Application) As System.Boolean
            If _centreValue Then
                _centreValue = False
                Dim position = _compared.Location
                If Not Centre(app, New System.Drawing.Rectangle(position.X, position.Y, 1, 1)) Then _skippedHidden = True
            ElseIf _firstArea >= 0 Then
                ' A manual scroll or zoom during the filtered search takes priority.
                If _firstArea > 0 AndAlso _viewKey IsNot Nothing AndAlso _viewKey <> ViewKey() Then
                    _firstArea = -1
                    Return True
                End If
                ' Bound COM work per tick when filters hide many separate edits.
                Dim remaining As System.Int32 = 16
                While _firstArea < _areas.Count
                    Dim candidate = _areas(_firstArea)
                    _firstArea += 1
                    If Centre(app, candidate) Then Exit While
                    _skippedHidden = True
                    remaining -= 1
                    If remaining = 0 AndAlso _firstArea < _areas.Count Then
                        _viewKey = ViewKey()
                        Return False
                    End If
                End While
                _firstArea = -1
            End If
            Return True
        End Function

        ' The first edit, the next off-screen group, and the two value arrows
        ' all use the same scroll-only operation. Never select a cell here.
        Private Function Centre(app As Microsoft.Office.Interop.Excel.Application, target As System.Drawing.Rectangle) As System.Boolean
            If Not Current(app) Then Return False
            Dim block = Sheet.Range(Caption(target))
            If CDbl(block.Width) <= 0 OrElse CDbl(block.Height) <= 0 Then Return False
            Dim targetRow = FirstAxis(target, True)
            Dim targetColumn = FirstAxis(target, False)
            ' With a filter, a block starting further down can have an
            ' earlier column on this same first visible row. Compare its
            ' actual visible start before choosing the first address.
            If _firstArea >= 0 AndAlso targetRow > target.Top Then
                For index As System.Int32 = _firstArea To _areas.Count - 1
                    Dim other = _areas(index)
                    If other.Top > targetRow Then Exit For
                    If other.Bottom <= targetRow OrElse other.Left >= targetColumn Then Continue For
                    If CDbl(Sheet.Range(Caption(other)).Width) <= 0 Then Continue For
                    targetColumn = System.Math.Min(targetColumn, FirstAxis(other, False))
                Next
            End If
            Dim cell = Sheet.Range(ExcelReviewCell.A1(targetRow, targetColumn))
            Dim windowPanes As Microsoft.Office.Interop.Excel.Panes = Owner.Panes
            Dim frozen = Owner.FreezePanes
            Dim pane As Microsoft.Office.Interop.Excel.Pane = If(frozen, windowPanes.Item(windowPanes.Count), Owner.ActivePane)
            Dim view = pane.VisibleRange
            Dim last = Sheet.Range(ExcelReviewCell.A1(view.Row + view.Rows.Count - 1, view.Column + view.Columns.Count - 1))
            Dim row = SheetReviewPane.CenteredStart(Sheet, True, If(frozen, Owner.SplitRow + 1, 1), cell.Row,
                CDbl(cell.Top), CDbl(last.Top) - CDbl(view.Top) - CDbl(cell.Height))
            Dim col = SheetReviewPane.CenteredStart(Sheet, False, If(frozen, Owner.SplitColumn + 1, 1), cell.Column,
                CDbl(cell.Left), CDbl(last.Left) - CDbl(view.Left) - CDbl(cell.Width))
            If Not Current(app) Then Return False
            If row > 0 AndAlso pane.ScrollRow <> row Then pane.ScrollRow = row
            If Not Current(app) Then Return False
            If col > 0 AndAlso pane.ScrollColumn <> col Then pane.ScrollColumn = col
            _byCell.TryGetValue(New System.Drawing.Point(targetColumn, targetRow), _compared)
            Return True
        End Function

        Private _skippedHidden As System.Boolean

        Private Shared Function ScreenBox(pane As Microsoft.Office.Interop.Excel.Pane,
                                          region As Microsoft.Office.Interop.Excel.Range) As System.Drawing.Rectangle
            Dim x = CDbl(region.Left), y = CDbl(region.Top)
            Dim x1 = pane.PointsToScreenPixelsX(CInt(x)), y1 = pane.PointsToScreenPixelsY(CInt(y))
            Dim x2 = pane.PointsToScreenPixelsX(CInt(x + CDbl(region.Width)))
            Dim y2 = pane.PointsToScreenPixelsY(CInt(y + CDbl(region.Height)))
            Return System.Drawing.Rectangle.FromLTRB(System.Math.Min(x1, x2), System.Math.Min(y1, y2),
                System.Math.Max(x1, x2), System.Math.Max(y1, y2))
        End Function

        ' Mixed hidden rows/columns contribute no cells to the visible count.
        ' Avoid SpecialCells for one cell: Excel would expand it to the used range.
        Private Shared Sub AddVisible(region As Microsoft.Office.Interop.Excel.Range, hit As System.Drawing.Rectangle,
                                      visible As System.Collections.Generic.List(Of System.Drawing.Rectangle))
            If hit.Height = 1 AndAlso hit.Width = 1 Then
                visible.Add(hit)
                Return
            End If
            Dim rowState = region.EntireRow.Hidden, colState = region.EntireColumn.Hidden
            If rowState IsNot Nothing AndAlso Not System.Convert.IsDBNull(rowState) AndAlso
               colState IsNot Nothing AndAlso Not System.Convert.IsDBNull(colState) Then
                If Not CBool(rowState) AndAlso Not CBool(colState) Then visible.Add(hit)
                Return
            End If
            Dim shown = region.SpecialCells(Microsoft.Office.Interop.Excel.XlCellType.xlCellTypeVisible)
            For Each part As Microsoft.Office.Interop.Excel.Range In shown.Areas
                visible.Add(System.Drawing.Rectangle.Intersect(hit, Bounds(part)))
            Next
        End Sub

        ' On a sparse sheet the number of changed cells can far exceed the
        ' number of screen edges. Resolve each edge once per pane in this frame.
        Private Function EdgePixel(pane As Microsoft.Office.Interop.Excel.Pane, vertical As System.Boolean,
                                   index As System.Int32, cache As System.Collections.Generic.Dictionary(Of System.Int32, System.Int32)) As System.Int32
            Dim pixel As System.Int32
            If cache.TryGetValue(index, pixel) Then Return pixel
            Dim cellIndex = System.Math.Min(index, If(vertical, 1048576, 16384))
            Dim edge = Sheet.Range(If(vertical, ExcelReviewCell.A1(cellIndex, 1), ExcelReviewCell.A1(1, cellIndex)))
            Dim position = CDbl(If(vertical, edge.Top, edge.Left))
            If cellIndex <> index Then position += CDbl(If(vertical, edge.Height, edge.Width))
            pixel = If(vertical, pane.PointsToScreenPixelsY(CInt(position)), pane.PointsToScreenPixelsX(CInt(position)))
            cache.Add(index, pixel)
            Return pixel
        End Function

        Private Function PlainView(pane As Microsoft.Office.Interop.Excel.Pane) As System.Boolean
            If _areas.Count < 24 Then Return False
            Dim view = pane.VisibleRange
            For Each flag As System.Object In {view.MergeCells, view.EntireRow.Hidden, view.EntireColumn.Hidden}
                If Not TypeOf flag Is System.Boolean OrElse CBool(flag) Then Return False
            Next
            Return True
        End Function

        Private Function Project(hwnd As System.IntPtr) As System.Boolean
            Dim views As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
            Dim pixels As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
            Dim visible As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
            Dim panes As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Pane)()
            Dim limits As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
            Dim windowPanes As Microsoft.Office.Interop.Excel.Panes = Owner.Panes
            For paneIndex As System.Int32 = 1 To windowPanes.Count
                Dim pane As Microsoft.Office.Interop.Excel.Pane = windowPanes.Item(paneIndex)
                Dim view = pane.VisibleRange
                panes.Add(pane)
                views.Add(Bounds(view))
                limits.Add(ScreenBox(pane, view))
            Next
            For i As System.Int32 = 0 To panes.Count - 1
                Dim clip = limits(i)
                ' VisibleRange can include part of the last cell. Never paint
                ' across a split, into scrollbars or into the task pane.
                For Each adjacent In limits
                    If adjacent.Left > clip.Left AndAlso adjacent.Left < clip.Right Then clip.Width = adjacent.Left - clip.Left
                    If adjacent.Top > clip.Top AndAlso adjacent.Top < clip.Bottom Then clip.Height = adjacent.Top - clip.Top
                Next
                If clip.Width <= 0 OrElse clip.Height <= 0 Then Continue For
                Dim viewport = views(i)
                If Not _areas.Any(Function(box) box.IntersectsWith(viewport)) Then Continue For
                Dim grid = GlowLayer.GridBounds(hwnd, clip)
                clip.Intersect(grid)
                Dim fast = PlainView(panes(i))
                Dim xs As New System.Collections.Generic.Dictionary(Of System.Int32, System.Int32)()
                Dim ys As New System.Collections.Generic.Dictionary(Of System.Int32, System.Int32)()
                For Each box In _areas
                    If Not viewport.IntersectsWith(box) Then Continue For
                    Dim hit = System.Drawing.Rectangle.Intersect(box, viewport)
                    If fast Then
                        Dim leftX = EdgePixel(panes(i), False, hit.Left, xs), rightX = EdgePixel(panes(i), False, hit.Right, xs)
                        Dim topY = EdgePixel(panes(i), True, hit.Top, ys), bottomY = EdgePixel(panes(i), True, hit.Bottom, ys)
                        Dim rect = System.Drawing.Rectangle.FromLTRB(System.Math.Min(leftX, rightX), System.Math.Min(topY, bottomY),
                            System.Math.Max(leftX, rightX), System.Math.Max(topY, bottomY))
                        rect.Intersect(clip)
                        If rect.Width > 0 AndAlso rect.Height > 0 Then
                            visible.Add(hit)
                            pixels.Add(rect)
                        End If
                        Continue For
                    End If
                    Dim region = Sheet.Range(Caption(hit))
                    Dim painted = region
                    If hit.Width = 1 AndAlso hit.Height = 1 AndAlso CBool(region.MergeCells) Then painted = region.MergeArea
                    Dim boundsOnScreen = ScreenBox(panes(i), painted)
                    boundsOnScreen.Intersect(clip)
                    If boundsOnScreen.Width <= 0 OrElse boundsOnScreen.Height <= 0 Then Continue For
                    pixels.Add(boundsOnScreen)
                    AddVisible(region, hit, visible)
                Next
            Next
            Dim showing = SizeOfAreas(Combine(visible))
            PlanVisit(views)
            Dim status = TotalText() & " · " & showing.ToString("N0") & " visible"
            If _skippedHidden OrElse (showing < _count AndAlso _nextArea.IsEmpty) Then status &= " · Check hidden rows or columns."
            If _partialValues Then status &= " · Some block comparisons are unavailable."
            Notice = New GlowNotice With {.summary = status, .nextLabel = If(_nextArea.IsEmpty, "", "Next · " & Caption(_nextArea))}
            If _compared Is Nothing AndAlso _ordered.Length > 0 Then
                _compared = _ordered.FirstOrDefault(Function(item) views.Any(Function(frame) frame.Contains(item.Location)) AndAlso
                    visible.Any(Function(regionBox) regionBox.Contains(item.Location)))
            End If
            DescribeValue()
            If pixels.Count = 0 Then Return False
            _layer = New GlowLayer()
            _layer.Create(hwnd, pixels)
            Return True
        End Function

        Private Function ViewKey() As System.String
            Dim key As New System.Text.StringBuilder()
            key.Append(Owner.Zoom).Append("|").Append(Owner.Width).Append("|").Append(Owner.Height)
            Dim windowPanes As Microsoft.Office.Interop.Excel.Panes = Owner.Panes
            For paneIndex As System.Int32 = 1 To windowPanes.Count
                Dim pane As Microsoft.Office.Interop.Excel.Pane = windowPanes.Item(paneIndex)
                Dim view = pane.VisibleRange
                key.Append("|").Append(view.Address).Append("|").Append(ScreenBox(pane, view).ToString())
            Next
            Return key.ToString()
        End Function

        Friend Function Tick(app As Microsoft.Office.Interop.Excel.Application, ByRef changed As System.Boolean) As System.Boolean
            Dim ms = _elapsed.ElapsedMilliseconds
            If ms >= 4000 Then Return False
            If _layer Is Nothing OrElse ms >= _checkAt Then
                If Not Current(app) Then Return False
                Dim hwnd = New System.IntPtr(CInt(Microsoft.VisualBasic.Interaction.CallByName(Owner, "Hwnd", Microsoft.VisualBasic.CallType.Get)))
                If Not app.Ready OrElse Not GlowLayer.CanPaint(hwnd) Then
                    If _firstArea = 0 AndAlso _waitForExcel < 10 Then
                        _waitForExcel += 1
                        Return True
                    End If
                    If Notice Is Nothing Then
                        Notice = New GlowNotice With {.summary = TotalText() & " · Show changes when Excel is ready."}
                        DescribeValue()
                        changed = True
                    End If
                    Return False
                End If
                If Owner.View <> Microsoft.Office.Interop.Excel.XlWindowView.xlNormalView Then
                    Notice = New GlowNotice With {.summary = TotalText() & " · Switch to Normal view to highlight."}
                    DescribeValue()
                    changed = True
                    Return False
                End If
                If _firstArea >= 0 OrElse _centreValue Then
                    If Not PositionView(app) Then Return True
                    If Not Current(app) Then Return False
                End If
                Dim key = ViewKey()
                If _layer Is Nothing OrElse key <> _viewKey Then
                    DropLayer()
                    _viewKey = key
                    changed = True
                    If Not Project(hwnd) OrElse Not Current(app) Then Return False
                    If Not _elapsed.IsRunning Then _elapsed.Start()
                End If
                _checkAt = ms + 120
            End If
            ' Match the preview: quick rise, steady fill, then a cosine fade.
            Dim amount = If(ms < 2800, System.Math.Min(1.0R, 0.15R + ms / 260.0R),
                (1.0R + System.Math.Cos(System.Math.PI * (ms - 2800) / 1200.0R)) / 2.0R)
            _layer.Fade(CByte(255 * amount))
            Return True
        End Function

        Private Sub DropLayer()
            Dim old = _layer
            _layer = Nothing
            If old IsNot Nothing Then old.Dispose()
        End Sub

        Friend Sub StopPainting()
            _elapsed.Reset()
            _viewKey = Nothing
            _checkAt = 0
            DropLayer()
        End Sub
    End Class

    ' A short-lived native popup owned by the exact Excel frame. It never
    ' activates, intercepts input, appears in Alt+Tab or creates a workbook shape.
    Private NotInheritable Class GlowLayer
        Inherits System.Windows.Forms.NativeWindow
        Implements System.IDisposable

        Private Const WsPopup As System.Int32 = &H80000000
        Private Const NoActivate As System.Int32 = &H8000000
        Private Const Layered As System.Int32 = &H80000
        Private Const Transparent As System.Int32 = &H20
        Private Const ToolWindow As System.Int32 = &H80
        Private Const UseAlpha As System.Int32 = 2
        Private Const ShowNoActivate As System.Int32 = 4

        <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
        Private Structure NativeRect
            Friend Left, Top, Right, Bottom As System.Int32
        End Structure

        <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential, Pack:=1)>
        Private Structure Blend
            Friend Operation, Flags, Opacity, Format As System.Byte
        End Structure

        Private Declare Auto Function IsWindowVisible Lib "user32.dll" (hwnd As System.IntPtr) As System.Boolean
        Private Declare Auto Function IsWindowEnabled Lib "user32.dll" (hwnd As System.IntPtr) As System.Boolean
        Private Declare Auto Function IsIconic Lib "user32.dll" (hwnd As System.IntPtr) As System.Boolean
        Private Declare Auto Function GetForegroundWindow Lib "user32.dll" () As System.IntPtr
        Private Declare Auto Function GetAncestor Lib "user32.dll" (hwnd As System.IntPtr, flags As System.UInt32) As System.IntPtr
        Private Declare Auto Function WindowFromPoint Lib "user32.dll" (ByVal location As System.Drawing.Point) As System.IntPtr
        Private Declare Auto Function GetClientRect Lib "user32.dll" (hwnd As System.IntPtr, ByRef area As NativeRect) As System.Boolean
        Private Declare Auto Function ClientToScreen Lib "user32.dll" (hwnd As System.IntPtr, ByRef location As System.Drawing.Point) As System.Boolean
        Private Declare Auto Function ShowWindow Lib "user32.dll" (hwnd As System.IntPtr, command As System.Int32) As System.Boolean
        Private Declare Auto Function CreateCompatibleDC Lib "gdi32.dll" (source As System.IntPtr) As System.IntPtr
        Private Declare Auto Function DeleteDC Lib "gdi32.dll" (dc As System.IntPtr) As System.Boolean
        Private Declare Auto Function SelectObject Lib "gdi32.dll" (dc As System.IntPtr, item As System.IntPtr) As System.IntPtr
        Private Declare Auto Function DeleteObject Lib "gdi32.dll" (item As System.IntPtr) As System.Boolean
        Private Declare Auto Function UpdateLayeredWindow Lib "user32.dll" (
            hwnd As System.IntPtr, screen As System.IntPtr, ByRef location As System.Drawing.Point, ByRef extent As System.Drawing.Size,
            dc As System.IntPtr, ByRef source As System.Drawing.Point, key As System.Int32, ByRef alpha As Blend, flags As System.Int32) As System.Boolean

        Private _dc, _bitmap, _original As System.IntPtr
        Private _location As System.Drawing.Point
        Private _extent As System.Drawing.Size
        Private _opacity As System.Int32 = -1

        Friend Shared Function CanPaint(hwnd As System.IntPtr) As System.Boolean
            Return Global.SharedLibrary.SharedLibrary.SharedMethods.IsWindowOnCurrentThread(hwnd) AndAlso
                IsWindowVisible(hwnd) AndAlso IsWindowEnabled(hwnd) AndAlso Not IsIconic(hwnd) AndAlso
                Global.SharedLibrary.SharedLibrary.SharedMethods.IsWindowInCurrentProcess(GetForegroundWindow())
        End Function

        Friend Shared Function GridBounds(hwnd As System.IntPtr, box As System.Drawing.Rectangle) As System.Drawing.Rectangle
            ' A floating chat may cover the corner. Sample another point in
            ' the same pane, never another Excel frame or a foreign process.
            For Each sample In {New System.Drawing.Point(box.Left + System.Math.Min(3, box.Width - 1), box.Top + System.Math.Min(3, box.Height - 1)),
                                New System.Drawing.Point(box.Left + box.Width \ 2, box.Top + box.Height \ 2)}
                Dim grid = WindowFromPoint(sample)
                Dim limits As NativeRect
                Dim origin As New System.Drawing.Point(0, 0)
                If grid <> System.IntPtr.Zero AndAlso GetAncestor(grid, 2UI) = hwnd AndAlso
                   GetClientRect(grid, limits) AndAlso ClientToScreen(grid, origin) Then
                    Return New System.Drawing.Rectangle(origin.X, origin.Y, limits.Right, limits.Bottom)
                End If
            Next
            Throw New System.InvalidOperationException("Excel could not confirm the worksheet viewport.")
        End Function

        Friend Sub Create(hwnd As System.IntPtr, boxes As System.Collections.Generic.List(Of System.Drawing.Rectangle))
            Dim outer = boxes(0)
            For Each box In boxes
                outer = System.Drawing.Rectangle.Union(outer, box)
            Next
            outer.Inflate(5, 5)
            If CLng(outer.Width) * outer.Height > 33554432L OrElse Not CanPaint(hwnd) Then Throw New System.InvalidOperationException("Check the Excel window.")
            _location = outer.Location
            _extent = outer.Size
            Dim style As New System.Windows.Forms.CreateParams With {
                .Parent = hwnd, .Style = WsPopup, .ExStyle = Layered Or Transparent Or NoActivate Or ToolWindow,
                .X = outer.Left, .Y = outer.Top, .Width = outer.Width, .Height = outer.Height}
            CreateHandle(style)
            Using image As New System.Drawing.Bitmap(outer.Width, outer.Height, System.Drawing.Imaging.PixelFormat.Format32bppPArgb)
                Using canvas = System.Drawing.Graphics.FromImage(image),
                      tint As New System.Drawing.SolidBrush(System.Drawing.Color.FromArgb(58, 255, 192, 12)),
                      halo As New System.Drawing.Pen(System.Drawing.Color.FromArgb(23, 255, 179, 0), 9.0F),
                      inner As New System.Drawing.Pen(System.Drawing.Color.FromArgb(47, 255, 172, 0), 5.0F),
                      rim As New System.Drawing.Pen(System.Drawing.Color.FromArgb(235, 228, 138, 0), 2.0F)
                    canvas.Clear(System.Drawing.Color.Transparent)
                    For Each box In boxes
                        Dim rect = box
                        rect.Offset(-outer.Left, -outer.Top)
                        ' Inset the edge to preserve Excel's own selection border.
                        If rect.Width > 6 AndAlso rect.Height > 6 Then rect.Inflate(-2, -2)
                        canvas.DrawRectangle(halo, rect)
                        canvas.DrawRectangle(inner, rect)
                        canvas.FillRectangle(tint, rect)
                        canvas.DrawRectangle(rim, rect)
                    Next
                End Using
                _bitmap = image.GetHbitmap(System.Drawing.Color.FromArgb(0))
            End Using
            _dc = CreateCompatibleDC(System.IntPtr.Zero)
            If _dc = System.IntPtr.Zero Then Throw New System.ComponentModel.Win32Exception()
            _original = SelectObject(_dc, _bitmap)
            If _original = System.IntPtr.Zero Then Throw New System.ComponentModel.Win32Exception()
        End Sub

        Friend Sub Fade(opacity As System.Byte)
            If Handle = System.IntPtr.Zero Then Throw New System.InvalidOperationException("The Excel window closed.")
            If _opacity = opacity Then Return
            Dim alpha As New Blend With {.Opacity = opacity, .Format = 1}
            Dim origin As New System.Drawing.Point(0, 0)
            If Not UpdateLayeredWindow(Handle, System.IntPtr.Zero, _location, _extent, _dc, origin, 0, alpha, UseAlpha) Then
                Throw New System.ComponentModel.Win32Exception()
            End If
            If _opacity < 0 Then ShowWindow(Handle, ShowNoActivate)
            _opacity = opacity
        End Sub

        Public Sub Dispose() Implements System.IDisposable.Dispose
            Try
                If Handle <> System.IntPtr.Zero Then DestroyHandle()
            Catch ex As System.Exception
                GlowTrace("Destroy", ex)
            Finally
                If _original <> System.IntPtr.Zero Then SelectObject(_dc, _original)
                If _dc <> System.IntPtr.Zero Then DeleteDC(_dc)
                If _bitmap <> System.IntPtr.Zero Then DeleteObject(_bitmap)
                _original = System.IntPtr.Zero
                _dc = System.IntPtr.Zero
                _bitmap = System.IntPtr.Zero
            End Try
        End Sub
    End Class
End Class
