' Part of "Red Ink for Excel"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: ThisAddIn.InkyAuto.vb
' Purpose: Coordinate live Excel reviews and apply verified spelling corrections.
' Architecture: Snapshot worksheet grants on the UI thread and track each correction independently.
' =============================================================================

' Each Excel window owns its review. No COM references cross the worker boundary.
Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    Private ReadOnly _sheetReviews As New System.Collections.Generic.List(Of SheetReviewPane)()

    Friend Sub ShowExcelAuto(Optional requested As Microsoft.Office.Interop.Excel.Window = Nothing)
        If HostWindowLifetimeToken.IsCancellationRequested Then Return
        Try
            If Not StartupCommandsAvailable Then
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Red Ink is still starting. Try again shortly.", "Inky Auto")
                Return
            End If
            If Not INIloaded Then InitializeConfig(False, False)
            If Not INIloaded OrElse GPTSetupError Then
                Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Check the Red Ink model settings before starting a review.", "Inky Auto")
                Return
            End If
            If INIValuesMissing() Then Return
            Dim window = If(requested, Application.ActiveWindow)
            If window Is Nothing Then Throw New System.InvalidOperationException()
            Dim sheet = TryCast(window.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
            If sheet Is Nothing Then Throw New System.InvalidOperationException()
            _sheetReviews.RemoveAll(Function(p) p.IsDisposed)
            Dim panel = _sheetReviews.Find(Function(p) p.Owns(window, sheet.Parent))
            If panel Is Nothing Then
                panel = New SheetReviewPane(Me, window, sheet)
                Try
                    panel.Open(sheet)
                    _sheetReviews.Add(panel)
                    AddHandler panel.Disposed, Sub() _sheetReviews.Remove(panel)
                Catch
                    panel.Release(False)
                    Throw
                End Try
            Else
                panel.Open(sheet)
            End If
            ' Keep the old tab until the new host has confirmed visibility.
            If chatForm IsNot Nothing AndAlso Not chatForm.IsDisposed Then panel.TakeOverFromChat(chatForm)
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("ExcelAuto.Open " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox("Open a worksheet and try Inky Auto again.", "Inky Auto")
        End Try
    End Sub

    Friend Shared Sub MatchExcelPaneWidth(source As Microsoft.Office.Tools.CustomTaskPane, target As Microsoft.Office.Tools.CustomTaskPane)
        Try
            If source Is Nothing OrElse target Is Nothing OrElse Not source.Visible OrElse Not target.Visible Then Return
            If source.DockPosition <> Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight OrElse
               target.DockPosition <> source.DockPosition Then Return
            If source.Width > 0 AndAlso source.Width <> target.Width Then target.Width = source.Width
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("ExcelAuto.Width " & ex.HResult.ToString("X8"))
        End Try
    End Sub

    Friend Sub ExcelChatShown(window As Microsoft.Office.Interop.Excel.Window, chat As Microsoft.Office.Tools.CustomTaskPane,
                              floating As System.Windows.Forms.Form)
        For Each review In _sheetReviews.ToArray()
            If Not review.IsDisposed AndAlso SameExcelWindow(review.OwnerWindow, window) Then review.YieldToChat(chat, floating)
        Next
    End Sub

    ' Passive notifications only. Do not select cells, handle keystrokes, change
    ' EnableEvents or run a review inside another subscriber's Excel event.
    Private Sub AutoCellsChanged(sheet As System.Object, target As Microsoft.Office.Interop.Excel.Range) Handles Application.SheetChange
        ForgetCellGlow(sheet)
        chatForm?.ObserveExcelChange(sheet)
        ObserveFreestyleChange(sheet)
        For Each panel In _sheetReviews.ToArray()
            If Not panel.Observes(sheet) Then Continue For
            Dim primary = SameExcelObject(panel.Target, sheet)
            panel.MarkChanged(If(primary, target, Nothing), Not primary)
        Next
    End Sub

    Private Sub AutoCalculated(sheet As System.Object) Handles Application.SheetCalculate
        For Each panel In _sheetReviews.ToArray()
            If panel.Observes(sheet) Then panel.MarkChanged(Nothing)
        Next
    End Sub

    Private Sub ReviewWindowActivated(book As Microsoft.Office.Interop.Excel.Workbook, window As Microsoft.Office.Interop.Excel.Window) Handles Application.WindowActivate
        For Each panel In _sheetReviews.ToArray()
            If panel.Owns(window, book) Then panel.Reenter()
        Next
    End Sub

    Private Sub ReviewSheetActivated(sheet As System.Object) Handles Application.SheetActivate
        For Each panel In _sheetReviews.ToArray()
            panel.Reenter()
        Next
    End Sub

    Private Sub AutoBookClosing(book As Microsoft.Office.Interop.Excel.Workbook, ByRef cancel As System.Boolean) Handles Application.WorkbookBeforeClose
        If cancel Then Return
        For Each panel In _sheetReviews.ToArray()
            If SameExcelObject(panel.Book, book) Then panel.Release(False)
        Next
    End Sub

    Private Sub StopExcelAuto() Handles Me.Shutdown
        For Each panel In _sheetReviews.ToArray()
            panel.Release(True)
        Next
        _sheetReviews.Clear()
    End Sub

    ' All changes go through the existing literal-cell writer and the same
    ' verified Excel undo stack as chat. Never write numeric or formula cells.
    Private Sub CorrectCells(sheet As Microsoft.Office.Interop.Excel.Worksheet, window As Microsoft.Office.Interop.Excel.Window,
                             changes As System.Collections.Generic.List(Of ExcelFinding), scope As Microsoft.Office.Interop.Excel.Range,
                             applied As System.Collections.Generic.HashSet(Of System.String), issues As CellWriteIssues)
        Dim stepInfo As New ChatUndoStep(sheet, checkCells:=True)
        Try
            For Each hint In changes
                Dim source = hint.Cell
                Try
                    If Not SameExcelWindow(Application.ActiveWindow, window) OrElse Application.ActiveSheet IsNot sheet OrElse
                       window.SelectedSheets.Count <> 1 OrElse Not Application.Ready OrElse sheet.Name <> source.SheetName Then
                        Throw New System.InvalidOperationException("Return to the reviewed worksheet, select one tab and retry.")
                    End If
                    If hint.Kind <> "spelling" OrElse hint.Replacement.Length = 0 OrElse Not source.IsText Then
                        Throw New System.InvalidOperationException("Review this suggestion again.")
                    End If
                    Dim cell As Microsoft.Office.Interop.Excel.Range = sheet.Range(source.Address)
                    ' A pinned selection can shift when the user inserts rows or columns.
                    If scope IsNot Nothing AndAlso (Not SameExcelObject(scope.Worksheet, sheet) OrElse
                       Application.Intersect(scope, cell) Is Nothing) Then Throw New System.InvalidOperationException("Select the original range and review it again.")
                    Dim protectedSheet = sheet.ProtectContents
                    If protectedSheet Then
                        Dim reason = CellWriteBlock(cell)
                        If reason.Length > 0 Then
                            issues.Add(source.Row, source.Column, reason)
                            Continue For
                        End If
                    End If
                    If CBool(cell.HasFormula) OrElse CBool(cell.MergeCells) OrElse CBool(cell.HasArray) OrElse cell.Hyperlinks.Count > 0 OrElse
                       Not System.String.Equals(TryCast(cell.Value2, System.String), source.Content, System.StringComparison.Ordinal) Then
                        issues.Add(source.Row, source.Column, "Check the original text. Auto can only correct unchanged plain text outside merges, links and formulas")
                        Continue For
                    End If
                    ' A whole-cell rewrite must never discard mixed character formatting.
                    Dim style = cell.Font
                    Dim formats As System.Object() = {style.Name, style.Size, style.Bold, style.Italic, style.Color,
                        style.Underline, style.Strikethrough, style.Subscript, style.Superscript}
                    If formats.Any(Function(part) part Is Nothing OrElse System.Convert.IsDBNull(part)) Then
                        issues.Add(source.Row, source.Column, "Edit this cell manually to preserve mixed character formatting")
                        Continue For
                    End If
                    Dim before As New ChatCellImage(cell)
                    Dim proposed = hint.Proposed()
                    Dim previousCount = stepInfo.Actions.Count
                    Try
                        before.WriteText(cell, proposed, protectedSheet)
                    Catch denied As System.Runtime.InteropServices.COMException When protectedSheet AndAlso denied.ErrorCode = &H800A03EC
                        If Not before.Unchanged(cell) Then Throw
                        System.Diagnostics.Trace.WriteLine("ExcelAuto.Write " & source.Address & " " & denied.ErrorCode.ToString("X8"))
                        issues.Add(source.Row, source.Column, "Excel refused the correction. Check the cell and its permissions")
                        Continue For
                    Finally
                        before.Record(cell, stepInfo, markCell:=False)
                    End Try
                    If CBool(cell.HasFormula) OrElse Not System.String.Equals(TryCast(cell.Value2, System.String),
                        proposed, System.StringComparison.Ordinal) Then Throw New System.InvalidOperationException("Check the text in Excel.")
                    applied.Add(source.Id)
                    If stepInfo.Actions.Count > previousCount Then stepInfo.Glow?.AddCell(cell, source.Content, proposed)
                Catch ex As System.Exception
                    Throw New System.InvalidOperationException("Stopped at " & source.Id & ". " & ex.Message, ex)
                End Try
            Next
        Finally
            If stepInfo.Actions.Count > 0 Then SaveChatStep(stepInfo)
        End Try
    End Sub

    Private NotInheritable Class SheetReviewPane
        Inherits System.Windows.Forms.UserControl

        Friend ReadOnly OwnerWindow As Microsoft.Office.Interop.Excel.Window
        Friend ReadOnly Book As Microsoft.Office.Interop.Excel.Workbook
        Friend Target As Microsoft.Office.Interop.Excel.Worksheet
        Private ReadOnly _host As ThisAddIn
        Private _pane As Microsoft.Office.Tools.CustomTaskPane
        Private _view As WordInkySurface
        Private ReadOnly _timer As New System.Windows.Forms.Timer() With {.Interval = 110}
        Private ReadOnly _on As System.Windows.Forms.CheckBox = Flag("On", True)
        Private ReadOnly _language As System.Windows.Forms.CheckBox = Flag("Spelling and grammar", True)
        Private ReadOnly _content As System.Windows.Forms.CheckBox = Flag("Data, logic and formulas", True)
        Private ReadOnly _whole As System.Windows.Forms.CheckBox = Flag("Entire worksheet", True)
        Private ReadOnly _idle As New System.Windows.Forms.NumericUpDown With {.Value = 3D, .Minimum = 0D, .Maximum = 300D, .Width = 62}
        Private ReadOnly _guidance As New System.Windows.Forms.TextBox With {.Multiline = True, .MaxLength = 1440, .Height = 54, .Width = 240}
        Private ReadOnly _native As New System.Windows.Forms.TableLayoutPanel With {.Dock = System.Windows.Forms.DockStyle.Fill, .ColumnCount = 1, .RowCount = 4}
        Private ReadOnly _buttons As New System.Windows.Forms.FlowLayoutPanel With {.AutoSize = True, .Dock = System.Windows.Forms.DockStyle.Fill}
        Private ReadOnly _options As New System.Windows.Forms.FlowLayoutPanel With {.AutoSize = True, .Dock = System.Windows.Forms.DockStyle.Fill, .Visible = False}
        Private ReadOnly _state As New System.Windows.Forms.Label With {.Dock = System.Windows.Forms.DockStyle.Fill, .Height = 60, .AutoEllipsis = True, .Padding = New System.Windows.Forms.Padding(6)}
        Private ReadOnly _list As New System.Windows.Forms.FlowLayoutPanel With {.AutoScroll = True, .Dock = System.Windows.Forms.DockStyle.Fill, .FlowDirection = System.Windows.Forms.FlowDirection.TopDown, .WrapContents = False}
        Private ReadOnly _pauseButton As System.Windows.Forms.Button = ActionButton("Pause")
        Private ReadOnly _allButton As System.Windows.Forms.Button = ActionButton("Accept all spelling")
        Private ReadOnly _glowButtons As New GlowButtons(Sub(key) Command(key, Nothing))
        Private ReadOnly _moreButton As System.Windows.Forms.Button = ActionButton("Show more")
        Private _started, _closing, _paused, _settings, _applying, _ticking, _refresh, _forced, _dirty, _recalculated As System.Boolean
        Private _recalcDuringRead As System.Boolean
        Private _due As System.DateTime
        Private _scope As Microsoft.Office.Interop.Excel.Range
        Private _firstRow, _firstColumn, _lastRow, _lastColumn, _chunkRows, _chunkCols As System.Int32
        Private _nextRow, _nextColumn As System.Int32
        Private _touched As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
        Private _chunks As New System.Collections.Generic.Dictionary(Of System.Int64, ExcelReviewCell())()
        Private _formulaChunks As New System.Collections.Generic.HashSet(Of System.Int64)()
        Private _previous As New System.Collections.Generic.Dictionary(Of System.String, ExcelReviewCell)(System.StringComparer.Ordinal)
        Private _current As New System.Collections.Generic.Dictionary(Of System.String, ExcelReviewCell)(System.StringComparer.Ordinal)
        Private _dueLanguage, _dueContent As ExcelReviewCell()
        Private _work As System.Threading.Tasks.Task(Of ExcelAutoReview.Result)
        Private _cancel As System.Threading.CancellationTokenSource
        Private _proofing As System.Boolean
        Private _progress As ExcelAutoReview.ReviewProgress
        Private _batchStart, _lastCompleted As System.Int32
        Private _proofDone, _proofCount, _deepDone, _problemCount As System.Int32
        Private _summary As System.String = ""
        Private _notice As System.String = ""
        Private _actionIssue As System.String = ""
        Private _inputPermissions As System.String = ""
        Private _limited As System.Boolean
        Private _hints As New System.Collections.Generic.List(Of ExcelFinding)()
        Private ReadOnly _ignored As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
        Private _serial, _revision As System.Int32
        Private _page As System.Int32 = 24

        Private Shared Function Flag(caption As System.String, initial As System.Boolean) As System.Windows.Forms.CheckBox
            Return New System.Windows.Forms.CheckBox With {.Text = caption, .Checked = initial, .AutoSize = True}
        End Function

        Private Shared Function ActionButton(caption As System.String) As System.Windows.Forms.Button
            Return New System.Windows.Forms.Button With {.Text = caption, .AutoSize = True, .FlatStyle = System.Windows.Forms.FlatStyle.System}
        End Function

        Private Sub AddAction(caption As System.String, key As System.String)
            Dim button = ActionButton(caption)
            AddHandler button.Click, Sub() Command(key, Nothing)
            _buttons.Controls.Add(button)
        End Sub

        Friend Sub New(host As ThisAddIn, window As Microsoft.Office.Interop.Excel.Window, sheet As Microsoft.Office.Interop.Excel.Worksheet)
            _host = host
            OwnerWindow = window
            Book = DirectCast(sheet.Parent, Microsoft.Office.Interop.Excel.Workbook)
            Target = sheet
            Dock = System.Windows.Forms.DockStyle.Fill
            _native.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100))
            For i As System.Int32 = 0 To 2
                _native.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
            Next
            _native.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100))
            _native.Controls.Add(_buttons, 0, 0)
            _native.Controls.Add(_options, 0, 1)
            _native.Controls.Add(_state, 0, 2)
            _native.Controls.Add(_list, 0, 3)
            Controls.Add(_native)
            _buttons.Controls.Add(_on)
            _buttons.Controls.Add(_whole)
            AddAction("Review all", "reviewAll")
            _buttons.Controls.Add(_pauseButton)
            AddAction("Settings", "settings")
            AddAction("Chat", "talk")
            AddAction("Clear hints", "clearHints")
            _buttons.Controls.Add(_allButton)
            _buttons.Controls.Add(_moreButton)
            _buttons.Controls.Add(_glowButtons)
            _options.Controls.AddRange(New System.Windows.Forms.Control() {_language, _content, _compare,
                New System.Windows.Forms.Label With {.Text = "Typing pause (s)", .AutoSize = True}, _idle,
                New System.Windows.Forms.Label With {.Text = "Review priorities", .AutoSize = True}, _guidance})
            AddHandler _pauseButton.Click, Sub() Command("pause", Nothing)
            AddHandler _allButton.Click, Sub() Command("apply", Nothing)
            AddHandler _moreButton.Click, Sub() Command("moreHints", Nothing)
            AddHandler _timer.Tick, AddressOf Tick
            AddHandler _on.CheckedChanged, AddressOf Toggle
            AddHandler _language.CheckedChanged, AddressOf Toggle
            AddHandler _compare.CheckedChanged, AddressOf Toggle
            AddHandler _guidance.TextChanged, Sub() _settingsChanged = True
            AddHandler _idle.ValueChanged, Sub() _settingsChanged = True
            AddHandler _content.CheckedChanged, AddressOf Toggle
            AddHandler _whole.CheckedChanged, AddressOf Toggle
            AddHandler _list.SizeChanged, Sub() ResizeTiles()
            Try
                _view = New WordInkySurface(Me, _native, AddressOf Presentation, AddressOf Command, "Excel.Review", "Loading Inky Auto…")
                _view.Bind("on", _on)
                _view.Bind("rest", _whole)
                _view.Bind("typeLanguage", _language)
                _view.Bind("content", _content)
                _view.Bind("compare", _compare)
                _view.CanRebuildFromNative = True
                _view.StartupAvailable = Function() ThisAddIn.StartupCommandsAvailable
                AddHandler _view.Connected, Sub() PublishCards()
                AddHandler _view.DisplayChanged, Sub() PublishCards()
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("ExcelAuto.Classic " & ex.GetType().Name)
                If _view IsNot Nothing Then _view.RestoreClassic(ex)
            End Try
        End Sub

        Private _chatPane As Microsoft.Office.Tools.CustomTaskPane
        Private _chatControl As System.Windows.Forms.Control
        Private _chatWindow As System.Windows.Forms.Form
        Private _switching As System.Boolean
        Private _blocked As System.Boolean

        Friend Function Owns(window As Microsoft.Office.Interop.Excel.Window, workbook As System.Object) As System.Boolean
            Return Not _closing AndAlso SameExcelObject(Book, workbook) AndAlso SameExcelWindow(OwnerWindow, window)
        End Function

        Private Function ReviewOpen() As System.Boolean
            If _closing OrElse _pane Is Nothing Then Return False
            Return _pane.Visible OrElse (_chatPane IsNot Nothing AndAlso _chatPane.Visible) OrElse
                (_chatWindow IsNot Nothing AndAlso Not _chatWindow.IsDisposed AndAlso _chatWindow.Visible)
        End Function

        Private Sub ReleaseChat()
            Dim previous = _chatPane
            _chatPane = Nothing
            If _chatControl IsNot Nothing Then
                RemoveHandler _chatControl.Disposed, AddressOf CoverChanged
                _chatControl = Nothing
            End If
            If _chatWindow IsNot Nothing Then
                RemoveHandler _chatWindow.VisibleChanged, AddressOf CoverChanged
                _chatWindow = Nothing
            End If
            If previous IsNot Nothing Then
                Try
                    RemoveHandler previous.VisibleChanged, AddressOf CoverChanged
                Catch ex As System.Exception
                    ' Excel may have disposed its pane before raising Control.Disposed.
                    System.Diagnostics.Trace.WriteLine("ExcelAuto.ReleaseChat " & ex.HResult.ToString("X8"))
                End Try
            End If
        End Sub

        Private Sub CoverChanged(sender As System.Object, e As System.EventArgs)
            If _closing OrElse _switching Then Return
            Try
                If sender IsNot _chatPane AndAlso sender IsNot _chatControl AndAlso sender IsNot _chatWindow Then Return
                If sender Is _chatPane AndAlso _chatPane.Visible Then Return
                If sender Is _chatWindow AndAlso Not _chatWindow.IsDisposed AndAlso _chatWindow.Visible Then Return
                ReleaseChat()
                If _pane.Visible Then Return
            Catch ex As System.Exception
                ReleaseChat()
                System.Diagnostics.Trace.WriteLine("ExcelAuto.ChatClosed " & ex.HResult.ToString("X8"))
            End Try
            StopWork()
            _timer.Stop()
        End Sub

        Friend Sub YieldToChat(chat As Microsoft.Office.Tools.CustomTaskPane, floatingChat As System.Windows.Forms.Form)
            If _closing OrElse _pane Is Nothing OrElse Not ReviewOpen() Then Return
            If chat Is Nothing AndAlso floatingChat Is Nothing Then Return
            _switching = True
            Try
                MatchExcelPaneWidth(_pane, chat)
                ReleaseChat()
                _chatPane = chat
                _chatWindow = floatingChat
                If chat IsNot Nothing Then
                    AddHandler chat.VisibleChanged, AddressOf CoverChanged
                    _chatControl = chat.Control
                Else
                    AddHandler floatingChat.VisibleChanged, AddressOf CoverChanged
                    _chatControl = floatingChat
                End If
                AddHandler _chatControl.Disposed, AddressOf CoverChanged
                _pane.Visible = False
            Finally
                _switching = False
            End Try
        End Sub

        Friend Sub TakeOverFromChat(form As frmAIChat)
            form.YieldToReview(OwnerWindow, _pane)
        End Sub

        Friend Sub Open(sheet As Microsoft.Office.Interop.Excel.Worksheet)
            Dim running = ReviewOpen()
            If _pane Is Nothing Then
                Dim container As New ExcelReviewHost()
                container.Controls.Add(Me)
                _pane = _host.CustomTaskPanes.Add(container, "Inky Auto", OwnerWindow)
                Global.SharedLibrary.SharedLibrary.InkyDisplay.TrackPane(container, _pane)
                _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight
                _pane.Width = System.Math.Max(335, CInt(390 * DeviceDpi / 96))
                AddHandler _pane.VisibleChanged, AddressOf Visibility
                AddHandler _pane.DockPositionChanged, AddressOf DockChanged
            End If
            _name = sheet.Name
            _switching = True
            Try
                _pane.Visible = True
                If Not _pane.Visible Then Throw New System.InvalidOperationException("Excel did not show the review pane.")
                ReleaseChat()
            Finally
                _switching = False
            End Try
            If Not _started Then
                _started = True
                _view?.Start()
            End If
            If Not SameExcelObject(Target, sheet) Then
                ChangeSheet(sheet)
            ElseIf Not running Then
                If Not _whole.Checked AndAlso _scope Is Nothing Then CaptureSelection()
                Schedule(False)
            ElseIf _dirty AndAlso _on.Checked AndAlso Not _paused Then
                _timer.Start()
            End If
            RefreshGlow()
            PublishCards()
        End Sub

        Private Sub Visibility(sender As System.Object, e As System.EventArgs)
            If _closing OrElse _switching Then Return
            If _pane.Visible Then
                ReleaseChat()
                If Not _timer.Enabled Then Schedule(False)
            ElseIf Not ReviewOpen() Then
                StopWork()
                _timer.Stop()
            End If
        End Sub

        Private Sub DockChanged(sender As System.Object, e As System.EventArgs)
            If _closing Then Return
            _view?.SetClassicDock(If(Floating(), "Dock in Excel", "Undock"))
            _view?.RefreshView()
        End Sub

        Private Function Floating() As System.Boolean
            Return _pane IsNot Nothing AndAlso _pane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionFloating
        End Function

        Friend Sub Release(shutdown As System.Boolean)
            If _closing Then Return
            _closing = True
            ReleaseChat()
            StopWork()
            _timer.Stop()
            Try
                If _pane IsNot Nothing Then
                    RemoveHandler _pane.VisibleChanged, AddressOf Visibility
                    RemoveHandler _pane.DockPositionChanged, AddressOf DockChanged
                    If Not shutdown Then _host.CustomTaskPanes.Remove(_pane)
                End If
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("ExcelAuto.Close " & ex.GetType().Name)
            Finally
                If Not IsDisposed Then Dispose()
            End Try
        End Sub

        Protected Overrides Sub Dispose(disposing As System.Boolean)
            If disposing AndAlso Not IsDisposed Then
                _closing = True
                ReleaseChat()
                StopWork()
                _timer.Dispose()
            End If
            MyBase.Dispose(disposing)
        End Sub

        Private Sub StopWork()
            _nextRow = 0
            ' A cancelled partial result cannot become the completed baseline
            ' just because the user subsequently reverted the latest change.
            If _work IsNot Nothing AndAlso Not _closing Then _forced = True
            _dueLanguage = Nothing
            _dueContent = Nothing
            If _cancel Is Nothing Then Return
            Dim old = _cancel
            _cancel = Nothing
            old.Cancel()
            If _work Is Nothing Then
                old.Dispose()
                Return
            End If
            Dim cleanup = _work.ContinueWith(Sub(done)
                                                If done.IsFaulted Then System.Diagnostics.Trace.WriteLine("ExcelAuto.Cancel " & done.Exception.GetType().Name)
                                                old.Dispose()
                                            End Sub, System.Threading.Tasks.TaskScheduler.Default)
            _work = Nothing
        End Sub

        ' The pane belongs to an Excel window. Read that window's worksheet,
        ' even while the keyboard is in a WebView or a different window is active.
        ' Commands which move the selection or write still require the active target.
        Private Function ReviewSheet() As Microsoft.Office.Interop.Excel.Worksheet
            Dim sheet = TryCast(OwnerWindow.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
            If sheet Is Nothing OrElse Not SameExcelObject(sheet.Parent, Book) Then Return Nothing
            Return sheet
        End Function

        Private Function ActiveSheet() As Microsoft.Office.Interop.Excel.Worksheet
            If Not Owns(_host.Application.ActiveWindow, _host.Application.ActiveWorkbook) Then Return Nothing
            Dim sheet = ReviewSheet()
            If Not SameExcelObject(sheet, _host.Application.ActiveSheet) Then Return Nothing
            Return sheet
        End Function

        ' Don't cancel a worker or lose its queue when Excel is temporarily busy.
        Private Sub WaitForEditor(message As System.String)
            _blocked = True
            _timer.Interval = 550
            If _summary <> message Then Status(message)
            _timer.Start()
        End Sub

        Private Sub ContinueAfterWait()
            _timer.Interval = 110
            If Not _blocked Then Return
            _blocked = False
            If _work IsNot Nothing Then
                Progress()
            Else
                Status("Reading cells…")
            End If
        End Sub

        Private Sub ChangeSheet(sheet As Microsoft.Office.Interop.Excel.Worksheet)
            StopWork()
            Target = sheet
            ReportCorrection("")
            _name = sheet.Name
            ' Changing worksheets alone never authorises a new selection.
            _scope = Nothing
            _sheets.Clear()
            _sourceNames.Clear()
            _bounds.Clear()
            _layout = ""
            _previous.Clear()
            _current.Clear()
            _recalculated = False
            _represented = 0
            _limited = False
            _problemCount = 0
            _chunks.Clear()
            _formulaChunks.Clear()
            _touched.Clear()
            _ignored.Clear()
            _hints.Clear()
            _page = 24
            _notice = ""
            _proofDone = 0
            _proofCount = 0
            _deepDone = 0
            Schedule(False)
            PublishCards()
        End Sub

        Private Sub CaptureSelection()
            _scope = Nothing
            If _whole.Checked Then Return
            ' Pin the range at the user's command. The idle delay applies to the
            ' data read, never to the choice of which cells may be sent.
            Try
                Dim selected = TryCast(OwnerWindow.Selection, Microsoft.Office.Interop.Excel.Range)
                If selected IsNot Nothing AndAlso SameExcelObject(selected.Worksheet, Target) AndAlso selected.Areas.Count = 1 Then _scope = selected
            Catch ex As System.Runtime.InteropServices.COMException
                ' BeginRead will request an explicit selection rather than guess.
                System.Diagnostics.Trace.WriteLine("ExcelAuto.Selection " & ex.HResult.ToString("X8"))
            End Try
        End Sub

        Private Sub Toggle(sender As System.Object, e As System.EventArgs)
            If _closing Then Return
            Try
                If sender Is _whole OrElse sender Is _compare Then
                    ChangeSheet(Target)
                    CaptureSelection()
                End If
                If sender Is _on Then
                    _paused = False
                    ReportCorrection("")
                End If
                Schedule(False, True)
                PublishCards()
            Catch ex As System.Exception
                Problem(ex, "Select a single rectangular range and choose Review all.")
            End Try
        End Sub

        Private Sub Schedule(immediate As System.Boolean, Optional force As System.Boolean = False)
            If _closing Then Return
            StopWork()
            _dirty = True
            _forced = _forced OrElse force
            _refresh = True
            _blocked = False
            _timer.Interval = 110
            _due = System.DateTime.UtcNow.AddSeconds(If(immediate, 0, CInt(_idle.Value)))
            If _on.Checked AndAlso Not _paused AndAlso ReviewOpen() Then
                _timer.Start()
                Status(If(immediate OrElse _idle.Value = 0D, "Reading cells…", "Review starts after the typing pause"))
            Else
                _timer.Stop()
                Status(If(_paused, "Paused", "Off"))
            End If
        End Sub

        Friend Function Observes(sheet As System.Object) As System.Boolean
            Return Not _closing AndAlso (SameExcelObject(Target, sheet) OrElse (_whole.Checked AndAlso _compare.Checked AndAlso
                _sheets.Exists(Function(item) SameExcelObject(item, sheet))))
        End Function

        Friend Sub MarkChanged(area As Microsoft.Office.Interop.Excel.Range, Optional otherSheet As System.Boolean = False)
            If _closing OrElse _applying OrElse Not _on.Checked OrElse _paused OrElse IsDisposed Then Return
            Try
                If Not ReviewOpen() Then Return
                If otherSheet Then
                    _refresh = True
                ElseIf area Is Nothing Then
                    If _nextRow > 0 Then
                        _recalcDuringRead = True
                        Return
                    End If
                    If _formulaChunks.Count = 0 OrElse _recalculated Then Return
                    If _work IsNot Nothing Then
                        _recalculated = True
                        Return
                    End If
                    _recalculated = True
                ElseIf Not _refresh AndAlso area.Areas.Count = 1 AndAlso _touched.Count < 128 Then
                    _touched.Add(New System.Drawing.Rectangle(area.Column, area.Row, area.Columns.Count, area.Rows.Count))
                Else
                    _refresh = True
                End If
                If _nextRow > 0 OrElse _work IsNot Nothing OrElse _dueContent IsNot Nothing Then _refresh = True
                StopWork()
                _dirty = True
                _due = System.DateTime.UtcNow.AddSeconds(CInt(_idle.Value))
                _timer.Start()
                ' Defer control updates as well as range reads to the timer.
                ' SheetChange can run inside another add-in's COM call.
            Catch ex As System.Exception
                StopWork()
                _refresh = True
                _dirty = True
                _due = System.DateTime.UtcNow.AddSeconds(CInt(_idle.Value))
                _timer.Start()
                System.Diagnostics.Trace.WriteLine("ExcelAuto.Notify " & ex.GetType().Name)
            End Try
        End Sub

        Private ReadOnly _sourceNames As New System.Collections.Generic.List(Of System.String)()
        Private ReadOnly _compare As System.Windows.Forms.CheckBox = Flag("Compare visible worksheets", False)
        Private ReadOnly _sheets As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Worksheet)()
        Private ReadOnly _bounds As New System.Collections.Generic.List(Of System.Drawing.Rectangle)()
        Private _reading As System.Int32
        Private _layout As System.String = ""
        Private _automaticRetries As System.Int32
        Private _sparse, _compact As System.Boolean
        Private _retained As System.Int32
        Private _characters As System.Int64
        Private _represented As System.Int64
        Private _checkedUntil As System.Int32

        Friend Sub Reenter()
            If _closing OrElse Not _on.Checked OrElse _paused OrElse _switching Then Return
            Try
                If Not ReviewOpen() Then Return
                Dim sheet = ReviewSheet()
                If sheet Is Nothing Then
                    If Not _timer.Enabled Then Schedule(False)
                    Return
                End If
                If Not SameExcelObject(Target, sheet) Then
                    ChangeSheet(sheet)
                ElseIf _compare.Checked AndAlso _whole.Checked AndAlso Not _timer.Enabled Then
                    Schedule(False)
                ElseIf _dirty OrElse _work IsNot Nothing OrElse _nextRow > 0 Then
                    _timer.Start()
                End If
            Catch ex As System.Exception
                System.Diagnostics.Trace.WriteLine("ExcelAuto.Activate " & ex.GetType().Name)
            End Try
        End Sub

        Private Function BeginRead() As System.Boolean
            If Not _whole.Checked AndAlso (_scope Is Nothing OrElse _scope.Areas.Count <> 1 OrElse Not SameExcelObject(_scope.Worksheet, Target)) Then
                _scope = Nothing
                _hints.Clear()
                _previous.Clear()
                PublishCards()
                Status("Select a range and choose Review all.")
                Return False
            End If
            _sheets.Clear()
            _sourceNames.Clear()
            _bounds.Clear()
            _sheets.Add(Target)
            If _whole.Checked AndAlso _compare.Checked Then
                For Each sheet As Microsoft.Office.Interop.Excel.Worksheet In Book.Worksheets
                    If Not SameExcelObject(sheet, Target) AndAlso sheet.Visible = Microsoft.Office.Interop.Excel.XlSheetVisibility.xlSheetVisible Then _sheets.Add(sheet)
                Next
            End If
            Dim layout As New System.Text.StringBuilder()
            Dim total As System.Int64 = 0
            For Each sheet In _sheets
                _sourceNames.Add(sheet.Name)
                Dim data As Microsoft.Office.Interop.Excel.Range = sheet.UsedRange
                If Not _whole.Checked Then data = _host.Application.Intersect(data, _scope)
                If data Is Nothing Then
                    _hints.Clear()
                    _previous.Clear()
                    PublishCards()
                    Status("No used cells in this selection.")
                    Return False
                End If
                Dim bounds As New System.Drawing.Rectangle(data.Column, data.Row, data.Columns.Count, data.Rows.Count)
                total += CLng(bounds.Width) * bounds.Height
                _bounds.Add(bounds)
                layout.Append(sheet.Name).Append(Microsoft.VisualBasic.vbNullChar).Append(bounds.ToString())
            Next
            _sparse = total > 2097152
            _compact = total > 32768
            If _sparse AndAlso _touched.Count > 0 Then _refresh = True
            If _refresh OrElse layout.ToString() <> _layout Then
                _layout = layout.ToString()
                _retained = 0
                _characters = 0
                _chunks.Clear()
                _formulaChunks.Clear()
                _refresh = True
            End If
            _reading = 0
            _recalcDuringRead = False
            StartSheet()
            Return True
        End Function

        Private Sub StartSheet()
            Dim bounds = _bounds(_reading)
            _firstRow = bounds.Top
            _checkedUntil = 0
            _firstColumn = bounds.Left
            _lastRow = bounds.Bottom - 1
            _lastColumn = bounds.Right - 1
            _chunkCols = System.Math.Min(8192, bounds.Width)
            _chunkRows = 8192 \ _chunkCols
            _nextRow = _firstRow
            _nextColumn = _firstColumn
        End Sub

        Private Shared Function Element(values As System.Object, i As System.Int32, j As System.Int32, multiple As System.Boolean) As System.Object
            Dim grid = TryCast(values, System.Array)
            If grid IsNot Nothing AndAlso grid.Rank = 2 Then Return grid.GetValue(grid.GetLowerBound(0) + i, grid.GetLowerBound(1) + j)
            If multiple Then Throw New System.IO.InvalidDataException("Incomplete Excel range.")
            Return values
        End Function

        Private Sub ReadChunk()
            ' UsedRange can extend to the final Excel row because of formatting.
            ' Probe large row groups in Excel first. Only materialise populated groups.
            If _sparse AndAlso _refresh AndAlso _nextColumn = _firstColumn AndAlso _nextRow > _checkedUntil Then
                Dim span = System.Math.Max(_chunkRows, (1048576 \ (_lastColumn - _firstColumn + 1) \ _chunkRows) * _chunkRows)
                _checkedUntil = System.Math.Min(_lastRow, _nextRow + span - 1)
                Dim block = _sheets(_reading).Range(ExcelReviewCell.A1(_nextRow, _firstColumn) & ":" & ExcelReviewCell.A1(_checkedUntil, _lastColumn))
                If _host.Application.WorksheetFunction.CountA(block) = 0 Then
                    _nextRow = _checkedUntil + 1
                    AdvanceSheet()
                    Return
                End If
            End If
            Dim rows = System.Math.Min(_chunkRows, _lastRow - _nextRow + 1)
            Dim cols = System.Math.Min(_chunkCols, _lastColumn - _nextColumn + 1)
            Dim key As System.Int64 = (CLng(_reading) * 1048576L + _nextRow - 1) * 16384L + _nextColumn
            Dim region As New System.Drawing.Rectangle(_nextColumn, _nextRow, cols, rows)
            If _refresh OrElse (Not _sparse AndAlso Not _chunks.ContainsKey(key)) OrElse (_recalculated AndAlso _formulaChunks.Contains(key)) OrElse
                    (_reading = 0 AndAlso _touched.Exists(Function(rect) rect.IntersectsWith(region))) Then
                Dim sheet = _sheets(_reading)
                Dim name = sheet.Name
                Dim part = sheet.Range(ExcelReviewCell.A1(_nextRow, _nextColumn) & ":" & ExcelReviewCell.A1(_nextRow + rows - 1, _nextColumn + cols - 1))
                Dim values As System.Object = part.Value2
                Dim formulas As System.Object = part.Formula
                Dim relative As System.Object = part.FormulaR1C1
                Dim captured As New System.Collections.Generic.List(Of ExcelReviewCell)()
                Dim multiple = rows * cols > 1
                Dim formulaFound As System.Boolean = False
                For i As System.Int32 = 0 To rows - 1
                    For j As System.Int32 = 0 To cols - 1
                        Dim value = Element(values, i, j, multiple)
                        Dim expr = Element(formulas, i, j, multiple)
                        If value Is Nothing AndAlso expr Is Nothing Then Continue For
                        Dim cell As New ExcelReviewCell(_nextRow + i, _nextColumn + j, value, expr, name, Element(relative, i, j, multiple))
                        If cell.Content.Length = 0 AndAlso cell.Formula.Length = 0 Then Continue For
                        captured.Add(cell)
                        If cell.Formula.Length > 0 Then formulaFound = True
                    Next
                Next
                Dim retained = If(_compact AndAlso formulaFound, ExcelReviewCell.Compact(captured), captured.ToArray())
                Dim old As ExcelReviewCell() = Nothing
                If _chunks.TryGetValue(key, old) Then
                    _retained -= old.Length
                    _characters -= SizeOfCells(old)
                End If
                _retained += retained.Length
                _characters += SizeOfCells(retained)
                If _retained > 250000 OrElse _characters > 32000000L Then
                    _chunks.Clear()
                    _refresh = True
                    _hints.Clear()
                    PublishCards()
                    _nextRow = 0
                    _timer.Stop()
                    _dirty = True
                    Status("Select a smaller area.", "More than 250,000 distinct cells or 32 million characters remain after grouping formulas. Disable the workbook comparison or select a range.", True)
                    Return
                End If
                _chunks(key) = retained
                If formulaFound Then
                    _formulaChunks.Add(key)
                Else
                    _formulaChunks.Remove(key)
                End If
            End If
            _nextColumn += cols
            If _nextColumn <= _lastColumn Then Return
            _nextColumn = _firstColumn
            _nextRow += rows
            AdvanceSheet()
        End Sub

        Private Shared Function SizeOfCells(cells As ExcelReviewCell()) As System.Int64
            Return cells.Sum(Function(c) CLng(c.Content.Length) + c.Formula.Length + c.RelativeFormula.Length + c.Pattern.Length)
        End Function

        Private Sub AdvanceSheet()
            If _nextRow <= _lastRow Then Return
            _reading += 1
            If _reading < _sheets.Count Then
                StartSheet()
            Else
                _nextRow = 0
            End If
        End Sub

        Private Sub FinishRead()
            _refresh = False
            _recalculated = False
            _touched.Clear()
            If _recalcDuringRead AndAlso _formulaChunks.Count > 0 Then
                ' Never publish or submit a mixture of pre- and post-calculation values.
                ' Keep the text chunks. The next pass reads only the formula chunks.
                _dirty = True
                _recalculated = True
                _due = System.DateTime.UtcNow.AddSeconds(CInt(_idle.Value))
                Status("Refreshing recalculated cells…")
                Return
            End If
            _current = New System.Collections.Generic.Dictionary(Of System.String, ExcelReviewCell)(System.StringComparer.Ordinal)
            Dim proof As New System.Collections.Generic.List(Of ExcelReviewCell)()
            Dim all As New System.Collections.Generic.List(Of ExcelReviewCell)()
            _proofCount = 0
            _represented = 0
            Dim changed As System.Boolean = _forced
            Dim activeName = Target.Name
            For Each entry In _chunks.OrderBy(Function(pair) pair.Key)
                For Each cell In entry.Value
                    _current.Add(cell.Id, cell)
                    _represented += cell.Represented
                    Dim before As ExcelReviewCell = Nothing
                    Dim different = _forced OrElse Not _previous.TryGetValue(cell.Id, before) OrElse Not cell.Matches(before)
                    changed = changed OrElse different
                    If _language.Checked AndAlso cell.IsText AndAlso cell.SheetName = activeName Then
                        _proofCount += 1
                        If different Then proof.Add(cell)
                    End If
                    If _content.Checked Then all.Add(cell)
                Next
            Next
            If Not changed AndAlso _previous.Count = _current.Count Then
                _timer.Stop()
                Progress()
                Return
            End If
            _hints.RemoveAll(Function(h)
                                 Dim cell As ExcelReviewCell = Nothing
                                 Return _forced OrElse Not IsLanguageHint(h) OrElse Not _current.TryGetValue(h.Cell.Id, cell) OrElse Not cell.Matches(h.Cell)
                             End Function)
            _proofDone = _proofCount - proof.Count
            _deepDone = 0
            _problemCount = 0
            _limited = False
            _notice = ""
            _inputPermissions = InputPermissions()
            _dueLanguage = proof.ToArray()
            _dueContent = all.ToArray()
            PublishCards()
            NextReview()
        End Sub

        Private Shared Function IsLanguageHint(h As ExcelFinding) As System.Boolean
            Return h.Kind = "spelling" OrElse h.Kind = "grammar" OrElse h.Kind = "punctuation"
        End Function

        Private Function InputPermissions() As System.String
            Try
                If _bounds.Count = 0 OrElse Not Target.ProtectContents Then Return ""
                Dim bounds = _bounds(0)
                Dim probes As System.Int32 = 32
                Dim accessInfo = ChatTurn.ProtectionMap(Target, bounds.Top, bounds.Left, bounds.Height, bounds.Width, probes, 192)
                Dim address = ExcelReviewCell.A1(bounds.Top, bounds.Left) & ":" & ExcelReviewCell.A1(bounds.Bottom - 1, bounds.Right - 1)
                Dim data = New With {.sheet = Target.Name, .area = address, .inputs = If(accessInfo = "", "protected, individual permissions unknown", accessInfo)}
                Return """inputPermissions"":" & Newtonsoft.Json.JsonConvert.SerializeObject(data) & ","
            Catch ex As System.Runtime.InteropServices.COMException
                System.Diagnostics.Trace.WriteLine("ExcelAuto.Permissions " & ex.HResult.ToString("X8"))
                Return ""
            End Try
        End Function

        Private Function ReviewSourcesCurrent() As System.Boolean
            If Not SameExcelObject(ReviewSheet(), Target) OrElse _sheets.Count <> _sourceNames.Count Then Return False
            For i As System.Int32 = 0 To _sheets.Count - 1
                Dim sheet = _sheets(i)
                If sheet.Name <> _sourceNames(i) OrElse Not SameExcelObject(sheet.Parent, Book) OrElse
                    sheet.Visible <> Microsoft.Office.Interop.Excel.XlSheetVisibility.xlSheetVisible Then Return False
            Next
            Return True
        End Function

        Private Sub NextReview()
            If Not ReviewSourcesCurrent() Then
                _hints.Clear()
                Schedule(False, True)
                PublishCards()
                Return
            End If
            Dim batch As ExcelReviewCell()
            If _dueLanguage IsNot Nothing AndAlso _dueLanguage.Length > 0 Then
                _proofing = True
                batch = _dueLanguage
                _dueLanguage = Nothing
            ElseIf _dueContent IsNot Nothing AndAlso _dueContent.Length > 0 Then
                _proofing = False
                batch = _dueContent
                _dueContent = Nothing
            Else
                _previous = _current
                _forced = _problemCount > 0
                If _recalculated Then
                    _dirty = True
                    _due = System.DateTime.UtcNow.AddSeconds(CInt(_idle.Value))
                Else
                    _timer.Stop()
                End If
                Progress()
                Return
            End If
            Dim runtime = ThisAddIn._context
            Dim proofing = _proofing
            Dim priority = _guidance.Text
            Dim permissions = _inputPermissions
            Dim restricted = Not _whole.Checked OrElse (proofing AndAlso batch.Length <> _proofCount)
            _cancel = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(_host.HostWindowLifetimeToken)
            Dim cancellation = _cancel.Token
            Dim progressInfo As New ExcelAutoReview.ReviewProgress()
            _progress = progressInfo
            _batchStart = If(proofing, _proofDone, 0)
            _lastCompleted = 0
            _work = System.Threading.Tasks.Task.Run(Of ExcelAutoReview.Result)(
                Function() ExcelAutoReview.RunAsync(runtime, batch, proofing, priority, restricted, cancellation, progressInfo, permissions), cancellation)
            Progress()
        End Sub

        Private Sub Receive()
            If Not ReviewSourcesCurrent() OrElse _recalculated Then
                _hints.Clear()
                Schedule(False, True)
                PublishCards()
                Return
            End If
            Dim result = _work.GetAwaiter().GetResult()
            _work = Nothing
            _cancel.Dispose()
            _cancel = Nothing
            If _proofing Then
                _proofDone = _batchStart + result.Checked.Count
            Else
                _deepDone = result.Checked.Count
                _limited = result.Batches > 1
                If result.Compared Then _notice &= " Cross-check based on original cells selected from each batch."
            End If
            _problemCount += result.Failed
            If result.Notice <> "" Then _notice &= " " & result.Notice
            Dim keys As New System.Collections.Generic.HashSet(Of System.String)(_hints.Select(Function(h) h.Key()), System.StringComparer.Ordinal)
            For Each hint In result.Hints
                If _ignored.Contains(hint.Key()) OrElse Not keys.Add(hint.Key()) Then Continue For
                _serial += 1
                hint.Serial = _serial
                _hints.Add(hint)
            Next
            PublishCards()
            NextReview()
        End Sub

        Private Sub Tick(sender As System.Object, e As System.EventArgs)
            If _closing OrElse _applying OrElse _ticking OrElse _switching OrElse Not _on.Checked OrElse _paused OrElse (_settings AndAlso _settingsChanged) Then Return
            _ticking = True
            Try
                If Not ReviewOpen() OrElse _host.HostWindowLifetimeToken.IsCancellationRequested Then
                    StopWork()
                    _timer.Stop()
                    Return
                End If
                If System.DateTime.UtcNow < _due Then
                    If _dirty AndAlso Not _blocked AndAlso _summary <> "Review starts after the typing pause" Then Status("Review starts after the typing pause")
                    Return
                End If
                If _work IsNot Nothing AndAlso Not _work.IsCompleted Then
                    Dim completed = System.Threading.Volatile.Read(_progress.Completed)
                    If completed <> _lastCompleted Then
                        _lastCompleted = completed
                        If _proofing Then
                            _proofDone = _batchStart + completed
                        Else
                            _deepDone = completed
                            _limited = completed < _current.Count
                        End If
                        Progress()
                    End If
                    Return
                End If
                If Not _host.Application.Ready Then
                    WaitForEditor("Waiting for Excel to finish editing or calculating…")
                    Return
                End If
                Dim sheet = ReviewSheet()
                If sheet Is Nothing Then
                    WaitForEditor("Open a worksheet in this window to resume.")
                    Return
                End If
                ContinueAfterWait()
                If Not SameExcelObject(Target, sheet) Then
                    ChangeSheet(sheet)
                    Return
                End If
                If _work IsNot Nothing Then
                    If Not _work.IsCompleted Then Return
                    Receive()
                    Return
                End If
                If _dirty Then
                    _dirty = False
                    _name = sheet.Name
                    Status("Reading cells…")
                    If Not BeginRead() Then
                        _timer.Stop()
                        Return
                    End If
                    If _dirty OrElse _closing OrElse Not _timer.Enabled Then Return
                End If
                If _nextRow > 0 Then
                    Dim elapsed = System.Diagnostics.Stopwatch.StartNew()
                    Do
                        ReadChunk()
                    Loop While _nextRow > 0 AndAlso elapsed.ElapsedMilliseconds < 10 AndAlso Not _dirty
                    If _dirty OrElse _closing OrElse Not _timer.Enabled Then Return
                    If _nextRow = 0 Then
                        Dim live = ReviewSheet()
                        If _dirty OrElse _closing OrElse Not _timer.Enabled Then Return
                        If Not SameExcelObject(live, Target) Then
                            Schedule(False)
                            Return
                        End If
                        _automaticRetries = 0
                        FinishRead()
                    Else
                        Status("Reading " & _sheets(_reading).Name & "…")
                    End If
                End If
            Catch ex As System.Runtime.InteropServices.COMException When _automaticRetries < 3 OrElse
                    ex.HResult = &H800AC472 OrElse ex.HResult = &H80010001 OrElse ex.HResult = &H8001010A
                _automaticRetries = System.Math.Min(3, _automaticRetries + 1)
                System.Diagnostics.Trace.WriteLine("ExcelAuto.Deferred " & ex.HResult.ToString("X8"))
                If _closing OrElse IsDisposed Then Return
                If _work Is Nothing Then
                    _dirty = True
                    _refresh = True
                    _nextRow = 0
                End If
                _due = System.DateTime.UtcNow.AddSeconds(_automaticRetries)
                WaitForEditor("Excel is busy. Retrying automatically…")
            Catch ex As System.Exception
                Problem(ex, "Could not finish the review. Choose Review all to retry.")
            Finally
                _ticking = False
            End Try
        End Sub

        Private _detail As System.String = ""
        Private _name As System.String = ""
        Private _attention As System.Boolean
        Private _settingsChanged As System.Boolean

        Private Sub Progress()
            Dim text As New System.Collections.Generic.List(Of System.String)()
            If _language.Checked Then text.Add("Spelling " & _proofDone.ToString() & "/" & _proofCount.ToString())
            If _content.Checked Then text.Add("Content " & _deepDone.ToString() & "/" & _current.Count.ToString())
            If text.Count = 0 Then
                Status("Choose checks in Settings.")
                Return
            End If
            If _current.Count = 0 OrElse (Not _content.Checked AndAlso _proofCount = 0) Then
                Status(If(_current.Count = 0, "No populated cells in this scope.", "No text cells to check."))
                Return
            End If
            Dim info = If(_whole.Checked AndAlso _compare.Checked, _sheets.Count.ToString() & " visible sheets. Spelling on the current sheet. ", "")
            If _represented > _current.Count Then info &= _represented.ToString() & " populated cells. Repeated formula patterns grouped. Counts show review entries. "
            info &= If(_limited, "Content reviewed in batches. ", "") & _notice
            If _notice.Contains("Local checks only.") AndAlso _content.Checked Then
                text(text.Count - 1) = text.Last().Replace("Content ", "Local only ")
            ElseIf _limited OrElse _represented > _current.Count Then
                If text.Count > 0 AndAlso _content.Checked Then text(text.Count - 1) = text.Last().Replace("Content ", "Grouped ")
            End If
            If _work IsNot Nothing Then
                info = If(_proofing, "Checking spelling and grammar. ", "Checking data, logic and formulas. ") & info
            ElseIf _problemCount = 0 AndAlso _notice.Length = 0 Then
                info = "Review complete. " & info
            End If
            Status(System.String.Join(" · ", text), info.Trim(), _problemCount > 0 OrElse _notice.Contains("only."))
        End Sub

        Private Sub Problem(ex As System.Exception, message As System.String)
            System.Diagnostics.Trace.WriteLine("ExcelAuto.Review " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            StopWork()
            _timer.Stop()
            Status(message, message, True)
        End Sub

        Private Sub Status(text As System.String, Optional detail As System.String = "", Optional attention As System.Boolean = False)
            _summary = text
            _detail = If(detail.Length = 0, text, detail)
            _attention = attention
            RefreshNativeStatus()
            _view?.RefreshView()
        End Sub

        Private Function CountCaption() As System.String
            Return If(_page < _hints.Count, _page.ToString() & " of ", "") & _hints.Count.ToString() & If(_hints.Count = 1, " hint", " hints")
        End Function

        Friend Sub RefreshGlow()
            If _closing OrElse IsDisposed Then Return
            _glowButtons.Display(_host.GlowFor(OwnerWindow), Not _applying)
            _view?.RefreshView()
        End Sub

        Private Function Presentation() As System.Object
            Return New With {.mode = "review", .host = "Excel", .sheetReview = True, .name = _name, .floating = Floating(),
                .glow = _host.GlowFor(OwnerWindow),
                .onLabel = "On", .settings = _settings, .status = _summary, .canConfigure = True, .canClear = _hints.Count > 0,
                .progress = New With {.first = _summary, .second = "", .detail = _detail, .attention = _attention},
                .cardRevision = _revision, .spellingRevision = _revision, .count = CountCaption(), .moreHints = _hints.Count > _page,
                .pause = If(_paused, "Resume", "Pause"), .canPause = _on.Checked, .canReviewAll = _on.Checked AndAlso Not _paused,
                .reviewingAll = _forced AndAlso (_work IsNot Nothing OrElse _nextRow > 0),
                .apply = "Accept all spelling", .canApply = _allButton.Enabled AndAlso Not _applying, .reset = "Reset ignored hints",
                .canReset = _ignored.Count > 0, .idle = CInt(_idle.Value), .proof = 0, .deep = 0, .goal = "", .guidance = _guidance.Text,
                .models = "InkyAutoLight for cell text · InkyAuto for data and formulas"}
        End Function

        Private Sub PublishCards()
            If _closing OrElse IsDisposed Then Return
            _revision += 1
            RefreshNativeStatus()
            _allButton.Enabled = _on.Checked AndAlso _hints.Exists(Function(h) h.Replacement.Length > 0)
            _allButton.Visible = _allButton.Enabled
            _moreButton.Visible = _page < _hints.Count
            _pauseButton.Enabled = _on.Checked
            _pauseButton.Text = If(_paused, "Resume", "Pause")
            _compare.Enabled = _whole.Checked
            Dim cards As New System.Collections.Generic.List(Of System.Object)()
            Dim modern = _view IsNot Nothing AndAlso _view.Active
            Dim offset = -_list.AutoScrollPosition.Y
            _list.SuspendLayout()
            Try
                While _list.Controls.Count > 0
                    _list.Controls(0).Dispose()
                End While
                For Each hint In _hints.Take(_page)
                    Dim title = hint.Cell.Id & " · " & hint.Kind.ToUpperInvariant()
                    Dim lines As New System.Collections.Generic.List(Of System.Object)()
                    lines.Add(New System.Object() {New With {.text = title, .style = 1}})
                    lines.Add(New System.Object() {New With {.text = hint.Note, .style = 0}})
                    Dim captions As New System.Collections.Generic.List(Of System.String) From {"Show"}
                    If hint.Related IsNot Nothing Then captions.Add("Show " & hint.Related.Id)
                    If hint.Replacement <> "" Then
                        lines.Add(New System.Object() {New With {.text = hint.Quote, .style = 8}, New With {.text = " → ", .style = 0},
                            New With {.text = hint.Replacement, .style = 4}})
                        If _on.Checked Then captions.Add("Apply")
                    End If
                    captions.Add("Chat")
                    captions.Add("Ignore")
                    Dim commands As New System.Collections.Generic.List(Of System.Object)()
                    For Each caption In captions
                        Dim action As System.Int32 = CardCommand(hint, caption)
                        commands.Add(New With {.id = action, .caption = caption})
                    Next
                    cards.Add(New With {.id = hint.Serial, .lines = lines, .buttons = commands})
                    If Not modern Then AddTile(hint, title, captions)
                Next
            Finally
                If Not modern Then ResizeTiles()
                _list.ResumeLayout(True)
                If Not modern Then _list.AutoScrollPosition = New System.Drawing.Point(0, offset)
            End Try
            _view?.Post(New With {.cards = cards, .target = 0, .revision = _revision, .count = CountCaption(), .moreHints = _page < _hints.Count})
            _view?.RefreshView()
        End Sub

        Private Sub ResizeTiles()
            For Each tile As System.Windows.Forms.Control In _list.Controls
                Dim size As New System.Drawing.Size(System.Math.Max(140, _list.ClientSize.Width - 30), 0)
                tile.MaximumSize = size
                For Each part As System.Windows.Forms.Control In tile.Controls
                    part.MaximumSize = New System.Drawing.Size(size.Width - 22, 0)
                Next
            Next
        End Sub

        Private Sub AddTile(hint As ExcelFinding, title As System.String, captions As System.Collections.Generic.List(Of System.String))
            Dim tile As New System.Windows.Forms.FlowLayoutPanel With {.AutoSize = True, .Margin = New System.Windows.Forms.Padding(4),
                .BackColor = System.Drawing.SystemColors.Window, .FlowDirection = System.Windows.Forms.FlowDirection.TopDown,
                .Padding = New System.Windows.Forms.Padding(8), .WrapContents = False}
            tile.Controls.Add(New System.Windows.Forms.Label With {.AutoSize = True, .UseMnemonic = False, .Text = title, .ForeColor = System.Drawing.Color.Firebrick})
            tile.Controls.Add(New System.Windows.Forms.Label With {.AutoSize = True, .UseMnemonic = False, .Text = hint.Note &
                If(hint.Replacement.Length = 0, "", System.Environment.NewLine & hint.Quote & " → " & hint.Replacement)})
            Dim actions As New System.Windows.Forms.FlowLayoutPanel With {.AutoSize = True}
            For Each caption In captions
                Dim button = ActionButton(caption.Replace("&", "&&"))
                Dim action As System.Int32 = CardCommand(hint, caption)
                AddHandler button.Click, Sub() CardAction(action)
                actions.Controls.Add(button)
            Next
            tile.Controls.Add(actions)
            _list.Controls.Add(tile)
        End Sub

        ' Choose the closest legal scroll origin in worksheet points. Searching
        ' cell boundaries handles uneven sizes and hidden rows without walking
        ' the worksheet or reading any additional cell contents.
        Friend Shared Function CenteredStart(sheet As Microsoft.Office.Interop.Excel.Worksheet,
                                              vertical As System.Boolean, first As System.Int32, index As System.Int32,
                                              position As System.Double, space As System.Double) As System.Int32
            If index < first Then Return 0 ' This axis is frozen.
            If space <= 0 OrElse index = first Then Return index
            Dim ideal = position - space / 2.0R
            If ideal <= 0 Then Return first
            Dim best = index
            Dim distance = position - ideal
            Dim last = index - 1
            While first <= last
                Dim candidate = first + (last - first) \ 2
                Dim edge = sheet.Range(If(vertical, ExcelReviewCell.A1(candidate, 1), ExcelReviewCell.A1(1, candidate)))
                Dim delta = If(vertical, CDbl(edge.Top), CDbl(edge.Left)) - ideal
                If System.Math.Abs(delta) < distance OrElse (delta = -distance) Then
                    best = candidate
                    distance = System.Math.Abs(delta)
                End If
                If delta <= 0 Then
                    first = candidate + 1
                Else
                    last = candidate - 1
                End If
            End While
            Return best
        End Function

        Private Function ShowingCell(cell As Microsoft.Office.Interop.Excel.Range) As System.Boolean
            If _closing OrElse Not SameExcelObject(ActiveSheet(), cell.Worksheet) Then Return False
            Dim active = OwnerWindow.ActiveCell
            Return active IsNot Nothing AndAlso active.Row = cell.Row AndAlso active.Column = cell.Column
        End Function

        Private Sub CenterShownCell(cell As Microsoft.Office.Interop.Excel.Range)
            Try
                ' Goto can switch sheets and invoke other add-ins. Resolve the
                ' active pane after selection and respect any intervening change.
                If Not ShowingCell(cell) Then Return
                Dim pane = OwnerWindow.ActivePane
                Dim view = pane.VisibleRange
                Dim sheet = cell.Worksheet
                Dim area = cell.MergeArea
                Dim frozen = OwnerWindow.FreezePanes
                ' VisibleRange includes the partially visible bottom and right
                ' edges. Only count space known to fit in the pane.
                Dim edge = sheet.Range(ExcelReviewCell.A1(view.Row + view.Rows.Count - 1, view.Column + view.Columns.Count - 1))
                Dim row = CenteredStart(sheet, True, If(frozen, OwnerWindow.SplitRow + 1, 1), area.Row,
                                        CDbl(area.Top), CDbl(edge.Top) - CDbl(view.Top) - CDbl(area.Height))
                Dim column = CenteredStart(sheet, False, If(frozen, OwnerWindow.SplitColumn + 1, 1), area.Column,
                                           CDbl(area.Left), CDbl(edge.Left) - CDbl(view.Left) - CDbl(area.Width))
                If Not ShowingCell(cell) Then Return
                If row > 0 AndAlso pane.ScrollRow <> row Then pane.ScrollRow = row
                If column > 0 AndAlso pane.ScrollColumn <> column Then pane.ScrollColumn = column
            Catch ex As System.Exception
                ' Keep Excel's native selection if pane geometry is unavailable.
                System.Diagnostics.Trace.WriteLine("ExcelAuto.CenterShownCell " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
                If ShowingCell(cell) Then cell.Show()
            End Try
        End Sub

        ' Both renderers use the same IDs. Only the serial and operation cross
        ' the UI bridge. Always resolve the finding against the current list.
        Private Const CardStride As System.Int32 = 5

        Private Shared Function CardCommand(hint As ExcelFinding, caption As System.String) As System.Int32
            Dim start = hint.Serial * CardStride
            Select Case caption
                Case "Show"
                    Return start
                Case "Apply"
                    Return start + 1
                Case "Ignore"
                    Return start + 2
                Case "Chat"
                    Return start + 4
                Case Else
                    Return start + 3
            End Select
        End Function

        Private Function CurrentCell(source As ExcelReviewCell) As Microsoft.Office.Interop.Excel.Range
            For Each sheet In _sheets
                If sheet.Name <> source.SheetName OrElse Not SameExcelObject(sheet.Parent, Book) OrElse
                    sheet.Visible <> Microsoft.Office.Interop.Excel.XlSheetVisibility.xlSheetVisible Then Continue For
                Dim cell = sheet.Range(source.Address)
                Dim current As New ExcelReviewCell(source.Row, source.Column, cell.Value2, cell.Formula, sheet.Name, cell.FormulaR1C1) With {.Pattern = source.Pattern}
                If source.Matches(current) Then Return cell
                Exit For
            Next
            Return Nothing
        End Function

        Private Function CellEvidence(source As ExcelReviewCell, cell As Microsoft.Office.Interop.Excel.Range) As System.Object
            If source Is Nothing OrElse cell Is Nothing Then Return Nothing
            Dim accessInfo As System.String = "read-only reference"
            If SameExcelObject(cell.Worksheet, Target) Then
                Try
                    accessInfo = If(Not Target.ProtectContents, "no worksheet protection",
                        If(CellWriteBlock(cell) = "", "editable input", "blocked or unverified input"))
                Catch ex As System.Runtime.InteropServices.COMException
                    System.Diagnostics.Trace.WriteLine("ExcelAuto.DiscussPermission " & ex.HResult.ToString("X8"))
                    accessInfo = "unknown"
                End Try
            End If
            Return New With {.address = source.Id, .inputAccess = accessInfo, .value = source.Content, .literalText = source.IsText,
                             .formula = source.Formula, .r1c1 = source.RelativeFormula, .run = source.Pattern,
                             .represented = source.Represented}
        End Function

        Private Function DiscussionFor(hint As ExcelFinding, owner As ChatTurn) As Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion
            If _closing OrElse IsDisposed OrElse Not ReviewOpen() OrElse Not SameExcelObject(ActiveSheet(), Target) OrElse
                Not _hints.Contains(hint) Then Return Nothing
            Dim primaryCell = CurrentCell(hint.Cell)
            Dim relatedCell As Microsoft.Office.Interop.Excel.Range = Nothing
            If primaryCell IsNot Nothing AndAlso hint.Related IsNot Nothing Then relatedCell = CurrentCell(hint.Related)
            If primaryCell Is Nothing OrElse (hint.Related IsNot Nothing AndAlso relatedCell Is Nothing) Then
                Schedule(False, True)
                Status("The source changed. Refreshing the review.")
                Return Nothing
            End If
            If Not SameExcelObject(ActiveSheet(), Target) OrElse Not _hints.Contains(hint) Then Return Nothing
            owner.WatchFinding(primaryCell, hint.Cell)
            If relatedCell IsNot Nothing Then owner.WatchFinding(relatedCell, hint.Related)
            Dim title = hint.Cell.Id & If(hint.Related Is Nothing, "", " ↔ " & hint.Related.Id)
            Return New Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion(hint.Kind, title,
                New With {.host = "Excel", .worksheet = Target.Name, .source = CellEvidence(hint.Cell, primaryCell), .related = CellEvidence(hint.Related, relatedCell),
                          .note = hint.Note, .quote = hint.Quote, .replacement = hint.Replacement})
        End Function

        Private Sub ShowSource(source As ExcelReviewCell)
            If source Is Nothing Then Return
            If Not SameExcelObject(ActiveSheet(), Target) Then
                Status("Return to this worksheet to show the cell.")
                Return
            End If
            Dim cell = CurrentCell(source)
            If cell IsNot Nothing Then
                ' This is the only navigation and runs only on the user's Show command.
                _host.Application.Goto(cell, False)
                CenterShownCell(cell)
                Return
            End If
            Schedule(False, True)
            Status("The source changed. Refreshing the review.")
        End Sub

        Private Sub CardAction(id As System.Int32)
            If _closing OrElse _applying Then Return
            Try
                Dim hint = _hints.Find(Function(h) h.Serial = id \ CardStride)
                If hint Is Nothing Then Return
                Select Case id Mod CardStride
                    Case 0
                        ShowSource(hint.Cell)
                    Case 1
                        ApplyCorrections(New System.Collections.Generic.List(Of ExcelFinding) From {hint})
                    Case 2
                        _ignored.Add(hint.Key())
                        _hints.Remove(hint)
                        PublishCards()
                    Case 3
                        ShowSource(hint.Related)
                    Case 4
                        If Not SameExcelObject(ActiveSheet(), Target) Then
                            Status("Return to this worksheet to discuss the finding.")
                            Return
                        End If
                        _host.ShowChatInWindow(OwnerWindow, Function(owner) DiscussionFor(hint, owner))
                End Select
            Catch ex As System.Exception
                Problem(ex, "The source is unavailable. Return to the original worksheet and choose Review all.")
            End Try
        End Sub

        Private Sub RefreshNativeStatus()
            _state.Text = If(_actionIssue <> "", _actionIssue & System.Environment.NewLine, "") &
                CountCaption() & " · " & _summary & If(_detail <> _summary, System.Environment.NewLine & _detail, "")
        End Sub

        Private Sub ReportCorrection(message As System.String)
            If _closing OrElse IsDisposed Then Return
            _actionIssue = message
            RefreshNativeStatus()
            _view?.Post(New With {.reviewActionIssue = message})
        End Sub

        Private Sub ApplyCorrections(items As System.Collections.Generic.List(Of ExcelFinding))
            If Not _on.Checked OrElse _applying Then Return
            If Not SameExcelObject(ActiveSheet(), Target) Then
                Status("Return to this worksheet to apply corrections.")
                Return
            End If
            If Not ReviewSourcesCurrent() OrElse (Not _whole.Checked AndAlso
                (_scope Is Nothing OrElse _scope.Areas.Count <> 1 OrElse Not SameExcelObject(_scope.Worksheet, Target))) Then
                Schedule(False, True)
                ReportCorrection("The review scope changed. Check the selected cells and choose Review all.")
                Return
            End If
            Dim changes As New System.Collections.Generic.List(Of ExcelFinding)()
            Dim applied As New System.Collections.Generic.HashSet(Of System.String)(System.StringComparer.Ordinal)
            Dim issues As New CellWriteIssues()
            Dim sheetName = Target.Name
            For Each group In items.Where(Function(h) h.Replacement <> "" AndAlso h.Cell.SheetName = sheetName).GroupBy(Function(h) h.Cell.Id)
                Dim first = group.First()
                Dim text = first.Cell.Content
                Dim edits = group.OrderByDescending(Function(h) h.Cell.Content.IndexOf(h.Quote, System.StringComparison.Ordinal))
                Dim bound = text.Length
                Dim overlap As System.Boolean = False
                For Each edit In edits
                    Dim start = first.Cell.Content.IndexOf(edit.Quote, System.StringComparison.Ordinal)
                    If start < 0 OrElse start + edit.Quote.Length > bound Then
                        overlap = True
                        Exit For
                    End If
                    text = text.Remove(start, edit.Quote.Length).Insert(start, edit.Replacement)
                    bound = start
                Next
                If overlap Then
                    issues.Add(first.Cell.Row, first.Cell.Column, "Apply overlapping suggestions individually")
                    Continue For
                End If
                If text.Length > 32767 OrElse text.IndexOf(Microsoft.VisualBasic.ChrW(0)) >= 0 Then
                    issues.Add(first.Cell.Row, first.Cell.Column, "Shorten the result to 32,767 characters and remove invalid characters")
                    Continue For
                End If
                changes.Add(New ExcelFinding With {.Cell = first.Cell, .Kind = "spelling", .Quote = first.Cell.Content, .Replacement = text})
            Next
            If changes.Count = 0 AndAlso issues.Count = 0 Then Return
            _applying = True
            Dim failure As System.String = ""
            Try
                _host.CorrectCells(Target, OwnerWindow, changes, If(_whole.Checked, Nothing, _scope), applied, issues)
            Catch ex As System.Exception
                failure = ex.Message & " Check the sheet before retrying."
                System.Diagnostics.Trace.WriteLine("ExcelAuto.Apply " & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            Finally
                _applying = False
            End Try
            _hints.RemoveAll(Function(h) applied.Contains(h.Cell.Id))
            If applied.Count > 0 OrElse failure <> "" Then Schedule(False)
            PublishCards()
            Dim message = (issues.Describe(sheetName) & " " & failure).Trim()
            If message <> "" AndAlso applied.Count > 0 Then
                message = "Updated " & applied.Count.ToString() & If(applied.Count = 1, " cell. ", " cells. ") & message
            End If
            ReportCorrection(message)
        End Sub

        Private Sub Command(key As System.String, data As Newtonsoft.Json.Linq.JObject)
            If _closing OrElse _applying Then Return
            Try
                Select Case key
                    Case "hide"
                        _pane.Visible = False
                    Case "detach"
                        _pane.DockPosition = If(Floating(), Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight,
                            Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionFloating)
                    Case "talk"
                        If _settings Then Command("settings", Nothing)
                        _host.ShowChatInWindow(OwnerWindow)
                        Return
                    Case "pause"
                        _paused = Not _paused
                        Schedule(False)
                    Case "settings"
                        _settings = If(data Is Nothing, Not _settings, CBool(data("value")))
                        _options.Visible = _settings
                        If Not _settings AndAlso _settingsChanged Then
                            _settingsChanged = False
                            Schedule(False, True)
                        End If
                    Case "fields"
                        _idle.Value = System.Math.Max(0, System.Math.Min(300, CInt(data("idle"))))
                        _guidance.Text = CStr(data("guidance"))
                    Case "reset"
                        _ignored.Clear()
                        Schedule(False, True)
                    Case "clearHints"
                        ReportCorrection("")
                        For Each item In _hints
                            _ignored.Add(item.Key())
                        Next
                        _hints.Clear()
                    Case "replayGlow", "nextGlow", "previousGlowValue", "nextGlowValue"
                        If ReviewOpen() AndAlso SameExcelObject(ActiveSheet(), Target) Then _host.ShowCellGlow(OwnerWindow, key)
                        Return
                    Case "reviewAll"
                        If Not _on.Checked OrElse _paused Then Return
                        ReportCorrection("")
                        If _settings Then Command("settings", Nothing)
                        If Not _whole.Checked Then
                            ' Invalidate all outstanding card actions before
                            ' authorising a different selection, even on failure.
                            _hints.Clear()
                            CaptureSelection()
                        End If
                        _automaticRetries = 0
                        Schedule(True, True)
                    Case "moreHints"
                        _page += 24
                    Case "apply"
                        If data Is Nothing OrElse CInt(data("revision")) = _revision Then
                            ApplyCorrections(_hints)
                        Else
                            ReportCorrection("The suggestions changed. Check the current cards before accepting them.")
                        End If
                        Return
                    Case "card"
                        CardAction(CInt(data("id")))
                        Return
                    Case Else
                        Return
                End Select
                PublishCards()
            Catch ex As System.Exception
                Problem(ex, "Excel could not complete this action. Check the worksheet and try again.")
            End Try
        End Sub
    End Class
End Class

Public NotInheritable Class ExcelReviewHost
    Inherits System.Windows.Forms.UserControl
End Class
