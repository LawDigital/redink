' Part of "Red Ink"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: Form1.Surface.vb
' Purpose: Connect Excel Chat to the active Office window and worksheet.
' Architecture: Session-scoped sheet identities, shared dialog and two chat views.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
    ' Session only. Keep worksheet identities across pane recreation, tab renames
    ' and Save As. A name is a display label, never an access grant.
    Private NotInheritable Class ChatSheetSet
        Friend ReadOnly Origin As Microsoft.Office.Interop.Excel.Worksheet
        Friend ReadOnly Book As Microsoft.Office.Interop.Excel.Workbook
        Friend ReadOnly References As New System.Collections.Generic.List(Of System.Tuple(Of Microsoft.Office.Interop.Excel.Workbook, Microsoft.Office.Interop.Excel.Worksheet))()
        Friend Missing As System.Boolean

        Friend Sub New(sheet As Microsoft.Office.Interop.Excel.Worksheet)
            Origin = sheet
            Book = DirectCast(sheet.Parent, Microsoft.Office.Interop.Excel.Workbook)
        End Sub
    End Class

    Private ReadOnly _chatSheets As New System.Collections.Generic.List(Of ChatSheetSet)()
    Private _pruneChatBooks As System.Windows.Forms.Timer

    Friend Shared Function LiveChatReference(sheet As Microsoft.Office.Interop.Excel.Worksheet,
                                            Optional fromBook As Microsoft.Office.Interop.Excel.Workbook = Nothing) As System.Boolean
        Try
            If sheet Is Nothing OrElse sheet.Visible <> Microsoft.Office.Interop.Excel.XlSheetVisibility.xlSheetVisible Then Return False
            Dim book = DirectCast(sheet.Parent, Microsoft.Office.Interop.Excel.Workbook)
            Return (fromBook Is Nothing OrElse SameExcelObject(book, fromBook)) AndAlso
                SameExcelObject(book.Worksheets.Item(sheet.Name), sheet) AndAlso
                SameExcelObject(book.Application.Workbooks.Item(book.Name), book)
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("ExcelChat.Reference " & ex.HResult.ToString("X8"))
            Return False
        End Try
    End Function

    ' BeforeClose may be cancelled by the subsequent Save prompt. Drop only
    ' identities that have actually left the Workbooks collection.
    Private Sub ChatBookClosing(book As Microsoft.Office.Interop.Excel.Workbook, ByRef cancel As System.Boolean) Handles Application.WorkbookBeforeClose
        If cancel OrElse _chatSheets.Count = 0 OrElse _pruneChatBooks IsNot Nothing Then Return
        _pruneChatBooks = New System.Windows.Forms.Timer With {.Interval = 500}
        AddHandler _pruneChatBooks.Tick, AddressOf PruneChatBooks
        _pruneChatBooks.Start()
    End Sub

    Private Sub StopChatBookTimer()
        If _pruneChatBooks Is Nothing Then Return
        _pruneChatBooks.Stop()
        RemoveHandler _pruneChatBooks.Tick, AddressOf PruneChatBooks
        _pruneChatBooks.Dispose()
        _pruneChatBooks = Nothing
    End Sub

    Private Sub ReleaseChatBooks() Handles Me.Shutdown
        StopChatBookTimer()
        _chatSheets.Clear()
    End Sub

    Private Sub PruneChatBooks(sender As System.Object, args As System.EventArgs)
        StopChatBookTimer()
        Try
            Dim books As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Workbook)()
            For Each book As Microsoft.Office.Interop.Excel.Workbook In Me.Application.Workbooks
                books.Add(book)
            Next
            _chatSheets.RemoveAll(Function(item) Not books.Exists(Function(openBook) SameExcelObject(item.Book, openBook)))
            For Each group In _chatSheets
                If group.References.RemoveAll(Function(pair) Not books.Exists(Function(openBook) SameExcelObject(pair.Item1, openBook))) > 0 Then group.Missing = True
            Next
            If chatForm IsNot Nothing AndAlso Not chatForm.IsDisposed Then chatForm.RefreshExcelIdentity()
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("ExcelChat.Cleanup " & ex.HResult.ToString("X8"))
        End Try
    End Sub

    Friend Function ChatReferences(origin As Microsoft.Office.Interop.Excel.Worksheet, ByRef missing As System.Boolean) As System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Worksheet)
        Dim result As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Worksheet)()
        If origin Is Nothing OrElse _chatSheets.Count = 0 Then
            missing = False
            Return result
        End If
        Dim sourceBook = DirectCast(origin.Parent, Microsoft.Office.Interop.Excel.Workbook)
        Dim group = _chatSheets.Find(Function(item) SameExcelObject(item.Origin, origin) AndAlso SameExcelObject(item.Book, sourceBook))
        missing = group IsNot Nothing AndAlso group.Missing
        If group IsNot Nothing Then
            For Each pair In group.References
                If LiveChatReference(pair.Item2, pair.Item1) Then
                    result.Add(pair.Item2)
                Else
                    missing = True
                End If
            Next
        End If
        Return result
    End Function

    Friend Sub SetChatReferences(origin As Microsoft.Office.Interop.Excel.Worksheet,
                                 selected As System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Worksheet))
        Dim group As New ChatSheetSet(origin)
        For Each sheet In selected
            If SameExcelObject(sheet, origin) OrElse Not LiveChatReference(sheet) Then
                Throw New System.InvalidOperationException("A selected worksheet is no longer available. Choose the sheets again.")
            End If
            group.References.Add(System.Tuple.Create(DirectCast(sheet.Parent, Microsoft.Office.Interop.Excel.Workbook), sheet))
        Next
        _chatSheets.RemoveAll(Function(item) SameExcelObject(item.Origin, origin))
        If selected.Count > 0 Then _chatSheets.Add(group)
    End Sub

    ' Expire a dated copy even when this Excel session never opens Chat.
    ' No worksheet or window access is needed for this per-user setting.
    Private Sub CleanSavedExcelChat() Handles Me.Startup
        Try
            frmAIChat.ExpireSavedExcelChat()
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_HISTORY_CLEANUP", ex.GetType().Name)
        End Try
    End Sub

    Private Sub InkyBookSaved(book As Microsoft.Office.Interop.Excel.Workbook, success As System.Boolean) Handles Application.WorkbookAfterSave
        If success AndAlso chatForm IsNot Nothing AndAlso Not chatForm.IsDisposed Then chatForm.ExcelBookSaved(book)
    End Sub

    Private Sub InkySheetActivated(sheet As System.Object) Handles Application.SheetActivate
        If chatForm IsNot Nothing AndAlso Not chatForm.IsDisposed Then chatForm.RefreshExcelIdentity()
    End Sub

    Private Sub InkyWindowActivated(book As Microsoft.Office.Interop.Excel.Workbook,
                                     window As Microsoft.Office.Interop.Excel.Window) Handles Application.WindowActivate
        If chatForm IsNot Nothing AndAlso Not chatForm.IsDisposed Then chatForm.RefreshExcelIdentity()
    End Sub
End Class

Partial Public Class frmAIChat
    Private _conversation As Global.SharedLibrary.SharedLibrary.InkyConversationHost
    Private _excelChatLoaded As System.Boolean
    Private _excelChatFrame As System.Windows.Forms.Control
    Private _lastExcelMessageUtc As System.Int64
    Private _excelTranscriptExpired As System.Boolean
    Private ReadOnly _recentExcel As New System.Windows.Forms.Button With {.AutoSize = True}
    Private ReadOnly btnUndoChat As New System.Windows.Forms.Button() With {.Text = "Undo", .AutoSize = True, .Enabled = False}

    Private Function WindowUndoCount() As System.Int32
        Try
            Dim count = Globals.ThisAddIn.CurrentChatUndoCount()
            If count < 1 OrElse _conversation Is Nothing Then Return 0
            Dim current = ExcelRequestWindow()
            If Not ThisAddIn.SameExcelWindow(current, Globals.ThisAddIn.Application.ActiveWindow) OrElse current.SelectedSheets.Count <> 1 Then Return 0
            Return count
        Catch ex As System.Runtime.InteropServices.COMException
            Return 0
        End Try
    End Function

    Private Sub UpdateExcelUndoButton()
        If ChatLifetimeEnded Then Return
        btnUndoChat.Enabled = btnSend.Enabled AndAlso WindowUndoCount() > 0
    End Sub
    Private _thinkingOffset As System.Int32 = -1
    Private _previousChatPrompt As System.String = ""

    Private ReadOnly _glowButtons As New ThisAddIn.GlowButtons(AddressOf ExcelAction)
    Private Const CellGlowTip As System.String = "Excel Chat and Inky Auto centre the first change and highlight changes for four seconds. Show again returns to the first change. Use the arrows or click a changed cell to compare values."

    Private Sub ChangeGlow(box As System.Windows.Forms.CheckBox)
        If ChatLifetimeEnded OrElse My.Settings.ExcelCellGlow = box.Checked Then Return
        Dim previous = My.Settings.ExcelCellGlow
        Try
            My.Settings.ExcelCellGlow = box.Checked
            My.Settings.Save()
        Catch ex As System.Exception
            My.Settings.ExcelCellGlow = previous
            box.Checked = previous
            System.Diagnostics.Trace.WriteLine("Excel.GlowSetting " & ex.HResult.ToString("X8"))
            ExcelChatMessage("Excel could not save the highlight setting. The previous setting still applies.")
            Return
        End Try
        If Not box.Checked Then Globals.ThisAddIn.ForgetCellGlow()
    End Sub

    Private Function CurrentGlow() As ThisAddIn.GlowNotice
        Try
            If _conversation IsNot Nothing AndAlso Not ChatLifetimeEnded AndAlso Not ThisAddIn.ChatVba.Running Then
                Return Globals.ThisAddIn.GlowFor(ExcelRequestWindow())
            End If
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("Excel.GlowStatus " & ex.HResult.ToString("X8"))
        End Try
        Return Nothing
    End Function

    Friend Sub RefreshGlow()
        If ChatLifetimeEnded OrElse _conversation Is Nothing Then Return
        _glowButtons.Display(CurrentGlow(), btnSend.Enabled)
        _conversation.Refresh()
    End Sub

    Private ReadOnly _programStatus As New System.Windows.Forms.Label With {
        .AutoSize = True, .MaximumSize = New System.Drawing.Size(310, 0), .Visible = False, .UseMnemonic = False}
    Private _programFailed As System.Boolean
    Private _changingProgram As System.Boolean

    Private Const RepeatActionsTip As System.String =
        "Inky can repeat a calculation or edit across matching cells, for example doubling only positive values. No VBA is used."

    Private Sub ProgramStatus(message As System.String, Optional failed As System.Boolean = False)
        _programFailed = failed
        _programStatus.Text = message
        _programStatus.ForeColor = If(failed, System.Drawing.Color.Firebrick, System.Drawing.SystemColors.ControlText)
        _programStatus.Visible = message.Length > 0
        _conversation.Refresh()
    End Sub

    Private Sub ChangeProgramMode(box As System.Windows.Forms.CheckBox)
        If _changingProgram OrElse ChatLifetimeEnded Then Return
        Dim previous = My.Settings.ExcelChatPrograms
        If box.Checked = previous Then Return
        _changingProgram = True
        Dim saving As System.Boolean = False
        Try
            If box.Checked Then
                Dim turn As New ThisAddIn.ChatTurn(Globals.ThisAddIn.Application, ExcelRequestWindow(), False)
                ThisAddIn.ChatActions.TestProgram(turn.Target, Function() Not ChatLifetimeEnded AndAlso turn.Current(False))
            End If
            saving = True
            My.Settings.ExcelChatPrograms = box.Checked
            My.Settings.Save()
            ProgramStatus(If(box.Checked, "Test passed.", ""))
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_PROGRAM_TEST",
                If(saving, "save ", "check ") & ex.GetType().Name & " " & ex.HResult.ToString("X8"))
            If saving Then My.Settings.ExcelChatPrograms = previous
            box.Checked = previous
            If saving Then
                ProgramStatus("The setting could not be saved. The previous setting is still active.", True)
            ElseIf TypeOf ex Is System.OperationCanceledException Then
                ProgramStatus("Test cancelled. This option stays off.", True)
            ElseIf TypeOf ex Is System.InvalidOperationException AndAlso ex.InnerException Is Nothing Then
                ProgramStatus("Test failed. This option stays off. " & ex.Message, True)
            Else
                ProgramStatus("Test failed. This option stays off. Open a worksheet and retry.", True)
            End If
        Finally
            _changingProgram = False
        End Try
    End Sub

    Private Sub PrepareExcelChat(table As System.Windows.Forms.TableLayoutPanel)
        _conversation = New Global.SharedLibrary.SharedLibrary.InkyConversationHost(Me, table, txtUserInput, btnSend,
            btnClear, chkStayOnTop, "excel", "Inky Chat", "Excel", AddressOf ExcelPresentation, AddressOf ExcelAction)
        _conversation.EnableTranscriptReplay()
        _conversation.Bind("selection", chkIncludeselection, AddressOf chkIncludeselection_Click)
        _conversation.Bind("document", chkIncludeDocText, AddressOf chkIncludeDocText_Click)
        _conversation.Bind("write", chkPermitCommands, AddressOf chkPermitCommands_Click)
        _conversation.Bind("memory", chkInkyMemory, AddressOf chkInkyMemory_Click)
        Dim highlight As New System.Windows.Forms.CheckBox With {
            .Text = "Highlight changed cells", .AccessibleDescription = CellGlowTip, .UseMnemonic = False,
            .AutoSize = True, .Checked = My.Settings.ExcelCellGlow}
        _toolTip.SetToolTip(highlight, CellGlowTip)
        AddHandler highlight.CheckedChanged, Sub() ChangeGlow(highlight)
        AddHandler btnSend.EnabledChanged, Sub() _glowButtons.Enabled = btnSend.Enabled
        pnlButtons.Controls.Add(highlight)
        pnlButtons.Controls.Add(_glowButtons)
        _conversation.Bind("cellGlow", highlight)
        Dim programs As New System.Windows.Forms.CheckBox With {
            .Text = ThisAddIn.ChatActions.RepeatActionsCaption, .AccessibleDescription = RepeatActionsTip,
            .UseMnemonic = False, .AutoSize = True, .Checked = My.Settings.ExcelChatPrograms}
        _toolTip.SetToolTip(programs, RepeatActionsTip)
        AddHandler programs.CheckedChanged, Sub() ChangeProgramMode(programs)
        AddHandler btnSend.EnabledChanged, Sub() programs.Enabled = btnSend.Enabled
        Dim syncProgram As System.ComponentModel.PropertyChangedEventHandler =
            Sub(sender, e)
                If e.PropertyName <> NameOf(My.Settings.ExcelChatPrograms) OrElse programs.IsDisposed Then Return
                If _changingProgram Then Return
                programs.Checked = My.Settings.ExcelChatPrograms
                ProgramStatus("")
            End Sub
        AddHandler My.Settings.PropertyChanged, syncProgram
        AddHandler programs.Disposed, Sub() RemoveHandler My.Settings.PropertyChanged, syncProgram
        pnlButtons.Controls.Add(programs)
        pnlButtons.Controls.Add(_programStatus)
        _conversation.Bind("programs", programs)
        AddHandler _vbaSwitch.CheckedChanged, Sub() ChangeVbaMode()
        AddHandler btnSend.EnabledChanged, Sub() _vbaSwitch.Enabled = Not _changingVba AndAlso (btnSend.Enabled OrElse _vbaSwitch.Checked)
        pnlButtons.Controls.Add(_vbaSwitch)
        pnlButtons.Controls.Add(_vbaStatus)
        _conversation.Bind("vba", _vbaSwitch)
        _conversation.Bind("top", chkStayOnTop, AddressOf chkStayontop_Click)
        _conversation.Bind("persist", chkPersistContext)
        _conversation.Watch(btnLoadContext, btnSwitchModel, lblInstructions, lnkEditMemory)
        Dim review As New System.Windows.Forms.Button With {.Text = "Inky Auto", .AutoSize = True}
        AddHandler review.Click, Sub() ExcelAction("auto")
        pnlButtons.Controls.Add(review)
        ' The conversation host moves the whole frame between pane and form.
        _excelChatFrame = table.Parent
        _recentExcel.Text = "Recent chats · " & ExcelHistoryPeriod()
        AddHandler _recentExcel.Click, Sub() ShowRecentExcelChat()
        AddHandler btnSend.EnabledChanged, Sub() _recentExcel.Enabled = btnSend.Enabled AndAlso btnLoadContext.Enabled
        AddHandler btnLoadContext.EnabledChanged, Sub() _recentExcel.Enabled = btnSend.Enabled AndAlso btnLoadContext.Enabled
        AddHandler btnSend.EnabledChanged, Sub()
                                             If btnSend.Enabled Then ScheduleSheetChat()
                                         End Sub
        AddHandler btnLoadContext.EnabledChanged, Sub()
                                                    If btnLoadContext.Enabled Then ScheduleSheetChat()
                                                End Sub
        AddHandler _excelChatFrame.VisibleChanged, Sub() ScheduleSheetChat()
        pnlButtons.Controls.Add(_recentExcel)
        AddHandler Me.VisibleChanged, AddressOf ExcelOwnerChanged
    End Sub

    Private _excelDockWindow As Microsoft.Office.Interop.Excel.Window
    Private _openingWindow As Microsoft.Office.Interop.Excel.Window

    Private Function ExcelDockTarget() As System.Object
        Dim nextWindow = If(_openingWindow, Globals.ThisAddIn.Application.ActiveWindow)
        If Not ThisAddIn.SameExcelWindow(_excelDockWindow, nextWindow) Then _excelDockWindow = nextWindow
        Return _excelDockWindow
    End Function

    Private Function ExcelRequestWindow() As Microsoft.Office.Interop.Excel.Window
        Return If(_conversation.Docked, _excelDockWindow, Globals.ThisAddIn.Application.ActiveWindow)
    End Function

    ' Bind to the actual form controls, never to the title of another task pane.
    ' The same native input stays in the frame in both Classic and Modern view.
    Private Function ExcelChatPane() As Microsoft.Office.Tools.CustomTaskPane
        If Not _conversation.Docked OrElse ChatLifetimeEnded Then Return Nothing
        For Each candidate As Microsoft.Office.Tools.CustomTaskPane In Globals.ThisAddIn.CustomTaskPanes
            If TypeOf candidate.Control Is Global.SharedLibrary.SharedLibrary.InkyConversationPane AndAlso
               candidate.Control.Contains(txtUserInput) Then Return candidate
        Next
        Return Nothing
    End Function

    Friend Sub YieldToReview(window As Microsoft.Office.Interop.Excel.Window, review As Microsoft.Office.Tools.CustomTaskPane)
        If ChatLifetimeEnded OrElse Not review.Visible Then Return
        If Not _conversation.Docked Then
            If Me.Visible Then Me.Hide()
            Return
        End If
        If Not ThisAddIn.SameExcelWindow(_excelDockWindow, window) Then Return
        Dim chat = ExcelChatPane()
        If chat Is Nothing OrElse Not chat.Visible Then Return
        ThisAddIn.MatchExcelPaneWidth(chat, review)
        chat.Visible = False
    End Sub

    Friend Sub ShowExcelChat(owner As System.Windows.Forms.IWin32Window, requested As Microsoft.Office.Interop.Excel.Window,
                             Optional finding As System.Func(Of ThisAddIn.ChatTurn, Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion) = Nothing)
        If finding IsNot Nothing Then
            If _pendingFinding IsNot Nothing OrElse (Not _restoringChat AndAlso Not btnSend.Enabled) Then
                ExcelChatMessage("Chat is busy. Reopen the suggestion when the current request finishes.")
                Return
            End If
            _pendingFinding = finding
        End If
        _openingWindow = requested
        Try
            _conversation.OpenConversation(owner, Globals.ThisAddIn.CustomTaskPanes, AddressOf ExcelDockTarget,
                               Function() Globals.ThisAddIn.IsHostModelessClosing, Sub() frmAIChat_Load(Me, System.EventArgs.Empty))
        Catch
            _pendingFinding = Nothing
            Throw
        Finally
            _openingWindow = Nothing
        End Try
        If ChatLifetimeEnded Then Return
        Dim pane = ExcelChatPane()
        If pane IsNot Nothing AndAlso pane.Visible Then
            Globals.ThisAddIn.ExcelChatShown(_excelDockWindow, pane, Nothing)
        ElseIf Me.Visible Then
            Globals.ThisAddIn.ExcelChatShown(If(requested, Globals.ThisAddIn.Application.ActiveWindow), Nothing, Me)
        Else
            _pendingFinding = Nothing
            Return
        End If
        If Not _restoringChat AndAlso btnSend.Enabled Then EnsureSheetChat(True)
        DispatchExcelFinding()
    End Sub

    Friend Sub RefreshExcelIdentity()
        ' A transient VBA book must never become the owner of a transcript.
        If ThisAddIn.ChatVba.Running Then Return
        ScheduleSheetChat()
        UpdateExcelUndoButton()
        RefreshSheetButton()
        RefreshGlow()
    End Sub

    Private Sub ExcelOwnerChanged(sender As System.Object, e As System.EventArgs)
        If Me.Visible Then
            If _dialogOwnerScope Is Nothing Then _dialogOwnerScope = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
        Else
            _dialogOwnerScope?.Dispose()
            _dialogOwnerScope = Nothing
        End If
    End Sub

    ' Resolve the visible Office window again after each asynchronous operation.
    Private Sub ExcelChatMessage(message As System.String)
        If ChatLifetimeEnded Then Return
        Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(_conversation.DialogOwner)
            Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomMessageBox(message)
        End Using
    End Sub

    Private Function ExcelChatConfirmation(message As System.String, accept As System.String, cancel As System.String) As System.Int32
        If ChatLifetimeEnded Then Return 0
        Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(_conversation.DialogOwner)
            Return Global.SharedLibrary.SharedLibrary.SharedMethods.ShowCustomYesNoBox(message, accept, cancel)
        End Using
    End Function

    Private ReadOnly _moreSheets As New System.Windows.Forms.Button With {.Text = "+ Sheets", .AutoSize = True}
    Private _choosingSheets As System.Boolean
    Private _sheetWarning As System.Boolean

    ' Share one native, filterable selector between the web and classic views.
    Private Sub ChooseChatSheets()
        If _choosingSheets OrElse Not ExcelHistoryReady() OrElse Not EnsureSheetChat(True, True) Then Return
        _choosingSheets = True
        Try
            Dim host = Globals.ThisAddIn
            Dim turn As New ThisAddIn.ChatTurn(host.Application, ExcelRequestWindow(), False)
            Dim missing As System.Boolean
            Dim previous = host.ChatReferences(turn.Target, missing)
            Dim sheets As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Worksheet)()
            Dim rows As New System.Collections.Generic.List(Of Global.SharedLibrary.SharedLibrary.ModelConfig)()
            Dim selected As New System.Collections.Generic.List(Of System.String)()
            For Each book As Microsoft.Office.Interop.Excel.Workbook In host.Application.Workbooks
                If book.IsAddin Then Continue For
                For Each sheet As Microsoft.Office.Interop.Excel.Worksheet In book.Worksheets
                    If ThisAddIn.SameExcelObject(sheet, turn.Target) OrElse
                        sheet.Visible <> Microsoft.Office.Interop.Excel.XlSheetVisibility.xlSheetVisible Then Continue For
                    Dim key = "sheet/" & sheets.Count.ToString(System.Globalization.CultureInfo.InvariantCulture)
                    sheets.Add(sheet)
                    rows.Add(New Global.SharedLibrary.SharedLibrary.ModelConfig With {
                        .Model = key, .ModelDescription = sheet.Name & "   [" & book.Name & "]"})
                    If previous.Exists(Function(item) ThisAddIn.SameExcelObject(item, sheet)) Then selected.Add(key)
                Next
            Next
            If sheets.Count = 0 Then
                If Not missing Then
                    ExcelChatMessage("No other visible worksheets are open in this Excel instance.")
                ElseIf ExcelChatConfirmation("The additional sheets are unavailable. Remove them from this chat?", "Remove", "Cancel") = 1 AndAlso
                    turn.Current(False) AndAlso ExcelHistoryReady() Then
                    host.SetChatReferences(turn.Target, sheets)
                End If
                Return
            End If
            Dim instruction = If(missing, "A previous source is unavailable. Confirm the remaining sheets. ", "") &
                "Read these sheets with every Selection or Worksheet request from " & turn.Target.Name &
                " while its workbook is open. Clear all checks to stop including them."
            Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(_conversation.DialogOwner),
                  picker As New Global.SharedLibrary.SharedLibrary.MultiModelSelectorForm(rows, "", "Red Ink — Additional worksheets",
                      resetChecked:=False, preselectMany:=selected, instruction:=instruction)
                Dim owner = Global.SharedLibrary.SharedLibrary.SharedMethods.ResolveSameThreadDialogOwner()
                If owner Is Nothing Then AddHandler picker.Shown, Sub() Global.SharedLibrary.SharedLibrary.SharedMethods.ForceDialogToForeground(picker)
                If picker.ShowDialog(owner) <> System.Windows.Forms.DialogResult.OK OrElse ChatLifetimeEnded Then Return
                If Not turn.Current(False) OrElse Not ExcelHistoryReady() Then Throw New System.InvalidOperationException("The active worksheet changed. Please choose again.")
                Dim chosen = picker.SelectedModels
                Dim result As New System.Collections.Generic.List(Of Microsoft.Office.Interop.Excel.Worksheet)()
                For index As System.Int32 = 0 To rows.Count - 1
                    If chosen.Contains(rows(index)) Then result.Add(sheets(index))
                Next
                host.SetChatReferences(turn.Target, result)
            End Using
        Catch ex As System.Exception
            If Not ChatLifetimeEnded Then AppendSystemError("Could not choose additional worksheets. " & ex.Message)
        Finally
            _choosingSheets = False
            If Not ChatLifetimeEnded Then
                RefreshSheetButton()
                _conversation.Refresh()
            End If
        End Try
    End Sub

    Private Function RefreshSheetButton() As System.Int32
        If ChatLifetimeEnded OrElse _conversation Is Nothing Then Return 0
        Dim count As System.Int32 = 0
        Dim tip As System.String = "Choose additional worksheets as read-only sources for this sheet"
        Dim missing As System.Boolean
        Dim enabled As System.Boolean = False
        Try
            Dim window = ExcelRequestWindow()
            If window IsNot Nothing AndAlso Not ThisAddIn.ChatVba.Running Then
                Dim sheet = TryCast(window.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
                If sheet IsNot Nothing Then
                    enabled = ThisAddIn.SameExcelWindow(window, Globals.ThisAddIn.Application.ActiveWindow)
                    Dim sources = Globals.ThisAddIn.ChatReferences(sheet, missing)
                    count = sources.Count
                    If missing Then tip = "A source is unavailable. Review the additional worksheets."
                    For Each item In sources
                        tip &= System.Environment.NewLine & item.Name & " [" & DirectCast(item.Parent, Microsoft.Office.Interop.Excel.Workbook).Name & "]"
                    Next
                    If Not (chkIncludeDocText.Checked OrElse chkIncludeselection.Checked) Then tip = "Paused. Enable Worksheet or Selection. " & tip
                End If
            End If
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine("ExcelChat.SheetButton " & ex.HResult.ToString("X8"))
            enabled = False
        End Try
        _sheetWarning = missing
        _moreSheets.Enabled = enabled AndAlso btnSend.Enabled AndAlso Not _choosingSheets
        _moreSheets.Text = If(missing, "+ !", If(count = 0, "+ Sheets", "+ " & count.ToString()))
        _toolTip.SetToolTip(_moreSheets, tip)
        Return count
    End Function

    Private Function ExcelPresentation() As System.Object
        Dim title As System.String = ""
        If Not _conversation.Docked Then
            Try
                Dim app = Globals.ThisAddIn.Application
                Dim book As Microsoft.Office.Interop.Excel.Workbook = app.ActiveWorkbook
                Dim sheet = TryCast(app.ActiveSheet, Microsoft.Office.Interop.Excel.Worksheet)
                If book IsNot Nothing Then title = book.Name
                If sheet IsNot Nothing Then title &= " · " & sheet.Name
            Catch ex As System.Exception
                Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_IDENTITY", ex.ToString())
            End Try
        End If
        Return New With {
            .sheetCount = RefreshSheetButton(), .sheetTip = _toolTip.GetToolTip(_moreSheets),
            .sheetEnabled = _moreSheets.Enabled, .sheetWarning = _sheetWarning,
            .sheetActive = chkIncludeDocText.Checked OrElse chkIncludeselection.Checked,
            .name = title, .excelReviewAvailable = True, .library = _context.INI_PromptLib, .help = lblInstructions.Text,
            .glow = CurrentGlow(), .glowTip = CellGlowTip,
            .programTip = RepeatActionsTip, .programStatus = _programStatus.Text, .programFailed = _programFailed,
            .vbaStatus = _vbaStatus.Text, .vbaFailed = _vbaFailed,
            .undoCount = WindowUndoCount(), .excelHistoryDays = ExcelHistoryDays(),
            .model = If(_useSecondApi, _context.INI_Model_2, _context.INI_Model), .modelAction = btnSwitchModel.Text,
            .switchable = btnSwitchModel.Parent IsNot Nothing AndAlso btnSwitchModel.Enabled,
            .context = btnLoadContext.Text, .canLoad = btnLoadContext.Enabled AndAlso btnSend.Enabled,
            .contextTip = _toolTip.GetToolTip(chkPersistContext),
            .loaded = Not System.String.IsNullOrWhiteSpace(_loadedContextContent)}
    End Function

    Private Sub ExcelAction(key As System.String)
        If ChatLifetimeEnded Then Return
        Select Case key
            Case "auto"
                If _conversation.Docked AndAlso _excelDockWindow Is Nothing Then
                    ExcelChatMessage("Reopen this chat in the worksheet window.")
                    Return
                End If
                Globals.ThisAddIn.ShowExcelAuto(If(_conversation.Docked, _excelDockWindow, Nothing))
            Case "recentChats"
                ShowRecentExcelChat()
            Case "historyPeriod"
                EditExcelHistoryPeriod()
            Case "deleteSavedExcel"
                DeleteSavedExcelChat()
            Case "moreSheets"
                ChooseChatSheets()
            Case "replayGlow", "nextGlow", "previousGlowValue", "nextGlowValue"
                If btnSend.Enabled AndAlso CurrentGlow() IsNot Nothing Then Globals.ThisAddIn.ShowCellGlow(ExcelRequestWindow(), key)
            Case "undoExcel"
                If btnSend.Enabled AndAlso WindowUndoCount() > 0 Then Globals.ThisAddIn.UndoChatEdit()
            Case "hide"
                btnExit_Click(btnExit, System.EventArgs.Empty)
            Case "context"
                If btnLoadContext.Enabled Then btnLoadContext.PerformClick()
            Case "model"
                If btnSwitchModel.Parent IsNot Nothing AndAlso btnSwitchModel.Enabled Then btnSwitchModel.PerformClick()
            Case "copyall"
                btnCopy.PerformClick()
            Case "copylast"
                btnCopyLastAnswer.PerformClick()
            Case "editmem"
                If chkInkyMemory.Checked AndAlso lnkEditMemory.Enabled Then lnkEditMemory_LinkClicked(lnkEditMemory, Nothing)
            Case "previous"
                If _previousChatPrompt.Length > 0 Then txtUserInput.SelectedText = _previousChatPrompt
            Case "slash"
                Dim press As New System.Windows.Forms.KeyPressEventArgs("/"c)
                UserInput_KeyPress(txtUserInput, press)
                If Not press.Handled Then txtUserInput.SelectedText = "/"
        End Select
    End Sub

    ' Preserve the plain transcript used for prompts and copying. Store only role
    ' boundaries alongside it so quoted role markers remain ordinary message text.
    Private ReadOnly _storedChat As New System.Text.StringBuilder()
    Private ReadOnly _chatRoles As New System.Collections.Generic.SortedDictionary(Of System.Int32, System.String)()
    Private _storedThinkingOffset As System.Int32

    Private Shared Function ExcelPrefix(role As System.String) As System.String
        Select Case role
            Case "system", "error"
                Return "[System] "
            Case "user"
                Return "You: "
            Case "assistant", "responseError"
                Return AN5 & ": "
            Case Else
                Return ""
        End Select
    End Function

    Private Shared Function ExcelDisplayText(text As System.String, role As System.String) As System.String
        Select Case role
            Case "system", "error", "responseError"
                Return If(role = "system", "ⓘ ", "⚠ ") & text.Substring(ExcelPrefix(role).Length)
            Case Else
                Return text
        End Select
    End Function

    Private Shared Function ExcelHistoryDays() As System.Int32
        Dim days As System.Int32 = My.Settings.ExcelChatRetentionDays
        Return If(days > 0, days, 3)
    End Function

    Private Shared Function ExcelHistoryPeriod() As System.String
        Return Global.SharedLibrary.SharedLibrary.SharedMethods.ChatHistoryPeriod(ExcelHistoryDays())
    End Function

    Private Function ExcelHistoryReady() As System.Boolean
        Return Not ChatLifetimeEnded AndAlso Not _restoringChat AndAlso btnSend.Enabled AndAlso btnLoadContext.Enabled AndAlso
            _excelChatFrame IsNot Nothing AndAlso Not _excelChatFrame.IsDisposed AndAlso _excelChatFrame.Visible
    End Function

    Private Sub EditExcelHistoryPeriod()
        If Not ExcelHistoryReady() Then Return
        Try
            Dim current As System.Int32 = ExcelHistoryDays()
            Dim days As System.Int32
            Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(_conversation.DialogOwner)
                days = Global.SharedLibrary.SharedLibrary.SharedMethods.ChooseChatRetentionDays(current, "Excel chat history",
                    "How many days after its last message should Excel keep each worksheet chat? The open chat and separately saved text context are kept.",
                    "any saved Excel transcript")
            End Using
            If days = current OrElse Not ExcelHistoryReady() OrElse current <> ExcelHistoryDays() Then Return
            SaveExcelHistoryDays(days)
            _recentExcel.Text = "Recent chats · " & ExcelHistoryPeriod()
            _conversation.Refresh()
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_PERIOD", ex.GetType().Name)
            ExcelChatMessage("Excel could not update the chat retention period.")
        End Try
    End Sub

    Private Sub ReadExcelRoles(value As System.String, boundaries As System.String)
        If Not System.String.IsNullOrEmpty(boundaries) Then
            Try
                Dim saved = Global.Newtonsoft.Json.JsonConvert.DeserializeObject(Of System.Collections.Generic.SortedDictionary(Of System.Int32, System.String))(boundaries)
                Dim nextStart As System.Int32 = 0
                For Each entry In saved
                    Dim prefix As System.String = ExcelPrefix(entry.Value)
                    If prefix.Length = 0 OrElse entry.Key < nextStart OrElse entry.Key > value.Length - prefix.Length OrElse
                        System.String.CompareOrdinal(value, entry.Key, prefix, 0, prefix.Length) <> 0 Then
                        Throw New System.FormatException("Invalid Excel chat role boundary.")
                    End If
                    _chatRoles.Add(entry.Key, entry.Value)
                    nextStart = entry.Key + prefix.Length
                Next
                Return
            Catch ex As System.Exception
                _chatRoles.Clear()
                Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("EXCEL_CHAT_LEGACY_REPLAY", ex.GetType().Name)
            End Try
        End If
        ' Older settings contain only the original line-based role delimiters.
        For Each found As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(
            value, "(?m)^(You: |" & System.Text.RegularExpressions.Regex.Escape(AN5) & ": |\[System\] )")
            _chatRoles.Add(found.Index, If(found.Value = "You: ", "user", If(found.Value = "[System] ", "system", "assistant")))
        Next
    End Sub

    Private Sub ReplayExcelHistory(value As System.String, boundaries As System.String)
        ReadExcelRoles(value, boundaries)
        Dim start As System.Int32 = 0
        Dim role As System.String = ""
        Dim display As New System.Text.StringBuilder()
        For Each boundary As System.Int32 In New System.Collections.Generic.List(Of System.Int32)(_chatRoles.Keys) From {value.Length}
            If boundary > start Then
                Dim part As System.String = value.Substring(start, boundary - start)
                display.Append(ExcelDisplayText(part, role))
                Dim body As System.String = part.Substring(ExcelPrefix(role).Length).TrimEnd(ChrW(10), ChrW(13))
                If body.Length > 0 Then
                    _conversation.AppendMessage(If(role = "responseError", "error", role), body)
                    If role = "user" OrElse role = "assistant" Then
                        _chatHistory.Add((role, body))
                        If role = "user" Then _previousChatPrompt = body
                    End If
                End If
            End If
            If boundary < value.Length Then role = _chatRoles(boundary)
            start = boundary
        Next
        txtChatHistory.Text = display.ToString()
    End Sub
End Class

Namespace My
    Partial Friend NotInheritable Class MySettings
        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("True")>
        Public Property ExcelCellGlow As System.Boolean
            Get
                Return CBool(Me(NameOf(ExcelCellGlow)))
            End Get
            Set(value As System.Boolean)
                Me(NameOf(ExcelCellGlow)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("True")>
        Public Property ExcelChatPrograms As System.Boolean
            Get
                Return CBool(Me(NameOf(ExcelChatPrograms)))
            End Get
            Set(value As System.Boolean)
                Me(NameOf(ExcelChatPrograms)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("3")>
        Public Property ExcelChatRetentionDays As System.Int32
            Get
                Return DirectCast(Me(NameOf(ExcelChatRetentionDays)), System.Int32)
            End Get
            Set(value As System.Int32)
                Me(NameOf(ExcelChatRetentionDays)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("0")>
        Public Property ExcelChatModifiedUtc As System.Int64
            Get
                Return DirectCast(Me(NameOf(ExcelChatModifiedUtc)), System.Int64)
            End Get
            Set(value As System.Int64)
                Me(NameOf(ExcelChatModifiedUtc)) = value
            End Set
        End Property

        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("")>
        Public Property ExcelChatRoles As System.String
            Get
                Return CStr(Me(NameOf(ExcelChatRoles)))
            End Get
            Set(value As System.String)
                Me(NameOf(ExcelChatRoles)) = value
            End Set
        End Property
    End Class
End Namespace
