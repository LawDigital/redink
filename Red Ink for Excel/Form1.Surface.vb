' Part of "Red Ink"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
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
                             Optional finding As System.Func(Of Global.SharedLibrary.SharedLibrary.InkyAutoDiscussion) = Nothing)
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
        If _conversation IsNot Nothing Then _conversation.Refresh()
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
            .name = title, .excelReviewAvailable = True, .library = _context.INI_PromptLib, .help = lblInstructions.Text,
            .programTip = RepeatActionsTip, .programStatus = _programStatus.Text, .programFailed = _programFailed,
            .vbaStatus = _vbaStatus.Text, .vbaFailed = _vbaFailed,
            .undoCount = WindowUndoCount(), .excelHistoryDays = ExcelHistoryDays(),
            .model = If(_useSecondApi, _context.INI_Model_2, _context.INI_Model), .modelAction = btnSwitchModel.Text,
            .switchable = btnSwitchModel.Parent IsNot Nothing AndAlso btnSwitchModel.Enabled,
            .context = btnLoadContext.Text, .canLoad = btnLoadContext.Enabled,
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
