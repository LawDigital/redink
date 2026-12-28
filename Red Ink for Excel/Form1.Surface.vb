' Part of "Red Ink"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
Option Strict On
Option Explicit On
Option Infer On

Partial Public Class ThisAddIn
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

    Private Sub PrepareExcelChat(table As System.Windows.Forms.TableLayoutPanel)
        _conversation = New Global.SharedLibrary.SharedLibrary.InkyConversationHost(Me, table, txtUserInput, btnSend,
            btnClear, chkStayOnTop, "excel", "Inky Chat", "Excel", AddressOf ExcelPresentation, AddressOf ExcelAction)
        _conversation.Bind("selection", chkIncludeselection, AddressOf chkIncludeselection_Click)
        _conversation.Bind("document", chkIncludeDocText, AddressOf chkIncludeDocText_Click)
        _conversation.Bind("write", chkPermitCommands, AddressOf chkPermitCommands_Click)
        _conversation.Bind("memory", chkInkyMemory, AddressOf chkInkyMemory_Click)
        _conversation.Bind("top", chkStayOnTop, AddressOf chkStayontop_Click)
        _conversation.Bind("persist", chkPersistContext)
        _conversation.Watch(btnLoadContext, btnSwitchModel, lblInstructions, lnkEditMemory)
        Dim review As New System.Windows.Forms.Button With {.Text = "Inky Auto", .AutoSize = True}
        AddHandler review.Click, Sub() ExcelAction("auto")
        pnlButtons.Controls.Add(review)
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
        DispatchExcelFinding()
    End Sub

    Friend Sub RefreshExcelIdentity()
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
            .undoCount = WindowUndoCount(),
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

    Private Sub SaveExcelTranscript()
        Dim cut As System.Int32 = System.Math.Max(0, _storedChat.Length - _context.INI_ChatCap)
        Dim retained As New System.Collections.Generic.SortedDictionary(Of System.Int32, System.String)()
        For Each entry In _chatRoles
            If entry.Key >= cut Then retained.Add(entry.Key - cut, entry.Value)
        Next
        My.Settings.LastChatHistory = _storedChat.ToString(cut, _storedChat.Length - cut)
        My.Settings.ExcelChatRoles = Global.Newtonsoft.Json.JsonConvert.SerializeObject(retained)
    End Sub

    Private Sub ReadExcelRoles(value As System.String)
        If Not System.String.IsNullOrEmpty(My.Settings.ExcelChatRoles) Then
            Try
                Dim saved = Global.Newtonsoft.Json.JsonConvert.DeserializeObject(Of System.Collections.Generic.SortedDictionary(Of System.Int32, System.String))(My.Settings.ExcelChatRoles)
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

    Private Sub ReplayExcelHistory(value As System.String)
        ReadExcelRoles(value)
        Dim start As System.Int32 = 0
        Dim role As System.String = ""
        Dim display As New System.Text.StringBuilder()
        For Each boundary As System.Int32 In New System.Collections.Generic.List(Of System.Int32)(_chatRoles.Keys) From {value.Length}
            If boundary > start Then
                Dim part As System.String = value.Substring(start, boundary - start)
                display.Append(ExcelDisplayText(part, role))
                Dim body As System.String = part.Substring(ExcelPrefix(role).Length).TrimEnd(ChrW(10), ChrW(13))
                If body.Length > 0 Then _conversation.AppendMessage(If(role = "responseError", "error", role), body)
            End If
            If boundary < value.Length Then role = _chatRoles(boundary)
            start = boundary
        Next
        txtChatHistory.Text = display.ToString()
    End Sub
End Class

Namespace My
    Partial Friend NotInheritable Class MySettings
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
