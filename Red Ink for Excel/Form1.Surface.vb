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
        AddHandler Me.VisibleChanged, AddressOf ExcelOwnerChanged
    End Sub

    Friend Sub ShowExcelChat(owner As System.Windows.Forms.IWin32Window)
        _conversation.OpenConversation(owner, Globals.ThisAddIn.CustomTaskPanes, Function() CObj(Globals.ThisAddIn.Application.ActiveWindow),
                           Function() Globals.ThisAddIn.IsHostModelessClosing, Sub() frmAIChat_Load(Me, System.EventArgs.Empty))
    End Sub

    Friend Sub RefreshExcelIdentity()
        If _conversation IsNot Nothing AndAlso Not _conversation.Docked Then _conversation.Refresh()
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
            .name = title, .library = _context.INI_PromptLib, .help = lblInstructions.Text,
            .model = If(_useSecondApi, _context.INI_Model_2, _context.INI_Model), .modelAction = btnSwitchModel.Text,
            .switchable = btnSwitchModel.Parent IsNot Nothing AndAlso btnSwitchModel.Enabled,
            .context = btnLoadContext.Text, .canLoad = btnLoadContext.Enabled,
            .contextTip = _toolTip.GetToolTip(chkPersistContext),
            .loaded = Not System.String.IsNullOrWhiteSpace(_loadedContextContent)}
    End Function

    Private Sub ExcelAction(key As System.String)
        If ChatLifetimeEnded Then Return
        Select Case key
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

    ' Legacy capped history can begin halfway through a message. Preserve that prefix.
    ' The visual split never modifies the stored text or the actual prompt history.
    Private Sub ReplayExcelHistory(value As System.String)
        Dim start As System.Int32 = 0
        Dim role As System.String = "system"
        For Each found As System.Text.RegularExpressions.Match In System.Text.RegularExpressions.Regex.Matches(
            value, "(?m)^(You: |" & System.Text.RegularExpressions.Regex.Escape(AN5) & ": |\[System\] )")
            If found.Index > start Then _conversation.AppendMessage(role, value.Substring(start, found.Index - start).TrimEnd(ChrW(10), ChrW(13)))
            role = If(found.Value = "You: ", "user", If(found.Value = "[System] ", "system", "assistant"))
            start = found.Index + found.Length
        Next
        If start < value.Length Then _conversation.AppendMessage(role, value.Substring(start).TrimEnd(ChrW(10), ChrW(13)))
    End Sub
End Class
