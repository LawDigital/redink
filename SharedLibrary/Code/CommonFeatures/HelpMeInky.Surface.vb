' Part of "Red Ink"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
Option Strict On
Option Explicit On
Option Infer On

Namespace SharedLibrary
    Partial Public Class HelpMeInky
        Private _conversation As InkyConversationHost
        Private _helpTable As System.Windows.Forms.TableLayoutPanel
        Private _helpLoaded As System.Boolean
        Private _previousQuestion As System.String = ""

        Public Sub ShowInHost(owner As System.Windows.Forms.IWin32Window, panes As Microsoft.Office.Tools.CustomTaskPaneCollection,
                              window As System.Func(Of System.Object), isClosing As System.Func(Of System.Boolean), office As System.String)
            If _conversation Is Nothing Then
                _conversation = New InkyConversationHost(Me, _helpTable, _txtInput, _btnSend, _btnClear, _chkNoTopMost,
                                                        "help", WindowTitle, office, AddressOf HelpPresentation, AddressOf HelpAction)
                _conversation.Bind("config", _chkIncludeConfig)
                _conversation.Bind("top", _chkNoTopMost)
            End If
            _conversation.OpenConversation(owner, panes, window, isClosing, Sub() OnLoadForm(Me, System.EventArgs.Empty))
        End Sub

        Private Function HelpPresentation() As System.Object
            Return New With {.title = WindowTitle, .assistant = AssistantName, .library = _context.INI_PromptLib}
        End Function

        Private Sub HelpAction(key As System.String)
            Select Case key
                Case "hide"
                    OnClose(Me, System.EventArgs.Empty)
                Case "previous"
                    If _previousQuestion.Length > 0 Then _txtInput.SelectedText = _previousQuestion
                Case "slash"
                    Dim press As New System.Windows.Forms.KeyPressEventArgs("/"c)
                    HelpPromptLibrary(_txtInput, press)
                    If Not press.Handled Then _txtInput.SelectedText = "/"
            End Select
        End Sub

        Private Sub HelpPromptLibrary(sender As System.Object, e As System.Windows.Forms.KeyPressEventArgs)
            If e.KeyChar <> "/"c OrElse Not _context.INI_PromptLib Then Return
            Dim result = SharedMethods.HandlePromptLibrarySlash(_txtInput, _context.INI_PromptLibPath,
                                                                _context.INI_PromptLibPathLocal, _context, _previousQuestion)
            e.Handled = result <> SharedMethods.PromptLibrarySlashAction.NotTriggered
        End Sub

        Private Sub FocusHelpInput()
            If _conversation Is Nothing Then
                _txtInput.Focus()
            Else
                _conversation.FocusInput()
            End If
        End Sub

        Private Sub HelpOwnerChanged(sender As System.Object, e As System.EventArgs)
            If Me.Visible Then
                If _dialogOwnerScope Is Nothing Then _dialogOwnerScope = SharedMethods.PushDialogOwner(Me)
            Else
                _dialogOwnerScope?.Dispose()
                _dialogOwnerScope = Nothing
            End If
        End Sub
    End Class
End Namespace
