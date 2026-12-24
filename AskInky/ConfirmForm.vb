' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ConfirmForm.vb
' Purpose: One yes/no question in the Red Ink design, in front of all other windows.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Part of Red Ink (AskInky). 2.1.13 (BUG-11906, DARO UID 2068): the set-up and connect questions used a plain
' Windows message box that opened behind other windows. This window shows the same question in the Red Ink design
' (logo, red main button) and comes to the front; closing it counts as "No".
Friend NotInheritable Class ConfirmForm
    Inherits WebDialog
    Private ReadOnly question As String
    Private ReadOnly yesKey As String
    Private ReadOnly uiLanguage As String
    Private ReadOnly dark As Boolean

    Public Sub New(language As String, darkMode As Boolean, questionText As String, Optional yesTextKey As String = "confirm.yes")
        MyBase.New("confirm.html", "Ask Inky", New System.Drawing.Size(440, 300))
        uiLanguage = UiStrings.NormalizeLanguage(language)
        dark = darkMode
        question = If(questionText, "")
        yesKey = yesTextKey
        ' 2.1.16 (DARO UID 2237): the size follows the content (FitToContent); this is only the lower bound.
        MinimumSize = New System.Drawing.Size(300, 180)
        ClientSize = New System.Drawing.Size(480, 300)   ' the base class minimum (376 x 420) had stretched it before
        MinimizeBox = False
        MaximizeBox = False
        ShowInTaskbar = True
        StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
    End Sub

    Protected Overrides ReadOnly Property FitToContent As Boolean
        Get
            Return True
        End Get
    End Property

    Protected Overrides ReadOnly Property FitWidth As Integer
        Get
            Return 480
        End Get
    End Property

    Protected Overrides ReadOnly Property Language As String
        Get
            Return uiLanguage
        End Get
    End Property

    Protected Overrides Sub OnShown(e As System.EventArgs)
        MyBase.OnShown(e)
        BringForward()
    End Sub

    ' Windows may deny the first foreground request; a short TopMost transition brings the window forward.
    ' 2.1.16 (DARO UID 2237): shared rule WindowFront.Bring. The question follows the person's own click on a set-up or
    ' connect link (the starting process passed its foreground right on), so it is a person action.
    Friend Function BringForward() As String
        Return WindowFront.Bring(Me, True)
    End Function

    Protected Overrides Sub PageReady()
        SendView(New With {.[type] = "confirm", .strings = UiStrings.GetBundle(uiLanguage), .language = uiLanguage, .darkMode = dark,
                           .question = question, .yesKey = yesKey})
    End Sub

    Protected Overrides Function HandleMessageAsync(message As System.Text.Json.JsonElement) As System.Threading.Tasks.Task
        Select Case HelperClient.TextValue(message, "action")
            Case "yes"
                DialogResult = System.Windows.Forms.DialogResult.Yes
                Close()
            Case "no"
                DialogResult = System.Windows.Forms.DialogResult.No
                Close()
        End Select
        Return System.Threading.Tasks.Task.CompletedTask
    End Function

    ' Modal question in front of all windows. Returns True only for an explicit "Yes".
    Friend Shared Function Ask(language As String, darkMode As Boolean, questionText As String, Optional yesTextKey As String = "confirm.yes") As Boolean
        Using dialog As New ConfirmForm(language, darkMode, questionText, yesTextKey)
            Return dialog.ShowDialog() = System.Windows.Forms.DialogResult.Yes
        End Using
    End Function
End Class
