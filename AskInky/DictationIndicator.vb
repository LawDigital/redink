' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: DictationIndicator.vb
' Purpose: 2.1.15 W911 (BUG-13917): always visible "Diktat aktiv" window while the dictation receiver is on.
' Architecture: Windows native host; small top-most window that never takes the focus (clicks do not steal it).
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
Friend NotInheritable Class DictationIndicator
    Inherits System.Windows.Forms.Form

    Private Const WS_EX_TOPMOST As Integer = &H8
    Private Const WS_EX_TOOLWINDOW As Integer = &H80
    Private Const WS_EX_NOACTIVATE As Integer = &H8000000

    Private ReadOnly dot As New System.Windows.Forms.Label()
    Private ReadOnly status As New System.Windows.Forms.Label()
    Private ReadOnly offLink As New System.Windows.Forms.LinkLabel()
    ' 2.1.18 W925 (DARO UID 2258, BUG-14482): the Enter line says what a spoken "Enter" does now and is a switch
    ' (click = change); before it was a grey label that did nothing on a click. A plain Label, not a LinkLabel: a
    ' LinkLabel calls Focus() on a click, which activates this window and takes the keyboard from the program the
    ' dictation types into (W925 check S4-7).
    Private ReadOnly enterLabel As New System.Windows.Forms.Label()
    Private Const WM_MOUSEACTIVATE As Integer = &H21
    Private Const MA_NOACTIVATE As Integer = 3
    Private ReadOnly tips As New System.Windows.Forms.ToolTip()
    Private ReadOnly language As String

    Public Event TurnOff()
    Public Event ToggleEnter()

    Public Sub New(uiLanguage As String, dark As Boolean)
        language = uiLanguage
        FormBorderStyle = System.Windows.Forms.FormBorderStyle.None
        ShowInTaskbar = False
        StartPosition = System.Windows.Forms.FormStartPosition.Manual
        AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi
        Text = "Ask Inky"
        Dim back As System.Drawing.Color = If(dark, System.Drawing.Color.FromArgb(32, 32, 32), System.Drawing.Color.White)
        Dim fore As System.Drawing.Color = If(dark, System.Drawing.Color.White, System.Drawing.Color.FromArgb(32, 32, 32))
        BackColor = back
        Padding = New System.Windows.Forms.Padding(1)
        Dim panel As New System.Windows.Forms.FlowLayoutPanel With {.Dock = System.Windows.Forms.DockStyle.Fill, .AutoSize = True,
            .WrapContents = False, .BackColor = back, .Padding = New System.Windows.Forms.Padding(8, 6, 8, 6)}
        ' Red Ink red dot
        dot.Text = ChrW(&H25CF)
        dot.ForeColor = System.Drawing.Color.FromArgb(200, 16, 46)
        dot.AutoSize = True
        dot.Font = New System.Drawing.Font("Segoe UI", 11.0F)
        status.AutoSize = True
        status.ForeColor = fore
        status.Font = New System.Drawing.Font("Segoe UI", 9.5F)
        status.Margin = New System.Windows.Forms.Padding(2, 3, 10, 0)
        offLink.AutoSize = True
        offLink.Font = New System.Drawing.Font("Segoe UI", 9.5F)
        offLink.Margin = New System.Windows.Forms.Padding(0, 3, 0, 0)
        offLink.LinkColor = System.Drawing.Color.FromArgb(200, 16, 46)
        offLink.Text = UiStrings.GetText("desktop.dictation.turnOff", language)
        AddHandler offLink.LinkClicked, Sub(s As Object, e As System.Windows.Forms.LinkLabelLinkClickedEventArgs) RaiseEvent TurnOff()
        panel.Controls.Add(dot)
        panel.Controls.Add(status)
        enterLabel.AutoSize = True
        enterLabel.Font = New System.Drawing.Font("Segoe UI", 9.0F)
        enterLabel.Margin = New System.Windows.Forms.Padding(0, 3, 10, 0)
        enterLabel.ForeColor = fore
        enterLabel.Cursor = System.Windows.Forms.Cursors.Hand
        enterLabel.AccessibleRole = System.Windows.Forms.AccessibleRole.CheckButton
        AddHandler enterLabel.MouseEnter, Sub(s As Object, e As System.EventArgs) SetEnterUnderline(True)
        AddHandler enterLabel.MouseLeave, Sub(s As Object, e As System.EventArgs) SetEnterUnderline(False)
        AddHandler enterLabel.MouseClick, Sub(s As Object, e As System.Windows.Forms.MouseEventArgs)
                                              If e.Button = System.Windows.Forms.MouseButtons.Left Then RaiseEvent ToggleEnter()
                                          End Sub
        tips.SetToolTip(enterLabel, UiStrings.GetText("desktop.dictation.enterTip", language) & " " & UiStrings.GetText("desktop.dictation.enterClick", language))
        panel.Controls.Add(enterLabel)
        panel.Controls.Add(offLink)
        Controls.Add(panel)
        AutoSize = True
        AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        SetEnter(False)
        SetState("ready")
    End Sub

    ' W911 round 2 (S2-1): shows whether a dictated line break presses Enter.
    Public Sub SetEnter(enabled As Boolean)
        enterLabel.Text = UiStrings.GetText(If(enabled, "desktop.dictation.enterOn", "desktop.dictation.enterOff"), language)
        enterLabel.AccessibleName = enterLabel.Text & ". " & UiStrings.GetText("desktop.dictation.enterClick", language)
        PlaceBottomRight()
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then tips.Dispose()
        MyBase.Dispose(disposing)
    End Sub

    Protected Overrides ReadOnly Property ShowWithoutActivation As Boolean
        Get
            Return True
        End Get
    End Property

    Protected Overrides ReadOnly Property CreateParams As System.Windows.Forms.CreateParams
        Get
            Dim cp As System.Windows.Forms.CreateParams = MyBase.CreateParams
            cp.ExStyle = cp.ExStyle Or WS_EX_TOPMOST Or WS_EX_TOOLWINDOW Or WS_EX_NOACTIVATE
            Return cp
        End Get
    End Property

    ' Underline on hover like a link (the current, DPI-scaled size is kept).
    Private Sub SetEnterUnderline(underline As Boolean)
        Dim old As System.Drawing.Font = enterLabel.Font
        Dim style As System.Drawing.FontStyle = If(underline, System.Drawing.FontStyle.Underline, System.Drawing.FontStyle.Regular)
        If old.Style = style Then Return
        enterLabel.Font = New System.Drawing.Font(old, style)
    End Sub

    ' W925 check S4-7: a click on this window never activates it (the dictation target keeps the keyboard focus).
    Protected Overrides Sub WndProc(ByRef m As System.Windows.Forms.Message)
        If m.Msg = WM_MOUSEACTIVATE Then
            m.Result = New System.IntPtr(MA_NOACTIVATE)
            Return
        End If
        MyBase.WndProc(m)
    End Sub

    ' state: ready | active | helperOff | signIn | offline
    Public Sub SetState(state As String)
        status.Text = UiStrings.GetText("desktop.dictation." & state, language)
        dot.ForeColor = If(state = "active", System.Drawing.Color.FromArgb(200, 16, 46), System.Drawing.Color.Gray)
        PlaceBottomRight()
    End Sub

    Private Sub PlaceBottomRight()
        Dim area As System.Drawing.Rectangle = System.Windows.Forms.Screen.PrimaryScreen.WorkingArea
        Dim size As System.Drawing.Size = PreferredSize
        Location = New System.Drawing.Point(area.Right - size.Width - 12, area.Bottom - size.Height - 12)
    End Sub
End Class
