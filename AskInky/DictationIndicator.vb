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

    ' 2.1.19 W945 (DARO UID 2309, BUG-14682): not signed in = the next step as two plain links in this window:
    ' "Anmelden" (guided sign-in, e.g. with Microsoft) and "Neuen Link holen" (Ask Inky page of the Red Ink server).
    ' Plain Labels like the Enter switch (no Focus() on a click); only visible in the state signIn.
    Private ReadOnly signInLabel As New System.Windows.Forms.Label()
    Private ReadOnly linkLabel As New System.Windows.Forms.Label()

    Public Event TurnOff()
    Public Event ToggleEnter()
    Public Event SignIn()
    Public Event GetLink()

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
        ConfigureLink(signInLabel, "desktop.dictation.signInButton", "desktop.dictation.signInTip", True, Sub() RaiseEvent SignIn())
        ConfigureLink(linkLabel, "desktop.dictation.getLink", "desktop.dictation.getLinkTip", False, Sub() RaiseEvent GetLink())
        panel.Controls.Add(signInLabel)
        panel.Controls.Add(linkLabel)
        panel.Controls.Add(offLink)
        Controls.Add(panel)
        AutoSize = True
        AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        SetEnter(False)
        SetState("connecting")       ' W974: green "ready" only after the Helper accepted the registration
    End Sub

    ' W911 round 2 (S2-1): shows whether a dictated line break presses Enter.
    Public Sub SetEnter(enabled As Boolean)
        enterLabel.Text = UiStrings.GetText(If(enabled, "desktop.dictation.enterOn", "desktop.dictation.enterOff"), language)
        enterLabel.AccessibleName = enterLabel.Text & ". " & UiStrings.GetText("desktop.dictation.enterClick", language)
        PlaceBottomRight()
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing Then
            tips.Dispose()
            If noticeTimer IsNot Nothing Then noticeTimer.Dispose()
        End If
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

    ' W945: a link-like label (Red Ink red, underline on hover, hand cursor); bold = the main next step.
    Private Sub ConfigureLink(target As System.Windows.Forms.Label, textKey As String, tipKey As String, main As Boolean, action As System.Action)
        target.AutoSize = True
        target.Font = New System.Drawing.Font("Segoe UI", 9.5F, If(main, System.Drawing.FontStyle.Bold, System.Drawing.FontStyle.Regular))
        target.Margin = New System.Windows.Forms.Padding(0, 3, 10, 0)
        target.ForeColor = System.Drawing.Color.FromArgb(200, 16, 46)
        target.Cursor = System.Windows.Forms.Cursors.Hand
        target.AccessibleRole = System.Windows.Forms.AccessibleRole.Link
        target.Text = UiStrings.GetText(textKey, language)
        target.AccessibleName = target.Text
        target.Visible = False
        tips.SetToolTip(target, UiStrings.GetText(tipKey, language))
        AddHandler target.MouseEnter, Sub(s As Object, e As System.EventArgs) SetUnderline(target, True)
        AddHandler target.MouseLeave, Sub(s As Object, e As System.EventArgs) SetUnderline(target, False)
        AddHandler target.MouseClick, Sub(s As Object, e As System.Windows.Forms.MouseEventArgs)
                                          If e.Button = System.Windows.Forms.MouseButtons.Left Then action()
                                      End Sub
    End Sub

    Private Shared Sub SetUnderline(target As System.Windows.Forms.Label, underline As Boolean)
        Dim old As System.Drawing.Font = target.Font
        Dim style As System.Drawing.FontStyle = If(underline, old.Style Or System.Drawing.FontStyle.Underline, old.Style And Not System.Drawing.FontStyle.Underline)
        If old.Style = style Then Return
        target.Font = New System.Drawing.Font(old, style)
    End Sub

    ' 2.1.20 W951 (P43-P010, BUG-16041): a short hint (about 6 s) in the status line, e.g. "the rest was not typed after
    ' a window change"; then the state text comes back. Never takes the focus (the window stays non-activating).
    Private noticeTimer As System.Windows.Forms.Timer
    Private shownNotice As String = ""
    Friend Const NoticeMs As Integer = 6000

    ' 2.1.23 W985 (DARO UID 2390, BUG-16680): adjustments during the dictation never pop up anything. A hint is a
    ' quiet line: only the status text changes for about 6 s, the dot keeps the colour of the state (no amber flash, it
    ' looked like an alert card), and the same hint comes at most once per NoticeRepeatMs (further ones only in the log).
    Friend Const NoticeRepeatMs As Long = 60000
    Friend Shared NowMs As System.Func(Of Long) = Function() System.Environment.TickCount64     ' SelfTest seam
    Private ReadOnly lastNoticeAt As New System.Collections.Generic.Dictionary(Of String, Long)(System.StringComparer.Ordinal)
    Private suppressedCount As Integer
    Friend ReadOnly Property NoticesSuppressed As Integer                                    ' SelfTest seam
        Get
            Return suppressedCount
        End Get
    End Property

    Public Sub ShowNotice(textKey As String, Optional warning As Boolean = False)
        ShowNoticeText(textKey, UiStrings.GetText(textKey, language), warning)
    End Sub

    ' W985: a hint with its own text (e.g. a tray message that would otherwise pop up while the dictation runs).
    ' Returns False when the same hint was shown less than NoticeRepeatMs ago (nothing changes then).
    ' W985 check S3-1: warning = True (a problem the person must see) is never suppressed by the once-a-minute rule.
    Public Function ShowNoticeText(noticeKey As String, text As String, Optional warning As Boolean = False) As Boolean
        If String.IsNullOrWhiteSpace(text) Then Return False
        Dim key As String = If(noticeKey, "")
        Dim now As Long = NowMs.Invoke()
        Dim last As Long
        If Not warning AndAlso lastNoticeAt.TryGetValue(key, last) AndAlso now - last < NoticeRepeatMs Then
            suppressedCount += 1
            ClientLog.Write("dictation.notice.quiet")
            Return False
        End If
        lastNoticeAt(key) = now
        status.Text = text
        dot.ForeColor = DotColor(If(shownState.Length > 0, shownState, "connecting"))
        shownNotice = key
        If noticeTimer Is Nothing Then
            noticeTimer = New System.Windows.Forms.Timer With {.Interval = NoticeMs}
            AddHandler noticeTimer.Tick, Sub(s As Object, e As System.EventArgs) EndNotice()
        End If
        noticeTimer.Stop()
        noticeTimer.Start()
        PlaceBottomRight()
        Return True
    End Function

    Friend Sub EndNotice()
        If noticeTimer IsNot Nothing Then noticeTimer.Stop()
        If shownNotice.Length = 0 Then Return
        shownNotice = ""
        SetState(If(shownState.Length > 0, shownState, "connecting"))
    End Sub

    ' W951 SelfTest seam: the hint shown now ("" = none).
    Friend ReadOnly Property CurrentNotice As String
        Get
            Return shownNotice
        End Get
    End Property

    ' 2.1.21 W974 (DARO UID 2369, BUG-16420): the dot tells the connection truth at a glance. Until 2.1.20 "ready"
    ' (registered at the Helper, waiting for the phone) was grey like "nothing works". Now:
    ' connecting = grey (not yet registered), ready = green (connected, waiting for the phone), active = Red Ink red
    ' (typing), helperOff / signIn / offline = amber (a problem, the text says the next step).
    Friend Shared ReadOnly DotGreen As System.Drawing.Color = System.Drawing.Color.FromArgb(16, 124, 16)
    Friend Shared ReadOnly DotRed As System.Drawing.Color = System.Drawing.Color.FromArgb(200, 16, 46)
    Friend Shared ReadOnly DotAmber As System.Drawing.Color = System.Drawing.Color.FromArgb(200, 120, 0)

    Friend Shared Function DotColor(state As String) As System.Drawing.Color
        Select Case state
            Case "ready" : Return DotGreen
            Case "active" : Return DotRed
            Case "helperOff", "signIn", "offline" : Return DotAmber
            Case Else : Return System.Drawing.Color.Gray
        End Select
    End Function

    ' W974 SelfTest seam: the dot colour shown now.
    Friend ReadOnly Property CurrentDotColor As System.Drawing.Color
        Get
            Return dot.ForeColor
        End Get
    End Property

    ' state: connecting | ready | active | helperOff | signIn | offline
    Public Sub SetState(state As String)
        If noticeTimer IsNot Nothing Then noticeTimer.Stop()
        shownNotice = ""
        status.Text = UiStrings.GetText("desktop.dictation." & state, language)
        dot.ForeColor = DotColor(state)
        ' W945: sign-in links instead of the Enter switch while Ask Inky is not signed in (nothing is typed then).
        Dim needSignIn As Boolean = (state = "signIn")
        signInLabel.Visible = needSignIn
        linkLabel.Visible = needSignIn
        enterLabel.Visible = Not needSignIn
        shownState = state
        shownSignIn = needSignIn
        PlaceBottomRight()
    End Sub

    ' W945 SelfTest seam: the state shown now.
    Private shownState As String = ""
    Private shownSignIn As Boolean
    Friend ReadOnly Property CurrentState As String
        Get
            Return shownState
        End Get
    End Property
    Friend ReadOnly Property SignInLinksShown As Boolean
        Get
            Return shownSignIn
        End Get
    End Property

    Private Sub PlaceBottomRight()
        Dim area As System.Drawing.Rectangle = System.Windows.Forms.Screen.PrimaryScreen.WorkingArea
        Dim size As System.Drawing.Size = PreferredSize
        Location = New System.Drawing.Point(area.Right - size.Width - 12, area.Bottom - size.Height - 12)
    End Sub
End Class
