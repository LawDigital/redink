' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: Form1.ChatPane.vb
' Purpose:
'   Host the same Word chat in a VSTO pane or a floating window.
' Architecture:
'   The registered form owns all controls and events. Only the layout moves.
' =============================================================================

Option Strict On
Option Explicit On
Option Infer On

Partial Public Class frmAIChat
    ' The form remains the registered lifetime/BeginInvoke target. Only the common
    ' layout changes parents. No second browser, input, event wiring or chat loop.
    Private _document As Microsoft.Office.Interop.Word.Document
    Private _targetWindow As Microsoft.Office.Interop.Word.Window
    Private _taskPane As Microsoft.Office.Tools.CustomTaskPane
    Private _paneHost As WordChatPaneHost
    Private _changingHost As System.Boolean
    Private _windowInputHeight As System.Int32
    Private _paneInputHeight As System.Int32
    Private _inputFitPending As System.Boolean
    Private _clearWindowIndex As System.Int32
    Private _paneWidth As System.Int32
    Private _windowPadding As System.Windows.Forms.Padding
    Private ReadOnly _paneBar As New System.Windows.Forms.FlowLayoutPanel() With {
        .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
        .Dock = System.Windows.Forms.DockStyle.Fill, .Margin = System.Windows.Forms.Padding.Empty, .Visible = False}
    Private ReadOnly _switchHost As New System.Windows.Forms.Button() With {
        .Text = "Dock in Word", .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink}
    Private ReadOnly _more As New System.Windows.Forms.Button() With {
        .Text = "More…", .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink}

    Friend ReadOnly Property ChatDocument As Microsoft.Office.Interop.Word.Document
        Get
            Return _document
        End Get
    End Property

    Friend ReadOnly Property ChatHasFocus As System.Boolean
        Get
            Return Me.ContainsFocus OrElse _chatFrame.ContainsFocus
        End Get
    End Property

    Friend ReadOnly Property ChatVisible As System.Boolean
        Get
            If Me.Visible Then Return True
            Try
                Return _taskPane IsNot Nothing AndAlso _taskPane.Visible
            Catch ex As System.Exception
                Return False
            End Try
        End Get
    End Property

    Friend Sub StartDocumentChat(target As Microsoft.Office.Interop.Word.Window)
        _document = target.Document
        _targetWindow = target
        AddHandler Me.Disposed, AddressOf DisposeChatHosts
        OpenDocumentStorage()
        ' Even when initially docked the hidden form needs a live UI handle for
        ' BeginInvoke, the modeless shutdown registry and the normal Close path.
        If Me.Handle = System.IntPtr.Zero Then Throw New System.InvalidOperationException("Word chat needs a UI handle.")
        InitializeDocumentChat()
    End Sub

    Private Sub InitializeChatHosts()
        _windowPadding = mainLayout.Padding
        _windowInputHeight = splitChat.Panel2.Height
        _paneInputHeight = splitChat.Panel2MinSize
        AddHandler txtUserInput.TextChanged, AddressOf QueueInputFit
        AddHandler txtUserInput.SizeChanged, AddressOf QueueInputFit
        AddHandler txtUserInput.FontChanged, AddressOf QueueInputFit
        AddHandler splitChat.SizeChanged, AddressOf QueueInputFit
        mainLayout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
        mainLayout.Controls.Add(_paneBar, 0, 4)
        pnlButtons.Controls.Add(_switchHost)
        pnlButtons.Controls.SetChildIndex(_switchHost, 1)
        pnlButtons.Controls.SetChildIndex(_turn.StopButton, 1)
        AddHandler _switchHost.Click, AddressOf ToggleChatHost
        AddHandler _more.Click, AddressOf ToggleMore
        AddHandler mainLayout.Layout, AddressOf UpdatePaneScroll
        For Each child As System.Windows.Forms.Control In pnlButtons.Controls
            Dim button As System.Windows.Forms.Button = TryCast(child, System.Windows.Forms.Button)
            If button IsNot Nothing Then WordPaneButtons.Style(button)
        Next
        WordPaneButtons.Style(_more)
        SetCompactCaptions(False)
        Global.SharedLibrary.SharedLibrary.InkyDisplay.TrackWindow(Me)
        PrepareChatSurface()
        If Global.SharedLibrary.SharedLibrary.InkyDisplay.PrefersWindow("Word.Chat") Then
            ShowFloatingChat()
        Else
            DockChat()
        End If
        StartChatSurface()
    End Sub

    Friend Sub ShowDocumentChat(target As Microsoft.Office.Interop.Word.Window)
        If ChatLifetimeEnded OrElse _changingHost OrElse target.Document IsNot _document Then Return
        RefreshDocumentIdentity()
        If _taskPane IsNot Nothing AndAlso _targetWindow Is target Then
            Try
                _taskPane.Visible = True
                FocusChatInput()
                Return
            Catch ex As System.Exception
                TraceWordPlan("Cannot reactivate chat pane: " & ex.ToString())
            End Try
        End If
        Dim movePane As System.Boolean = _taskPane IsNot Nothing OrElse
            (Not Me.Visible AndAlso Not Global.SharedLibrary.SharedLibrary.InkyDisplay.PrefersWindow("Word.Chat"))
        If _taskPane IsNot Nothing Then ReleasePane()
        _targetWindow = target
        If movePane Then
            DockChat()
        Else
            ShowFloatingChat()
        End If
    End Sub

    ' Floating chats stay attached to their original document even when another
    ' document is active. Never substitute an unrelated active window.
    Private Function ActivateChatTarget() As System.Boolean
        Try
            If _document Is Nothing OrElse _document.Windows.Count = 0 Then Return False
            Dim app As Microsoft.Office.Interop.Word.Application = Globals.ThisAddIn.Application
            Dim liveWindow As Microsoft.Office.Interop.Word.Window = Nothing
            For Each candidate As Microsoft.Office.Interop.Word.Window In _document.Windows
                If candidate Is _targetWindow Then
                    liveWindow = candidate
                    Exit For
                End If
            Next
            If liveWindow Is Nothing Then
                If _taskPane IsNot Nothing Then Return False
                liveWindow = _document.Windows(1)
                _targetWindow = liveWindow
            End If
            If app.ActiveWindow IsNot liveWindow Then liveWindow.Activate()
            Return app.ActiveWindow Is liveWindow AndAlso app.ActiveDocument Is _document AndAlso liveWindow.Document Is _document
        Catch ex As System.Exception
            TraceWordPlan("Chat target no longer available: " & ex.ToString())
            Return False
        End Try
    End Function

    Private Sub OpenChatReview(sender As System.Object, e As System.EventArgs)
        If ChatLifetimeEnded OrElse _changingHost OrElse _paneHost Is Nothing OrElse sender IsNot _paneHost.AutoButton Then Return
        If _taskPane Is Nothing OrElse Not ActivateChatTarget() Then Return
        Globals.ThisAddIn.ShowAutoReview(_targetWindow)
    End Sub

    Private Sub ToggleChatHost(sender As System.Object, e As System.EventArgs)
        If _changingHost OrElse ChatLifetimeEnded Then Return
        Dim wasDocked As System.Boolean = _taskPane IsNot Nothing
        If Not wasDocked Then
            DockChat()
        Else
            _changingHost = True
            Try
                ReleasePane()
                ShowFloatingChat()
            Finally
                _changingHost = False
            End Try
        End If
        If ChatVisible AndAlso wasDocked <> (_taskPane IsNot Nothing) Then
            Global.SharedLibrary.SharedLibrary.InkyDisplay.RememberHost("Word.Chat", _taskPane Is Nothing)
        End If
    End Sub

    Private Sub DockChat()
        _changingHost = True
        Try
            If Not ActivateChatTarget() Then Throw New System.InvalidOperationException("The original Word window is unavailable.")
            _paneHost = New WordChatPaneHost() With {.Font = Me.Font}
            AddHandler _paneHost.AutoButton.Click, AddressOf OpenChatReview
            AddHandler _paneHost.Releasing, AddressOf PaneHostReleasing
            AddHandler _paneHost.CloseRequested, AddressOf ClosePaneChat
            _taskPane = Globals.ThisAddIn.CustomTaskPanes.Add(_paneHost, "Inky Chat", _targetWindow)
            _taskPane.DockPosition = Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight
            _taskPane.DockPositionRestrict = Microsoft.Office.Core.MsoCTPDockPositionRestrict.msoCTPDockPositionRestrictNoChange
            Try
                Dim desired = If(_paneWidth > 0, CInt(_paneWidth * Me.DeviceDpi / 96.0R), Me.Font.Height * 25)
                _taskPane.Width = System.Math.Min(desired, System.Windows.Forms.Screen.FromHandle(New System.IntPtr(_targetWindow.Hwnd)).WorkingArea.Width \ 2)
            Catch widthError As System.Exception
                TraceWordPlan("Using the Word pane width: " & widthError.ToString())
            End Try
            _taskPane.Visible = True
            If Not _taskPane.Visible Then Throw New System.InvalidOperationException("Word did not display the chat pane.")
            _windowInputHeight = splitChat.Panel2.Height
            _paneHost.ChatBody.Controls.Add(_chatFrame)
            Global.SharedLibrary.SharedLibrary.InkyDisplay.TrackPane(_paneHost, _taskPane)
            _paneHost.AutoButton.AccessibleDescription = "Review original document text during writing pauses."
            _contextToolTip.SetToolTip(_paneHost.AutoButton, _paneHost.AutoButton.AccessibleDescription)
            SetPaneLayout(True)
            QueueInputFit(Me, System.EventArgs.Empty)
            Globals.ThisAddIn.FitReviewPanes(_targetWindow, Me)
            Me.Hide()
            ReleaseChatOwner()
            FocusChatInput()
        Catch ex As System.Exception
            TraceWordPlan("Docking failed, restoring the chat window: " & ex.ToString())
            ReleasePane()
            ShowFloatingChat()
            ChatMessage("Word could not display the pane. Your chat is open in its own window.")
        Finally
            _changingHost = False
        End Try
    End Sub

    Private Sub ShowFloatingChat()
        If ChatLifetimeEnded Then Return
        If Me.WindowState = System.Windows.Forms.FormWindowState.Minimized Then Me.WindowState = System.Windows.Forms.FormWindowState.Normal
        Global.SharedLibrary.SharedLibrary.SharedMethods.EnsureVisibleOnScreen(Me)
        If Not Me.Visible Then Me.Show()
        Me.Activate()
        FocusChatInput()
    End Sub

    Private Sub ReleasePane()
        Dim pane As Microsoft.Office.Tools.CustomTaskPane = _taskPane
        Dim host As WordChatPaneHost = _paneHost
        If host Is Nothing Then Return
        RemoveHandler host.AutoButton.Click, AddressOf OpenChatReview
        RemoveHandler host.Releasing, AddressOf PaneHostReleasing
        RemoveHandler host.CloseRequested, AddressOf ClosePaneChat
        If host.ClientSize.Width > 0 Then _paneWidth = CInt(host.ClientSize.Width * 96.0R / System.Math.Max(1, host.DeviceDpi))
        RestoreWindowLayout()
        If pane Is Nothing Then
            host.Dispose()
        ElseIf Not Globals.ThisAddIn.IsHostModelessClosing Then
            Try
                pane.Visible = False
            Catch ex As System.Exception
                TraceWordPlan("Hide chat pane: " & ex.ToString())
            End Try
            Try
                Globals.ThisAddIn.CustomTaskPanes.Remove(pane)
            Catch ex As System.Exception
                TraceWordPlan("Remove chat pane: " & ex.ToString())
            End Try
        End If
    End Sub

    ' VSTO can dispose a pane before the add-in Shutdown event. Detach the shared
    ' controls before UserControl.Dispose walks its children. Do not call Remove here.
    Private Sub PaneHostReleasing(sender As System.Object, e As System.EventArgs)
        If sender Is _paneHost Then RestoreWindowLayout()
    End Sub

    Private Sub RestoreWindowLayout()
        If _paneHost IsNot Nothing Then _contextToolTip.SetToolTip(_paneHost.AutoButton, Nothing)
        _taskPane = Nothing
        _paneHost = Nothing
        If _chatFrame.IsDisposed OrElse _chatFrame.Parent Is Me Then Return
        If Me.IsDisposed OrElse Me.Disposing Then
            _chatFrame.Dispose()
            Return
        End If
        Me.Controls.Add(_chatFrame)
        SetPaneLayout(False)
    End Sub

    Private Sub ClosePaneChat(sender As System.Object, e As System.EventArgs)
        HideChatView()
    End Sub

    ' X, Escape and Hide end only the presentation. Keep the live document,
    ' input, pending response and recent changes together until Word closes it.
    Private Sub HideChatView()
        If ChatLifetimeEnded OrElse _changingHost OrElse _endingDocumentChat Then Return
        RefreshDocumentIdentity()
        SaveChatWindowBounds()
        Try
            If _taskPane IsNot Nothing Then
                _taskPane.Visible = False
            Else
                Me.Hide()
            End If
            ReleaseChatOwner()
        Catch ex As System.Exception
            TraceWordPlan("Cannot hide chat: " & ex.ToString())
        End Try
    End Sub

    Friend Sub EndDocumentChat()
        If _endingDocumentChat OrElse ChatLifetimeEnded Then Return
        _endingDocumentChat = True
        Me.Close()
    End Sub

    Private Sub DisposeChatHosts(sender As System.Object, e As System.EventArgs)
        ReleaseChatOwner()
        ReleasePane()
        RemoveHandler Microsoft.Win32.SystemEvents.DisplaySettingsChanged, AddressOf OnDisplaySettingsChanged
        _contextToolTip.Dispose()
        _more.Dispose()
        _targetWindow = Nothing
        _document = Nothing
    End Sub

    Private Sub SetCompactCaptions(compact As System.Boolean)
        _switchHost.Text = If(compact, "Undock", "Dock in Word")
        chkIncludeselection.Text = If(compact, "Selection", "Include selection")
        chkIncludeDocText.Text = If(compact, "Document", "Include document")
        chkPermitCommands.Text = If(compact, "Allow edits", "Grant write access")
        _contextToolTip.SetToolTip(_switchHost, If(compact, "Open this chat in its own window", "Move this chat into its Word document"))
        _contextToolTip.SetToolTip(_more, Me.Text)
    End Sub

    Private Sub SetPaneLayout(compact As System.Boolean)
        mainLayout.SuspendLayout()
        Try
            mainLayout.Padding = If(compact, New System.Windows.Forms.Padding(3), _windowPadding)
            lblInstructions.Visible = Not compact
            _contextToolTip.SetToolTip(chkStayOnTop, If(compact, "Applies to the floating chat window", ""))
            _paneBar.Visible = compact
            pnlButtons.Visible = Not compact
            pnlCheckboxes.Visible = Not compact
            _more.Text = "More…"
            SetCompactCaptions(compact)
            If compact Then
                _paneBar.Controls.AddRange(New System.Windows.Forms.Control() {
                    chkIncludeselection, chkIncludeDocText, chkPermitCommands})
                _clearWindowIndex = pnlButtons.Controls.GetChildIndex(btnClear)
                _paneHost.SendButtons.Controls.AddRange(New System.Windows.Forms.Control() {btnSend, _turn.StopButton, btnClear})
                If _agentMode.ToggleButton.Parent IsNot Nothing Then _paneHost.SendButtons.Controls.Add(_agentMode.ToggleButton)
                _paneHost.Actions.Controls.AddRange(New System.Windows.Forms.Control() {_paneHost.SendButtons, _more, _paneHost.HostButtons})
                _paneHost.HostButtons.Controls.AddRange(New System.Windows.Forms.Control() {_switchHost, _paneHost.AutoButton})
            Else
                Dim scope As System.Windows.Forms.Control() = {chkIncludeselection, chkIncludeDocText, chkPermitCommands}
                pnlCheckboxes.Controls.AddRange(scope)
                For i As System.Int32 = 0 To scope.Length - 1
                    pnlCheckboxes.Controls.SetChildIndex(scope(i), i)
                Next
                _paneBar.Controls.Add(_more)
                pnlButtons.Controls.Add(btnSend)
                pnlButtons.Controls.SetChildIndex(btnSend, 0)
                pnlButtons.Controls.Add(_switchHost)
                pnlButtons.Controls.SetChildIndex(_switchHost, 1)
                pnlButtons.Controls.Add(_turn.StopButton)
                pnlButtons.Controls.SetChildIndex(_turn.StopButton, 1)
                If _agentMode.ToggleButton.Parent IsNot Nothing Then pnlButtons.Controls.Add(_agentMode.ToggleButton)
                pnlButtons.Controls.Add(btnClear)
                pnlButtons.Controls.SetChildIndex(btnClear, _clearWindowIndex)
            End If
        Finally
            mainLayout.ResumeLayout(True)
        End Try
        SyncChatHost()
        Dim distance As System.Int32 = splitChat.Height - splitChat.SplitterWidth -
            System.Math.Max(splitChat.Panel2MinSize, If(compact, _paneInputHeight, _windowInputHeight))
        If distance >= splitChat.Panel1MinSize Then splitChat.SplitterDistance = distance
    End Sub

    Private Sub ToggleMore(sender As System.Object, e As System.EventArgs)
        Dim expand As System.Boolean = Not pnlButtons.Visible
        mainLayout.SuspendLayout()
        pnlButtons.Visible = expand
        pnlCheckboxes.Visible = expand
        _more.Text = If(expand, "Less", "More…")
        mainLayout.ResumeLayout(True)
    End Sub

    ' Measure native edit lines after Word has finished docking or reflowing the input.
    Private Sub QueueInputFit(sender As System.Object, e As System.EventArgs)
        If _inputFitPending OrElse _paneHost Is Nothing OrElse Not Me.IsHandleCreated OrElse ChatLifetimeEnded Then Return
        _inputFitPending = True
        Me.BeginInvoke(New System.Action(AddressOf FitInput))
    End Sub

    Private Sub FitInput()
        _inputFitPending = False
        If _paneHost Is Nothing OrElse ChatLifetimeEnded OrElse Not txtUserInput.IsHandleCreated OrElse
            _chatFrame.Parent IsNot _paneHost.ChatBody OrElse txtUserInput.ClientSize.Width < 1 Then Return
        Dim lines As System.Int32 = System.Math.Min(3, 1 + txtUserInput.GetLineFromCharIndex(txtUserInput.TextLength))
        Dim border As System.Int32 = System.Math.Max(0, txtUserInput.Height - txtUserInput.ClientSize.Height)
        Dim needed As System.Int32 = System.Math.Max(splitChat.Panel2MinSize, lines * txtUserInput.Font.Height + border + 4)
        Dim available As System.Int32 = splitChat.Height - splitChat.SplitterWidth
        If available < splitChat.Panel1MinSize + splitChat.Panel2MinSize Then Return
        Dim heightWanted As System.Int32 = System.Math.Min(needed, available - splitChat.Panel1MinSize)
        ' Preserve a larger height the user chose with the splitter.
        If splitChat.Panel2.Height > System.Math.Max(_paneInputHeight, heightWanted) + 2 Then Return
        _paneInputHeight = heightWanted
        If splitChat.SplitterDistance <> available - heightWanted Then splitChat.SplitterDistance = available - heightWanted
    End Sub

    Private Sub UpdatePaneScroll(sender As System.Object, e As System.Windows.Forms.LayoutEventArgs)
        If _paneHost Is Nothing OrElse _chatFrame.Parent IsNot _paneHost.ChatBody OrElse ChatLifetimeEnded Then Return
        If _chatView IsNot Nothing AndAlso _chatView.Active Then Return
        Dim width As System.Int32 = System.Math.Max(1, _paneHost.ChatBody.ClientSize.Width - mainLayout.Padding.Horizontal -
            System.Windows.Forms.SystemInformation.VerticalScrollBarWidth)
        Dim minHeight As System.Int32 = mainLayout.Padding.Vertical + splitChat.Margin.Vertical +
            splitChat.Panel1MinSize + splitChat.Panel2MinSize + splitChat.SplitterWidth
        Dim minWidth As System.Int32 = 0
        For Each row As System.Windows.Forms.FlowLayoutPanel In {_paneBar, pnlCheckboxes, pnlButtons}
            If Not row.Visible Then Continue For
            For Each child As System.Windows.Forms.Control In row.Controls
                If child.Visible Then minWidth = System.Math.Max(minWidth, child.PreferredSize.Width + child.Margin.Horizontal + row.Padding.Horizontal + row.Margin.Horizontal)
            Next
            minHeight += row.GetPreferredSize(New System.Drawing.Size(System.Math.Max(1, width - row.Margin.Horizontal), 0)).Height + row.Margin.Vertical
        Next
        Dim required As New System.Drawing.Size(minWidth + mainLayout.Padding.Horizontal, minHeight)
        If _paneHost.ChatBody.AutoScrollMinSize <> required Then _paneHost.ChatBody.AutoScrollMinSize = required
    End Sub
End Class

Public NotInheritable Class WordChatPaneHost
    Inherits System.Windows.Forms.UserControl

    ' Keep the shortcut outside the scrolling surface, even with More expanded.
    Friend ReadOnly ChatBody As New System.Windows.Forms.Panel With {
        .AutoScroll = True, .Dock = System.Windows.Forms.DockStyle.Fill}
    Friend ReadOnly Actions As New System.Windows.Forms.FlowLayoutPanel With {
        .Dock = System.Windows.Forms.DockStyle.Bottom, .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink}
    Friend ReadOnly SendButtons As New System.Windows.Forms.FlowLayoutPanel With {
        .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
        .WrapContents = False, .Margin = System.Windows.Forms.Padding.Empty}
    Friend ReadOnly HostButtons As New System.Windows.Forms.FlowLayoutPanel With {
        .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
        .WrapContents = False, .Margin = System.Windows.Forms.Padding.Empty}
    Friend ReadOnly AutoButton As New System.Windows.Forms.Button With {.Text = "Inky Auto"}

    Public Sub New()
        WordPaneButtons.Style(AutoButton)
        Me.Controls.Add(ChatBody)
        Me.Controls.Add(Actions)
    End Sub

    Friend Event Releasing As System.EventHandler
    Friend Event CloseRequested As System.EventHandler

    Protected Overrides Function ProcessCmdKey(ByRef msg As System.Windows.Forms.Message, keyData As System.Windows.Forms.Keys) As System.Boolean
        If keyData = System.Windows.Forms.Keys.Escape Then
            RaiseEvent CloseRequested(Me, System.EventArgs.Empty)
            Return True
        End If
        Return MyBase.ProcessCmdKey(msg, keyData)
    End Function

    Protected Overrides Sub Dispose(disposing As System.Boolean)
        Try
            If disposing AndAlso Not IsDisposed Then RaiseEvent Releasing(Me, System.EventArgs.Empty)
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub
End Class
