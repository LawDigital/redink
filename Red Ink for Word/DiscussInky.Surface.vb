' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.

' =============================================================================
' File: DiscussInky.Surface.vb
' Purpose: Present Discuss this and its native controls.
' Architecture: Dispatch WebView actions through the discussion host and its dialog owner.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Namespace My
    Partial Friend NotInheritable Class MySettings
        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("False")>
        Public Property DiscussModernBounds As System.Boolean
            Get
                Return CBool(Me(NameOf(DiscussModernBounds)))
            End Get
            Set(value As System.Boolean)
                Me(NameOf(DiscussModernBounds)) = value
            End Set
        End Property
    End Class
End Namespace

Partial Public Class DiscussInky
    Private ReadOnly _agentMode As New WordAgentMode()

    Private Sub ToggleAgentMode(sender As System.Object, e As System.EventArgs)
        If FormLifetimeEnded OrElse Not _btnSend.Enabled OrElse Not _txtInput.Enabled OrElse _turn.RequestId.Length > 0 Then Return
        If Not _agentMode.Toggle(_context, Sub(message As System.String) AppendSystemError(message)) Then Return
        _selectedToolsForChat = Nothing
        _chkEnableTooling.Visible = Not _agentMode.Active
        _chkAdvancedTools.Visible = Not _agentMode.Active
        _btnAlternateModel.Enabled = Not _agentMode.Active
        UpdateWindowTitle()
        UpdateToolingControlsState()
        _discussionView?.RefreshView()
    End Sub

    Private _discussionView As WordInkySurface
    Private ReadOnly _discussionFrame As New System.Windows.Forms.Panel With {.Dock = System.Windows.Forms.DockStyle.Fill}
    Private _discussionTable As System.Windows.Forms.TableLayoutPanel
    Private _discussionHost As Global.SharedLibrary.SharedLibrary.InkyWindowHost
    Private _discussionInitialized As System.Boolean

    Private Function DiscussionOwner() As System.Windows.Forms.IWin32Window
        If _discussionHost IsNot Nothing Then Return _discussionHost.DialogOwner
        Return Global.SharedLibrary.SharedLibrary.SharedMethods.IfOwnerOnCurrentThread(Me)
    End Function

    Private Function DiscussionOwnerHandle() As System.IntPtr
        Dim owner As System.Windows.Forms.IWin32Window = DiscussionOwner()
        Return If(owner Is Nothing, System.IntPtr.Zero, owner.Handle)
    End Function

    Private Sub DiscussionVisibilityChanged(sender As System.Object, e As System.EventArgs)
        If Me.Visible Then
            If _ownerScope Is Nothing Then _ownerScope = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(Me)
        Else
            _ownerScope?.Dispose()
            _ownerScope = Nothing
        End If
    End Sub

    Private Sub RefreshDiscussionHost()
        If _discussionView Is Nothing OrElse FormLifetimeEnded Then Return
        Dim docked As System.Boolean = _discussionHost.Docked
        _discussionView.SetClassicDock(If(docked, "Undock", "Dock in Word"))
        Dim compact As System.Boolean = docked AndAlso _discussionView.ClassicMode
        _discussionTable.AutoScrollMinSize = If(compact, New System.Drawing.Size(Me.Font.Height * 21, Me.Font.Height * 50), System.Drawing.Size.Empty)
        _discussionTable.AutoScroll = compact
        _discussionView.RefreshView()
    End Sub

    Private _discussionSelection As System.String
    Private _discussionVersion As System.Int64
    Private _readingDiscussion As System.Boolean
    Private _discussionBacklog As New System.Collections.Generic.List(Of System.Object)()
    Private ReadOnly _discussionButtons As New System.Collections.Generic.Dictionary(Of System.String, System.Windows.Forms.Button)()

    Private Sub RestoreDiscussionBounds()
        Try
            Dim saved = My.Settings.DiscussFormSize
            Dim location = My.Settings.DiscussFormLocation
            Dim hasSize As System.Boolean = saved.Width > 0 AndAlso saved.Height > 0
            Dim area = If(hasSize, System.Windows.Forms.Screen.FromRectangle(New System.Drawing.Rectangle(location, saved)),
                          System.Windows.Forms.Screen.FromControl(Me)).WorkingArea
            Me.MinimumSize = New System.Drawing.Size(System.Math.Min(Me.MinimumSize.Width, area.Width),
                                                     System.Math.Min(Me.MinimumSize.Height, area.Height))
            ' Enlarge older windows once. Respect subsequent manual resizing, including smaller sizes.
            If Not hasSize OrElse Not My.Settings.DiscussModernBounds Then
                Dim scale As System.Double = Me.DeviceDpi / 96.0R
                saved.Width = System.Math.Max(saved.Width, CInt(System.Math.Min(1120 * scale, area.Width * 0.92R)))
                saved.Height = System.Math.Max(saved.Height, CInt(System.Math.Min(780 * scale, area.Height * 0.92R)))
            End If
            Me.Size = New System.Drawing.Size(System.Math.Min(saved.Width, area.Width), System.Math.Min(saved.Height, area.Height))
            If Not hasSize Then location = New System.Drawing.Point(area.Left + (area.Width - Me.Width) \ 2, area.Top + (area.Height - Me.Height) \ 2)
            Me.Location = New System.Drawing.Point(System.Math.Max(area.Left, System.Math.Min(location.X, area.Right - Me.Width)),
                                                   System.Math.Max(area.Top, System.Math.Min(location.Y, area.Bottom - Me.Height)))
            Global.SharedLibrary.SharedLibrary.SharedMethods.EnsureVisibleOnScreen(Me)
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("DISCUSS_BOUNDS", ex.ToString())
            Global.SharedLibrary.SharedLibrary.SharedMethods.EnsureVisibleOnScreen(Me)
        End Try
    End Sub

    Private Sub InitializeDiscussionSurface(table As System.Windows.Forms.Control)
        _discussionTable = DirectCast(table, System.Windows.Forms.TableLayoutPanel)
        _discussionFrame.Controls.Add(table)
        Me.Controls.Add(_discussionFrame)
        _discussionHost = New Global.SharedLibrary.SharedLibrary.InkyWindowHost(Me, _discussionFrame, "Word.Discuss",
            "Discuss This", AddressOf RefreshDiscussionHost, AddressOf FocusDiscussionInput, defaultWindow:=True)
        AddHandler Me.VisibleChanged, AddressOf DiscussionVisibilityChanged
        Try
            _discussionView = New WordInkySurface(_discussionFrame, table, AddressOf DiscussionPresentation, AddressOf DiscussionAction, "Word.Discuss", "Loading Discuss This…")
            _discussionView.CheckDialogOwner = AddressOf DiscussionOwner
            _discussionView.SetClassicDock("Dock in Word")
            AddHandler _discussionView.Connected, AddressOf DiscussionConnected
            AddHandler _discussionView.DisplayChanged, AddressOf DiscussionDisplayChanged
            _discussionButtons.Add("send", _btnSend)
            _discussionButtons.Add("clear", _btnClear)
            _discussionButtons.Add("hide", _btnClose)
            _discussionButtons.Add("sendDoc", _btnSendToDoc)
            _discussionButtons.Add("insertDoc", _btnInsertSelectionToDoc)
            _discussionButtons.Add("persona", _btnPersona)
            _discussionButtons.Add("mission", _btnMission)
            _discussionButtons.Add("editPersona", _btnEditPersona)
            _discussionButtons.Add("context", _btnKnowledge)
            _discussionButtons.Add("manageDocs", _btnManageDocs)
            _discussionButtons.Add("manageIndexes", _btnManageIndexes)
            _discussionButtons.Add("archive", _btnArchive)
            _discussionButtons.Add("model", _btnAlternateModel)
            _discussionButtons.Add("autoRespond", _btnAutoRespond)
            _discussionButtons.Add("sortOut", _btnSortOut)
            _discussionButtons.Add("tools", _btnTools)
            For Each item As System.Windows.Forms.Control In _txtInput.Parent.Controls
                If TypeOf item Is System.Windows.Forms.Button Then
                    _discussionButtons.Add("mic", DirectCast(item, System.Windows.Forms.Button))
                    Exit For
                End If
            Next
            With _discussionView
                For Each button As System.Windows.Forms.Button In _discussionButtons.Values
                    .Watch(button)
                Next
                .Watch(Me, _txtInput, _lnkEditMemory)
                .Bind("activeDoc", _chkIncludeActiveDoc)
                .Bind("persist", _chkPersistKnowledge)
                .Bind("agents", _chkEnableTooling)
                .Bind("advanced", _chkAdvancedTools)
                .Bind("log", _chkShowToolingLog)
                .Bind("memory", _chkInkyMemory)
            End With
            AddHandler _txtInput.TextChanged, AddressOf DiscussionInputChanged
        Catch ex As System.Exception
            _discussionBacklog = Nothing
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("DISCUSS_CLASSIC_VIEW", ex.ToString())
            If _discussionView IsNot Nothing Then _discussionView.RestoreClassic(ex)
        End Try
    End Sub

    Private Sub StartDiscussionSurface(sender As System.Object, e As System.EventArgs)
        If Not FormLifetimeEnded AndAlso _discussionView IsNot Nothing Then _discussionView.Start()
    End Sub

    ' Keep the existing document, transcript persistence and archive pipeline authoritative.
    ' Buffer only events before WebView2 is ready. A manual Classic switch keeps both views live.
    Private Sub MirrorDiscussion(message As System.Object, Optional reset As System.Boolean = False)
        If _discussionBacklog IsNot Nothing Then
            If reset Then _discussionBacklog.Clear()
            _discussionBacklog.Add(message)
        ElseIf _discussionView IsNot Nothing AndAlso _discussionView.Available Then
            _discussionView.Post(message)
        End If
    End Sub

    Private Sub DiscussionConnected(sender As System.Object, e As System.EventArgs)
        Dim backlog = _discussionBacklog
        _discussionBacklog = Nothing
        If backlog Is Nothing Then Return
        For Each message As System.Object In backlog
            _discussionView.Post(message)
        Next
    End Sub

    Private Sub DiscussionDisplayChanged(sender As System.Object, e As System.EventArgs)
        If FormLifetimeEnded Then Return
        If Not _discussionView.KeepsTranscript Then _discussionBacklog = Nothing
        PublishDiscussionInput()
        RefreshDiscussionHost()
        If _discussionFrame.ContainsFocus Then FocusDiscussionInput()
    End Sub

    Private Sub FocusDiscussionInput()
        If _discussionView IsNot Nothing AndAlso _discussionView.Active Then
            If _txtInput.Enabled Then _discussionView.FocusView()
        Else
            _txtInput.Focus()
        End If
    End Sub

    Private Function DiscussionPresentation() As System.Object
        Dim buttons As New System.Collections.Generic.Dictionary(Of System.String, System.Object)()
        For Each pair In _discussionButtons
            Dim button = pair.Value
            buttons.Add(pair.Key, New With {
                .caption = button.Text, .tip = _toolTip.GetToolTip(button), .enabled = button.Enabled,
                .visible = button.Parent IsNot Nothing AndAlso button.Visible})
        Next
        Return New With {
            .mode = "discuss", .floating = Not _discussionHost.Docked, .actions = buttons, .persona = _currentPersonaName, .mission = _currentMissionName,
            .agentAvailable = _agentMode.ToggleButton.Parent IsNot Nothing, .agentActive = _agentMode.Active,
            .agentName = _agentMode.Caption,
            .requestId = _turn.RequestId, .cancelling = _turn.Cancelling,
            .library = _context.INI_PromptLib, .canSend = _btnSend.Enabled AndAlso _txtInput.Enabled,
            .canClear = _btnClear.Enabled AndAlso _btnSend.Enabled, .inputEnabled = _txtInput.Enabled,
            .inputScale = _txtInput.Font.SizeInPoints / 10.0R,
            .canEditMemory = _lnkEditMemory.Visible AndAlso _lnkEditMemory.Enabled,
            .contextTip = _toolTip.GetToolTip(_chkPersistKnowledge),
            .loaded = _btnManageDocs.Enabled OrElse _btnManageIndexes.Enabled}
    End Function

    Private Sub DiscussionInputChanged(sender As System.Object, e As System.EventArgs)
        If Not _readingDiscussion Then PublishDiscussionInput()
    End Sub

    Private Sub PublishDiscussionInput()
        If _discussionView Is Nothing OrElse Not _discussionView.Active OrElse FormLifetimeEnded Then Return
        _discussionView.Post(New With {.draft = _txtInput.Text, .version = _discussionVersion,
                                       .caret = _txtInput.SelectionStart, .length = _txtInput.SelectionLength})
    End Sub

    Private Function ReadDiscussionInput(data As Newtonsoft.Json.Linq.JObject) As System.Boolean
        Dim version As System.Int64 = CLng(data("version"))
        If version < _discussionVersion Then Return False
        _discussionVersion = version
        If Not _txtInput.Enabled Then
            PublishDiscussionInput()
            Return False
        End If
        _readingDiscussion = True
        Try
            Dim value As System.String = CStr(data("text"))
            If Not System.String.Equals(_txtInput.Text, value, System.StringComparison.Ordinal) Then _txtInput.Text = value
            _txtInput.Select(CInt(data("caret")), CInt(data("length")))
            Return True
        Finally
            _readingDiscussion = False
        End Try
    End Function

    Private Sub DiscussionAction(key As System.String, data As Newtonsoft.Json.Linq.JObject)
        If FormLifetimeEnded OrElse _discussionHost.Busy Then Return
        If key = "detach" Then
            _discussionHost.ToggleHost()
            Return
        End If
        Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(DiscussionOwner())
            DispatchDiscussion(key, data)
        End Using
    End Sub

    Private Sub DispatchDiscussion(key As System.String, data As Newtonsoft.Json.Linq.JObject)
        Select Case key
            Case "agentModel"
                ToggleAgentMode(Nothing, System.EventArgs.Empty)
                Return
            Case "cancelRequest"
                _turn.Cancel(CStr(data("requestId")))
                Return
            Case "draft", "send", "previous", "slash", "mic"
                If Not ReadDiscussionInput(data) OrElse key = "draft" Then Return
            Case "clearNow"
                key = "clear"
            Case "knowledgeTip"
                OnPersistKnowledgeTooltipRefresh(_chkPersistKnowledge, System.EventArgs.Empty)
                Return
            Case "inputZoom"
                AdjustDiscussionFont(System.Math.Sign(CInt(data("delta"))))
                Return
            Case "link"
                If Not Global.SharedLibrary.SharedLibrary.SharedMethods.SafeOpenExternalLink(CStr(data("url"))) Then
                    _discussionView.Post(New With {.toast = "Could not open this link."})
                End If
                Return
            Case "copy"
                Try
                    Dim value As System.String = CStr(data("text"))
                    If Not System.String.IsNullOrEmpty(value) Then System.Windows.Forms.Clipboard.SetText(value)
                    _discussionView.Post(New With {.toast = "Copied"})
                Catch ex As System.Exception
                    Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("DISCUSS_COPY", ex.ToString())
                    _discussionView.Post(New With {.toast = "Could not copy this answer."})
                End Try
                Return
        End Select

        ' Reuse the actual handlers and their owner scope, including archive and knowledge warnings.
        Select Case key
            Case "previous"
                OnInputKeyDown(_txtInput, New System.Windows.Forms.KeyEventArgs(System.Windows.Forms.Keys.Control Or System.Windows.Forms.Keys.P))
            Case "slash"
                Dim press As New System.Windows.Forms.KeyPressEventArgs("/"c)
                OnInputKeyPress(_txtInput, press)
                If Not press.Handled Then _txtInput.SelectedText = "/"
            Case "editmem"
                If _lnkEditMemory.Enabled AndAlso _lnkEditMemory.Visible Then OnEditMemoryClicked(_lnkEditMemory, Nothing)
            Case Else
                Dim button As System.Windows.Forms.Button = Nothing
                If Not _discussionButtons.TryGetValue(key, button) OrElse button.Parent Is Nothing OrElse
                    Not button.Visible OrElse Not button.Enabled Then Return
                If key = "clear" AndAlso Not _btnSend.Enabled Then Return
                Try
                    If key = "insertDoc" Then _discussionSelection = If(CStr(data("selection")), "")
                    button.PerformClick()
                Finally
                    _discussionSelection = Nothing
                End Try
        End Select
        If FormLifetimeEnded Then Return
        If key = "previous" OrElse key = "slash" OrElse key = "mic" Then
            PublishDiscussionInput()
            FocusDiscussionInput()
        End If
    End Sub
End Class
