' Part of "Red Ink for Word"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: WordInkySurface.vb
' Purpose: Host the embedded Inky surface for the Office add-ins.
' Architecture: Serialize WebView commands on the UI thread and publish native state.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On

Namespace My
    Partial Friend NotInheritable Class MySettings
        <Global.System.Configuration.UserScopedSettingAttribute(), Global.System.Configuration.DefaultSettingValueAttribute("95")>
        Public Property InkyTextPercent As System.Int32
            Get
                Return CInt(Me(NameOf(InkyTextPercent)))
            End Get
            Set(value As System.Int32)
                Me(NameOf(InkyTextPercent)) = value
            End Set
        End Property
    End Class
End Namespace

' Presentation only. The document-scoped WinForms instance remains the authority for
' permissions, commands, async work, persistence and lifetime in either host.
' Shared by Word and Excel Chat, Help me Inky, Discuss This and the Word/Outlook review panes.
' The WebView stays alive during manual view changes. Only actual failures
' release it. All hosts use the same font scale rules and keyboard handling.
Friend NotInheritable Class WordInkySurface
    Private ReadOnly _parent As System.Windows.Forms.Control
    Private ReadOnly _native As System.Windows.Forms.Control
    ' Keep one opaque WinForms layer between the controller HWND and the
    ' native model. Docking and DPI changes cannot expose individual native
    ' controls while the browser is still synchronizing its own viewport.
    Private ReadOnly _layer As New System.Windows.Forms.Panel With {
        .Dock = System.Windows.Forms.DockStyle.Fill, .BackColor = System.Drawing.SystemColors.Window, .TabStop = False}
    Private ReadOnly _watched As New System.Collections.Generic.HashSet(Of System.Windows.Forms.Control)()
    Private _web As New InkyBrowser()
    Private _closed, _refitQueued, _startRequested As System.Boolean

    Private NotInheritable Class InkyBrowser
        Inherits Global.SharedLibrary.SharedLibrary.DpiAwareWebView2

        Private WithEvents _events As Microsoft.Web.WebView2.Core.CoreWebView2
        Private _owner As WordInkySurface

        Friend Sub Connect(owner As WordInkySurface)
            _owner = owner
            _events = CoreWebView2
        End Sub

        Private Function Current() As System.Boolean
            Return _owner IsNot Nothing AndAlso _owner.IsCurrent(Me)
        End Function

        Private Sub Starting(sender As System.Object, e As Microsoft.Web.WebView2.Core.CoreWebView2NavigationStartingEventArgs) Handles _events.NavigationStarting
            If Not Current() Then
                e.Cancel = True
                Return
            End If
            _owner.Navigating(sender, e)
        End Sub

        Private Sub BlockWindow(sender As System.Object, e As Microsoft.Web.WebView2.Core.CoreWebView2NewWindowRequestedEventArgs) Handles _events.NewWindowRequested
            e.Handled = True
        End Sub

        Private Sub Received(sender As System.Object, e As Microsoft.Web.WebView2.Core.CoreWebView2WebMessageReceivedEventArgs) Handles _events.WebMessageReceived
            If Current() Then _owner.Receive(sender, e)
        End Sub

        Private Sub ProcessFault(sender As System.Object, e As Microsoft.Web.WebView2.Core.CoreWebView2ProcessFailedEventArgs) Handles _events.ProcessFailed
            If Current() Then _owner.DeferFailure("WebView2: " & e.ProcessFailedKind.ToString())
        End Sub

        Private Sub Finished(sender As System.Object, e As Microsoft.Web.WebView2.Core.CoreWebView2NavigationCompletedEventArgs) Handles _events.NavigationCompleted
            If Current() AndAlso Not e.IsSuccess AndAlso Not _owner._ready Then _owner.DeferFailure("Navigation: " & e.WebErrorStatus.ToString())
        End Sub

        Friend Sub SynchronizeViewport()
            If Not Current() OrElse Not IsHandleCreated OrElse Not Visible OrElse Width <= 0 OrElse Height <= 0 Then Return
            ' WebView2 WinForms commits controller bounds in OnSizeChanged.
            ' A deferred controller, reparent or DPI transition may leave the
            ' same managed Size and therefore skip the normal notification.
            MyBase.OnSizeChanged(System.EventArgs.Empty)
        End Sub

        Protected Overrides Sub Dispose(disposing As System.Boolean)
            If disposing Then
                _owner = Nothing
                Try
                    ' Remove all five event subscriptions before the base class
                    ' closes the COM controller, also on parent-driven disposal.
                    _events = Nothing
                Catch ex As System.Exception
                    System.Diagnostics.Trace.WriteLine("Inky.Disconnect: " & ex.GetType().Name)
                End Try
            End If
            MyBase.Dispose(disposing)
        End Sub
    End Class

    Private _isolated, _canRestart As System.Boolean
    Friend Property CanRebuildFromNative As System.Boolean
    ' Count only responsive, visible UI time. A delayed WM_TIMER after a blocked
    ' Office startup must never outrun the queued WebView2 completion callback.
    Private ReadOnly _deadline As New System.Windows.Forms.Timer With {.Interval = 500}
    Private ReadOnly _startupClock As New System.Diagnostics.Stopwatch()
    Private _startupElapsed As System.Int32
    Private _startupStage As System.String
    Private _painted As System.Boolean
    Friend Property StartupAvailable As System.Func(Of System.Boolean)
    Private ReadOnly _snapshot As System.Func(Of System.Object)
    Private ReadOnly _command As System.Action(Of System.String, Newtonsoft.Json.Linq.JObject)
    Private ReadOnly _checks As New System.Collections.Generic.Dictionary(Of System.String, System.Windows.Forms.CheckBox)()
    Private ReadOnly _clicks As New System.Collections.Generic.Dictionary(Of System.String, System.EventHandler)()
    Private _started, _ready, _failed, _queued, _navigated As System.Boolean
    Private _last As System.String
    Private _classic, _editorFocused As System.Boolean
    Private _reviewPaneFocused As System.Boolean
    Private ReadOnly _classicBar As New System.Windows.Forms.FlowLayoutPanel With {
        .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink, .Dock = System.Windows.Forms.DockStyle.Top, .Visible = False}
    Private ReadOnly _modernButton As New System.Windows.Forms.Button With {
        .Name = "InkyModernView", .Text = "Modern view", .TabStop = True}
    Private _dockButton As System.Windows.Forms.Button
    Private _startup As System.Windows.Forms.Label
    Private ReadOnly _feature As System.String
    Private _rememberModern As System.Boolean
    Friend ReadOnly Property ClassicMode As System.Boolean
        Get
            Return _classic OrElse _failed
        End Get
    End Property

    ' A cold Classic session keeps the same transcript until the first request for Modern.
    Friend ReadOnly Property KeepsTranscript As System.Boolean
        Get
            Return (_canRestart OrElse Not _failed) AndAlso (_classic OrElse _rememberModern OrElse Available)
        End Get
    End Property
    Private _dispatching As System.Boolean
    Private ReadOnly _pending As New System.Collections.Generic.Queue(Of System.String)()
    Friend Property CheckDialogOwner As System.Func(Of System.Windows.Forms.IWin32Window)
    Friend Event DisplayChanged As System.EventHandler
    Friend Event Connected As System.EventHandler

    Friend ReadOnly Property Active As System.Boolean
        Get
            Return Available AndAlso Not _classic
        End Get
    End Property

    ' WebView2 can own keyboard input in a child outside the host UI thread.
    ' Reuse its editor focus notifications without querying or activating the page.
    Friend ReadOnly Property HasEditorInput As System.Boolean
        Get
            Return Active AndAlso _web.IsHandleCreated AndAlso _web.Visible AndAlso
                (_web.Focused OrElse _editorFocused OrElse _reviewPaneFocused) AndAlso
                Global.SharedLibrary.SharedLibrary.NativeMethods.IsWindowVisible(_web.Handle)
        End Get
    End Property

    Friend ReadOnly Property Available As System.Boolean
        Get
            Return _ready AndAlso IsCurrent(_web)
        End Get
    End Property

    Friend Sub New(parent As System.Windows.Forms.Control, native As System.Windows.Forms.Control,
                   snapshot As System.Func(Of System.Object),
                   command As System.Action(Of System.String, Newtonsoft.Json.Linq.JObject),
                   feature As System.String, Optional startupCaption As System.String = Nothing)
        _feature = feature
        _classic = Global.SharedLibrary.SharedLibrary.InkyDisplay.IsClassic(feature)
        LoadUserScale()
        _parent = parent
        _native = native
        _snapshot = snapshot
        _command = command
        StyleButton(_modernButton)
        _classicBar.Controls.Add(_modernButton)
        _parent.Controls.Add(_classicBar)
        _layer.Visible = Not _classic
        Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.WebView2DpiHost.MatchWindow(_parent)
            _parent.Controls.Add(_layer)
            AttachBrowser()
        End Using
        If System.String.IsNullOrEmpty(startupCaption) Then _native.BringToFront()
        AddHandler _parent.Disposed, AddressOf ParentDisposed
        AddHandler Global.SharedLibrary.SharedLibrary.InkyDisplay.ScaleChanged, AddressOf BoundControlChanged
        AddHandler _modernButton.Click, AddressOf ShowModern
        AddHandler _deadline.Tick, AddressOf CheckStartup
        AddHandler _parent.VisibleChanged, AddressOf HostLayoutChanged
        AddHandler _parent.ClientSizeChanged, AddressOf HostLayoutChanged
        AddHandler _parent.HandleCreated, AddressOf HostLayoutChanged
        AddHandler _parent.HandleDestroyed, AddressOf HostHandleLost
        AddHandler _parent.DpiChangedAfterParent, AddressOf HostLayoutChanged
        AddHandler _parent.ParentChanged, AddressOf HostLayoutChanged
        AddHandler _native.Enter, AddressOf RedirectFocus
        ' Keep the native controls live (their Visible and Enabled state drives the model).
        ' Install the opaque surface before Office shows its host for the first time.
        If _classic Then
            _native.BringToFront()
            _classicBar.Visible = True
            _classicBar.SendToBack()
        ElseIf Not System.String.IsNullOrEmpty(startupCaption) Then
            _startup = New System.Windows.Forms.Label With {
                .Dock = System.Windows.Forms.DockStyle.Fill, .AutoSize = False, .UseMnemonic = False,
                .BackColor = System.Drawing.SystemColors.Window, .ForeColor = System.Drawing.SystemColors.GrayText,
                .TextAlign = System.Drawing.ContentAlignment.MiddleCenter, .Text = startupCaption}
            _parent.Controls.Add(_startup)
            _startup.BringToFront()
        End If
    End Sub

    Private Sub AttachBrowser()
        _web.Dock = System.Windows.Forms.DockStyle.Fill
        _web.TabStop = False
        _web.AccessibleName = "Red Ink"
        AddHandler _web.PreviewKeyDown, AddressOf PreviewEditorKey
        AddHandler _web.KeyDown, AddressOf EditorKeyDown
        _layer.Controls.Add(_web)
    End Sub

    Private Shared Sub StyleButton(button As System.Windows.Forms.Button)
        button.AutoSize = True
        button.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink
        button.Margin = New System.Windows.Forms.Padding(2)
        button.Padding = New System.Windows.Forms.Padding(5, 1, 5, 1)
        button.FlatStyle = System.Windows.Forms.FlatStyle.Standard
        button.UseVisualStyleBackColor = True
        button.ForeColor = If(System.Windows.Forms.SystemInformation.HighContrast,
            System.Drawing.SystemColors.ControlText, System.Drawing.Color.Black)
    End Sub

    Private Shared Function StartupTime(previous As System.Int32, interval As System.Int64, usable As System.Boolean) As System.Int32
        If Not usable OrElse interval < 0 OrElse interval > 1500 Then Return previous
        Return previous + CInt(interval)
    End Function

    Private Sub StartupProgress(stage As System.String)
        _startupStage = stage
        _startupElapsed = 0
        _startupClock.Restart()
    End Sub

    Private Sub CheckStartup(sender As System.Object, e As System.EventArgs)
        If Not IsCurrent(_web) OrElse _painted Then Return
        Dim elapsed = _startupClock.ElapsedMilliseconds
        _startupClock.Restart()
        Dim usable = CanInitialize()
        If Not _started Then
            If usable Then Start()
            Return
        End If
        _startupElapsed = StartupTime(_startupElapsed, elapsed, usable)
        If _startupElapsed < 20000 Then Return
        Dim reason As System.String = "WebView2 startup timed out during " & _startupStage
        If Not RetryStartup(reason) Then Fail(reason)
    End Sub

    Private Function RetryStartup(reason As System.String) As System.Boolean
        ' At most one fresh controller per failed cold start. Never tear down
        ' a visible conversation or interrupt an intentional Classic session.
        If _isolated OrElse _failed OrElse _classic OrElse _painted OrElse Not _started OrElse
           (_ready AndAlso Not CanRebuildFromNative) OrElse _parent.IsDisposed OrElse _parent.Disposing Then Return False
        Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("INKY_CONTROLLER_RETRY", _feature & " " & _startupStage & " " & reason)
        RestartController()
        Return True
    End Function

    Private Sub EndStartup()
        If _startup Is Nothing Then Return
        Dim cover = _startup
        _startup = Nothing
        cover.Dispose()
    End Sub

    ' Keep Return out of the host's dialog navigation. WebView2 may route an
    ' accelerator through WinForms before it reaches the JavaScript listener.
    Private Sub PreviewEditorKey(sender As System.Object, e As System.Windows.Forms.PreviewKeyDownEventArgs)
        If Active AndAlso _editorFocused AndAlso e.KeyCode = System.Windows.Forms.Keys.Enter Then e.IsInputKey = True
    End Sub

    Private Sub EditorKeyDown(sender As System.Object, e As System.Windows.Forms.KeyEventArgs)
        If Not Active OrElse Not _editorFocused OrElse e.Shift OrElse e.KeyCode <> System.Windows.Forms.Keys.Enter Then Return
        e.SuppressKeyPress = True
        e.Handled = True
        QueueUi(Sub()
                    If Active AndAlso _editorFocused Then Post(New With {.enterKey = True})
                End Sub)
    End Sub

    Friend Shared Sub LoadUserScale()
        Global.SharedLibrary.SharedLibrary.InkyDisplay.LoadScale(ReadTextPercent())
    End Sub

    Private Shared Function ReadTextPercent() As System.Int32
        Try
            Dim value As System.Int32 = My.Settings.InkyTextPercent
            If value >= 80 AndAlso value <= 130 AndAlso value Mod 5 = 0 Then Return value
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("INKY_FONT_READ", ex.ToString())
        End Try
        Return 95
    End Function

    Private Sub SaveTextPercent(value As System.Int32)
        If Not Global.SharedLibrary.SharedLibrary.InkyDisplay.SetScale(value) Then
            _last = Nothing
            RefreshView()
            Post(New With {.toast = "Could not save the font size."})
        End If
    End Sub

    Private Sub RememberView(classic As System.Boolean)
        If Not Global.SharedLibrary.SharedLibrary.InkyDisplay.Remember(_feature, classic) Then
            _modernButton.Text = "Modern view (preference not saved)"
            If Active Then Post(New With {.toast = "Could not save the view preference."})
        Else
            _modernButton.Text = "Modern view"
        End If
        _modernButton.AccessibleName = _modernButton.Text
    End Sub

    Private Function IsCurrent(browser As Microsoft.Web.WebView2.WinForms.WebView2) As System.Boolean
        Return Not _closed AndAlso Not _failed AndAlso browser Is _web AndAlso Not browser.IsDisposed AndAlso
            Not browser.Disposing AndAlso Not _parent.IsDisposed AndAlso Not _parent.Disposing
    End Function

    Private Function CanInitialize() As System.Boolean
        Return _parent.IsHandleCreated AndAlso _parent.Visible AndAlso _parent.Enabled AndAlso
            _parent.ClientSize.Width > 0 AndAlso _parent.ClientSize.Height > 0 AndAlso
            (StartupAvailable Is Nothing OrElse StartupAvailable.Invoke())
    End Function

    ' A callback posted by an old controller must never act on its replacement.
    Private Function QueueUi(work As System.Action) As System.Boolean
        Dim browser = _web
        If Not IsCurrent(browser) OrElse Not _parent.IsHandleCreated Then Return False
        Try
            _parent.BeginInvoke(New System.Action(Sub()
                                                      If IsCurrent(browser) Then work.Invoke()
                                                  End Sub))
            Return True
        Catch ex As System.InvalidOperationException
            System.Diagnostics.Trace.WriteLine("Inky.Queue: " & ex.GetType().Name)
            Return False
        End Try
    End Function

    Private Sub HostHandleLost(sender As System.Object, e As System.EventArgs)
        _refitQueued = False
        _queued = False
        _editorFocused = False
        _reviewPaneFocused = False
        If Not _closed Then _deadline.Stop()
    End Sub

    Private Sub HostLayoutChanged(sender As System.Object, e As System.EventArgs)
        If _classic OrElse Not IsCurrent(_web) OrElse Not _parent.IsHandleCreated Then Return
        If Not _parent.Visible Then
            _editorFocused = False
            _reviewPaneFocused = False
            _deadline.Stop()
            Return
        End If
        If _startRequested AndAlso Not _painted AndAlso Not _deadline.Enabled Then
            _startupClock.Restart()
            _deadline.Start()
        End If
        If Not _refitQueued Then _refitQueued = QueueUi(AddressOf Refit)
    End Sub

    Private Sub Refit()
        _refitQueued = False
        If Not IsCurrent(_web) OrElse _classic OrElse Not _parent.Visible OrElse Not _parent.IsHandleCreated Then Return
        If Not _started Then
            If _startRequested Then Start()
            Return
        End If
        Try
            Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.WebView2DpiHost.MatchWindow(_parent)
                _parent.PerformLayout()
                Global.SharedLibrary.SharedLibrary.WebView2DpiHost.SynchronizeLayout(_web)
                _web.SynchronizeViewport()
            End Using
            If _pending.Count > 0 AndAlso Not _dispatching Then QueueUi(AddressOf Drain)
            If Active Then
                Post(New With {.refit = True})
                RefreshView()
            End If
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("INKY_REFIT", ex.ToString())
            DeferFailure("Layout: " & ex.GetType().Name)
        End Try
    End Sub

    Private Sub ReleaseBrowser()
        _ready = False
        _queued = False
        _refitQueued = False
        _editorFocused = False
        _reviewPaneFocused = False
        _pending.Clear()
        _last = Nothing
        RemoveHandler _web.PreviewKeyDown, AddressOf PreviewEditorKey
        RemoveHandler _web.KeyDown, AddressOf EditorKeyDown
        If _web.IsDisposed OrElse _web.Disposing Then Return
        Try
            _web.Dispose()
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("INKY_CONTROLLER_DISPOSE", ex.ToString())
            If Not _layer.IsDisposed Then _layer.Controls.Remove(_web)
        End Try
    End Sub

    Private Sub ParentDisposed(sender As System.Object, e As System.EventArgs)
        If _closed Then Return
        _closed = True
        RemoveHandler Global.SharedLibrary.SharedLibrary.InkyDisplay.ScaleChanged, AddressOf BoundControlChanged
        RemoveHandler _parent.Disposed, AddressOf ParentDisposed
        RemoveHandler _parent.VisibleChanged, AddressOf HostLayoutChanged
        RemoveHandler _parent.ClientSizeChanged, AddressOf HostLayoutChanged
        RemoveHandler _parent.HandleCreated, AddressOf HostLayoutChanged
        RemoveHandler _parent.HandleDestroyed, AddressOf HostHandleLost
        RemoveHandler _parent.DpiChangedAfterParent, AddressOf HostLayoutChanged
        RemoveHandler _parent.ParentChanged, AddressOf HostLayoutChanged
        RemoveHandler _native.Enter, AddressOf RedirectFocus
        RemoveHandler _modernButton.Click, AddressOf ShowModern
        If _dockButton IsNot Nothing Then RemoveHandler _dockButton.Click, AddressOf ClassicDockClick
        For Each item In _watched
            RemoveHandler item.EnabledChanged, AddressOf BoundControlChanged
            RemoveHandler item.TextChanged, AddressOf BoundControlChanged
            RemoveHandler item.VisibleChanged, AddressOf BoundControlChanged
        Next
        For Each box In _checks.Values
            RemoveHandler box.CheckedChanged, AddressOf BoundControlChanged
        Next
        _watched.Clear()
        _checks.Clear()
        _clicks.Clear()
        _startupClock.Stop()
        RemoveHandler _deadline.Tick, AddressOf CheckStartup
        _deadline.Dispose()
        ReleaseBrowser()
    End Sub

    Friend Sub SetClassicDock(caption As System.String)
        If _dockButton Is Nothing Then
            _dockButton = New System.Windows.Forms.Button()
            StyleButton(_dockButton)
            AddHandler _dockButton.Click, AddressOf ClassicDockClick
            _classicBar.Controls.Add(_dockButton)
        End If
        _dockButton.Text = caption
    End Sub

    Private Sub ClassicDockClick(sender As System.Object, e As System.EventArgs)
        If Not Active Then _command.Invoke("detach", New Newtonsoft.Json.Linq.JObject())
    End Sub

    ' A voluntary switch keeps the initialized controller, bindings and document
    ' session alive. Only a real initialization or rendering fault tears them down.
    Private Sub ShowClassic()
        If Not Active Then Return
        _editorFocused = False
        _reviewPaneFocused = False
        _classic = True
        RememberView(True)
        _web.TabStop = False
        _layer.Visible = False
        _native.BringToFront()
        EndStartup()
        _classicBar.Visible = True
        _classicBar.SendToBack()
        RaiseEvent DisplayChanged(Me, System.EventArgs.Empty)
    End Sub

    Private Sub ShowModern(sender As System.Object, e As System.EventArgs)
        If _failed AndAlso _canRestart Then
            _modernButton.Enabled = False
            _rememberModern = True
            RestartController()
            Return
        End If
        If Not _classic OrElse _failed Then Return
        _classic = False
        If Not _started Then
            ' First switch from a saved Classic session. Commit only after a successful paint.
            _rememberModern = True
            _modernButton.Enabled = False
            _layer.Visible = True
            Start()
            Return
        End If
        If Not Available Then Return
        _classicBar.Visible = False
        _layer.Visible = True
        _web.TabStop = True
        _layer.BringToFront()
        Refit()
        _last = Nothing
        Post(New With {.resumed = True})
        Publish()
        If Not Active Then Return
        RememberView(False)
        RaiseEvent DisplayChanged(Me, System.EventArgs.Empty)
        FocusView()
    End Sub

    ' Review panes and mail chat can opt in. The owner of keyboard input can
    ' change between the native Enter event and its queued WebView callback.
    Friend Property DeferViewFocus As System.Func(Of System.Boolean)

    Private Sub RedirectFocus(sender As System.Object, e As System.EventArgs)
        If DeferViewFocus IsNot Nothing AndAlso DeferViewFocus.Invoke() Then Return
        If Active AndAlso _web.IsHandleCreated Then
            QueueUi(Sub()
                        If _native.ContainsFocus Then FocusView()
                    End Sub)
        End If
    End Sub

    Friend Sub Watch(ParamArray controls As System.Windows.Forms.Control())
        For Each item As System.Windows.Forms.Control In controls
            If Not _watched.Add(item) Then Continue For
            AddHandler item.EnabledChanged, AddressOf BoundControlChanged
            AddHandler item.TextChanged, AddressOf BoundControlChanged
            AddHandler item.VisibleChanged, AddressOf BoundControlChanged
        Next
    End Sub

    Friend Sub Bind(key As System.String, box As System.Windows.Forms.CheckBox, Optional click As System.EventHandler = Nothing)
        _checks.Add(key, box)
        If click IsNot Nothing Then _clicks.Add(key, click)
        Watch(box)
        AddHandler box.CheckedChanged, AddressOf BoundControlChanged
    End Sub

    ' Keep the embedded Inky pages out of the profile used by other Office
    ' hosts and unrelated WebViews. They may require different browser options.
    Private Function BrowserFolder() As System.String
        If _isolated Then
            Dim transient = Global.SharedLibrary.SharedLibrary.SharedMethods.CreateWebView2TransientFolder()
            AddHandler _web.Disposed, Sub(sender, e) ReleaseTransientProfile(transient)
            Return transient
        End If
        Using host = System.Diagnostics.Process.GetCurrentProcess()
            Dim folder = System.IO.Path.Combine(Global.SharedLibrary.SharedLibrary.SharedMethods.GetRedInkLocalRoot(), "WebView2", "Inky", host.ProcessName)
            System.IO.Directory.CreateDirectory(folder)
            Return folder
        End Using
    End Function

    Private Shared Async Sub ReleaseTransientProfile(folder As System.String)
        ' Allow the browser process to release its files. The startup sweep
        ' will reclaim any remaining locked files in this unique directory.
        Try
            Await System.Threading.Tasks.Task.Delay(2500).ConfigureAwait(False)
            Global.SharedLibrary.SharedLibrary.SharedMethods.CleanupOrphanedWebView2ProfileCandidates({folder})
        Catch ex As System.Exception
            System.Diagnostics.Trace.WriteLine(ex.ToString())
        End Try
    End Sub

    Private Shared Function ConflictingEnvironment(failure As System.Exception) As System.Boolean
        While failure IsNot Nothing
            If failure.HResult = &H8007139F Then Return True
            failure = failure.InnerException
        End While
        Return False
    End Function

    Private Sub ControllerFailed(browser As Microsoft.Web.WebView2.WinForms.WebView2, failure As System.Exception)
        If _parent.IsDisposed OrElse _parent.Disposing OrElse browser IsNot _web OrElse _failed Then Return
        Dim detail As System.String = If(ConflictingEnvironment(failure), "0x8007139F ", "") & failure.GetType().Name &
            " 0x" & failure.HResult.ToString("X8")
        If Not RetryStartup(detail) Then Fail(failure.ToString())
    End Sub

    ' A failed WebView2 controller cannot be reused with another environment.
    ' Replace only the browser. The host retains all controls and command bindings.
    Private Sub RestartController()
        If _parent.IsDisposed OrElse _parent.Disposing Then Return
        _deadline.Stop()
        _isolated = True
        _failed = False
        _canRestart = False
        _classic = False
        _painted = False
        _started = False
        _navigated = False
        Try
            ReleaseBrowser()
            _web = New InkyBrowser()
            AttachBrowser()
            _layer.Visible = True
            _layer.SendToBack()
            If _classicBar.Visible Then _classicBar.SendToBack()
            Start()
        Catch ex As System.Exception
            Fail(ex.ToString())
        End Try
    End Sub

    Friend Async Sub Start()
        If _started OrElse Not IsCurrent(_web) Then Return
        _startRequested = True
        If _classic Then
            RaiseEvent DisplayChanged(Me, System.EventArgs.Empty)
            Return
        End If
        ' A message-pumping startup dialog can deliver WebView failures even
        ' before Office is available. Retain the loading cover and the retry.
        If Not CanInitialize() Then
            If _parent.IsHandleCreated AndAlso _parent.Visible Then _deadline.Start()
            Return
        End If
        _started = True
        Dim browser = _web
        Try
            StartupProgress("environment")
            _deadline.Start()
            Dim folder = BrowserFolder()
            Dim env = Await Microsoft.Web.WebView2.Core.CoreWebView2Environment.CreateAsync(Nothing, folder)
            If Not Global.SharedLibrary.SharedLibrary.SharedMethods.IsOnHostUiThread Then Await Global.SharedLibrary.SharedLibrary.SharedMethods.SwitchToHostUiThread()
            If Not IsCurrent(browser) Then Return
            If Not CanInitialize() Then
                _started = False
                Return
            End If
            ' The Office task pane can still have its design-time bounds when
            ' the environment is requested. Re-read layout on the host STA.
            Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.WebView2DpiHost.MatchWindow(_parent)
                _parent.PerformLayout()
                _layer.PerformLayout()
            End Using
            If Not IsCurrent(browser) Then Return
            If Not _layer.Visible OrElse browser.Width <= 0 OrElse browser.Height <= 0 Then
                _started = False
                Return
            End If
            StartupProgress("controller")
            Await Global.SharedLibrary.SharedLibrary.WebView2DpiHost.EnsureInitializedAsync(browser, env)
            If Not Global.SharedLibrary.SharedLibrary.SharedMethods.IsOnHostUiThread Then Await Global.SharedLibrary.SharedLibrary.SharedMethods.SwitchToHostUiThread()
            If Not IsCurrent(browser) Then Return
            StartupProgress("navigation")
            Dim core = browser.CoreWebView2
            core.Settings.AreHostObjectsAllowed = False
            core.Settings.AreDevToolsEnabled = False
            core.Settings.IsWebMessageEnabled = True
            _web.AllowExternalDrop = False
            browser.Connect(Me)
            browser.SynchronizeViewport()
            Using stream = GetType(WordInkySurface).Assembly.GetManifestResourceStream("RedInk.Word.Inky.html"),
                  reader As New System.IO.StreamReader(stream, System.Text.Encoding.UTF8),
                  picture As New System.IO.MemoryStream()
                My.Resources.Red_Ink_Logo_Large.Save(picture, System.Drawing.Imaging.ImageFormat.Png)
                core.NavigateToString(reader.ReadToEnd().Replace("RI_NONCE", System.Guid.NewGuid().ToString("N")).Replace("LOGODATA", "data:image/png;base64," & System.Convert.ToBase64String(picture.ToArray())))
            End Using
        Catch ex As System.Exception
            If _parent.IsDisposed OrElse _parent.Disposing OrElse browser IsNot _web OrElse _failed Then Return
            Dim failure As System.Exception = ex
            ' Leave the callback before replacing the controller on its owning STA.
            QueueUi(Sub() ControllerFailed(browser, failure))
        End Try
    End Sub

    Private Sub Navigating(sender As System.Object, e As Microsoft.Web.WebView2.Core.CoreWebView2NavigationStartingEventArgs)
        ' Only the initial embedded shell. Block refresh, dropped URLs and all subsequent navigation.
        e.Cancel = _navigated OrElse _web.IsDisposed OrElse _failed
        _navigated = True
    End Sub

    Private Sub Receive(sender As System.Object, e As Microsoft.Web.WebView2.Core.CoreWebView2WebMessageReceivedEventArgs)
        If _failed OrElse _web.IsDisposed OrElse e.Source <> "about:blank" Then Return
        Try
            Dim payload As System.String = e.WebMessageAsJson
            ' Never open a modal dialog, move a host or enter Word inside a WebView callback.
            _pending.Enqueue(payload)
            If Not _dispatching AndAlso _pending.Count = 1 Then QueueUi(AddressOf Drain)
        Catch ex As System.Exception
            DeferFailure(ex.ToString())
        End Try
    End Sub

    ' Modal dialogs pump messages. Nested callbacks must not run a second
    ' action while a picker is still open or a temporary model is loaded.
    Private Sub Drain()
        If _dispatching OrElse Not IsCurrent(_web) Then Return
        Dim browser = _web
        _dispatching = True
        Try
            While _pending.Count > 0 AndAlso IsCurrent(browser)
                Dispatch(_pending.Dequeue())
            End While
        Finally
            _dispatching = False
            If _pending.Count > 0 Then QueueUi(AddressOf Drain)
        End Try
    End Sub

    Private Sub Dispatch(payload As System.String)
        If _failed OrElse _web.IsDisposed OrElse _parent.Disposing Then Return
        Try
            ' A draft consisting of an ISO date must remain the exact user string.
            Dim data As Newtonsoft.Json.Linq.JObject
            Using input As New System.IO.StringReader(payload),
                  reader As New Newtonsoft.Json.JsonTextReader(input) With {.DateParseHandling = Newtonsoft.Json.DateParseHandling.None}
                data = Newtonsoft.Json.Linq.JObject.Load(reader)
            End Using
            Dim key As System.String = CStr(data("key"))
            Select Case key
                Case "ready"
                    If _ready Then Return
                    _ready = True
                    StartupProgress("first paint")
                    Publish()
                    RaiseEvent Connected(Me, System.EventArgs.Empty)
                    Return
                Case "painted"
                    If Not Active OrElse _painted Then Return
                    _painted = True
                    _startupClock.Stop()
                    _deadline.Stop()
                    If _rememberModern Then
                        _rememberModern = False
                        _modernButton.Enabled = True
                        _classicBar.Visible = False
                        RememberView(False)
                    End If
                    Dim hadFocus As System.Boolean = _native.ContainsFocus
                    _web.TabStop = True
                    _layer.BringToFront()
                    EndStartup()
                    HostLayoutChanged(Me, System.EventArgs.Empty)
                    RaiseEvent DisplayChanged(Me, System.EventArgs.Empty)
                    If hadFocus Then FocusView()
                    Return
                Case "fault"
                    Fail("Rendering failed at " & CStr(data("line")))
                    Return
                Case "classic"
                    ShowClassic()
                    Return
                Case "reviewPaneFocus"
                    ' A review button can own WebView focus without the chat
                    ' input owning Enter. Do not route keys to the composer.
                    _reviewPaneFocused = Active AndAlso _parent.Visible AndAlso CBool(data("value"))
                    Return
                Case "editor"
                    _editorFocused = Active AndAlso CBool(data("value"))
                    Return
                Case "textSize"
                    If Active AndAlso data("value").Type = Newtonsoft.Json.Linq.JTokenType.Integer Then SaveTextPercent(CInt(data("value")))
                    Return
            End Select
            If Not Active OrElse Not _parent.Enabled OrElse (Not _parent.Visible AndAlso key <> "draft") Then
                ' A queued send can outlive its visible pane. Release its editor without starting a request.
                If key = "send" Then Post(New With {.sendHandled = True, .rejectedVersion = data("version")})
                Return
            End If
            Dim box As System.Windows.Forms.CheckBox = Nothing
            If _checks.TryGetValue(key, box) Then
                If box.Enabled AndAlso data("value").Type = Newtonsoft.Json.Linq.JTokenType.Boolean AndAlso box.Checked <> CBool(data("value")) Then
                    Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(CheckDialogOwner?.Invoke())
                        box.Checked = CBool(data("value"))
                        If _clicks.ContainsKey(key) Then _clicks(key).Invoke(box, System.EventArgs.Empty)
                    End Using
                End If
                _last = Nothing
            Else
                _command.Invoke(key, data)
                If key = "send" Then Post(New With {.sendHandled = True})
                If key = "draft" Then Return
            End If
            RefreshView()
        Catch ex As System.Exception
            Fail(ex.ToString())
        End Try
    End Sub

    Private Sub BoundControlChanged(sender As System.Object, e As System.EventArgs)
        RefreshView()
    End Sub

    Friend Sub RefreshView()
        If Not Active OrElse _queued OrElse Not _web.IsHandleCreated OrElse _parent.Disposing Then Return
        _queued = QueueUi(AddressOf Publish)
    End Sub

    Private Sub Publish()
        _queued = False
        If Not Active Then Return
        Try
            Dim flags As New System.Collections.Generic.Dictionary(Of System.String, System.Object)()
            For Each pair In _checks
                flags.Add(pair.Key, New With {.value = pair.Value.Checked, .enabled = pair.Value.Enabled, .caption = pair.Value.Text})
            Next
            Dim json = Newtonsoft.Json.JsonConvert.SerializeObject(New With {.state = _snapshot.Invoke(), .flags = flags, .textPercent = Global.SharedLibrary.SharedLibrary.InkyDisplay.Scale})
            If json = _last Then Return
            _last = json
            _web.CoreWebView2.PostWebMessageAsJson(json)
        Catch ex As System.Exception
            Fail(ex.ToString())
        End Try
    End Sub

    Friend Sub Post(value As System.Object)
        If Not Available Then Return
        Try
            _web.CoreWebView2.PostWebMessageAsJson(Newtonsoft.Json.JsonConvert.SerializeObject(value))
        Catch ex As System.Exception
            Fail(ex.ToString())
        End Try
    End Sub

    Friend Sub FocusView()
        If Not Active OrElse Not _web.Visible Then Return
        If DeferViewFocus IsNot Nothing AndAlso DeferViewFocus.Invoke() Then Return
        _web.Focus()
        Post(New With {.focus = True})
    End Sub

    Friend Sub RestoreClassic(ex As System.Exception)
        Fail(ex.ToString())
    End Sub

    Private Sub DeferFailure(reason As System.String)
        QueueUi(Sub()
                    If Not RetryStartup(reason) Then Fail(reason)
                End Sub)
    End Sub

    Private Sub Fail(reason As System.String)
        If _failed OrElse _parent.IsDisposed OrElse _parent.Disposing Then Return
        _failed = True
        _startupClock.Stop()
        ' Do not offer an empty transcript if a conversation was already live.
        ' Review cards can always be rebuilt from the native controls.
        _canRestart = CanRebuildFromNative OrElse (_started AndAlso Not _ready)
        _classic = _canRestart
        _pending.Clear()
        _deadline.Stop()
        Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("WORD_INKY_CLASSIC_VIEW", _feature & System.Environment.NewLine & reason)
        _layer.Visible = False
        _native.BringToFront()
        EndStartup()
        _modernButton.Text = "Retry modern view"
        _modernButton.AccessibleName = _modernButton.Text
        _modernButton.Enabled = _canRestart
        _modernButton.Visible = _canRestart
        _classicBar.Visible = _canRestart OrElse _dockButton IsNot Nothing
        _classicBar.SendToBack()
        ReleaseBrowser()
        RaiseEvent DisplayChanged(Me, System.EventArgs.Empty)
    End Sub
End Class

' A child of the chat host, never an independent drop-down window. Classic
' and modern sessions share the same actions and dialog ownership rules.
Friend NotInheritable Class InkyRecentChats
    Inherits System.Windows.Forms.UserControl

    Private NotInheritable Class Choice
        Friend Title As System.String
        Friend WithText, ChatOnly, DeleteOne As System.Action
        Public Overrides Function ToString() As System.String
            Return Title
        End Function
    End Class

    Private ReadOnly _host As System.Windows.Forms.Control
    Private ReadOnly _closed As New System.Threading.Tasks.TaskCompletionSource(Of System.Boolean)(System.Threading.Tasks.TaskCreationOptions.RunContinuationsAsynchronously)
    Private ReadOnly _title As New System.Windows.Forms.Label With {
        .AutoSize = True, .UseMnemonic = False, .Text = "Loading recent chats…", .Dock = System.Windows.Forms.DockStyle.Fill}
    Private ReadOnly _list As New System.Windows.Forms.ListBox With {
        .Dock = System.Windows.Forms.DockStyle.Fill, .IntegralHeight = False, .HorizontalScrollbar = True, .AccessibleName = "Recent chats"}
    Private ReadOnly _commands As New System.Windows.Forms.FlowLayoutPanel With {
        .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink, .Dock = System.Windows.Forms.DockStyle.Fill}
    Private ReadOnly _withText, _only, _remove As System.Windows.Forms.Button

    Private Sub New(host As System.Windows.Forms.Control)
        _host = host
        Me.AccessibleName = "Recent chats"
        Me.Dock = System.Windows.Forms.DockStyle.Fill
        Me.BackColor = System.Drawing.SystemColors.Window
        Me.ForeColor = System.Drawing.SystemColors.WindowText
        Me.Padding = New System.Windows.Forms.Padding(6)
        Dim layout As New System.Windows.Forms.TableLayoutPanel With {
            .Dock = System.Windows.Forms.DockStyle.Fill, .AutoScroll = True, .ColumnCount = 2, .RowCount = 3}
        layout.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100))
        layout.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.AutoSize))
        layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
        layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100))
        layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
        Dim closeButton = MakeButton("Close", Sub() Dismiss())
        layout.Controls.Add(_title, 0, 0)
        layout.Controls.Add(closeButton, 1, 0)
        layout.Controls.Add(_list, 0, 1)
        layout.SetColumnSpan(_list, 2)
        layout.Controls.Add(_commands, 0, 2)
        layout.SetColumnSpan(_commands, 2)
        _withText = AddCommand("Continue with saved text context", Sub() Choose(Function(row) row.WithText))
        _only = AddCommand("Continue with chat only", Sub() Choose(Function(row) row.ChatOnly))
        _remove = AddCommand("Delete saved chat…", Sub() Choose(Function(row) row.DeleteOne))
        AddHandler _list.SelectedIndexChanged, AddressOf SelectionChanged
        SelectionChanged(Me, System.EventArgs.Empty)
        Me.Controls.Add(layout)
        AddHandler host.VisibleChanged, AddressOf HostChanged
        AddHandler host.ParentChanged, AddressOf HostClosed
        AddHandler host.HandleDestroyed, AddressOf HostClosed
    End Sub

    Friend Shared Function Open(host As System.Windows.Forms.Control) As InkyRecentChats
        If host.IsDisposed OrElse host.Disposing OrElse Not host.Visible OrElse Not host.IsHandleCreated Then Return Nothing
        For Each child As System.Windows.Forms.Control In host.Controls
            Dim existing = TryCast(child, InkyRecentChats)
            If existing IsNot Nothing Then
                existing.Dismiss()
                Return Nothing
            End If
        Next
        Dim picker As New InkyRecentChats(host)
        Try
            Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.WebView2DpiHost.MatchWindow(host)
                host.Controls.Add(picker)
                picker.BringToFront()
                picker._list.MinimumSize = New System.Drawing.Size(0, picker._list.ItemHeight * 4)
            End Using
            ' Only the user's opening gesture enters the list. An asynchronous
            ' history result must never reclaim focus after the user left.
            picker._list.Focus()
            Return picker
        Catch
            picker.Dispose()
            Throw
        End Try
    End Function

    Friend ReadOnly Property Closed As System.Threading.Tasks.Task
        Get
            Return _closed.Task
        End Get
    End Property

    Private Shared Function MakeButton(caption As System.String, action As System.Action) As System.Windows.Forms.Button
        Dim button As New System.Windows.Forms.Button With {
            .Text = caption, .AutoSize = True, .AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink,
            .UseVisualStyleBackColor = True, .Padding = New System.Windows.Forms.Padding(3)}
        AddHandler button.Click, Sub() action.Invoke()
        Return button
    End Function

    Private Function AddCommand(caption As System.String, action As System.Action) As System.Windows.Forms.Button
        Dim button = MakeButton(caption, action)
        _commands.Controls.Add(button)
        Return button
    End Function

    Friend Sub AddOption(caption As System.String, action As System.Action)
        AddCommand(caption, Sub() Execute(action))
    End Sub

    Friend Sub AddChat(title As System.String, current As System.Boolean, withText As System.Action, chatOnly As System.Action, deleteOne As System.Action)
        _list.Items.Add(New Choice With {.Title = If(current, "✓ ", "") & title,
            .WithText = withText, .ChatOnly = chatOnly, .DeleteOne = deleteOne})
    End Sub

    Friend Sub Finish(caption As System.String, Optional unavailable As System.Boolean = False)
        If IsDisposed Then Return
        _title.Text = caption & If(unavailable, System.Environment.NewLine & "Some chats could not be read",
            If(_list.Items.Count = 0, System.Environment.NewLine & "No recent chats", ""))
        If _list.Items.Count > 0 Then _list.SelectedIndex = 0
    End Sub

    Private Sub SelectionChanged(sender As System.Object, e As System.EventArgs)
        If Disposing OrElse IsDisposed Then Return
        Dim row = TryCast(_list.SelectedItem, Choice)
        _withText.Visible = row IsNot Nothing AndAlso row.WithText IsNot Nothing
        _only.Visible = row IsNot Nothing AndAlso row.ChatOnly IsNot Nothing
        _remove.Visible = row IsNot Nothing AndAlso row.DeleteOne IsNot Nothing
    End Sub

    Private Sub Choose(getAction As System.Func(Of Choice, System.Action))
        Dim row = TryCast(_list.SelectedItem, Choice)
        If row IsNot Nothing Then Execute(getAction.Invoke(row))
    End Sub

    Private Sub Execute(action As System.Action)
        If IsDisposed OrElse Disposing OrElse action Is Nothing Then Return
        ' Remove the picker and its handlers before a confirmation or another
        ' modal operation can pump messages. The host revalidates the action.
        Dismiss()
        If _host.IsDisposed OrElse _host.Disposing OrElse Not _host.Visible Then Return
        Using scope As System.IDisposable = Global.SharedLibrary.SharedLibrary.SharedMethods.PushDialogOwner(_host)
            action.Invoke()
        End Using
    End Sub

    Protected Overrides Function ProcessCmdKey(ByRef msg As System.Windows.Forms.Message, keyData As System.Windows.Forms.Keys) As System.Boolean
        If keyData = System.Windows.Forms.Keys.Escape Then
            Dismiss()
            Return True
        End If
        Return MyBase.ProcessCmdKey(msg, keyData)
    End Function

    Protected Overrides Sub OnLeave(e As System.EventArgs)
        MyBase.OnLeave(e)
        If Disposing OrElse IsDisposed OrElse Not IsHandleCreated Then Return
        ' Leave may run inside a native focus transition. Never close a newer
        ' picker, steal focus back or dispose a control in the transition.
        Try
            BeginInvoke(New System.Action(Sub()
                                              If Not ContainsFocus Then Dismiss()
                                          End Sub))
        Catch ex As System.InvalidOperationException
            System.Diagnostics.Trace.WriteLine("Inky.History.Closing: " & ex.GetType().Name)
        End Try
    End Sub

    Private Sub HostChanged(sender As System.Object, e As System.EventArgs)
        If Not _host.Visible Then Dismiss()
    End Sub

    Private Sub HostClosed(sender As System.Object, e As System.EventArgs)
        Dismiss()
    End Sub

    Private Sub Dismiss()
        If Not IsDisposed AndAlso Not Disposing Then Dispose()
    End Sub

    Protected Overrides Sub Dispose(disposing As System.Boolean)
        If disposing AndAlso _host IsNot Nothing AndAlso _closed.TrySetResult(True) Then
            RemoveHandler _host.VisibleChanged, AddressOf HostChanged
            RemoveHandler _host.ParentChanged, AddressOf HostClosed
            RemoveHandler _host.HandleDestroyed, AddressOf HostClosed
            RemoveHandler _list.SelectedIndexChanged, AddressOf SelectionChanged
        End If
        MyBase.Dispose(disposing)
    End Sub
End Class
