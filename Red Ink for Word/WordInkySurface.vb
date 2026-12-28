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
    Private _web As New Global.SharedLibrary.SharedLibrary.DpiAwareWebView2()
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
                (_web.Focused OrElse _editorFocused) AndAlso
                Global.SharedLibrary.SharedLibrary.NativeMethods.IsWindowVisible(_web.Handle)
        End Get
    End Property

    Friend ReadOnly Property Available As System.Boolean
        Get
            Return _ready AndAlso Not _failed AndAlso Not _web.IsDisposed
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
        AttachBrowser()
        If System.String.IsNullOrEmpty(startupCaption) Then _native.BringToFront()
        AddHandler _parent.Disposed, AddressOf ParentDisposed
        AddHandler Global.SharedLibrary.SharedLibrary.InkyDisplay.ScaleChanged, AddressOf BoundControlChanged
        AddHandler _modernButton.Click, AddressOf ShowModern
        AddHandler _deadline.Tick, AddressOf CheckStartup
        AddHandler _parent.VisibleChanged, AddressOf BoundControlChanged
        AddHandler _parent.DpiChangedAfterParent, AddressOf HostLayoutChanged
        AddHandler _parent.ParentChanged, AddressOf HostLayoutChanged
        AddHandler _native.Enter, AddressOf RedirectFocus
        ' Keep the native controls live (their Visible and Enabled state drives the model).
        ' Install the opaque surface before Office shows its host for the first time.
        If _classic Then
            _web.Visible = False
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
        _parent.Controls.Add(_web)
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
        If _failed OrElse _painted OrElse _parent.IsDisposed OrElse _parent.Disposing Then Return
        Dim elapsed = _startupClock.ElapsedMilliseconds
        _startupClock.Restart()
        Dim usable = _parent.Visible AndAlso _parent.Enabled AndAlso _parent.IsHandleCreated AndAlso
            (StartupAvailable Is Nothing OrElse StartupAvailable.Invoke())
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
        _web.BeginInvoke(New System.Action(Sub()
                                              If Active AndAlso _editorFocused Then Post(New With {.enterKey = True})
                                          End Sub))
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

    Private Sub HostLayoutChanged(sender As System.Object, e As System.EventArgs)
        If _failed OrElse _parent.Disposing OrElse _parent.Parent Is Nothing OrElse Not _parent.IsHandleCreated Then Return
        _parent.BeginInvoke(New System.Action(AddressOf Refit))
    End Sub

    Private Sub Refit()
        If _failed OrElse _parent.IsDisposed OrElse _parent.Disposing OrElse _web.IsDisposed Then Return
        Try
            Global.SharedLibrary.SharedLibrary.WebView2DpiHost.SynchronizeLayout(_web)
            If Active Then Post(New With {.refit = True})
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("INKY_REFIT", ex.ToString())
        End Try
    End Sub

    Private Sub ParentDisposed(sender As System.Object, e As System.EventArgs)
        RemoveHandler Global.SharedLibrary.SharedLibrary.InkyDisplay.ScaleChanged, AddressOf BoundControlChanged
        _startupClock.Stop()
        _deadline.Dispose()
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
        _classic = True
        RememberView(True)
        _web.TabStop = False
        _web.Visible = False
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
            _web.Visible = True
            Start()
            Return
        End If
        If Not Available Then Return
        _classicBar.Visible = False
        _web.Visible = True
        _web.TabStop = True
        _web.BringToFront()
        _last = Nothing
        Post(New With {.resumed = True})
        Publish()
        If Not Active Then Return
        RememberView(False)
        RaiseEvent DisplayChanged(Me, System.EventArgs.Empty)
        FocusView()
    End Sub

    ' Only the Word review pane opts in. The owner of keyboard input can
    ' change between the native Enter event and its queued WebView callback.
    Friend Property DeferViewFocus As System.Func(Of System.Boolean)

    Private Sub RedirectFocus(sender As System.Object, e As System.EventArgs)
        If DeferViewFocus IsNot Nothing AndAlso DeferViewFocus.Invoke() Then Return
        If Active AndAlso _web.IsHandleCreated Then
            _web.BeginInvoke(New System.Action(Sub()
                                                  If _native.ContainsFocus Then FocusView()
                                              End Sub))
        End If
    End Sub

    Friend Sub Watch(ParamArray controls As System.Windows.Forms.Control())
        For Each item As System.Windows.Forms.Control In controls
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
        _ready = False
        _painted = False
        _started = False
        _queued = False
        _navigated = False
        _editorFocused = False
        _last = Nothing
        _pending.Clear()
        Try
            Dim previous = _web
            _web = New Global.SharedLibrary.SharedLibrary.DpiAwareWebView2()
            If Not previous.IsDisposed Then previous.Dispose()
            AttachBrowser()
            _web.SendToBack()
            If _classicBar.Visible Then _classicBar.SendToBack()
            Start()
        Catch ex As System.Exception
            Fail(ex.ToString())
        End Try
    End Sub

    Friend Async Sub Start()
        If _started OrElse _failed Then Return
        If _classic Then
            RaiseEvent DisplayChanged(Me, System.EventArgs.Empty)
            Return
        End If
        ' A message-pumping startup dialog can deliver WebView failures even
        ' before Office is available. Retain the loading cover and the retry.
        If StartupAvailable IsNot Nothing AndAlso Not StartupAvailable.Invoke() Then
            _deadline.Start()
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
            If browser IsNot _web OrElse browser.IsDisposed OrElse _failed Then Return
            StartupProgress("controller")
            Await Global.SharedLibrary.SharedLibrary.WebView2DpiHost.EnsureInitializedAsync(browser, env)
            If Not Global.SharedLibrary.SharedLibrary.SharedMethods.IsOnHostUiThread Then Await Global.SharedLibrary.SharedLibrary.SharedMethods.SwitchToHostUiThread()
            If browser IsNot _web OrElse browser.IsDisposed OrElse _failed Then Return
            StartupProgress("navigation")
            Dim core = browser.CoreWebView2
            core.Settings.AreHostObjectsAllowed = False
            core.Settings.AreDevToolsEnabled = False
            core.Settings.IsWebMessageEnabled = True
            _web.AllowExternalDrop = False
            AddHandler core.NavigationStarting, Sub(sender, e)
                                                    If browser IsNot _web Then
                                                        e.Cancel = True
                                                        Return
                                                    End If
                                                    Navigating(sender, e)
                                                End Sub
            AddHandler core.NewWindowRequested, Sub(sender, e) e.Handled = True
            AddHandler core.WebMessageReceived, Sub(sender, e)
                                                    If browser Is _web Then Receive(sender, e)
                                                End Sub
            AddHandler core.ProcessFailed, Sub(sender, e)
                                               If browser Is _web Then DeferFailure("WebView2: " & e.ProcessFailedKind.ToString())
                                           End Sub
            AddHandler core.NavigationCompleted, Sub(sender, e)
                                                     If browser Is _web AndAlso Not e.IsSuccess AndAlso Not _ready Then DeferFailure("Navigation: " & e.WebErrorStatus.ToString())
                                                 End Sub
            Using stream = GetType(WordInkySurface).Assembly.GetManifestResourceStream("RedInk.Word.Inky.html"),
                  reader As New System.IO.StreamReader(stream, System.Text.Encoding.UTF8),
                  picture As New System.IO.MemoryStream()
                My.Resources.Red_Ink_Logo_Large.Save(picture, System.Drawing.Imaging.ImageFormat.Png)
                core.NavigateToString(reader.ReadToEnd().Replace("RI_NONCE", System.Guid.NewGuid().ToString("N")).Replace("LOGODATA", "data:image/png;base64," & System.Convert.ToBase64String(picture.ToArray())))
            End Using
        Catch ex As System.Exception
            If _parent.IsDisposed OrElse _parent.Disposing OrElse browser IsNot _web OrElse _failed Then Return
            Dim failure As System.Exception = ex
            Try
                ' Leave the WebView callback before replacing the control, on the owning STA.
                _parent.BeginInvoke(New System.Action(Sub() ControllerFailed(browser, failure)))
            Catch closed As System.InvalidOperationException
                Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("INKY_CONTROLLER_CLOSED", closed.ToString())
            End Try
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
            If Not _dispatching AndAlso _pending.Count = 1 Then _web.BeginInvoke(New System.Action(AddressOf Drain))
        Catch ex As System.Exception
            DeferFailure(ex.ToString())
        End Try
    End Sub

    ' Modal dialogs pump messages. Nested callbacks must not run a second
    ' action while a picker is still open or a temporary model is loaded.
    Private Sub Drain()
        If _dispatching OrElse _failed OrElse _web.IsDisposed Then Return
        _dispatching = True
        Try
            While _pending.Count > 0 AndAlso Not _failed AndAlso Not _web.IsDisposed
                Dispatch(_pending.Dequeue())
            End While
        Finally
            _dispatching = False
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
                    _web.BringToFront()
                    EndStartup()
                    RaiseEvent DisplayChanged(Me, System.EventArgs.Empty)
                    If hadFocus Then FocusView()
                    Return
                Case "fault"
                    Fail("Rendering failed at " & CStr(data("line")))
                    Return
                Case "classic"
                    ShowClassic()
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
        _queued = True
        _web.BeginInvoke(New System.Action(AddressOf Publish))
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
        If _web.IsDisposed OrElse _failed OrElse Not _parent.IsHandleCreated OrElse _parent.Disposing Then Return
        Dim browser = _web
        Try
            _parent.BeginInvoke(New System.Action(Sub()
                                                      If browser Is _web AndAlso Not RetryStartup(reason) Then Fail(reason)
                                                  End Sub))
        Catch closed As System.InvalidOperationException
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker("INKY_CONTROLLER_CLOSED", closed.ToString())
        End Try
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
        _native.BringToFront()
        EndStartup()
        _modernButton.Text = "Retry modern view"
        _modernButton.AccessibleName = _modernButton.Text
        _modernButton.Enabled = _canRestart
        _modernButton.Visible = _canRestart
        _classicBar.Visible = _canRestart OrElse _dockButton IsNot Nothing
        _classicBar.SendToBack()
        If Not _web.IsDisposed Then _web.Dispose()
        RaiseEvent DisplayChanged(Me, System.EventArgs.Empty)
    End Sub
End Class
