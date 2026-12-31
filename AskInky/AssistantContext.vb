' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: AssistantContext.vb
' Purpose: Manages tray lifecycle, VDI hotkey recovery and the assistant windows.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Part of Red Ink (AskInky). Tray lifecycle and one configurable global keyboard shortcut only.
Public NotInheritable Class AssistantContext
    Inherits System.Windows.Forms.ApplicationContext
    Private ReadOnly host As HotkeyWindow
    Private ReadOnly hotkeys As HotkeyService
    Private ReadOnly ocrHotkeys As HotkeyService
    Private ReadOnly tray As System.Windows.Forms.NotifyIcon
    Private ReadOnly menu As System.Windows.Forms.ContextMenuStrip
    Private ReadOnly hotkeyRecoveryTimer As System.Windows.Forms.Timer
    Private ReadOnly uiHeartbeatTimer As System.Windows.Forms.Timer
    Private ReadOnly uiStallMonitor As System.Threading.Timer
    Private lastUiPulse As Long
    Private lastStallReported As Long
    Private reconnectPending As Integer
    Private sessionEventsSubscribed As Boolean
    Private lastHotkeyWarning As System.DateTime = System.DateTime.MinValue
    Private form As AssistantForm
    Private settingsForm As SettingsForm
    Private config As ClientConfig
    Private keptSession As SavedSession        ' W1040 round 6, N1: from before the update, until the question window exists
    Private capturing As Boolean
    Private busy As Boolean
    Private exiting As Boolean
    Private initialConfigurationNeeded As Boolean
    Private startupRegistrationPending As Boolean
    Private startupRegistryCheckNeeded As Boolean
    Private deferredUserAction As Integer ' 1 = Inky, 2 = OCR, 3 = Settings
    Private deferredCaptureSelection As Boolean
    Private startupInitializationStarted As Boolean
    Private startupRegistrationFeedback As String = ""
    Private pendingAutoRegistered As ClientConfig

    Private ReadOnly startedByAutostart As Boolean
    Private ReadOnly startedByUpdate As Boolean
    Private updateOutcome As String = ""
    ' 2.1.15 W911 (DARO UID 2225): dictation from the person's own Inky Prompter phone (off by default).
    Private dictationItem As System.Windows.Forms.ToolStripMenuItem
    Private dictationEnterItem As System.Windows.Forms.ToolStripMenuItem
    Private dictation As DictationReceiver
    Private dictationIndicator As DictationIndicator
    Private dictationAccount As String = ""

    Public Sub New(Optional autostart As Boolean = False, Optional afterUpdate As Boolean = False)
        startedByAutostart = autostart
        startedByUpdate = afterUpdate
        config = ConfigStore.Load()
        keptSession = SavedSession.Take(SavedSession.DefaultPath)      ' at every start: never longer on disk than needed
        initialConfigurationNeeded = Not ConfigStore.LoadFailed AndAlso Not ConfigStore.HasSavedHelperHost AndAlso
            String.IsNullOrEmpty(config.ApiKeyProtected) AndAlso String.IsNullOrEmpty(config.DeviceTokenProtected)
        ' A new HelperLink outranks saved credentials; an applied one-time link is never fetched again.
        startupRegistryCheckNeeded = Not ConfigStore.LoadFailed AndAlso Not config.IgnoreRegistryHelperLink
        host = New HotkeyWindow(Me)
        hotkeys = New HotkeyService(host.Handle)
        ocrHotkeys = New HotkeyService(host.Handle, 2)
        ' 2.1.18 W925 (DARO UID 2258, BUG-14482): the check margin is shown, so a switched item shows its state (without
        ' it a click on "Zeilenumbruch ..." changed the setting invisibly and looked like nothing happened).
        menu = New System.Windows.Forms.ContextMenuStrip With {.ShowImageMargin = False, .ShowCheckMargin = True, .ShowItemToolTips = True}
        menu.Items.Add("", Nothing, Sub(sender As Object, e As System.EventArgs) ShowInky(False))
        menu.Items.Add("", Nothing, Sub(sender As Object, e As System.EventArgs) StartOcrCapture())
        dictationItem = New System.Windows.Forms.ToolStripMenuItem("", Nothing, Sub(sender As Object, e As System.EventArgs) ToggleDictation())
        menu.Items.Add(dictationItem)
        dictationEnterItem = New System.Windows.Forms.ToolStripMenuItem("", Nothing, Sub(sender As Object, e As System.EventArgs) ToggleDictationEnter())
        menu.Items.Add(dictationEnterItem)
        menu.Items.Add("", Nothing, Sub(sender As Object, e As System.EventArgs) ShowSettings(NeedsSignIn(), True))
        menu.Items.Add("", Nothing, Sub(sender As Object, e As System.EventArgs) ExitThread())
        tray = New System.Windows.Forms.NotifyIcon With {.Text = "Ask Inky", .ContextMenuStrip = menu, .Icon = System.Drawing.Icon.ExtractAssociatedIcon(System.Windows.Forms.Application.ExecutablePath), .Visible = True}
        AddHandler tray.MouseClick, Sub(sender As Object, e As System.Windows.Forms.MouseEventArgs)
                                        If e.Button = System.Windows.Forms.MouseButtons.Left Then menu.Show(System.Windows.Forms.Cursor.Position)
                                    End Sub
        ApplyMenuLanguage()
        hotkeyRecoveryTimer = New System.Windows.Forms.Timer With {.Interval = 15000}
        AddHandler hotkeyRecoveryTimer.Tick, AddressOf RecoverHotkeyOnUiThread
        Try
            AddHandler Microsoft.Win32.SystemEvents.SessionSwitch, AddressOf SessionSwitched
            sessionEventsSubscribed = True
        Catch ex As System.Exception
            ClientLog.Write("hotkey.session-events.unavailable", ex)
        End Try
        hotkeyRecoveryTimer.Start()
        System.Threading.Interlocked.Exchange(lastUiPulse, System.Environment.TickCount64)
        uiHeartbeatTimer = New System.Windows.Forms.Timer With {.Interval = 2000}
        AddHandler uiHeartbeatTimer.Tick, AddressOf PulseUi
        uiHeartbeatTimer.Start()
        uiStallMonitor = New System.Threading.Timer(AddressOf CheckUiHeartbeat, Nothing, 10000, 5000)
        ' P18 W367 (DARO UID 569): the installed copy starts with Windows as set (first start: installer default, else on).
        ApplyAutostartSetting()
        ' P18 W367/W430: self-update check a minute after start, then every 5 minutes a cheap look whether a check
        ' (20-hour rhythm), a retry (1 hour after an unreachable Helper) or a waiting install (idle moment) is due.
        FinishUpdateBookkeeping()
        Dim updateTimer As New System.Windows.Forms.Timer With {.Interval = 60000}
        AddHandler updateTimer.Tick, Sub(sender As Object, e As System.EventArgs)
                                         If updateTimer.Interval <> 300000 Then HelperModern.CleanupUpdates(True)   ' the update helper has ended by now
                                         updateTimer.Interval = 300000
                                         TellRestartWanted()
                                         CheckForUpdateAsync()
                                     End Sub
        updateTimer.Start()
        ' P18 W367: address handed over by the Helper's download page (redink-askinky://connect?helper=...).
        Dim connectTimer As New System.Windows.Forms.Timer With {.Interval = 2000}
        AddHandler connectTimer.Tick, Sub(sender As Object, e As System.EventArgs)
                                          ApplyPendingConnect()
                                          ApplyPendingSetup() ' P18 W625
                                      End Sub
        connectTimer.Start()
        If Not hotkeys.TryApply(config, False) Then WarnHotkeyUnavailable()
        If Not ocrHotkeys.TryApply(OcrShortcutConfig(config), False) Then WarnHotkeyUnavailable()
        If ConfigStore.LoadFailed Then TrayNotice(6000, "Ask Inky", UiStrings.GetText("desktop.configLoadFailed", config.UiLanguage), System.Windows.Forms.ToolTipIcon.Warning)
        If initialConfigurationNeeded OrElse startupRegistryCheckNeeded Then AddHandler System.Windows.Forms.Application.Idle, AddressOf InitializeFirstRun
        ' 2.0.4 (DARO UID 577): never stay silently in the tray when the person started Ask Inky or is not signed in.
        AddHandler System.Windows.Forms.Application.Idle, AddressOf OpenOnStart
        WatchExternalStarts()
        ' P18 W415: Lesedienst (released folders) starts with the saved sign-in.
        LesedienstHost.Apply(config)
        ApplyDictation()
        SelectionReader.Warm()   ' W1040 (BUG-18405): the first capture does not wait for the reader process
    End Sub

    Private Async Sub InitializeFirstRun(sender As Object, e As System.EventArgs)
        RemoveHandler System.Windows.Forms.Application.Idle, AddressOf InitializeFirstRun
        If exiting OrElse Not (initialConfigurationNeeded OrElse startupRegistryCheckNeeded) OrElse startupInitializationStarted Then Return
        startupInitializationStarted = True
        startupRegistrationPending = True
        Try
            Dim link As String = If(config.IgnoreRegistryHelperLink, "", RegistryRegistration.FindLink())
            If link.Length > 0 AndAlso
               Not System.String.Equals(RegistryRegistration.Fingerprint(link), config.AppliedRegistryLinkFingerprint, System.StringComparison.Ordinal) Then
                Try
                    Dim isInvite As Boolean = HelperClient.IsDeviceInvite(link)
                    If Not isInvite OrElse (RegistryRegistration.TryMarkAttempt(link) AndAlso SettingsForm.TryReserveInvite(link)) Then
                        Using deadline As New System.Threading.CancellationTokenSource(System.TimeSpan.FromSeconds(20))
                            Dim registered As ClientConfig
                            If isInvite Then
                                registered = Await HelperClient.RegisterAsync(link, ConfigStore.Clone(config), deadline.Token)
                            Else
                                registered = HelperClient.ApplyConnectionLink(link, ConfigStore.Clone(config))
                            End If
                                registered.AppliedRegistryLinkFingerprint = RegistryRegistration.Fingerprint(link)
                            If exiting Then Return
                            Try
                                CommitCredentials(registered)
                                ' 2.1.13 (BUG-11900): an address-only value is no sign-in; the personal set-up link of
                                ' the downloaded installer (W625) may still complete the sign-in.
                                If isInvite OrElse Not RegistryRegistration.IsAddressOnly(link) Then initialConfigurationNeeded = False
                                ClientLog.Write(If(isInvite, "registry.registration.completed", "registry.configuration.applied"))
                            Catch saveError As System.Exception
                                ' Retain protected connection data for a subsequent manual save.
                                pendingAutoRegistered = registered
                                startupRegistrationFeedback = UiStrings.GetText("desktop.registrationPendingSave", config.UiLanguage)
                                ClientLog.Write("registry.registration.credentials-save-failed", saveError)
                            End Try
                        End Using
                    End If
                Catch ex As System.Exception
                    ClientLog.Write("registry.registration.failed", ex)
                    startupRegistrationFeedback = UiStrings.GetText("desktop.registryRegistrationFailed", config.UiLanguage)
                End Try
            End If
            ' P18 W625: personal set-up link of the downloaded installer (one confirmation, no typing).
            If initialConfigurationNeeded AndAlso pendingAutoRegistered Is Nothing AndAlso Not exiting Then
                If Await TrySetupFromDownloadAsync() Then initialConfigurationNeeded = False
            End If
        Catch ex As System.Exception
            ClientLog.Write("registry.registration.startup.failed", ex)
            startupRegistrationFeedback = UiStrings.GetText("desktop.registryRegistrationFailed", config.UiLanguage)
        Finally
            startupRegistrationPending = False
            startupRegistryCheckNeeded = False
            If Not exiting Then
                Try
                    Dim nextAction As Integer = deferredUserAction
                    deferredUserAction = 0
                    If initialConfigurationNeeded OrElse pendingAutoRegistered IsNot Nothing OrElse nextAction = 3 Then
                        ShowSettings()
                    ElseIf nextAction = 1 Then
                        ShowInky(deferredCaptureSelection)
                    ElseIf nextAction = 2 Then
                        StartOcrCapture()
                    End If
                Catch ex As System.Exception
                    ClientLog.Write("registry.registration.deferred-action.failed", ex)
                End Try
            End If
        End Try
    End Sub

    Private Sub PulseUi(sender As Object, e As System.EventArgs)
        System.Threading.Interlocked.Exchange(lastUiPulse, System.Environment.TickCount64)
        System.Threading.Interlocked.Exchange(lastStallReported, 0)
    End Sub

    Private Sub CheckUiHeartbeat(state As Object)
        If exiting Then Return
        Dim last As Long = System.Threading.Interlocked.Read(lastUiPulse)
        Dim elapsed As Long = System.Environment.TickCount64 - last
        ' Avoid claiming a crash on sleep/hibernation; this is a diagnostic
        ' indicator only. The native UI timer stops ticking when the pump blocks.
        If elapsed >= 15000 AndAlso System.Threading.Interlocked.CompareExchange(lastStallReported, 1, 0) = 0 Then
            ClientLog.Write("ui.message-pump.unresponsive.over-15s")
        End If
    End Sub

    Private Sub WarnHotkeyUnavailable()
        ' Do not repeatedly interrupt VDI users with balloons on every retry.
        If System.DateTime.UtcNow - lastHotkeyWarning < System.TimeSpan.FromMinutes(10) Then Return
        lastHotkeyWarning = System.DateTime.UtcNow
        ClientLog.Write("hotkey.unavailable.tray-menu-remains-available")
        TrayNotice(6000, "Ask Inky", UiStrings.GetText("desktop.hotkeyConflict", config.UiLanguage), System.Windows.Forms.ToolTipIcon.Warning)
    End Sub

    Private Sub SessionSwitched(sender As Object, e As Microsoft.Win32.SessionSwitchEventArgs)
        If exiting Then Return
        Select Case e.Reason
            Case Microsoft.Win32.SessionSwitchReason.SessionUnlock,
                 Microsoft.Win32.SessionSwitchReason.RemoteConnect,
                 Microsoft.Win32.SessionSwitchReason.ConsoleConnect
                System.Threading.Interlocked.Exchange(reconnectPending, 1)
                ClientLog.Write("hotkey.session.reconnect-observed")
                If Not Native.PostMessage(host.Handle, Native.WM_ASKINKY_REBIND, System.IntPtr.Zero, System.IntPtr.Zero) Then
                    ClientLog.Write("hotkey.session.rebind-post-failed")
                End If
        End Select
    End Sub

    Private Sub RecoverHotkeyOnUiThread(sender As Object, e As System.EventArgs)
        If exiting OrElse capturing Then Return
        Try
            Dim reconnect As Boolean = System.Threading.Interlocked.Exchange(reconnectPending, 0) <> 0
            If reconnect Then
                If Not hotkeys.Rebind(config) Then WarnHotkeyUnavailable()
                If Not ocrHotkeys.Rebind(OcrShortcutConfig(config)) Then WarnHotkeyUnavailable()
            Else
                If Not hotkeys.IsRegistered AndAlso Not hotkeys.TryApply(config, False) Then WarnHotkeyUnavailable()
                If Not ocrHotkeys.IsRegistered AndAlso Not ocrHotkeys.TryApply(OcrShortcutConfig(config), False) Then WarnHotkeyUnavailable()
            End If
        Catch ex As System.Exception
            ClientLog.Write("hotkey.recovery.failed", ex)
        End Try
    End Sub

    Private Shared Function OcrShortcutConfig(source As ClientConfig) As ClientConfig
        Dim value As ClientConfig = ConfigStore.Clone(source)
        value.HotkeyModifiers = source.OcrHotkeyModifiers
        value.HotkeyKey = source.OcrHotkeyKey
        Return value
    End Function

    Private Sub ApplyMenuLanguage()
        menu.Items(0).Text = UiStrings.GetText("desktop.open", config.UiLanguage)
        DirectCast(menu.Items(0), System.Windows.Forms.ToolStripMenuItem).ShortcutKeyDisplayString = HotkeyService.Format(config.HotkeyModifiers, config.HotkeyKey)
        menu.Items(1).Text = UiStrings.GetText("desktop.ocrMenu", config.UiLanguage)
        DirectCast(menu.Items(1), System.Windows.Forms.ToolStripMenuItem).ShortcutKeyDisplayString = HotkeyService.Format(config.OcrHotkeyModifiers, config.OcrHotkeyKey)
        dictationItem.Text = UiStrings.GetText("desktop.dictation.menu", config.UiLanguage)
        dictationItem.Checked = config.DictationReceiver
        dictationEnterItem.Text = UiStrings.GetText("desktop.dictation.enter", config.UiLanguage)
        dictationEnterItem.ToolTipText = UiStrings.GetText("desktop.dictation.enterTip", config.UiLanguage)
        dictationEnterItem.Checked = config.DictationEnter
        menu.Items(4).Text = UiStrings.GetText("settings", config.UiLanguage)
        menu.Items(5).Text = UiStrings.GetText("desktop.exit", config.UiLanguage)
    End Sub

    Friend Sub SetBusy(value As Boolean)
        busy = value
        If Not exiting Then menu.Items(4).Enabled = Not value
    End Sub

    Friend Async Sub ShowInky(captureSelection As Boolean)
        If exiting OrElse capturing Then Return
        Try
            If startupRegistrationPending OrElse (startupRegistryCheckNeeded AndAlso Not startupInitializationStarted) Then
                deferredUserAction = 1
                deferredCaptureSelection = captureSelection
                If Not startupInitializationStarted Then InitializeFirstRun(Me, System.EventArgs.Empty)
                Return
            End If
            ' Keep settings activation inside the exception boundary: a window may be
            ' disposed between IsDisposed and Activate during repeated hotkey presses.
            If initialConfigurationNeeded Then
                ShowSettings()
                Return
            End If
            If settingsForm IsNot Nothing AndAlso Not settingsForm.IsDisposed Then
                WindowFront.Bring(settingsForm, True)
                Return
            End If
            capturing = True
            Dim source As System.IntPtr = Native.GetForegroundWindow()
            Dim process As UInteger
            Native.GetWindowThreadProcessId(source, process)
            Dim capture As Boolean = captureSelection AndAlso Not busy AndAlso source <> System.IntPtr.Zero AndAlso process <> CUInt(System.Environment.ProcessId)
            Dim selected As SelectionResult = Nothing
            If capture Then selected = Await SelectionService.CaptureAsync(source)
            If exiting Then Return
            If form Is Nothing OrElse form.IsDisposed Then form = New AssistantForm(Me)
            If capture Then form.LoadSelection(selected.Text, selected)
            If form.WindowState = System.Windows.Forms.FormWindowState.Minimized Then form.WindowState = System.Windows.Forms.FormWindowState.Normal
            WindowPlacement.EnsureVisible(form)
            form.Show()
            ' VDI remote desktops may reject foreground activation after asynchronous clipboard capture.
            ' 2.1.16 (DARO UID 2237): shared rule (direct, input-queue join, TopMost pulse, taskbar flash last).
            ' The question window is always opened by the person (hotkey, tray, start, after their sign-in).
            Dim how As String = WindowFront.Bring(form, True)
            If how <> "direct" Then ClientLog.Write("assistant.foreground." & how)
            If capture Then form.SourceIsBehind()
            form.FocusQuestion()
        Catch ex As System.Exception
            ClientLog.Write("assistant.open.failed", ex)
            TrayNotice(5000, "Ask Inky", HelperClient.Describe(ex, config.UiLanguage), System.Windows.Forms.ToolTipIcon.Warning)
        Finally
            capturing = False
        End Try
    End Sub

    Friend Async Sub StartOcrCapture()
        If exiting OrElse capturing OrElse busy Then Return
        Try
            If startupRegistrationPending OrElse (startupRegistryCheckNeeded AndAlso Not startupInitializationStarted) Then
                deferredUserAction = 2
                If Not startupInitializationStarted Then InitializeFirstRun(Me, System.EventArgs.Empty)
                Return
            End If
            If initialConfigurationNeeded Then
                ShowSettings()
                Return
            End If
            If settingsForm IsNot Nothing AndAlso Not settingsForm.IsDisposed Then Return
            capturing = True
            Dim png As Byte() = Nothing
            Dim restoreForm As Boolean = form IsNot Nothing AndAlso Not form.IsDisposed AndAlso form.Visible
            If restoreForm Then form.Hide()
            ' Yield to the window compositor so Ask Inky is not captured in the image.
            Await System.Threading.Tasks.Task.Delay(180)
            Using picker As New ScreenRegionPicker()
                If picker.ShowDialog() <> System.Windows.Forms.DialogResult.OK Then
                    If restoreForm Then form.Show()
                    Return
                End If
                png = picker.SelectedPng()
            End Using
            If restoreForm Then form.Show()
            If png Is Nothing Then Return
            ClientLog.Write("ocr.capture.selected.bytes=" & png.Length.ToString(System.Globalization.CultureInfo.InvariantCulture))
            Dim text As String
            Dim askedBy As Integer = AccountNumber
            Using progress As New OcrProgressForm()
                progress.Show()
                progress.Refresh()
                Try
                    text = Await HelperClient.OcrImageAsync(config, png, System.Threading.CancellationToken.None)
                Finally
                    progress.Close()
                End Try
            End Using
            If exiting OrElse askedBy <> AccountNumber Then Return
            If form Is Nothing OrElse form.IsDisposed Then form = New AssistantForm(Me)
            form.LoadSelection(text)
            form.Show()
            WindowFront.Bring(form, True)
            form.FocusQuestion()
            ClientLog.Write("ocr.capture.completed")
        Catch ex As System.Exception
            ClientLog.Write("ocr.capture.failed", ex)
            TrayNotice(6000, "Ask Inky", HelperClient.Describe(ex, config.UiLanguage), System.Windows.Forms.ToolTipIcon.Warning)
            If form IsNot Nothing AndAlso Not form.IsDisposed Then form.Show()
        Finally
            capturing = False
        End Try
    End Sub

    Friend Sub RememberAssistantPosition(position As System.Drawing.Point)
        If exiting Then Return
        If form Is Nothing OrElse form.IsDisposed OrElse form.WindowState <> System.Windows.Forms.FormWindowState.Normal Then Return
        ' Only persist a location if the form is actually visible on an attached monitor.
        If Not WindowPlacement.IsMeaningfullyVisible(form.Bounds) Then Return
        If config.AssistantLeft.HasValue AndAlso config.AssistantTop.HasValue AndAlso
           config.AssistantLeft.Value = position.X AndAlso config.AssistantTop.Value = position.Y Then Return
        config.AssistantLeft = position.X
        config.AssistantTop = position.Y
        Try
            ConfigStore.Save(config)
        Catch ex As System.Exception
            ClientLog.Write("assistant.position.save.failed", ex)
        End Try
    End Sub

    Friend Sub ShowSettings()
        ShowSettings(NeedsSignIn())
    End Sub

    ' 2.1.17 (check-2116 S4-6): personAction = the person chose "Einstellungen" in the tray menu (window comes to the front
    ' also during dictation; typing pauses first, S3-1). Otherwise the window may open by itself and only flashes.
    Friend Sub ShowSettings(welcome As Boolean, Optional personAction As Boolean = False)
        If exiting OrElse busy Then Return
        ' A tray or shortcut event can arrive before the first Application.Idle.
        ' Complete the very same startup attempt first, so a Settings save cannot
        ' overwrite registration credentials committed by a pending startup task.
        If startupRegistrationPending OrElse ((initialConfigurationNeeded OrElse startupRegistryCheckNeeded) AndAlso Not startupInitializationStarted) Then
            deferredUserAction = 3
            If Not startupInitializationStarted Then InitializeFirstRun(Me, System.EventArgs.Empty)
            Return
        End If
        If settingsForm IsNot Nothing AndAlso Not settingsForm.IsDisposed Then
            ' 2.1.13 (BUG-11907): an already open sign-in window comes to the front, not only activated.
            If settingsForm.WindowState = System.Windows.Forms.FormWindowState.Minimized Then settingsForm.WindowState = System.Windows.Forms.FormWindowState.Normal
            BringForward(settingsForm, personAction)
            Return
        End If
        settingsForm = New SettingsForm(Me, If(pendingAutoRegistered, config),
                                        initialConfigurationNeeded AndAlso pendingAutoRegistered Is Nothing,
                                        startupRegistrationFeedback, pendingAutoRegistered IsNot Nothing, welcome AndAlso pendingAutoRegistered Is Nothing)
        startupRegistrationFeedback = ""
        AddHandler settingsForm.FormClosed, Sub(sender As Object, e As System.Windows.Forms.FormClosedEventArgs)
                                                settingsForm = Nothing
                                                If form IsNot Nothing AndAlso Not form.IsDisposed Then form.SetSettingsOpen(False)
                                            End Sub
        ' Modeless Show(owner) does not guarantee CenterParent positioning.
        ' Position explicitly against the current assistant rectangle, then constrain
        ' the entire Settings window to its monitor working area.
        Dim visibleOwner As Boolean = form IsNot Nothing AndAlso Not form.IsDisposed AndAlso form.Visible
        If visibleOwner Then
            form.SetSettingsOpen(True)
            WindowPlacement.CenterOverOwner(settingsForm, form)
            settingsForm.Show(form)
        Else
            WindowPlacement.CenterOnActiveScreen(settingsForm)
            settingsForm.Show()
        End If

        BringForward(settingsForm, personAction)
    End Sub

    ' Windows/VDI may deny foreground activation on the first request.
    ' A transient topmost transition helps bring the window forward;
    ' the window must never stay permanently topmost.
    ' 2.1.16 (DARO UID 2237): shared rule in WindowFront. Settings/sign-in may open by itself after a set-up step, so
    ' it does not take the focus while dictation is typing (person actions pass through ShowInky/the tray anyway).
    Private Shared Sub BringForward(target As System.Windows.Forms.Form, Optional personAction As Boolean = False)
        WindowFront.Bring(target, personAction)
    End Sub

    ' 2.1.13 (BUG-11906/11907): after a set-up or connect step that did not sign Ask Inky in, the sign-in window opens
    ' in front by itself; nobody has to find the tray icon.
    Private Sub OpenSignInIfNeeded()
        If exiting Then Return
        If NeedsSignIn() Then ShowSettings(True)
    End Sub

    ' 2.1.13 (BUG-11906): signed in by a set-up link while running: the open sign-in window closes and the question
    ' window opens with the ready hint.
    Private Sub FinishSetupSignIn()
        If exiting Then Return
        Try
            If settingsForm IsNot Nothing AndAlso Not settingsForm.IsDisposed Then settingsForm.Close()
        Catch ex As System.Exception
            ClientLog.Write("setup.settings.close.failed", ex)
        End Try
        ShowAfterSignIn()
    End Sub

' P18 W367 2.0.4 (DARO UID 577): not signed in = no device token and no API key (a loopback Helper without
    ' credentials, the classic local setup, counts as ready).
    Friend Function NeedsSignIn() As Boolean
        If Not String.IsNullOrEmpty(config.DeviceTokenProtected) OrElse Not String.IsNullOrEmpty(config.ApiKeyProtected) Then Return False
        Try
            If Not HelperModern.IsUnconfigured(config.HelperUrl) Then
                Dim uri As New System.Uri(HelperClient.NormalizeHelperUrl(config.HelperUrl))
                If uri.IsLoopback Then Return False
            End If
        Catch
        End Try
        Return True
    End Function

    ' Started by the person (Start menu, after the installation, second start while running): not signed in ->
    ' guided sign-in; signed in -> the question window. Autostart at Windows sign-in stays quiet when signed in.
    Friend Sub OpenForPerson()
        If exiting Then Return
        If NeedsSignIn() Then
            ShowSettings(True)
        Else
            ShowInky(False)
        End If
    End Sub

    Friend Sub ShowAfterSignIn()
        If exiting Then Return
        ShowInky(False)
        Try
            If form IsNot Nothing AndAlso Not form.IsDisposed Then
                form.ShowStatus(UiStrings.GetText("desktop.readyAfterSignIn", config.UiLanguage).Replace("{hotkey}", HotkeyService.Format(config.HotkeyModifiers, config.HotkeyKey)))
            End If
        Catch ex As System.Exception
            ClientLog.Write("assistant.after-signin.status.failed", ex)
        End Try
    End Sub

    Private Sub OpenOnStart(sender As Object, e As System.EventArgs)
        RemoveHandler System.Windows.Forms.Application.Idle, AddressOf OpenOnStart
        If exiting Then Return
        TellUpdateOutcome()
        ' The startup registry check runs first (it may sign Ask Inky in, or opens the sign-in itself).
        If startupRegistrationPending OrElse (startupRegistryCheckNeeded AndAlso startupInitializationStarted) Then
            Dim retry As New System.Windows.Forms.Timer With {.Interval = 400}
            AddHandler retry.Tick, Sub(s As Object, a As System.EventArgs)
                                       retry.Stop() : retry.Dispose()
                                       OpenOnStart(Me, System.EventArgs.Empty)
                                   End Sub
            retry.Start()
            Return
        End If
        If settingsForm IsNot Nothing AndAlso Not settingsForm.IsDisposed Then Return ' first-run sign-in already open
        ' 2.1.13 (BUG-11906): started by a set-up or connect link: that link asks first and then opens the right window.
        If System.IO.File.Exists(Program.PendingSetupPath) OrElse System.IO.File.Exists(Program.PendingConnectPath) Then Return
        If Not UpdateWatch.OpensAtStart(startedByAutostart, startedByUpdate, updateOutcome, NeedsSignIn()) Then Return
        OpenForPerson()
    End Sub

    Private uiContext As System.Threading.SynchronizationContext

    Private Sub WatchExternalStarts()
        uiContext = System.Threading.SynchronizationContext.Current
        Dim thread As New System.Threading.Thread(Sub()
                                                      Try
                                                          Using signal As New System.Threading.EventWaitHandle(False, System.Threading.EventResetMode.AutoReset, Program.ShowSignalName)
                                                              Do While Not exiting
                                                                  If signal.WaitOne(1000) AndAlso Not exiting AndAlso uiContext IsNot Nothing Then uiContext.Post(Sub(s As Object) OpenForPerson(), Nothing)
                                                              Loop
                                                          End Using
                                                      Catch ex As System.Exception
                                                          ClientLog.Write("instance.signal.failed", ex)
                                                      End Try
                                                  End Sub) With {.IsBackground = True, .Name = "AskInky.ShowSignal"}
        thread.Start()
    End Sub

    Friend Function TryCommit(candidate As ClientConfig) As Boolean
        If candidate.HotkeyModifiers = candidate.OcrHotkeyModifiers AndAlso candidate.HotkeyKey = candidate.OcrHotkeyKey Then Return False
        Dim previous As ClientConfig = ConfigStore.Clone(config)
        If Not ocrHotkeys.TryApply(OcrShortcutConfig(candidate), False) Then Return False
        If Not hotkeys.TryApply(candidate, False) Then
            ocrHotkeys.TryApply(OcrShortcutConfig(previous), False)
            Return False
        End If
        Try
            ConfigStore.Save(candidate)
        Catch
            hotkeys.TryApply(previous, False)
            ocrHotkeys.TryApply(OcrShortcutConfig(previous), False)
            Throw
        End Try
        If SavedSession.OtherAccount(config, candidate) Then ForgetConversation()
        config = candidate
        ApplyMenuLanguage()
        initialConfigurationNeeded = False
        pendingAutoRegistered = Nothing
        If Not config.ShowLlmDebug Then
            HelperClient.LastRequest = ""
            HelperClient.LastResponse = ""
        End If
        ApplyMenuLanguage()
        If form IsNot Nothing AndAlso Not form.IsDisposed Then form.ApplySettings()
        LesedienstHost.Apply(config)
        ApplyDictation()
        Return True
    End Function

    Friend Sub KeepSession(session As SavedSession)
        keptSession = session
    End Sub

    ' For the new question window; afterwards the window holds it and no file stays.
    Friend Function TakeKeptSession() As SavedSession
        Dim session As SavedSession = keptSession
        keptSession = Nothing
        If session IsNot Nothing Then SavedSession.Discard(SavedSession.DefaultPath)
        Return session
    End Function

    ' O1: counts sign-outs and account changes. An answer, a file or a screen region that was asked for before is dropped.
    Private accountChanges As Integer

    Friend ReadOnly Property AccountNumber As Integer
        Get
            Return accountChanges
        End Get
    End Property

    ' W1040 round 6, N1: signed out or another account: nothing of the first person stays, in no place.
    Private Sub ForgetConversation()
        accountChanges += 1
        keptSession = Nothing
        SavedSession.Discard(SavedSession.DefaultPath)
        If form IsNot Nothing AndAlso Not form.IsDisposed Then form.ForgetConversation()
    End Sub

    Friend Sub CommitCredentials(registered As ClientConfig)
        ' One-time registration must survive closing settings, independent of unsaved hotkey edits.
        Dim candidate As ClientConfig = ConfigStore.Clone(config)
        candidate.HelperUrl = registered.HelperUrl
        candidate.CredentialOrigin = registered.CredentialOrigin
        candidate.UserId = registered.UserId
        candidate.LicenseUser = registered.LicenseUser
        candidate.UiLanguage = UiStrings.NormalizeLanguage(registered.UiLanguage)
        candidate.ApiKeyProtected = registered.ApiKeyProtected
        candidate.DeviceTokenProtected = registered.DeviceTokenProtected
        candidate.AppliedRegistryLinkFingerprint = registered.AppliedRegistryLinkFingerprint
        ConfigStore.Save(candidate)
        If SavedSession.OtherAccount(config, candidate) Then ForgetConversation()
        config = candidate
        ApplyMenuLanguage()
        initialConfigurationNeeded = False
        pendingAutoRegistered = Nothing
        LesedienstHost.Apply(config)
        ApplyDictation()
    End Sub

    Friend Function Settings() As ClientConfig
        Return config
    End Function

    ' P18 W367: mode switches of the assistant window (agent, thinking level, web search) only.
    Friend Sub SaveOptions(candidate As ClientConfig)
        Dim updated As ClientConfig = ConfigStore.Clone(config)
        updated.AgentMode = candidate.AgentMode
        updated.ThinkingLevel = candidate.ThinkingLevel
        updated.WebSearch = candidate.WebSearch
        Try
            ConfigStore.Save(updated)
            config = updated
        Catch ex As System.Exception
            ClientLog.Write("config.options.save.failed", ex)
        End Try
    End Sub

    ' P18 W367: self-update from the Helper, at most once a day, only when the admin offers it
    ' (/askinky/update.json answers 404 otherwise, also on every older Helper).
    ' P18 W430 (DARO UID 651, BUG-4881..4883): fully automatic. No question to the user: a newer version that the
    ' Helper offers and that passes size, SHA-256 and the Authenticode signer check is installed silently while Ask
    ' Inky is idle (no open window, no running request, no dictation); otherwise the install waits a few minutes. Ask Inky restarts
    ' itself after the install (AUTOSTARTAFTERINSTALL=1). A version that does not install is tried at most 3 times.
    Private updateCheckRunning As Boolean
    Private nextUpdateTryUtc As System.DateTime = System.DateTime.MinValue
    Private pendingUpdatePath As String = ""
    Private pendingUpdateVersion As String = ""
    Private Const MaxUpdateAttempts As Integer = 3

    Private Function UserIsActive() As Boolean
        If busy OrElse capturing OrElse WindowFront.DictationTyping Then Return True
        If form IsNot Nothing AndAlso Not form.IsDisposed AndAlso form.Visible Then Return True
        If settingsForm IsNot Nothing AndAlso Not settingsForm.IsDisposed AndAlso settingsForm.Visible Then Return True
        Return False
    End Function

    Friend Async Sub CheckForUpdateAsync()
        If exiting OrElse updateCheckRunning Then Return
        If System.DateTime.UtcNow < nextUpdateTryUtc Then Return
        If String.IsNullOrEmpty(config.DeviceTokenProtected) Then Return
        updateCheckRunning = True
        Try
            ' A verified installer is already waiting for an idle moment.
            If pendingUpdatePath.Length > 0 AndAlso System.IO.File.Exists(pendingUpdatePath) Then
                Await TryInstallPending()
                Return
            End If
            If System.DateTime.UtcNow - config.LastUpdateCheckUtc < System.TimeSpan.FromHours(20) Then Return
            Dim snapshot As ClientConfig = ConfigStore.Clone(config)
            Dim result As HelperModern.UpdateCheckResult = Await HelperModern.CheckUpdateDetailedAsync(snapshot, System.Threading.CancellationToken.None)
            If Not result.Answered Then
                ' Helper not reachable (offline, VPN off): try again within the hour, not only tomorrow.
                nextUpdateTryUtc = System.DateTime.UtcNow.AddMinutes(55)
                Return
            End If
            Dim stamped As ClientConfig = ConfigStore.Clone(config)
            stamped.LastUpdateCheckUtc = System.DateTime.UtcNow
            ConfigStore.Save(stamped)
            config = stamped
            Dim info As ClientUpdateInfo = result.Info
            If info Is Nothing OrElse Not HelperModern.IsNewer(info.Version, HelperModern.ClientVersion) Then
                ClientLog.Write("update.none installed=" & HelperModern.ClientVersion)
                Return
            End If
            If info.Version = config.UpdateAttemptVersion AndAlso config.UpdateAttemptCount >= MaxUpdateAttempts Then
                ClientLog.Write("update.stopped.after-attempts version=" & info.Version)
                Return
            End If
            ClientLog.Write("update.available version=" & info.Version & " installed=" & HelperModern.ClientVersion)
            Dim path As String = Await HelperModern.DownloadUpdateAsync(snapshot, info, System.Threading.CancellationToken.None)
            ClientLog.Write("update.verified version=" & info.Version)
            pendingUpdatePath = path
            pendingUpdateVersion = info.Version
            Await TryInstallPending()
        Catch ex As System.Exception
            ' Refused package (signature/hash) or download failure: logged, no dialog, next try after the 20-hour pause.
            ClientLog.Write("update.failed", ex)
        Finally
            updateCheckRunning = False
        End Try
    End Sub

    Private announcedUpdateVersion As String = ""

    ' 2.1.28 (DARO UID 2546, BUG-18930): first the message at the tray icon, then time to read it, then the installation
    ' without a window. Before, the message disappeared at once, because Ask Inky ended right after it.
    Private Async Function TryInstallPending() As System.Threading.Tasks.Task
        If exiting OrElse DeferUpdate() Then Return
        If announcedUpdateVersion <> pendingUpdateVersion Then
            announcedUpdateVersion = pendingUpdateVersion      ' once per version, also when the person becomes active meanwhile
            TellUpdate("desktop.updateInstalling", pendingUpdateVersion, System.Windows.Forms.ToolTipIcon.None)
            Await System.Threading.Tasks.Task.Delay(8000)
            If exiting Then Return
            If DeferUpdate() Then
                announcedUpdateVersion = ""                    ' the later installation is announced again
                Return
            End If
        End If
        ' W1040 round 5, U1: closing the question window only hides it. Its question, answers and conversation go on in the next
        ' version; when they cannot be kept, there is no update now.
        Dim attempt As ClientConfig = ConfigStore.Clone(config)
        attempt.UpdateAttemptCount = If(attempt.UpdateAttemptVersion = pendingUpdateVersion, attempt.UpdateAttemptCount + 1, 1)
        attempt.UpdateAttemptVersion = pendingUpdateVersion
        Try
            If form IsNot Nothing AndAlso Not form.IsDisposed Then
                SavedSession.Save(form.CurrentSession(), SavedSession.DefaultPath)
            ElseIf keptSession IsNot Nothing Then
                SavedSession.Save(keptSession, SavedSession.DefaultPath)       ' two updates before the window was opened
            End If
            ConfigStore.Save(attempt)
        Catch ex As System.Exception
            ClientLog.Write("update.deferred.not-kept", ex)
            SavedSession.Discard(SavedSession.DefaultPath)                     ' Ask Inky goes on: no file stays
            announcedUpdateVersion = ""
            nextUpdateTryUtc = System.DateTime.UtcNow.AddMinutes(55)
            Return
        End Try
        config = attempt
        ClientLog.Write("update.install.start version=" & pendingUpdateVersion & " attempt=" & attempt.UpdateAttemptCount.ToString(System.Globalization.CultureInfo.InvariantCulture))
        Dim package As String = pendingUpdatePath
        pendingUpdatePath = ""
        Try
            UpdateWatch.Start(package)
        Catch ex As System.Exception
            ' W1040 round 5, U3: neither the helper process nor the installer can be started. Ask Inky goes on; next try with the
            ' next daily check, at most MaxUpdateAttempts times.
            ClientLog.Write("update.install.start.failed", ex)
            SavedSession.Discard(SavedSession.DefaultPath)
            TellUpdate(If(config.UpdateAttemptCount >= MaxUpdateAttempts, "desktop.updateStopped", "desktop.updateFailed"), pendingUpdateVersion, System.Windows.Forms.ToolTipIcon.Warning)
            Return
        End Try
        ExitThread()
    End Function

    Private Function DeferUpdate() As Boolean
        If Not UserIsActive() Then Return False
        ClientLog.Write("update.deferred.user-active version=" & pendingUpdateVersion)
        nextUpdateTryUtc = System.DateTime.UtcNow.AddMinutes(4)   ' next 5-minute tick tries again
        Return True
    End Function

    Private Sub TellUpdate(key As String, version As String, icon As System.Windows.Forms.ToolTipIcon)
        Try
            TrayNotice(8000, "Ask Inky", UiStrings.GetText(key, config.UiLanguage).Replace("{version}", version).Replace("{current}", HelperModern.ClientVersion), icon, alwaysBalloon:=True)   ' W945 (UID 2310): no big blue info circle
        Catch ex As System.Exception
            ClientLog.Write("update.balloon.failed", ex)
        End Try
    End Sub

    Private updateOutcomeTold As Boolean
    Private updateOutcomeVersion As String = ""

    ' One message at the tray icon after the restart; a failed update is told once, not at every start.
    Private Sub TellUpdateOutcome()
        If updateOutcomeTold OrElse updateOutcome.Length = 0 Then Return
        updateOutcomeTold = True
        TellUpdate(If(updateOutcome = "done", "desktop.updateDone", If(updateOutcome = "failed", "desktop.updateFailed", "desktop.updateStopped")),
                   If(updateOutcome = "done", HelperModern.ClientVersion, updateOutcomeVersion),
                   If(updateOutcome = "done", System.Windows.Forms.ToolTipIcon.None, System.Windows.Forms.ToolTipIcon.Warning))
    End Sub

    ' 2.1.44: the update is installed, but Windows has to be restarted. One message; Ask Inky never restarts Windows.
    Private Sub TellRestartWanted()
        If exiting OrElse Not UpdateWatch.TakeRestartNote(UpdateWatch.RestartNotePath, System.DateTime.UtcNow.AddMilliseconds(-System.Environment.TickCount64)) Then Return
        TellUpdate("desktop.updateRestart", HelperModern.ClientVersion, System.Windows.Forms.ToolTipIcon.None)
    End Sub

    ' Called once at start: a finished update clears its attempt counter, old installers are removed.
    Private Sub FinishUpdateBookkeeping()
        Try
            updateOutcomeVersion = config.UpdateAttemptVersion
            updateOutcome = UpdateWatch.Outcome(config.UpdateAttemptVersion, config.UpdateAttemptCount, HelperModern.ClientVersion, startedByUpdate, MaxUpdateAttempts)
            If updateOutcome = "failed" OrElse updateOutcome = "stopped" Then ClientLog.Write("update.failed." & updateOutcome & " version=" & config.UpdateAttemptVersion)
            If updateOutcome = "done" Then
                Dim done As ClientConfig = ConfigStore.Clone(config)
                ClientLog.Write("update.installed version=" & HelperModern.ClientVersion)
                done.UpdateAttemptVersion = ""
                done.UpdateAttemptCount = 0
                ConfigStore.Save(done)
                config = done
            End If
        Catch ex As System.Exception
            ClientLog.Write("update.bookkeeping.failed", ex)
        End Try
        HelperModern.CleanupUpdates()
    End Sub

    Private Sub ApplyAutostartSetting()
        Try
            ' 2.1.44 (BUG-19507): settings that can not be read: what Windows does now counts as the choice, so the next saving
            ' does not switch it on again.
            If ConfigStore.LoadFailed Then config.StartWithWindows = Autostart.Current.IsEnabled()
            Autostart.Current.AtStart(config.StartWithWindows, ConfigStore.LoadFailed)
        Catch ex As System.Exception
            ClientLog.Write("autostart.startup.failed", ex)
        End Try
    End Sub

    Private connectPromptOpen As Boolean
    ' ---------------------------------------------------------------- P18 W625: personal set-up link

    ' Set-up from the installer's download address (first start only). True when Ask Inky is now connected.
    Private Async Function TrySetupFromDownloadAsync() As System.Threading.Tasks.Task(Of Boolean)
        Dim source As String = ""
        Try
            Using key As Microsoft.Win32.RegistryKey = Microsoft.Win32.Registry.CurrentUser.OpenSubKey("Software\Red Ink\AskInky\Install")
                If key IsNot Nothing Then source = TryCast(key.GetValue("Source"), String)
            End Using
        Catch ex As System.Exception
            ClientLog.Write("setup.download.source.failed", ex)
        End Try
        Dim helper As String = "", token As String = ""
        If Not HelperModern.SetupFromDownloadMark(source, helper, token) Then Return False
        Dim handled As String = System.IO.Path.Combine(StoragePaths.Root, "setup-mark-handled.txt")
        Dim fingerprint As String = System.Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(token)))
        Try
            If System.IO.File.Exists(handled) AndAlso System.IO.File.ReadAllText(handled).Trim() = fingerprint Then Return False
            System.IO.Directory.CreateDirectory(StoragePaths.Root)
            System.IO.File.WriteAllText(handled, fingerprint)
        Catch ex As System.Exception
            ClientLog.Write("setup.download.mark.failed", ex)
        End Try
        ClientLog.Write("setup.download.found")
        Return Await RunSetupAsync(helper, token, True)
    End Function

    Private Async Sub ApplyPendingSetup()
        If exiting OrElse connectPromptOpen OrElse busy OrElse startupRegistrationPending Then Return
        If Not System.IO.File.Exists(Program.PendingSetupPath) Then Return
        Dim pending As String = ""
        Try
            pending = ConfigStore.Reveal(System.IO.File.ReadAllText(Program.PendingSetupPath).Trim())
        Catch ex As System.Exception
            ClientLog.Write("setup.pending.invalid", ex)
        Finally
            Try
                System.IO.File.Delete(Program.PendingSetupPath)
            Catch
            End Try
        End Try
        Dim parts As String() = If(pending, "").Split(vbLf.ToCharArray(), 2)
        If parts.Length <> 2 Then
            OpenSignInIfNeeded()
            Return
        End If
        Await RunSetupAsync(parts(0), parts(1), False)
    End Sub

    ' One confirmation that names the server and the account, then the one-time device issue.
    Private Async Function RunSetupAsync(helper As String, token As String, fromDownload As Boolean) As System.Threading.Tasks.Task(Of Boolean)
        connectPromptOpen = True
        Try
            Dim root As String = HelperClient.NormalizeHelperUrl(helper)
            If Not root.StartsWith("https://", System.StringComparison.OrdinalIgnoreCase) Then Return False
            Dim origin As String = HelperClient.GetOrigin(root)
            Dim preview As HelperModern.SetupPreview
            Using deadline As New System.Threading.CancellationTokenSource(System.TimeSpan.FromSeconds(20))
                preview = Await HelperModern.GetSetupPreviewAsync(root, token, deadline.Token)
            End Using
            If preview.Problem.Length > 0 Then
                ClientLog.Write("setup.preview." & preview.Problem)
                ' A re-installed Ask Inky meets its already used link: an ordinary first start, no message.
                If fromDownload AndAlso preview.Problem = "used" Then Return False
                TrayNotice(9000, "Ask Inky", UiStrings.GetText("desktop.setup." & preview.Problem, config.UiLanguage), System.Windows.Forms.ToolTipIcon.Warning)
                If Not fromDownload Then OpenSignInIfNeeded()
                Return False
            End If
            ' 2.1.16 (W914, BUG-13972): 'already connected' only when the Helper still accepts the stored device;
            ' a rejected or sign-in-limited device is replaced with this link instead of keeping it for ever.
            Dim storedDeviceAccepted As Boolean = True
            If String.Equals(origin, config.CredentialOrigin, System.StringComparison.OrdinalIgnoreCase) AndAlso
               String.Equals(preview.Account, config.UserId, System.StringComparison.OrdinalIgnoreCase) AndAlso
               Not String.IsNullOrEmpty(config.DeviceTokenProtected) Then
                Try
                    Dim current As ClientConfig = ConfigStore.Clone(config)
                    current.HelperUrl = root
                    Using check As New System.Threading.CancellationTokenSource(System.TimeSpan.FromSeconds(20))
                        storedDeviceAccepted = HelperClient.StoredDeviceAccepted(Await HelperClient.ProbeAsync(current, check.Token))
                    End Using
                Catch refused As HelperFailure When (refused.HttpStatus = 401 OrElse refused.HttpStatus = 403 OrElse refused.HttpStatus = 429) AndAlso
                                                    refused.ResourceKey <> "desktop.sourceBlocked"
                    ' /health itself refused (e.g. an outdated API key): the stored access data are not accepted either.
                    storedDeviceAccepted = False
                Catch ex As System.Exception
                    ' Not reachable or no answer: keep the stored device, do not use up the link.
                    ClientLog.Write("setup.device-check.failed", ex)
                End Try
                If Not storedDeviceAccepted Then ClientLog.Write("setup.stale-device")
            End If
            If storedDeviceAccepted AndAlso String.Equals(origin, config.CredentialOrigin, System.StringComparison.OrdinalIgnoreCase) AndAlso
               String.Equals(preview.Account, config.UserId, System.StringComparison.OrdinalIgnoreCase) AndAlso
               Not String.IsNullOrEmpty(config.DeviceTokenProtected) Then
                ClientLog.Write("setup.already-connected")
                TrayNotice(6000, "Ask Inky", UiStrings.GetText("desktop.setup.done", config.UiLanguage), System.Windows.Forms.ToolTipIcon.None)   ' W945 (UID 2310): no big blue info circle
                If Not fromDownload Then FinishSetupSignIn()
                Return True
            End If
            Dim host As String = New System.Uri(root).Host
            Dim account As String = If(String.IsNullOrWhiteSpace(preview.DisplayName), preview.Account, preview.DisplayName & " (" & preview.Account & ")")
            Dim question As String = UiStrings.GetText("desktop.setup.confirm", config.UiLanguage).Replace("{host}", host).Replace("{account}", account)
            ' 2.1.13 (BUG-11906): Red Ink window in front instead of a Windows message box behind other windows.
            If Not ConfirmForm.Ask(config.UiLanguage, config.DarkMode, question) Then
                ClientLog.Write("setup.declined")
                If Not fromDownload Then OpenSignInIfNeeded()
                Return False
            End If
            If preview.SignIn = "microsoft" Then
                ' The organisation wants Microsoft sign-in: the link only sets the server address.
                CommitCredentials(HelperClient.ApplyConnectionLink(root, ConfigStore.Clone(config)))
                ClientLog.Write("setup.server-only.applied")
                ShowSettings()
                Return True
            End If
            Dim connected As ClientConfig
            Using deadline As New System.Threading.CancellationTokenSource(System.TimeSpan.FromSeconds(60))
                connected = Await HelperModern.RedeemSetupAsync(root, token, System.Environment.MachineName, ConfigStore.Clone(config), deadline.Token)
            End Using
            CommitCredentials(connected)
            ClientLog.Write("setup.completed")
            TrayNotice(9000, "Ask Inky", UiStrings.GetText("desktop.setup.done", config.UiLanguage), System.Windows.Forms.ToolTipIcon.None)   ' W945 (UID 2310): no big blue info circle
            ' 2.1.13 (BUG-11906): straight to the question window (at start-up, the start-up flow opens it).
            If Not fromDownload Then FinishSetupSignIn()
            Return True
        Catch failure As HelperFailure
            ClientLog.Write("setup.failed." & failure.ResourceKey)
            TrayNotice(9000, "Ask Inky", UiStrings.GetText(failure.ResourceKey, config.UiLanguage), System.Windows.Forms.ToolTipIcon.Warning)
            If Not fromDownload Then OpenSignInIfNeeded()
            Return False
        Catch ex As System.Exception
            ClientLog.Write("setup.failed", ex)
            TrayNotice(9000, "Ask Inky", UiStrings.GetText("desktop.setup.failed", config.UiLanguage), System.Windows.Forms.ToolTipIcon.Warning)
            If Not fromDownload Then OpenSignInIfNeeded()
            Return False
        Finally
            connectPromptOpen = False
        End Try
    End Function

    Private Sub ApplyPendingConnect()
        If exiting OrElse connectPromptOpen OrElse busy OrElse startupRegistrationPending Then Return
        If Not System.IO.File.Exists(Program.PendingConnectPath) Then Return
        Dim target As String = ""
        Try
            target = System.IO.File.ReadAllText(Program.PendingConnectPath).Trim()
            System.IO.File.Delete(Program.PendingConnectPath)
            target = HelperClient.NormalizeHelperUrl(target)
        Catch ex As System.Exception
            ClientLog.Write("connect.pending.invalid", ex)
            OpenSignInIfNeeded()
            Return
        End Try
        If Not target.StartsWith("https://", System.StringComparison.OrdinalIgnoreCase) Then
            OpenSignInIfNeeded()
            Return
        End If
        If String.Equals(HelperClient.GetOrigin(target), config.CredentialOrigin, System.StringComparison.OrdinalIgnoreCase) AndAlso Not String.IsNullOrEmpty(config.DeviceTokenProtected) Then
            ShowSettings() ' already connected to this server
            Return
        End If
        connectPromptOpen = True
        Try
            Dim question As String = UiStrings.GetText("desktop.connectConfirm", config.UiLanguage).Replace("{url}", target)
            ' 2.1.13 (BUG-11906): Red Ink window in front; "No" still opens the sign-in when Ask Inky is not signed in.
            If Not ConfirmForm.Ask(config.UiLanguage, config.DarkMode, question, "confirm.yesSignIn") Then
                ClientLog.Write("connect.declined")
                OpenSignInIfNeeded()
                Return
            End If
            ' A configuration link without credentials: old credentials of another server are not forwarded.
            Dim connected As ClientConfig = HelperClient.ApplyConnectionLink(target, ConfigStore.Clone(config))
            CommitCredentials(connected)
            ClientLog.Write("connect.helper-address.applied")
            ShowSettings()
        Catch ex As System.Exception
            ClientLog.Write("connect.apply.failed", ex)
        Finally
            connectPromptOpen = False
        End Try
    End Sub

    Private NotInheritable Class UpdateInfoHolder
        Public Property Info As ClientUpdateInfo
    End Class

    Private Sub HotkeyPressed(id As Integer)
        If Not hotkeys.IsActive(id) AndAlso Not ocrHotkeys.IsActive(id) Then Return
        ClientLog.Write(If(ocrHotkeys.IsActive(id), "ocr.hotkey.message.received", "hotkey.message.received"))
        If settingsForm IsNot Nothing AndAlso Not settingsForm.IsDisposed AndAlso settingsForm.IsRecordingHotkey Then
            If settingsForm.RecordingOcrHotkey Then
                settingsForm.RecordCurrentHotkey(config.OcrHotkeyModifiers, config.OcrHotkeyKey, True)
            Else
                settingsForm.RecordCurrentHotkey(config.HotkeyModifiers, config.HotkeyKey, False)
            End If
        ElseIf ocrHotkeys.IsActive(id) Then
            StartOcrCapture()
        Else
            ShowInky(True)
        End If
    End Sub

    ' ---------------------------------------------------------------- 2.1.15 W911: dictation receiver
    ' The person switches "Diktat empfangen" on in the tray menu. While on, a small top-most window shows the state
    ' and has "Aus". Ask Inky then types the dictation of the person's own Prompter phone where the cursor is.
    Private Sub ToggleDictation()
        If exiting Then Return
        Dim updated As ClientConfig = ConfigStore.Clone(config)
        updated.DictationReceiver = Not config.DictationReceiver
        Try
            ConfigStore.Save(updated)
            config = updated
        Catch ex As System.Exception
            ClientLog.Write("dictation.switch.save.failed", ex)
            Return
        End Try
        ApplyDictation()
        ' 2.1.19 W945 (DARO UID 2309, BUG-14682): switched on without a sign-in -> the guided sign-in opens at once
        ' (before: only a small balloon; the person did not know what to do next).
        If config.DictationReceiver AndAlso NeedsSignIn() Then ShowSettings(True, True)
    End Sub

    ' W945: "Anmelden" in the dictation window = the guided sign-in (also when an old sign-in was refused).
    Private Sub DictationSignIn()
        If exiting Then Return
        ShowSettings(True, True)
    End Sub

    ' W945: "Neuen Link holen" = the Ask Inky page of the person's own Red Ink server in the browser (https only).
    Friend Shared Function DownloadPageUrl(helperUrl As String) As String
        Try
            If HelperModern.IsUnconfigured(helperUrl) Then Return ""
            Dim uri As New System.Uri(HelperClient.NormalizeHelperUrl(helperUrl))
            If uri.Scheme <> System.Uri.UriSchemeHttps OrElse uri.IsLoopback Then Return ""
            Return uri.GetLeftPart(System.UriPartial.Authority) & "/inky/apps/askinky"
        Catch
            Return ""
        End Try
    End Function

    Private Sub DictationGetLink()
        If exiting Then Return
        Dim target As String = DownloadPageUrl(config.HelperUrl)
        If target.Length = 0 Then
            DictationSignIn()                            ' no https server known: the sign-in asks for the address
            Return
        End If
        Try
            System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(target) With {.UseShellExecute = True})
            ClientLog.Write("dictation.getLink.opened")
        Catch ex As System.Exception
            ClientLog.Write("dictation.getLink.failed", ex)
        End Try
    End Sub

    ' W911 round 2 (S2-1): "Zeilenumbruch als Eingabetaste senden", off by default; off = a line break is a space.
    Private Sub ToggleDictationEnter()
        If exiting Then Return
        Dim updated As ClientConfig = ConfigStore.Clone(config)
        updated.DictationEnter = Not config.DictationEnter
        Try
            ConfigStore.Save(updated)
            config = updated
        Catch ex As System.Exception
            ClientLog.Write("dictation.enter.save.failed", ex)
            Return
        End Try
        If dictationEnterItem IsNot Nothing Then dictationEnterItem.Checked = config.DictationEnter
        If dictationIndicator IsNot Nothing AndAlso Not dictationIndicator.IsDisposed Then dictationIndicator.SetEnter(config.DictationEnter)
        ' 2.1.19 W945 (DARO UID 2310, BUG-14684): no Windows notification for this switch any more (the big blue
        ' circle was too loud). The dictation window line and the tray menu check mark show the new setting.
        ClientLog.Write("dictation.enter." & If(config.DictationEnter, "on", "off"))
    End Sub

    Private Sub ApplyDictation()
        If exiting OrElse dictationItem Is Nothing Then Return
        dictationItem.Checked = config.DictationReceiver
        If dictationEnterItem IsNot Nothing Then dictationEnterItem.Checked = config.DictationEnter
        Dim account As String = config.HelperUrl & "|" & config.UserId & "|" & config.DeviceTokenProtected
        Dim wanted As Boolean = config.DictationReceiver AndAlso Not NeedsSignIn()
        ' Another account or server: the old receiver stops first (it must never type for a previous sign-in).
        If dictation IsNot Nothing AndAlso (Not wanted OrElse account <> dictationAccount) Then StopDictation()
        If Not wanted Then Return
        If dictation Is Nothing Then
            dictationAccount = account
            dictation = New DictationReceiver(Function() config)
            AddHandler dictation.StateChanged, AddressOf DictationStateChanged
            AddHandler dictation.RestDropped, AddressOf DictationRestDropped           ' W951 (P43-P010)
            AddHandler dictation.RestLost, AddressOf DictationRestLost                 ' 2.1.28 (P44-P040)
            SelectionReader.Warm()                                                      ' tells two fields of a web page apart (P44-P003)
            dictationIndicator = New DictationIndicator(config.UiLanguage, config.DarkMode)
            AddHandler dictationIndicator.TurnOff, Sub()
                                                       If config.DictationReceiver Then ToggleDictation()
                                                   End Sub
            AddHandler dictationIndicator.ToggleEnter, Sub() ToggleDictationEnter()   ' W925: the line is a switch too
            AddHandler dictationIndicator.SignIn, Sub() DictationSignIn()             ' W945
            AddHandler dictationIndicator.GetLink, Sub() DictationGetLink()           ' W945
            dictationIndicator.SetEnter(config.DictationEnter)
            dictationIndicator.Show()
            tray.Text = UiStrings.GetText("desktop.dictation.trayActive", config.UiLanguage)
            dictation.Start()
        End If
    End Sub

    Private Sub StopDictation()
        If dictation IsNot Nothing Then
            RemoveHandler dictation.StateChanged, AddressOf DictationStateChanged
            RemoveHandler dictation.RestDropped, AddressOf DictationRestDropped
            RemoveHandler dictation.RestLost, AddressOf DictationRestLost
            dictation.Stop()
            dictation = Nothing
        End If
        If dictationIndicator IsNot Nothing Then
            Try
                dictationIndicator.Close()
                dictationIndicator.Dispose()
            Catch ex As System.Exception
                ClientLog.Write("dictation.indicator.close.failed", ex)
            End Try
            dictationIndicator = Nothing
        End If
        dictationAccount = ""
        WindowFront.DictationTyping = False
        If Not exiting Then tray.Text = "Ask Inky"
    End Sub

    ' Raised on the receiver's background thread.
    Private Sub DictationStateChanged(state As String)
        WindowFront.DictationTyping = (state = "active")
        Dim target As DictationIndicator = dictationIndicator
        If target Is Nothing OrElse target.IsDisposed OrElse state = "off" Then Return
        Try
            target.BeginInvoke(Sub()
                                   If Not target.IsDisposed Then target.SetState(state)
                               End Sub)
        Catch ex As System.Exception
            ClientLog.Write("dictation.indicator.update.failed", ex)
        End Try
    End Sub

    ' 2.1.23 W985 (DARO UID 2390, BUG-16681): while the dictation is on, nothing pops up for adjustments or info.
    ' "line"        = info text to the dictation window's status line (quiet, ~6 s, same text at most once a minute);
    ' "lineWarning" = a warning while the receiver is typing: the line too, but never suppressed;
    ' "balloon"     = Windows tray message (dictation off, receiver not typing, or alwaysBalloon).
    ' W985 check S3-1/S4 (round 2): a warning (e.g. assistant.open.failed, OCR capture failed, setup failed) goes to the
    ' line ONLY while the receiver is really typing ("active"); otherwise it stays a balloon. Warnings are never
    ' suppressed by the once-a-minute rule (only info hints are). alwaysBalloon (update installing: explains why Ask
    ' Inky closes) always shows the balloon.
    Friend Shared Function TrayNoticeRoute(dictationOn As Boolean, typing As Boolean, icon As System.Windows.Forms.ToolTipIcon, alwaysBalloon As Boolean) As String
        If Not dictationOn OrElse alwaysBalloon Then Return "balloon"
        If icon = System.Windows.Forms.ToolTipIcon.None OrElse icon = System.Windows.Forms.ToolTipIcon.Info Then Return "line"
        Return If(typing, "lineWarning", "balloon")
    End Function

    Private Sub TrayNotice(timeoutMs As Integer, title As String, text As String, icon As System.Windows.Forms.ToolTipIcon, Optional alwaysBalloon As Boolean = False)
        Dim target As DictationIndicator = dictationIndicator
        Dim dictationOn As Boolean = target IsNot Nothing AndAlso Not target.IsDisposed
        Dim route As String = TrayNoticeRoute(dictationOn, WindowFront.DictationTyping, icon, alwaysBalloon)
        If route = "balloon" Then
            tray.ShowBalloonTip(timeoutMs, title, text, icon)
            Return
        End If
        Dim warning As Boolean = (route = "lineWarning")
        ClientLog.Write("dictation.notice.toLine" & If(warning, ".warning", ""))
        Try
            If target.InvokeRequired Then
                target.BeginInvoke(Sub()
                                       If Not target.IsDisposed Then target.ShowNoticeText("tray:" & text, text, warning)
                                   End Sub)
            Else
                target.ShowNoticeText("tray:" & text, text, warning)
            End If
        Catch ex As System.Exception
            ClientLog.Write("dictation.indicator.notice.failed", ex)
        End Try
    End Sub

    ' 2.1.20 W951 (P43-P010, BUG-16041): raised on the receiver's thread when the rest of a dictated segment was not
    ' typed because another window or field has the focus now. Short hint in the dictation window (no focus change).
    Private Sub DictationRestDropped()
        ShowDictationNotice("desktop.dictation.restDropped", False)
    End Sub

    ' 2.1.28 (P44-P040): confirmed text was not typed at all. The person must repeat it, so this hint is never suppressed.
    Private Sub DictationRestLost()
        ShowDictationNotice("desktop.dictation.restLost", True)
    End Sub

    Private Sub ShowDictationNotice(textKey As String, warning As Boolean)
        Dim target As DictationIndicator = dictationIndicator
        If target Is Nothing OrElse target.IsDisposed Then Return
        Try
            target.BeginInvoke(Sub()
                                   If Not target.IsDisposed Then target.ShowNotice(textKey, warning)
                               End Sub)
        Catch ex As System.Exception
            ClientLog.Write("dictation.indicator.notice.failed", ex)
        End Try
    End Sub

    Protected Overrides Sub ExitThreadCore()
        If exiting Then Return
        exiting = True
        RemoveHandler System.Windows.Forms.Application.Idle, AddressOf InitializeFirstRun
        If sessionEventsSubscribed Then
            Try
                RemoveHandler Microsoft.Win32.SystemEvents.SessionSwitch, AddressOf SessionSwitched
            Catch ex As System.Exception
                ClientLog.Write("hotkey.session-events.cleanup.failed", ex)
            End Try
        End If
        LesedienstHost.Stop()
        StopDictation()
        SelectionReader.Stop()
        uiStallMonitor.Dispose()
        uiHeartbeatTimer.Stop()
        uiHeartbeatTimer.Dispose()
        hotkeyRecoveryTimer.Stop()
        hotkeyRecoveryTimer.Dispose()
        If settingsForm IsNot Nothing AndAlso Not settingsForm.IsDisposed Then settingsForm.Dispose()
        If form IsNot Nothing AndAlso Not form.IsDisposed Then form.Shutdown()
        hotkeys.Dispose()
        ocrHotkeys.Dispose()
        host.Dispose()
        tray.Visible = False
        tray.Dispose()
        menu.Dispose()
        MyBase.ExitThreadCore()
    End Sub

    Private NotInheritable Class HotkeyWindow
        Inherits System.Windows.Forms.NativeWindow
        Implements System.IDisposable
        Private ReadOnly owner As AssistantContext
        Public Sub New(parent As AssistantContext)
            owner = parent
            CreateHandle(New System.Windows.Forms.CreateParams With {.Parent = New System.IntPtr(-3)})
        End Sub
        Protected Overrides Sub WndProc(ByRef message As System.Windows.Forms.Message)
            Try
                If message.Msg = Native.WM_HOTKEY Then
                    owner.HotkeyPressed(message.WParam.ToInt32())
                ElseIf message.Msg = Native.WM_ASKINKY_REBIND Then
                    owner.RecoverHotkeyOnUiThread(Me, System.EventArgs.Empty)
                End If
            Catch ex As System.Exception
                ' A recoverable UI race must not escape the native window callback.
                ClientLog.Write("hotkey.dispatch.failed", ex)
            End Try
            MyBase.WndProc(message)
        End Sub
        Public Sub Dispose() Implements System.IDisposable.Dispose
            DestroyHandle()
        End Sub
    End Class
End Class
