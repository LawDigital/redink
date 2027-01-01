' Part of "Red Ink for Word / Excel / Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ThisAddIn.StartupAvailability.vb
' Purpose: Coordinate Office startup, on-demand status, setup, retry and approved restarts.
' Architecture: All hosts link this partial class. The Office thread owns state transitions,
'   ribbon updates and modeless forms. Only a completed, licensed configuration reaches host services.
'   Notices use a text-only body that fits the message and choices to the current screen.
' =============================================================================
Option Strict On
Option Explicit On
Option Infer On
Imports SLib = SharedLibrary.SharedLibrary.SharedMethods

Partial Public Class ThisAddIn
    Private ReadOnly startupSession As New SLib.OfficeStartupSession()
    Private startupHostName As System.String
    Private startupContinuation As System.Action
    Private startupStopping As System.Boolean
    Private startupServicesEntered As System.Boolean
    Private startupCheckInFlight As System.Boolean
    Private startupRequiresSetup As System.Boolean
    Private Shared startupAvailable As System.Boolean
    Private Shared startupReason As System.String = "Red Ink is waiting for Office to finish loading."
    Friend Shared Event StartupAvailabilityChanged As System.Action
    Private startupStatusForm As OfficeStartupNoticeForm
    Private startupRetry As System.Windows.Forms.Button
    Private startupReview As System.Windows.Forms.Button
    Private pendingUpdateReview As System.Action
    Private Shared reviewMessage As System.String = System.String.Empty
    Private Shared unreadNotice As System.String = System.String.Empty
    Private startupSetup As System.Windows.Forms.Button

    Friend Shared ReadOnly Property StartupCommandsAvailable As System.Boolean
        Get
            Return System.Threading.Volatile.Read(startupAvailable)
        End Get
    End Property

    Private Shared ReadOnly Property StatusMessage As System.String
        Get
            If reviewMessage.Length = 0 Then Return startupReason
            If System.String.IsNullOrWhiteSpace(startupReason) Then Return reviewMessage
            Return startupReason & System.Environment.NewLine & System.Environment.NewLine & reviewMessage
        End Get
    End Property

    Friend Shared ReadOnly Property UnreadStartupNotice As System.String
        Get
            Return unreadNotice
        End Get
    End Property

    Friend Shared ReadOnly Property StartupStatusTextAvailable As System.Boolean
        Get
            Return Not System.String.IsNullOrWhiteSpace(StatusMessage)
        End Get
    End Property

    Private Sub StartOfficeConfiguration(host As System.String, afterCheck As System.Action)
        If startupContinuation IsNot Nothing OrElse startupStopping OrElse IsHostModelessClosing Then Return
        startupHostName = host
        Global.SharedLibrary.SharedLibrary.UpdateHandler.RestartOfficeAfterUpdate = AddressOf RestartAfterUpdate
        startupContinuation = afterCheck
        CheckOfficeConfiguration(False)
    End Sub

    Private Shared Function RestartSignalName(key As System.Guid, suffix As System.String) As System.String
        Return "Local\RedInk.Update." & key.ToString("N") & "." & suffix
    End Function

    ' The caller dispatches its own native quit request to the Office thread.
    ' Do not close Office if policy blocks Windows PowerShell or the child cannot identify the host.
    Private Shared Sub PrepareUpdateRestart(requestQuit As System.Action(Of System.Action), token As System.Threading.CancellationToken)
        token.ThrowIfCancellationRequested()
        Dim key = System.Guid.NewGuid()
        Dim culture = System.Globalization.CultureInfo.InvariantCulture
        Using host As System.Diagnostics.Process = System.Diagnostics.Process.GetCurrentProcess(),
              ready As New System.Threading.EventWaitHandle(False, System.Threading.EventResetMode.ManualReset, RestartSignalName(key, "ready")),
              proceed As New System.Threading.EventWaitHandle(False, System.Threading.EventResetMode.ManualReset, RestartSignalName(key, "proceed")),
              cancel As New System.Threading.EventWaitHandle(False, System.Threading.EventResetMode.ManualReset, RestartSignalName(key, "cancel"))
            ' Run the fixed command in the Windows component. Do not write a script or
            ' override execution policy. Only process identity and the event prefix vary.
            Dim command As System.String =
                "$ErrorActionPreference = 'Stop'" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$p = [System.Diagnostics.Process]::GetProcessById([int]$env:RI_RestartPid)" & Microsoft.VisualBasic.Constants.vbCrLf &
                "if ($p.Handle -eq [IntPtr]::Zero -or $p.StartTime.ToFileTimeUtc() -ne [long]$env:RI_RestartTime -or $p.HasExited) { exit 1 }" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$exe = $p.MainModule.FileName" & Microsoft.VisualBasic.Constants.vbCrLf &
                "if ([System.IO.Path]::GetFileName($exe) -notin 'WINWORD.EXE','EXCEL.EXE','OUTLOOK.EXE') { exit 2 }" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$name = $env:RI_RestartName" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$ready = [System.Threading.EventWaitHandle]::OpenExisting($name + 'ready')" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$go = [System.Threading.EventWaitHandle]::OpenExisting($name + 'proceed')" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$cancel = [System.Threading.EventWaitHandle]::OpenExisting($name + 'cancel')" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$env:RI_RestartPid = $null" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$env:RI_RestartTime = $null" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$env:RI_RestartName = $null" & Microsoft.VisualBasic.Constants.vbCrLf &
                "Add-Type -AssemblyName System.Windows.Forms" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$start = New-Object System.Diagnostics.ProcessStartInfo" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$start.FileName = $exe" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$start.WorkingDirectory = [System.IO.Path]::GetDirectoryName($exe)" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$start.UseShellExecute = $false" & Microsoft.VisualBasic.Constants.vbCrLf &
                "[void]$ready.Set()" & Microsoft.VisualBasic.Constants.vbCrLf &
                "if (-not $go.WaitOne(15000) -or $cancel.WaitOne(0)) { exit 0 }" & Microsoft.VisualBasic.Constants.vbCrLf &
                "try {" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$clock = [System.Diagnostics.Stopwatch]::StartNew()" & Microsoft.VisualBasic.Constants.vbCrLf &
                "while (-not $p.WaitForExit(250)) {" & Microsoft.VisualBasic.Constants.vbCrLf &
                "if ($cancel.WaitOne(0)) { exit 0 }" & Microsoft.VisualBasic.Constants.vbCrLf &
                "if ($clock.Elapsed.TotalMinutes -ge 5) { throw 'Office did not exit within five minutes.' }" & Microsoft.VisualBasic.Constants.vbCrLf &
                "}" & Microsoft.VisualBasic.Constants.vbCrLf &
                "if (-not $cancel.WaitOne(0)) { [void][System.Diagnostics.Process]::Start($start) }" & Microsoft.VisualBasic.Constants.vbCrLf &
                "} catch {" & Microsoft.VisualBasic.Constants.vbCrLf &
                "$detail = $_.Exception.Message" & Microsoft.VisualBasic.Constants.vbCrLf &
                "try { [System.IO.File]::AppendAllText([System.IO.Path]::Combine([Environment]::GetFolderPath('ApplicationData'),'redink','RI_Logfile.txt'), ('[Update] Restart failed: ' + $detail + [Environment]::NewLine)) } catch {}" & Microsoft.VisualBasic.Constants.vbCrLf &
                "[void][System.Windows.Forms.MessageBox]::Show('Red Ink installed the update. Please close and reopen the application manually.', 'Red Ink Updater')" & Microsoft.VisualBasic.Constants.vbCrLf &
                "}"
            Dim shellPath = System.IO.Path.Combine(System.Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe")
            Dim info As New System.Diagnostics.ProcessStartInfo(shellPath, "-NoProfile -NonInteractive -Command """ & command & """") With {
                .UseShellExecute = False, .CreateNoWindow = True, .WorkingDirectory = System.Environment.SystemDirectory}
            info.EnvironmentVariables("RI_RestartPid") = host.Id.ToString(culture)
            info.EnvironmentVariables("RI_RestartTime") = host.StartTime.ToFileTimeUtc().ToString(culture)
            info.EnvironmentVariables("RI_RestartName") = RestartSignalName(key, System.String.Empty)
            Using child As System.Diagnostics.Process = System.Diagnostics.Process.Start(info)
                If child Is Nothing OrElse Not ready.WaitOne(8000) OrElse child.HasExited Then
                    Throw New System.InvalidOperationException("Windows PowerShell did not confirm readiness.")
                End If
                token.ThrowIfCancellationRequested()
                Try
                    ' Arm on the Office thread just before Quit. A late dispatch cannot
                    ' close Office after PowerShell has stopped waiting.
                    requestQuit.Invoke(
                        Sub()
                            token.ThrowIfCancellationRequested()
                            If child.HasExited Then Throw New System.InvalidOperationException("Windows PowerShell exited.")
                            proceed.Set()
                        End Sub)
                Catch ex As System.Exception When Not token.IsCancellationRequested
                    ' Normal Office shutdown may unload the add-in during Quit.
                    cancel.Set()
                    Throw
                End Try
            End Using
        End Using
    End Sub

    Private restartPending As System.Boolean

    Private Async Sub RestartAfterUpdate()
        If restartPending OrElse startupStopping OrElse IsHostModelessClosing Then Return
        Dim token = HostWindowLifetimeToken
        restartPending = True
        Try
            Dim handoff = System.Threading.Tasks.Task.Run(
                Sub() PrepareUpdateRestart(Sub(arm As System.Action) RequestOfficeQuit(token, arm), token), token)
            Await System.Threading.Tasks.Task.WhenAny(handoff).ConfigureAwait(False)
            Await SLib.SwitchToHostUiThread()
            Await handoff
        Catch ex As System.OperationCanceledException When token.IsCancellationRequested
            Return
        Catch ex As System.Exception
            Global.SharedLibrary.SharedLibrary.UpdateHandler.WriteUpdateLog("[Update] Office restart stopped", ex)
            If Not token.IsCancellationRequested AndAlso SLib.IsOnHostUiThread Then
                Try
                    SLib.ShowCustomMessageBox($"Red Ink installed the update. {startupHostName} did not restart. Save your work, then close and reopen {startupHostName} manually.",
                                              "Red Ink Updater")
                Catch dialogError As System.Exception
                    Global.SharedLibrary.SharedLibrary.UpdateHandler.WriteUpdateLog("[Update] restart notification failed", dialogError)
                End Try
            End If
        Finally
            restartPending = False
        End Try
    End Sub

    ' Only the background worker waits. The Office thread handles its own
    ' native save prompts. A canceled quit must disarm the pending relaunch.
    Private Sub RequestOfficeQuit(token As System.Threading.CancellationToken, arm As System.Action)
        SLib.PostToHostUiAsync(
            Sub()
                token.ThrowIfCancellationRequested()
                If startupStopping OrElse IsHostModelessClosing Then Throw New System.OperationCanceledException()
                Global.SharedLibrary.SharedLibrary.UpdateHandler.WriteUpdateLog("[Update] requesting native quit for " & startupHostName)
                arm.Invoke()
                QuitOfficeForUpdate()
            End Sub).GetAwaiter().GetResult()
        If token.WaitHandle.WaitOne(1500) Then Return
        ' Some hosts return normally on Cancel. If the original UI remains active,
        ' do not let a later unrelated manual close trigger a restart.
        If SLib.GetHostWindowHandle() <> System.IntPtr.Zero AndAlso Not token.IsCancellationRequested Then
            Throw New System.OperationCanceledException("Office kept a window open after Quit.")
        End If
    End Sub

    Private Async Sub CheckOfficeConfiguration(interactiveSetup As System.Boolean)
        If startupStopping OrElse startupServicesEntered OrElse startupCheckInFlight OrElse startupContinuation Is Nothing OrElse StartupCommandsAvailable OrElse IsHostModelessClosing Then Return
        Dim token = HostWindowLifetimeToken
        startupCheckInFlight = True
        startupRequiresSetup = False
        startupReason = "Red Ink is checking its configuration and license. You can continue using Office."
        Try
            Await System.Threading.Tasks.Task.Yield()
            Await SLib.SwitchToHostUiThread()
            If token.IsCancellationRequested OrElse startupStopping Then Return
            UpdateStartupStatus()
            Dim hostVersion = startupHostName & " (" & Version & ")"
            Dim attempt As SLib.OfficeStartupAttempt = Nothing
            Dim activation As System.String = Nothing
            If interactiveSetup Then
                ' Only the explicit Set up button enters the existing, owner-aware interactive workflow.
                token.ThrowIfCancellationRequested()
                Using ownerScope As System.IDisposable = SLib.PushDialogOwner(startupStatusForm)
                    attempt = startupSession.Check(hostVersion, True, token)
                End Using
                If attempt.ConfigurationSaved Then
                    token.ThrowIfCancellationRequested()
                    startupReason = "Settings saved. Red Ink is checking the active configuration."
                    UpdateStartupStatus()
                    activation = attempt.ActivationMessage
                End If
            End If
            If attempt Is Nothing OrElse attempt.ConfigurationSaved Then
                Dim check = System.Threading.Tasks.Task.Run(Function() startupSession.Check(hostVersion, False, token), token)
                ' Observe both success and failure on Office's thread, including status/cleanup in Finally.
                Await System.Threading.Tasks.Task.WhenAny(Of SLib.OfficeStartupAttempt)(check).ConfigureAwait(False)
                Await SLib.SwitchToHostUiThread()
                attempt = Await check
                If System.String.IsNullOrEmpty(attempt.ActivationMessage) Then attempt.ActivationMessage = activation
            End If
            If token.IsCancellationRequested OrElse startupStopping OrElse IsHostModelessClosing Then Return
            startupReason = attempt.Reason
            startupRequiresSetup = attempt.NeedsSetup
            If Not System.String.IsNullOrEmpty(attempt.ActivationMessage) Then
                Try
                    Dim notice As New OfficeStartupNoticeForm("Red Ink license activation", attempt.ActivationMessage)
                    notice.CancelButton = notice.AddChoice("Close", Sub() notice.Close())
                    ShowHostModelessForm(notice)
                Catch ex As System.Exception
                    RecordOptionalStartupNotice(attempt.ActivationMessage)
                End Try
            End If
            If Not attempt.Ready Then
                ' License usage reporting has its own eligibility rules and also runs when model setup failed.
                If licenseCounterReporter IsNot Nothing Then licenseCounterReporter.Dispose()
                licenseCounterReporter = SLib.StartLicenseCounterReporting(attempt.Context, startupCounterHostId)
                Return
            End If

            startupServicesEntered = True
            _context = attempt.Context
            SLib.RegisterDictationHost(_context)
            System.Threading.Volatile.Write(startupAvailable, True)
            UpdateStartupStatus()
            startupContinuation.Invoke()
        Catch ex As System.OperationCanceledException When token.IsCancellationRequested
            Return
        Catch ex As System.Exception
            System.Threading.Volatile.Write(startupAvailable, False)
            startupReason = "Red Ink could not finish initialization. " & ex.Message
            If startupServicesEntered Then startupReason &= " Restart " & startupHostName & " to initialize Red Ink again."
        Finally
            startupCheckInFlight = False
            If Not token.IsCancellationRequested AndAlso Not startupStopping AndAlso Not IsHostModelessClosing Then UpdateStartupStatus()
        End Try
    End Sub

    Private Sub UpdateStartupStatus()
        ' Keep initialization progress quiet. Only a real, unread message pulses.
        If startupCheckInFlight OrElse startupStatusForm IsNot Nothing OrElse Not StartupStatusTextAvailable Then
            unreadNotice = System.String.Empty
        Else
            unreadNotice = StatusMessage
        End If
        RaiseEvent StartupAvailabilityChanged()
        If startupStatusForm Is Nothing OrElse startupStatusForm.IsDisposed Then Return
        startupStatusForm.MessageText = If(StartupStatusTextAvailable, StatusMessage, "Red Ink is ready.")
        startupRetry.Enabled = Not startupServicesEntered AndAlso Not startupCheckInFlight AndAlso Not StartupCommandsAvailable AndAlso startupContinuation IsNot Nothing
        startupSetup.Visible = startupRequiresSetup AndAlso Not StartupCommandsAvailable
        startupSetup.Enabled = startupRetry.Enabled
        startupReview.Visible = pendingUpdateReview IsNot Nothing
        startupStatusForm.QueueNoticeFit()
    End Sub

    Private Sub RecordOptionalStartupNotice(message As System.String)
        If startupStopping OrElse IsHostModelessClosing OrElse System.String.IsNullOrWhiteSpace(message) Then Return
        If startupReason.IndexOf(message, System.StringComparison.Ordinal) >= 0 Then Return
        startupReason = If(System.String.IsNullOrWhiteSpace(startupReason), message,
                           startupReason & System.Environment.NewLine & System.Environment.NewLine & message)
        UpdateStartupStatus()
    End Sub

    Private Function CreateStartupUpdateReview() As System.Action(Of System.String, System.Boolean)
        Dim token = HostWindowLifetimeToken
        Dim dispatcher = _uiContext
        Dim approved As New System.Threading.Tasks.TaskCompletionSource(Of System.Boolean)(System.Threading.Tasks.TaskCreationOptions.RunContinuationsAsynchronously)
        Return Sub(message As System.String, needsDecision As System.Boolean)
                   token.ThrowIfCancellationRequested()
                   If needsDecision AndAlso approved.Task.IsCompleted Then Return
                   dispatcher.Post(Sub(ignored)
                                       If token.IsCancellationRequested OrElse startupStopping Then Return
                                       If needsDecision Then
                                           pendingUpdateReview = Sub() approved.TrySetResult(True)
                                           reviewMessage = message
                                           UpdateStartupStatus()
                                       Else
                                           RecordOptionalStartupNotice(message)
                                       End If
                                   End Sub, Nothing)
                   ' The scheduled updater runs on a worker. Preserve its exact question and
                   ' never consume a user's decision or block Office while waiting to review it.
                   If needsDecision Then approved.Task.Wait(token)
               End Sub
    End Function

    Friend Sub ShowOfficeStartupStatus()
        If _hostModelessWindows Is Nothing OrElse startupStopping OrElse IsHostModelessClosing Then Return
        If startupStatusForm IsNot Nothing AndAlso Not startupStatusForm.IsDisposed Then
            startupStatusForm.Activate()
            Return
        End If
        Dim form As New OfficeStartupNoticeForm("Red Ink status", StatusMessage, passive:=False)
        form.CancelButton = form.AddChoice("Close", Sub() form.Close())
        startupReview = form.AddChoice("Review update…", Sub()
                                                            Dim review = pendingUpdateReview
                                                            If review Is Nothing Then Return
                                                            pendingUpdateReview = Nothing
                                                            reviewMessage = System.String.Empty
                                                            UpdateStartupStatus()
                                                            If Not StartupStatusTextAvailable Then form.Close()
                                                            review.Invoke()
                                                        End Sub)
        startupRetry = form.AddChoice("Retry", Sub() CheckOfficeConfiguration(False))
        startupSetup = form.AddChoice("Set up…", Sub() CheckOfficeConfiguration(True))
        startupStatusForm = form
        AddHandler form.Disposed, Sub()
                                      If startupStatusForm Is form Then
                                          startupStatusForm = Nothing
                                          startupReview = Nothing
                                          startupRetry = Nothing
                                          startupSetup = Nothing
                                      End If
                                  End Sub
        Try
            UpdateStartupStatus()
            ShowHostModelessForm(form)
        Catch
            form.Dispose()
            Throw
        End Try
    End Sub
End Class

Friend NotInheritable Class OfficeStartupNoticeForm
    Inherits System.Windows.Forms.Form
    Private ReadOnly choices As New System.Windows.Forms.FlowLayoutPanel()
    Private ReadOnly messageBox As New System.Windows.Forms.RichTextBox()
    Private ReadOnly dialogFont As New System.Drawing.Font("Segoe UI", 9.0F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point)
    Private ReadOnly passiveNotice As System.Boolean

    Private fitQueued As System.Boolean
    Private lastWorkArea As System.Drawing.Rectangle

    Public Sub New(caption As System.String, message As System.String, Optional passive As System.Boolean = True)
        passiveNotice = passive
        Text = caption
        ShowInTaskbar = False
        StartPosition = System.Windows.Forms.FormStartPosition.CenterParent
        AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Font = dialogFont
        ClientSize = If(passive, New System.Drawing.Size(490, 260), New System.Drawing.Size(475, 160))
        MinimumSize = New System.Drawing.Size(390, 175)
        MinimizeBox = False
        MaximizeBox = False
        Padding = New System.Windows.Forms.Padding(12)
        SLib.ApplyStandardDialogIcon(Me, embeddedOnly:=True)

        Dim layout As New System.Windows.Forms.TableLayoutPanel With {
            .Dock = System.Windows.Forms.DockStyle.Fill, .ColumnCount = 1, .RowCount = 2}
        layout.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100.0F))
        layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100.0F))
        layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
        messageBox.ReadOnly = True
        messageBox.DetectUrls = False
        messageBox.BorderStyle = System.Windows.Forms.BorderStyle.None
        messageBox.BackColor = BackColor
        messageBox.ForeColor = System.Drawing.SystemColors.ControlText
        messageBox.ScrollBars = System.Windows.Forms.RichTextBoxScrollBars.Vertical
        messageBox.Dock = System.Windows.Forms.DockStyle.Fill
        messageBox.AccessibleName = caption
        messageBox.Text = message
        messageBox.TabStop = True
        choices.AutoSize = True
        choices.Dock = System.Windows.Forms.DockStyle.Fill
        choices.FlowDirection = System.Windows.Forms.FlowDirection.RightToLeft
        choices.WrapContents = True
        choices.Padding = New System.Windows.Forms.Padding(0, 6, 0, 0)
        layout.Controls.Add(messageBox, 0, 0)
        layout.Controls.Add(choices, 0, 1)
        Controls.Add(layout)
        AddHandler Me.Load, AddressOf FitNoticeToText
        AddHandler Me.Shown, Sub(sender As System.Object, e As System.EventArgs) QueueNoticeFit()
        AddHandler Me.DpiChanged, Sub(sender As System.Object, e As System.Windows.Forms.DpiChangedEventArgs) QueueNoticeFit()
        AddHandler Me.Layout, AddressOf NoticeLayoutChanged
        AddHandler Me.LocationChanged, Sub(sender As System.Object, e As System.EventArgs) CheckNoticeScreen()
        Global.SharedLibrary.SharedLibrary.InkyDisplay.TrackWindow(Me)
    End Sub

    Private Sub NoticeLayoutChanged(sender As System.Object, e As System.Windows.Forms.LayoutEventArgs)
        CheckNoticeScreen()
    End Sub

    Private Sub CheckNoticeScreen()
        If Not IsHandleCreated OrElse Not Visible OrElse IsDisposed OrElse Disposing Then Return
        If System.Windows.Forms.Screen.FromControl(Me).WorkingArea <> lastWorkArea Then QueueNoticeFit()
    End Sub

    ' Defer until all button visibility and DPI changes have taken effect.
    Friend Sub QueueNoticeFit()
        If fitQueued OrElse Not Visible OrElse Not IsHandleCreated OrElse IsDisposed OrElse Disposing Then Return
        fitQueued = True
        Try
            BeginInvoke(New System.Action(AddressOf RefitNotice))
        Catch ex As System.InvalidOperationException
            fitQueued = False
            System.Diagnostics.Trace.WriteLine("Startup notice layout: " & ex.Message)
        End Try
    End Sub

    Private Sub RefitNotice()
        fitQueued = False
        If Not Visible OrElse IsDisposed OrElse Disposing Then Return
        FitNoticeToText(Me, System.EventArgs.Empty)
    End Sub

    ' Load runs after the caller adds all choices and WinForms applies font scaling.
    ' Let RichEdit wrap at the actual width, including long unbroken values.
    Private Sub FitNoticeToText(sender As System.Object, e As System.EventArgs)
        Try
            Dim area = System.Windows.Forms.Screen.FromControl(Me).WorkingArea
            If area.Width <= 0 OrElse area.Height <= 0 Then Return
            lastWorkArea = area
            Dim initial = Me.Bounds
            Me.PerformLayout()
            messageBox.Parent.PerformLayout()
            Dim lineHeight = messageBox.Font.Height
            Dim textWidth As System.Int32 = 0
            Dim flags = System.Windows.Forms.TextFormatFlags.NoPrefix Or System.Windows.Forms.TextFormatFlags.SingleLine
            Using graphics = messageBox.CreateGraphics()
                For Each line As System.String In messageBox.Lines
                    Dim measured = System.Windows.Forms.TextRenderer.MeasureText(
                        graphics, line, messageBox.Font, New System.Drawing.Size(System.Int32.MaxValue, System.Int32.MaxValue), flags)
                    textWidth = System.Math.Max(textWidth, measured.Width)
                Next
            End Using

            Dim frameWidth = Me.Width - messageBox.Width
            Dim desiredWidth = frameWidth + System.Math.Min(textWidth + lineHeight, 48 * lineHeight)
            Dim buttonWidth = Me.Width - choices.Width + choices.GetPreferredSize(System.Drawing.Size.Empty).Width
            Me.Width = System.Math.Min(area.Width, System.Math.Max(Me.Width, System.Math.Max(desiredWidth, buttonWidth)))

            ' Account for the real button row, borders and padding. If necessary, use
            ' the remaining screen width before falling back to native vertical scrolling.
            For pass As System.Int32 = 1 To 2
                messageBox.Parent.PerformLayout()
                Dim lastChar = System.Math.Max(0, messageBox.TextLength - 1)
                Dim lines = messageBox.GetLineFromCharIndex(lastChar) + 1
                Dim lastBottom = messageBox.GetPositionFromCharIndex(lastChar).Y + lineHeight
                Dim textHeight = System.Math.Max(lines * lineHeight, lastBottom) + lineHeight
                Dim desiredHeight = Me.Height - messageBox.Height + textHeight
                If desiredHeight <= area.Height OrElse Me.Width >= area.Width OrElse pass = 2 Then
                    Me.Height = System.Math.Min(area.Height, System.Math.Max(Me.Height, desiredHeight))
                    If desiredHeight > area.Height Then
                        Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogMarker(
                            "STARTUP_NOTICE_SCREEN_LIMIT", $"Required height {desiredHeight}, available {area.Height}.")
                    End If
                    Exit For
                End If
                Me.Width = area.Width
            Next

            Dim x = initial.Left + (initial.Width - Me.Width) \ 2
            Dim y = initial.Top + (initial.Height - Me.Height) \ 2
            Me.Location = New System.Drawing.Point(
                System.Math.Max(area.Left, System.Math.Min(x, area.Right - Me.Width)),
                System.Math.Max(area.Top, System.Math.Min(y, area.Bottom - Me.Height)))
        Catch ex As System.Exception
            ' Keep the existing resizable, scrollable notice available on measurement failure.
            Global.SharedLibrary.SharedLibrary.RiCrashLogger.LogException("STARTUP_NOTICE_FIT_FAILED", ex)
        End Try
    End Sub

    Public WriteOnly Property MessageText As System.String
        Set(value As System.String)
            If messageBox.Text = value Then Return
            messageBox.Text = value
            messageBox.Select(0, 0)
            If messageBox.IsHandleCreated Then messageBox.ScrollToCaret()
        End Set
    End Property

    Protected Overrides ReadOnly Property ShowWithoutActivation As System.Boolean
        Get
            Return passiveNotice
        End Get
    End Property

    Protected Overrides Sub Dispose(disposing As System.Boolean)
        Try
            MyBase.Dispose(disposing)
        Finally
            If disposing Then dialogFont.Dispose()
        End Try
    End Sub

    Public Function AddChoice(caption As System.String, action As System.Action) As System.Windows.Forms.Button
        Dim button As New System.Windows.Forms.Button With {.Text = caption, .AutoSize = True}
        AddHandler button.Click, Sub() action.Invoke()
        choices.Controls.Add(button)
        Return button
    End Function
End Class

' Install the status action before VSTO loads the ribbon. Keep the built-in disabled appearance
' on the actual commands, including controls promoted to the Quick Access Toolbar.
Friend NotInheritable Class OfficeStartupRibbon
    Implements System.IDisposable

    Private Const StatusLabel As System.String = "New Status"
    Private ReadOnly pulseTimer As New System.Windows.Forms.Timer With {.Interval = 400}
    Private lastNotice As System.String = System.String.Empty
    Private pulseStep As System.Int32
    Private iconRequest As System.Object
    Private menuImage As System.Drawing.Bitmap
    Private disposed As System.Boolean
    Private ReadOnly firstGroup As Microsoft.Office.Tools.Ribbon.RibbonGroup
    Private ReadOnly shortcuts As Microsoft.Office.Tools.Ribbon.RibbonGroup
    Private ReadOnly status As Microsoft.Office.Tools.Ribbon.RibbonButton
    Private ReadOnly refresh As System.Func(Of System.Threading.Tasks.Task)
    Private ReadOnly saved As New System.Collections.Generic.Dictionary(Of Microsoft.Office.Tools.Ribbon.RibbonControl, System.Boolean)()

    Public Sub New(factory As Microsoft.Office.Tools.Ribbon.RibbonFactory, group As Microsoft.Office.Tools.Ribbon.RibbonGroup,
                   quickGroup As Microsoft.Office.Tools.Ribbon.RibbonGroup, refreshControls As System.Func(Of System.Threading.Tasks.Task))
        firstGroup = group
        shortcuts = quickGroup
        refresh = refreshControls
        status = factory.CreateRibbonButton()
        status.Name = "RI_StartupStatus"
        status.Label = StatusLabel
        AddHandler pulseTimer.Tick, AddressOf PulseStatus
        status.ScreenTip = "Check Red Ink availability"
        AddHandler status.Click, AddressOf ShowStatus
        group.Items.Add(status)
        AddHandler ThisAddIn.StartupAvailabilityChanged, AddressOf UpdateState
        UpdateState()
    End Sub

    Public Async Sub ApplyMenuIcon(menu As Microsoft.Office.Tools.Ribbon.RibbonMenu, logoType As SLib.LogoType)
        If disposed OrElse Not ThisAddIn.StartupCommandsAvailable Then Return
        Dim request As New System.Object()
        iconRequest = request
        Dim image As System.Drawing.Bitmap = Nothing
        Try
            image = Await System.Threading.Tasks.Task.Run(Function() SLib.GetOwnedLogoBitmap(logoType))
            If disposed OrElse request IsNot iconRequest OrElse Not ThisAddIn.StartupCommandsAvailable Then Return
            menu.Image = image
            Dim previous = menuImage
            menuImage = image
            image = Nothing
            If previous IsNot Nothing Then previous.Dispose()
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("Red Ink ribbon image: " & ex.Message)
        Finally
            If image IsNot Nothing Then image.Dispose()
        End Try
    End Sub

    ' Change only the marker. Hiding the control would move adjacent ribbon buttons.
    Private Sub PulseStatus(sender As System.Object, args As System.EventArgs)
        If disposed Then Return
        pulseStep += 1
        If pulseStep >= 4 Then pulseTimer.Stop()
        Try
            status.Label = If(pulseStep Mod 2 = 1, "● " & StatusLabel, StatusLabel)
        Catch ex As System.Exception
            pulseTimer.Stop()
            System.Diagnostics.Debug.WriteLine("Red Ink ribbon status: " & ex.Message)
        End Try
    End Sub

    Private Sub UpdatePulse()
        Dim notice = ThisAddIn.UnreadStartupNotice
        If System.String.Equals(notice, lastNotice, System.StringComparison.Ordinal) Then Return
        lastNotice = notice
        pulseTimer.Stop()
        Try
            status.Label = StatusLabel
            pulseStep = 0
            If notice.Length > 0 Then pulseTimer.Start()
        Catch ex As System.Exception
            ' A cosmetic failure must never interrupt command restoration.
            System.Diagnostics.Debug.WriteLine("Red Ink ribbon status: " & ex.Message)
        End Try
    End Sub

    Private Sub ShowStatus(sender As System.Object, args As Microsoft.Office.Tools.Ribbon.RibbonControlEventArgs)
        Globals.ThisAddIn.ShowOfficeStartupStatus()
    End Sub

    Private Sub DisableControl(control As Microsoft.Office.Tools.Ribbon.RibbonControl)
        If control Is status OrElse TypeOf control Is Microsoft.Office.Tools.Ribbon.RibbonSeparator Then Return
        If Not saved.ContainsKey(control) Then saved.Add(control, control.Enabled)
        control.Enabled = False
        Dim menu = TryCast(control, Microsoft.Office.Tools.Ribbon.RibbonMenu)
        If menu Is Nothing Then Return
        For Each child In menu.Items
            DisableControl(child)
        Next
    End Sub

    Private Async Sub UpdateState()
        If disposed Then Return
        Try
            status.Visible = Not ThisAddIn.StartupCommandsAvailable OrElse ThisAddIn.StartupStatusTextAvailable
            UpdatePulse()
            If Not ThisAddIn.StartupCommandsAvailable Then
                For Each item In firstGroup.Items
                    DisableControl(item)
                Next
                If shortcuts IsNot Nothing Then
                    For Each item In shortcuts.Items
                        DisableControl(item)
                    Next
                End If
            ElseIf saved.Count > 0 Then
                For Each item In saved
                    item.Key.Enabled = item.Value
                Next
                saved.Clear()
                Await refresh()
            End If
        Catch ex As System.Exception
            System.Diagnostics.Debug.WriteLine("Red Ink ribbon availability: " & ex.Message)
        End Try
    End Sub

    Public Sub Dispose() Implements System.IDisposable.Dispose
        If disposed Then Return
        disposed = True
        pulseTimer.Stop()
        RemoveHandler pulseTimer.Tick, AddressOf PulseStatus
        pulseTimer.Dispose()
        If menuImage IsNot Nothing Then menuImage.Dispose()
        menuImage = Nothing
        RemoveHandler ThisAddIn.StartupAvailabilityChanged, AddressOf UpdateState
        RemoveHandler status.Click, AddressOf ShowStatus
    End Sub
End Class
