' Part of "Red Ink for Word / Excel / Outlook"
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: ThisAddIn.StartupAvailability.vb
' Purpose: Coordinate Office startup, on-demand status, setup and retry.
' Architecture: All hosts link this partial class. The Office thread owns state transitions,
'   ribbon updates and modeless forms. Only a completed, licensed configuration reaches host services.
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
    Private startupSetup As System.Windows.Forms.Button

    Friend Shared ReadOnly Property StartupCommandsAvailable As System.Boolean
        Get
            Return System.Threading.Volatile.Read(startupAvailable)
        End Get
    End Property

    Friend Shared ReadOnly Property StartupStatusTextAvailable As System.Boolean
        Get
            Return Not System.String.IsNullOrWhiteSpace(startupReason)
        End Get
    End Property

    Private Sub StartOfficeConfiguration(host As System.String, afterCheck As System.Action)
        If startupContinuation IsNot Nothing OrElse startupStopping OrElse IsHostModelessClosing Then Return
        startupHostName = host
        startupContinuation = afterCheck
        CheckOfficeConfiguration(False)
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
        RaiseEvent StartupAvailabilityChanged()
        If startupStatusForm Is Nothing OrElse startupStatusForm.IsDisposed Then Return
        startupStatusForm.MessageText = If(StartupStatusTextAvailable, startupReason, "Red Ink is ready.")
        startupRetry.Enabled = Not startupServicesEntered AndAlso Not startupCheckInFlight AndAlso Not StartupCommandsAvailable AndAlso startupContinuation IsNot Nothing
        startupSetup.Visible = startupRequiresSetup AndAlso Not StartupCommandsAvailable
        startupSetup.Enabled = startupRetry.Enabled
        startupReview.Visible = pendingUpdateReview IsNot Nothing
    End Sub

    Private Sub RecordOptionalStartupNotice(message As System.String)
        If startupStopping OrElse IsHostModelessClosing OrElse System.String.IsNullOrWhiteSpace(message) Then Return
        If startupReason.IndexOf(message, System.StringComparison.Ordinal) < 0 Then
            startupReason = If(StartupStatusTextAvailable, startupReason & System.Environment.NewLine & System.Environment.NewLine, System.String.Empty) & message
        End If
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
                                       If needsDecision Then pendingUpdateReview = Sub() approved.TrySetResult(True)
                                       RecordOptionalStartupNotice(message)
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
        Dim form As New OfficeStartupNoticeForm("Red Ink status", startupReason, passive:=False)
        form.CancelButton = form.AddChoice("Close", Sub() form.Close())
        startupReview = form.AddChoice("Review update…", Sub()
                                                            Dim review = pendingUpdateReview
                                                            pendingUpdateReview = Nothing
                                                            UpdateStartupStatus()
                                                            If review IsNot Nothing Then review.Invoke()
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
            .Dock = System.Windows.Forms.DockStyle.Fill, .ColumnCount = 2, .RowCount = 2}
        layout.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.AutoSize))
        layout.ColumnStyles.Add(New System.Windows.Forms.ColumnStyle(System.Windows.Forms.SizeType.Percent, 100.0F))
        layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.Percent, 100.0F))
        layout.RowStyles.Add(New System.Windows.Forms.RowStyle(System.Windows.Forms.SizeType.AutoSize))
        Dim logo As New System.Windows.Forms.PictureBox With {
            .Image = SLib.GetLogoBitmap(SLib.LogoType.Large, True), .Size = New System.Drawing.Size(40, 40),
            .SizeMode = System.Windows.Forms.PictureBoxSizeMode.Zoom, .TabStop = False,
            .Margin = New System.Windows.Forms.Padding(0, 0, 12, 0), .AccessibleName = "Red Ink logo"}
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
        layout.Controls.Add(logo, 0, 0)
        layout.Controls.Add(messageBox, 1, 0)
        layout.Controls.Add(choices, 0, 1)
        layout.SetColumnSpan(choices, 2)
        Controls.Add(layout)
    End Sub

    Public WriteOnly Property MessageText As System.String
        Set(value As System.String)
            If messageBox.Text <> value Then messageBox.Text = value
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
        status.Label = "Red Ink status"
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
        Try
            status.Visible = Not ThisAddIn.StartupCommandsAvailable OrElse ThisAddIn.StartupStatusTextAvailable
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
        disposed = True
        If menuImage IsNot Nothing Then menuImage.Dispose()
        menuImage = Nothing
        RemoveHandler ThisAddIn.StartupAvailabilityChanged, AddressOf UpdateState
        RemoveHandler status.Click, AddressOf ShowStatus
    End Sub
End Class
