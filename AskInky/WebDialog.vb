' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: WebDialog.vb
' Purpose: Ask Inky desktop functionality in the modular Windows client.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Part of Red Ink (AskInky). Shared deterministic WebView2 shell and strict message boundary.
Friend MustInherit Class WebDialog
    Inherits System.Windows.Forms.Form
    Protected ReadOnly View As New Microsoft.Web.WebView2.WinForms.WebView2 With {.Dock = System.Windows.Forms.DockStyle.Fill}
    Protected ReadOnly Lifetime As New System.Threading.CancellationTokenSource()
    Private ReadOnly pageName As String
    Private ReadOnly resourceStreams As New System.Collections.Generic.List(Of System.IO.Stream)()
    Private initialized As Boolean
    Private initializing As Boolean
    Private disposedResources As Boolean
    Private failurePanel As System.Windows.Forms.Panel
    Protected Property ViewReady As Boolean
    Private Const Origin As String = "https://redink-ui.invalid/"

    Protected Sub New(page As String, title As String, size As System.Drawing.Size)
        pageName = page
        Text = title
        ClientSize = size
        MinimumSize = New System.Drawing.Size(376, 420)
        AutoScaleMode = System.Windows.Forms.AutoScaleMode.Dpi
        StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen
        Font = New System.Drawing.Font("Segoe UI", 9.0F)
        BackColor = System.Drawing.Color.FromArgb(246, 246, 247)
        Icon = System.Drawing.Icon.ExtractAssociatedIcon(System.Windows.Forms.Application.ExecutablePath)
        Controls.Add(View)
    End Sub

    ' 2.1.16 (DARO UID 2237, BUG-13926): a short dialog (question, notice) sizes itself to its content. The page measures
    ' what it needs (CSS px + devicePixelRatio, which already contains the monitor scaling) and sends "fit"; the window
    ' then gets FitWidth CSS px wide (at most 90 % of the work area) and exactly as high as the content (at most 85 %).
    ' It stays invisible until the first fit (at most 1.5 s), so the person never sees a cut or scrolling window.
    Protected Overridable ReadOnly Property FitToContent As Boolean
        Get
            Return False
        End Get
    End Property

    Protected Overridable ReadOnly Property FitWidth As Integer
        Get
            Return 500
        End Get
    End Property

    Private fitted As Boolean
    Private fitFallback As System.Windows.Forms.Timer

    Protected Overrides Sub OnLoad(e As System.EventArgs)
        ' 2.1.18 W925 (DARO UID 2258, BUG-14480): sizes are logical (96 DPI); scale them to the monitor once, before
        ' the base OnLoad centres the window.
        WindowPlacement.ScaleForDpi(Me, AutoScaleFactor.Width)
        If FitToContent Then
            Opacity = 0
            fitFallback = New System.Windows.Forms.Timer With {.Interval = 1500}
            AddHandler fitFallback.Tick, Sub(s As Object, a As System.EventArgs)
                                             fitFallback.Stop()
                                             If Not IsDisposed Then Opacity = 1
                                         End Sub
            fitFallback.Start()
        End If
        MyBase.OnLoad(e)
    End Sub

    ' Pure size rule (SelfTest): client size in device px for the measured content.
    Friend Shared Function FitClientSize(cssWidth As Integer, cssHeight As Double, dpr As Double, workArea As System.Drawing.Rectangle,
                                         nonClient As System.Drawing.Size) As System.Drawing.Size
        Dim scale As Double = System.Math.Min(4.0, System.Math.Max(0.5, If(Double.IsNaN(dpr), 1.0, dpr)))
        Dim maxW As Integer = CInt(System.Math.Floor(workArea.Width * 0.9)) - nonClient.Width
        Dim maxH As Integer = CInt(System.Math.Floor(workArea.Height * 0.85)) - nonClient.Height
        Dim w As Integer = System.Math.Min(maxW, CInt(System.Math.Round(cssWidth * scale)))
        Dim h As Integer = System.Math.Min(maxH, CInt(System.Math.Ceiling(System.Math.Max(0.0, cssHeight) * scale)) + 2)
        Return New System.Drawing.Size(System.Math.Max(200, w), System.Math.Max(120, h))
    End Function

    Private Sub ApplyFit(message As System.Text.Json.JsonElement)
        Dim contentHeight As Double, dpr As Double = 1.0
        Dim value As System.Text.Json.JsonElement
        If Not message.TryGetProperty("height", value) OrElse value.ValueKind <> System.Text.Json.JsonValueKind.Number OrElse Not value.TryGetDouble(contentHeight) Then Return
        If message.TryGetProperty("dpr", value) AndAlso value.ValueKind = System.Text.Json.JsonValueKind.Number Then value.TryGetDouble(dpr)
        If contentHeight <= 0 OrElse contentHeight > 20000 Then Return
        Dim area As System.Drawing.Rectangle = System.Windows.Forms.Screen.FromControl(Me).WorkingArea
        Dim nonClient As New System.Drawing.Size(Width - ClientSize.Width, Height - ClientSize.Height)
        Dim target As System.Drawing.Size = FitClientSize(FitWidth, contentHeight, dpr, area, nonClient)
        ' The width is set once; the page then measures again for the new width and only the height follows.
        If fitted Then target = New System.Drawing.Size(ClientSize.Width, target.Height)
        Dim widthChanged As Boolean = System.Math.Abs(target.Width - ClientSize.Width) > 2
        ClientLog.Write("dialog.fit.css" & CInt(contentHeight).ToString(System.Globalization.CultureInfo.InvariantCulture) & ".px" &
                        target.Width.ToString(System.Globalization.CultureInfo.InvariantCulture) & "x" & target.Height.ToString(System.Globalization.CultureInfo.InvariantCulture))
        ' Small height changes after the first fit are ignored (no creeping by rounding).
        If widthChanged OrElse System.Math.Abs(target.Height - ClientSize.Height) > If(fitted, 6, 2) Then
            MinimumSize = New System.Drawing.Size(System.Math.Min(MinimumSize.Width, target.Width + nonClient.Width), System.Math.Min(MinimumSize.Height, target.Height + nonClient.Height))
            ClientSize = target
            Location = New System.Drawing.Point(area.Left + System.Math.Max(0, (area.Width - Width) \ 2), area.Top + System.Math.Max(0, (area.Height - Height) \ 2))
        End If
        fitted = True
        If widthChanged Then
            ' The text wraps differently at the new width: the page measures once more (only the height follows then);
            ' the window stays invisible until that second answer (or the 1.5 s fallback).
            SendView(New With {.[type] = "measure"})
        ElseIf Opacity < 1 Then
            If fitFallback IsNot Nothing Then fitFallback.Stop()
            Opacity = 1
        End If
    End Sub

    Protected MustOverride ReadOnly Property Language As String
    Protected MustOverride Sub PageReady()
    Protected MustOverride Function HandleMessageAsync(message As System.Text.Json.JsonElement) As System.Threading.Tasks.Task

    Protected Overrides Async Sub OnShown(e As System.EventArgs)
        MyBase.OnShown(e)
        Await InitializeViewAsync()
    End Sub

    Private Async Function InitializeViewAsync() As System.Threading.Tasks.Task
        If initialized OrElse initializing OrElse IsDisposed Then Return
        initializing = True
        Try
            If View.CoreWebView2 Is Nothing Then
                Dim profile As String = System.IO.Path.Combine(StoragePaths.Root, "WebView2")
                Dim environment As Microsoft.Web.WebView2.Core.CoreWebView2Environment = Await Microsoft.Web.WebView2.Core.CoreWebView2Environment.CreateAsync(Nothing, profile)
                If IsDisposed Then Return
                Await View.EnsureCoreWebView2Async(environment)
            End If
            If IsDisposed Then Return
            Dim core As Microsoft.Web.WebView2.Core.CoreWebView2 = View.CoreWebView2
            core.Settings.AreHostObjectsAllowed = False
            core.Settings.AreDefaultScriptDialogsEnabled = False
            core.Settings.AreDefaultContextMenusEnabled = False
            core.Settings.AreDevToolsEnabled = False
            core.Settings.AreBrowserAcceleratorKeysEnabled = False
            core.Settings.IsWebMessageEnabled = True
            core.Settings.IsScriptEnabled = True
            core.Settings.IsStatusBarEnabled = False
            core.Settings.IsBuiltInErrorPageEnabled = False
            core.Settings.IsGeneralAutofillEnabled = False
            core.Settings.IsPasswordAutosaveEnabled = False
            AddHandler core.NavigationStarting, AddressOf NavigationStarting
            AddHandler core.NavigationCompleted, Sub(sender As Object, args As Microsoft.Web.WebView2.Core.CoreWebView2NavigationCompletedEventArgs)
                                                     If Not args.IsSuccess Then
                                                         ClientLog.Write("webview.navigation.failed")
                                                         ShowFailure()
                                                     End If
                                                 End Sub
            AddHandler core.FrameNavigationStarting, Sub(sender As Object, args As Microsoft.Web.WebView2.Core.CoreWebView2NavigationStartingEventArgs) args.Cancel = True
            AddHandler core.NewWindowRequested, Sub(sender As Object, args As Microsoft.Web.WebView2.Core.CoreWebView2NewWindowRequestedEventArgs) args.Handled = True
            AddHandler core.DownloadStarting, Sub(sender As Object, args As Microsoft.Web.WebView2.Core.CoreWebView2DownloadStartingEventArgs) args.Cancel = True
            AddHandler core.PermissionRequested, Sub(sender As Object, args As Microsoft.Web.WebView2.Core.CoreWebView2PermissionRequestedEventArgs) args.State = Microsoft.Web.WebView2.Core.CoreWebView2PermissionState.Deny
            AddHandler core.WebResourceRequested, AddressOf ResourceRequested
            AddHandler core.WebMessageReceived, AddressOf MessageReceived
            AddHandler core.ProcessFailed, AddressOf BrowserFailed
            core.AddWebResourceRequestedFilter("*", Microsoft.Web.WebView2.Core.CoreWebView2WebResourceContext.All)
            initialized = True
            If failurePanel IsNot Nothing Then
                failurePanel.Dispose()
                failurePanel = Nothing
            End If
            View.Visible = True
            core.Navigate(Origin & pageName)
        Catch ex As System.Exception
            ClientLog.Write("webview.initialize.failed", ex)
            ShowFailure()
        Finally
            initializing = False
        End Try
    End Function

    Private Sub NavigationStarting(sender As Object, args As Microsoft.Web.WebView2.Core.CoreWebView2NavigationStartingEventArgs)
        ' No remote page, file URI, data URI, fragment navigation or reload with altered query.
        If Not String.Equals(args.Uri, Origin & pageName, System.StringComparison.Ordinal) Then
            args.Cancel = True
            ClientLog.Write("webview.navigation.blocked")
        End If
    End Sub

    Private Sub ResourceRequested(sender As Object, args As Microsoft.Web.WebView2.Core.CoreWebView2WebResourceRequestedEventArgs)
        Dim bytes As Byte() = System.Array.Empty(Of Byte)()
        Dim contentType As String = "text/plain; charset=utf-8"
        Dim code As Integer = 403
        Dim resource As System.Uri = Nothing
        Try
            If System.Uri.TryCreate(args.Request.Uri, System.UriKind.Absolute, resource) AndAlso resource.GetLeftPart(System.UriPartial.Authority) & "/" = Origin AndAlso resource.Query.Length = 0 AndAlso args.Request.Method = "GET" Then
                Dim name As String = resource.AbsolutePath.TrimStart("/"c)
                If WebAssets.IsPublicAsset(name) Then
                    bytes = WebAssets.ReadBytes(name)
                    contentType = WebAssets.ContentType(name)
                    code = 200
                End If
            End If
        Catch ex As System.Exception
            ClientLog.Write("webview.resource.failed", ex)
            code = 500
        End Try
        ' Creating a response can fail if the browser process is gone while a request is
        ' in flight. Keep only streams actually handed off; a native event must not throw.
        Dim stream As System.IO.MemoryStream = Nothing
        Try
            stream = New System.IO.MemoryStream(bytes, False)
            args.Response = View.CoreWebView2.Environment.CreateWebResourceResponse(stream, code, If(code = 200, "OK", "Blocked"), "Content-Type: " & contentType & vbCrLf & "Cache-Control: no-store" & vbCrLf & "X-Content-Type-Options: nosniff")
            resourceStreams.Add(stream) ' WebView2 may still be reading after this callback.
        Catch ex As System.Exception
            If stream IsNot Nothing Then stream.Dispose()
            ClientLog.Write("webview.resource.response-failed", ex)
        End Try
    End Sub

    Protected Property DroppedFilePath As String = ""

    Protected Function IsTrustedPage() As Boolean
        Try
            Return Not IsDisposed AndAlso Not View.IsDisposed AndAlso View.CoreWebView2 IsNot Nothing AndAlso String.Equals(View.CoreWebView2.Source, Origin & pageName, System.StringComparison.Ordinal)
        Catch ex As System.Exception
            ClientLog.Write("webview.origin.unavailable", ex)
            Return False
        End Try
    End Function

    Private Async Sub MessageReceived(sender As Object, args As Microsoft.Web.WebView2.Core.CoreWebView2WebMessageReceivedEventArgs)
        If Not IsTrustedPage() OrElse Not String.Equals(args.Source, Origin & pageName, System.StringComparison.Ordinal) Then Return
        Try
            Dim json As String = args.WebMessageAsJson
            If json.Length > 1048576 Then Throw New System.IO.InvalidDataException("UI message too large")
            Using document As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(json)
                Dim message As System.Text.Json.JsonElement = document.RootElement
                If message.ValueKind <> System.Text.Json.JsonValueKind.Object OrElse HelperClient.TextValue(message, "version") <> "1" Then Return
                If HelperClient.TextValue(message, "action") = "ready" Then
                    ViewReady = True
                    PageReady()
                ElseIf ViewReady AndAlso FitToContent AndAlso HelperClient.TextValue(message, "action") = "fit" Then
                    ApplyFit(message)
                ElseIf ViewReady AndAlso HelperClient.TextValue(message, "action") = "openLink" Then
                    OpenLink(HelperClient.TextValue(message, "url"))
                ElseIf ViewReady Then
                    ' P18 W367: a file dropped on the page arrives as a WebView2 file object (path only, no content in the message).
                    DroppedFilePath = ""
                    Try
                        If args.AdditionalObjects IsNot Nothing AndAlso args.AdditionalObjects.Count > 0 Then
                            Dim dropped As Microsoft.Web.WebView2.Core.CoreWebView2File = TryCast(args.AdditionalObjects(0), Microsoft.Web.WebView2.Core.CoreWebView2File)
                            If dropped IsNot Nothing Then DroppedFilePath = dropped.Path
                        End If
                    Catch ex As System.Exception
                        ClientLog.Write("webview.dropped-file.unavailable", ex)
                    End Try
                    Await HandleMessageAsync(message)
                End If
            End Using
        Catch ex As System.Exception
            ClientLog.Write("webview.message.failed", ex)
            SendView(New With {.[type] = "error", .message = HelperClient.Describe(ex, Language)})
        End Try
    End Sub

    Private Sub OpenLink(value As String)
        Dim target As System.Uri = Nothing
        If value.Length > 8192 OrElse Not System.Uri.TryCreate(value, System.UriKind.Absolute, target) Then Return
        If target.UserInfo.Length <> 0 OrElse (target.Scheme <> "https" AndAlso target.Scheme <> "http" AndAlso target.Scheme <> "mailto") Then Return
        System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(target.AbsoluteUri) With {.UseShellExecute = True})
    End Sub

    Protected Sub SendView(value As Object)
        If Not ViewReady OrElse Not IsTrustedPage() Then Return
        Try
            View.CoreWebView2.PostWebMessageAsJson(System.Text.Json.JsonSerializer.Serialize(value))
        Catch ex As System.Exception
            ClientLog.Write("webview.post.failed", ex)
            ViewReady = False
            ShowFailure()
        End Try
    End Sub

    Protected Async Function ReadCopyPayloadAsync(Optional selectionOnly As Boolean = False) As System.Threading.Tasks.Task(Of String)
        If Not ViewReady OrElse Not IsTrustedPage() Then Throw New System.InvalidOperationException("View not ready")
        Dim script As String = If(selectionOnly, "window.redInkAnswer.getSelectedCopyPayload()", "window.redInkAnswer.getCopyPayload()")
        Dim value As String = Await View.CoreWebView2.ExecuteScriptAsync(script)
        If Not IsTrustedPage() Then Throw New System.InvalidOperationException("View origin changed")
        Return value
    End Function

    Private Sub BrowserFailed(sender As Object, args As Microsoft.Web.WebView2.Core.CoreWebView2ProcessFailedEventArgs)
        ViewReady = False
        ClientLog.Write("webview.process.failed." & args.ProcessFailedKind.ToString())
        ShowFailure()
    End Sub

    Private Sub ShowFailure()
        If IsDisposed OrElse failurePanel IsNot Nothing Then Return
        View.Visible = False
        failurePanel = New System.Windows.Forms.Panel With {.Dock = System.Windows.Forms.DockStyle.Fill, .Padding = New System.Windows.Forms.Padding(20)}
        Dim text As New System.Windows.Forms.Label With {.Dock = System.Windows.Forms.DockStyle.Fill, .Text = UiStrings.GetText("desktop.webviewMissing", Language), .AutoSize = False}
        failurePanel.Controls.Add(text)
        Controls.Add(failurePanel)
        failurePanel.BringToFront()
    End Sub

    Protected Overrides Sub Dispose(disposing As Boolean)
        If disposing AndAlso Not disposedResources Then
            disposedResources = True
            If fitFallback IsNot Nothing Then fitFallback.Dispose()
            Lifetime.Cancel()
            ViewReady = False
            View.Dispose()
            For Each stream As System.IO.Stream In resourceStreams
                stream.Dispose()
            Next
            resourceStreams.Clear()
            Lifetime.Dispose()
        End If
        MyBase.Dispose(disposing)
    End Sub
End Class
