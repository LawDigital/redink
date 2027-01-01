' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: Program.vb
' Purpose: Main Windows entry point and application initialization.
' Version: V121026 (12 October 2026). Update on each dated delivery.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Third-party elements: Markdig (BSD-2-Clause), Microsoft.Web.WebView2 (Microsoft license),
' .NET runtime components (applicable Microsoft/.NET licenses), adapted Lucide/Feather SVG paths
' (ISC/MIT) and adapted Office Web styling; full notices: LICENSE.txt.
'
' Part of Red Ink (AskInky). Standalone WinForms message loop, not a VSTO add-in.
Friend Module Program
    Public Const Version As String = "V221126"
    ' 2.0.4: a second start (Start menu, installer) asks the running Ask Inky to open itself.
    Friend Const ShowSignalName As String = "Local\RedInk.AskInky.Show"
    Friend Const AutostartArgument As String = "--autostart"
    ' 2.1.28 (DARO UID 2546): started after an automatic update (by the installer or by UpdateWatch): no window opens.
    Friend Const AfterUpdateArgument As String = "--after-update"
    Friend ReadOnly PendingConnectPath As String = System.IO.Path.Combine(StoragePaths.Root, "pending-connect.txt")
    ' P18 W625: redink-askinky://setup?helper=..&setup_token=.. (personal set-up link, DPAPI-protected while pending).
    Friend ReadOnly PendingSetupPath As String = System.IO.Path.Combine(StoragePaths.Root, "pending-setup.txt")
    <System.STAThread>
    Public Sub Main(args As String())
        ' 2.1.26 W1040 (BUG-18405): the reader process of a running Ask Inky; no window, no settings, no instance lock.
        If args IsNot Nothing AndAlso args.Length = 1 AndAlso args(0) = SelectionReader.Argument Then
            ' 2.1.43 (W1091): places on the screen in real pixels, also on two screens with different scaling (UiaCom.ShowsMark)
            System.Windows.Forms.Application.SetHighDpiMode(System.Windows.Forms.HighDpiMode.PerMonitorV2)
            SelectionReaderChild.Run(AddressOf SelectionReaderChild.Answer)
            Return
        End If
        If args IsNot Nothing AndAlso args.Length = 3 AndAlso args(0) = UpdateWatch.Argument Then
            UpdateWatch.RunProcess(args(1), args(2))
            Return
        End If
        AddHandler System.AppDomain.CurrentDomain.UnhandledException, AddressOf LogUnhandledException
        ' P18 W367 (DARO UID 551): "Ask Inky mit diesem Server verbinden" on the Helper's download page opens
        ' redink-askinky://connect?helper=<address>. Only the address is passed, never a credential; the
        ' running instance asks the person before it uses it.
        Dim connect As String = ConnectTarget(args)
        Dim setup As String = SetupTarget(args)
        ' 2.1.13 (BUG-11905): a set-up link without (or with an unusable) token still names the server: it is
        ' handled like the connect link (one question, then the sign-in window), never silently ignored.
        If setup.Length > 0 Then connect = ""
        Dim created As Boolean
        Using instance As New System.Threading.Mutex(True, UpdateWatch.InstanceName, created)
            If setup.Length > 0 Then
                Try
                    System.IO.Directory.CreateDirectory(StoragePaths.Root)
                    System.IO.File.WriteAllText(PendingSetupPath, ConfigStore.Protect(setup), New System.Text.UTF8Encoding(False))
                Catch ex As System.Exception
                    ClientLog.Write("setup.pending.write.failed", ex)
                End Try
            End If
            If connect.Length > 0 Then
                Try
                    System.IO.Directory.CreateDirectory(StoragePaths.Root)
                    System.IO.File.WriteAllText(PendingConnectPath, connect, New System.Text.UTF8Encoding(False))
                Catch ex As System.Exception
                    ClientLog.Write("connect.pending.write.failed", ex)
                End Try
            End If
            Dim autostart As Boolean = args IsNot Nothing AndAlso System.Array.Exists(args, Function(a) String.Equals(a, AutostartArgument, System.StringComparison.OrdinalIgnoreCase))
            Dim afterUpdate As Boolean = args IsNot Nothing AndAlso System.Array.Exists(args, Function(a) String.Equals(a, AfterUpdateArgument, System.StringComparison.OrdinalIgnoreCase))
            Dim quiet As Boolean = autostart OrElse afterUpdate      ' not started by the person
            If Not created Then
                ' One Ask Inky per Windows session; the running one picks up the address, or opens itself.
                ' 2.1.16 (DARO UID 2237): this start came from the person (it owns the foreground right); pass it on,
                ' otherwise Windows keeps the running Ask Inky's window behind the current application.
                If Not quiet Then WindowFront.PassForegroundToRunningInstance()
                If connect.Length = 0 AndAlso setup.Length = 0 AndAlso Not quiet Then
                    Try
                        Using signal As New System.Threading.EventWaitHandle(False, System.Threading.EventResetMode.AutoReset, ShowSignalName)
                            signal.Set()
                        End Using
                    Catch ex As System.Exception
                        ClientLog.Write("instance.signal.send.failed", ex)
                    End Try
                End If
                Return
            End If
            System.Windows.Forms.Application.SetHighDpiMode(System.Windows.Forms.HighDpiMode.PerMonitorV2)
            System.Windows.Forms.Application.EnableVisualStyles()
            System.Windows.Forms.Application.SetCompatibleTextRenderingDefault(False)
            System.Windows.Forms.Application.Run(New AssistantContext(autostart, afterUpdate))
        End Using
        ' 2.1.42 (BUG-19412): the run of a question stopped a moment ago may still have to be cancelled. Nothing to do = at once. The
        ' instance mark is free already, so that Ask Inky can be started again in this time.
        RedInk.AskInky.RunStart.FinishAsync(System.TimeSpan.FromSeconds(5)).Wait()
    End Sub

    ' redink-askinky://connect?helper=https://server  ->  normalized https address, or "".
    Friend Function ConnectTarget(args As String()) As String
        If args Is Nothing OrElse args.Length = 0 Then Return ""
        Dim uri As System.Uri = Nothing
        Dim raw As String = If(args(0), "").Trim()
        If raw.Length > 2048 OrElse Not System.Uri.TryCreate(raw, System.UriKind.Absolute, uri) OrElse
           Not String.Equals(uri.Scheme, "redink-askinky", System.StringComparison.OrdinalIgnoreCase) OrElse
           Not (String.Equals(uri.Host, "connect", System.StringComparison.OrdinalIgnoreCase) OrElse
                String.Equals(uri.Host, "setup", System.StringComparison.OrdinalIgnoreCase)) Then Return ""
        For Each pair As String In uri.Query.TrimStart("?"c).Split("&"c)
            Dim kv As String() = pair.Split("="c, 2)
            If kv.Length = 2 AndAlso kv(0) = "helper" Then
                Try
                    Dim value As String = HelperClient.NormalizeHelperUrl(System.Uri.UnescapeDataString(kv(1)))
                    If value.StartsWith("https://", System.StringComparison.OrdinalIgnoreCase) Then Return value
                Catch
                    Return ""
                End Try
            End If
        Next
        Return ""
    End Function

    ' P18 W625: redink-askinky://setup?helper=https://server&setup_token=T  ->  "https://server" & vbLf & "T", or "".
    Friend Function SetupTarget(args As String()) As String
        If args Is Nothing OrElse args.Length = 0 Then Return ""
        Dim uri As System.Uri = Nothing
        Dim raw As String = If(args(0), "").Trim()
        If raw.Length > 2048 OrElse Not System.Uri.TryCreate(raw, System.UriKind.Absolute, uri) OrElse
           Not String.Equals(uri.Scheme, "redink-askinky", System.StringComparison.OrdinalIgnoreCase) OrElse
           Not String.Equals(uri.Host, "setup", System.StringComparison.OrdinalIgnoreCase) Then Return ""
        Dim helper As String = "", token As String = ""
        For Each pair As String In uri.Query.TrimStart("?"c).Split("&"c)
            Dim kv As String() = pair.Split("="c, 2)
            If kv.Length <> 2 Then Continue For
            Try
                If kv(0) = "helper" Then helper = HelperClient.NormalizeHelperUrl(System.Uri.UnescapeDataString(kv(1)))
                If kv(0) = "setup_token" Then token = System.Uri.UnescapeDataString(kv(1)).Trim()
            Catch
                Return ""
            End Try
        Next
        If Not helper.StartsWith("https://", System.StringComparison.OrdinalIgnoreCase) OrElse token.Length = 0 OrElse token.Length > 200 Then Return ""
        Return helper & vbLf & token
    End Function

    Private Sub LogUnhandledException(sender As Object, e As System.UnhandledExceptionEventArgs)
        ClientLog.Write("application.unhandled." & If(e.IsTerminating, "terminating", "reported"), TryCast(e.ExceptionObject, System.Exception))
    End Sub
End Module
