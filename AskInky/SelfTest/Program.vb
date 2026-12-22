' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.13 (W834, checker 17.12.): unit checks of the changed Windows paths. Exit code 0 = all passed.
Imports AskInky

Module Program
    Private failed As Integer
    Private passed As Integer

    Private Sub Check(name As String, ok As Boolean)
        If ok Then passed += 1 Else failed += 1
        System.Console.WriteLine(If(ok, "PASS ", "FAIL ") & name)
    End Sub

    ' Minimal one-shot HTTP server on a loopback port: answers every request with the given status and body.
    Private Function FakeServer(status As Integer, body As String, ByRef port As Integer) As System.Threading.Tasks.Task
        Dim listener As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        listener.Start()
        port = DirectCast(listener.LocalEndpoint, System.Net.IPEndPoint).Port
        Return System.Threading.Tasks.Task.Run(
            Async Function()
                Try
                    For i As Integer = 1 To 4
                        Dim acceptTask = listener.AcceptTcpClientAsync()
                        If Await System.Threading.Tasks.Task.WhenAny(acceptTask, System.Threading.Tasks.Task.Delay(8000)) IsNot acceptTask Then Exit For
                        Using client As System.Net.Sockets.TcpClient = acceptTask.Result
                            Dim stream = client.GetStream()
                            Dim buf(16383) As Byte
                            Await stream.ReadAsync(buf, 0, buf.Length)
                            Dim payload = System.Text.Encoding.UTF8.GetBytes(body)
                            Dim head = System.Text.Encoding.ASCII.GetBytes("HTTP/1.1 " & status & " X" & vbCrLf & "Content-Type: application/json" & vbCrLf &
                                "Content-Length: " & payload.Length & vbCrLf & "Connection: close" & vbCrLf & vbCrLf)
                            Await stream.WriteAsync(head, 0, head.Length)
                            Await stream.WriteAsync(payload, 0, payload.Length)
                        End Using
                    Next
                Finally
                    listener.Stop()
                End Try
            End Function)
    End Function

    Private Function ClosedPort() As Integer
        Dim l As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        l.Start()
        Dim p As Integer = DirectCast(l.LocalEndpoint, System.Net.IPEndPoint).Port
        l.Stop()
        Return p
    End Function

    <System.STAThread>
    Function Main() As Integer
        ' ---- BUG-11903: licence refusal names the reason (Microsoft licenseReason, mail/set-up reason)
        Check("licence: licenseReason SEATS_FULL", HelperModern.LicenseFailure("{""code"":""LICENSE_REQUIRED"",""licenseReason"":""SEATS_FULL""}").ResourceKey = "desktop.license.seatsFull")
        Check("licence: reason NOT_CONFIGURED", HelperModern.LicenseFailure("{""code"":""LICENSE_REQUIRED"",""reason"":""NOT_CONFIGURED""}").ResourceKey = "desktop.license.notConfigured")
        Check("licence: SERVER_UNREACHABLE", HelperModern.LicenseFailure("{""reason"":""SERVER_UNREACHABLE""}").ResourceKey = "desktop.license.serverUnreachable")
        Check("licence: ACTIVATION_UNCERTAIN has its own text (O004)", HelperModern.LicenseFailure("{""reason"":""ACTIVATION_UNCERTAIN""}").ResourceKey = "desktop.license.uncertain")
        ' ---- BUG-13348 (O006): the own time limit of the search is "not found", a real cancel stays a cancel
        Dim silent As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        silent.Start()
        Dim silentUrl As String = "http://127.0.0.1:" & DirectCast(silent.LocalEndpoint, System.Net.IPEndPoint).Port & "/x"
        HelperModern.LookUpSeconds = 0.5
        Dim looked = System.Threading.Tasks.Task.Run(Function() HelperModern.LookUpAsync(silentUrl, System.Threading.CancellationToken.None, System.Threading.CancellationToken.None)).GetAwaiter().GetResult()
        Check("discovery: time limit = not found (O006)", Not looked.HasValue)
        Dim stopped As Boolean = False
        Using person As New System.Threading.CancellationTokenSource(100)
            Try
                Dim ignored = System.Threading.Tasks.Task.Run(Function() HelperModern.LookUpAsync(silentUrl, person.Token, person.Token)).GetAwaiter().GetResult()
            Catch ex As System.OperationCanceledException
                stopped = True
            End Try
        End Using
        Check("discovery: cancel by the person stays a cancel (O006)", stopped)
        HelperModern.LookUpSeconds = 8 : silent.Stop()
        For Each lang In {"de", "en", "fr", "it"}
            Dim done As String = RedInkPage.SignInResult(lang, True)
            Check("browser page promises no finished sign-in (O003) " & lang, done.Contains("Microsoft") AndAlso Not done.Contains("Anmeldung abgeschlossen") AndAlso Not done.Contains("Sign-in complete"))
        Next
        Check("licence: unknown -> refused", HelperModern.LicenseFailure("{""reason"":""X""}").ResourceKey = "desktop.license.refused" AndAlso HelperModern.LicenseFailure("not json").ResourceKey = "desktop.license.refused")
        For Each key In {"desktop.license.seatsFull", "desktop.license.notConfigured", "desktop.license.serverUnreachable", "desktop.license.uncertain", "desktop.license.refused", "settings.notSignedIn", "settings.notSignedInShort", "settings.signInLockedReason", "settings.signInServerUnreachable"}
            For Each lang In {"de", "en", "fr", "it"}
                Dim text As String = Nothing : UiStrings.GetBundle(lang).TryGetValue(key, text)
                Check("text " & lang & " " & key, Not String.IsNullOrWhiteSpace(text) AndAlso text <> key)
            Next
        Next

        ' ---- BUG-11903: set-up redeem 402 with reason -> specific key (real HTTP round trip)
        Dim port As Integer
        Dim srv = FakeServer(402, "{""code"":""LICENSE_REQUIRED"",""reason"":""SEATS_FULL"",""licenseReason"":""SEATS_FULL""}", port)
        Dim key402 As String = ""
        Try
            HelperModern.RedeemSetupAsync("http://127.0.0.1:" & port, "tok", "PC", New ClientConfig(), System.Threading.CancellationToken.None).GetAwaiter().GetResult()
        Catch ex As HelperFailure
            key402 = ex.ResourceKey
        End Try
        Check("set-up redeem 402 SEATS_FULL -> seatsFull", key402 = "desktop.license.seatsFull")

        ' ---- BUG-11901: server that does not answer -> not reachable; answering server -> reachable
        Dim offerClosed = HelperModern.GetSignInOfferAsync("http://127.0.0.1:" & ClosedPort(), System.Threading.CancellationToken.None).GetAwaiter().GetResult()
        Check("sign-in offer: closed port -> Reachable False", Not offerClosed.Reachable)
        Dim p2 As Integer
        Dim srv2 = FakeServer(404, "{}", p2)
        Dim offerOpen = HelperModern.GetSignInOfferAsync("http://127.0.0.1:" & p2, System.Threading.CancellationToken.None).GetAwaiter().GetResult()
        Check("sign-in offer: answering server (404) -> Reachable True", offerOpen.Reachable)
        Dim prev = HelperModern.GetSetupPreviewAsync("http://127.0.0.1:" & ClosedPort(), "tok", System.Threading.CancellationToken.None).GetAwaiter().GetResult()
        Check("set-up preview: closed port -> unreachable", prev.Problem = "unreachable")

        ' ---- BUG-11900: an address-only value never locks the sign-in; a link with access data does
        Check("address only: https://inky.example.test", RegistryRegistration.IsAddressOnly("https://inky.example.test"))
        Check("address only: with lang", RegistryRegistration.IsAddressOnly("https://inky.example.test/?lang=de"))
        Check("not address only: api_key", Not RegistryRegistration.IsAddressOnly("https://inky.example.test/?api_key=x"))
        Check("not address only: uid", Not RegistryRegistration.IsAddressOnly("https://inky.example.test/?uid=x"))
        Check("not address only: register path", Not RegistryRegistration.IsAddressOnly("https://inky.example.test/register?auth=x"))
        Check("not address only: empty/garbage", Not RegistryRegistration.IsAddressOnly("") AndAlso Not RegistryRegistration.IsAddressOnly("kein link"))

        ' ---- BUG-11905: Mark-of-the-Web of the installer carries the personal set-up link
        Dim h As String = "", t As String = ""
        Check("download mark: https + /askinky/get/ + token", HelperModern.SetupFromHostUrl("[ZoneTransfer]" & vbCrLf & "ZoneId=3" & vbCrLf & "HostUrl=https://inky.example.test/askinky/get/AskInky-2.1.13-x64.msi?setup_token=abc%2Ddef" & vbCrLf, h, t) AndAlso h = "https://inky.example.test" AndAlso t = "abc-def")
        Check("download mark: http refused", Not HelperModern.SetupFromHostUrl("HostUrl=http://inky.example.test/askinky/get/x.msi?setup_token=abc", h, t))
        Check("download mark: other path refused", Not HelperModern.SetupFromHostUrl("HostUrl=https://inky.example.test/askinky/download/x.msi?setup_token=abc", h, t))
        Check("download mark: no token -> no set-up", Not HelperModern.SetupFromHostUrl("HostUrl=https://inky.example.test/askinky/get/x.msi", h, t))

        ' ---- 401 'Testen' on a remote server = not signed in (page shows 'Jetzt anmelden'), loopback = local denial
        Dim remote As New ClientConfig With {.HelperUrl = "https://inky.example.test"}
        Dim local As New ClientConfig With {.HelperUrl = "http://127.0.0.1:63863"}
        Check("401 remote -> authRequired", HelperClient.StatusFailure(System.Net.HttpStatusCode.Unauthorized, remote).ResourceKey = "desktop.authRequired")
        Check("401 loopback -> localServerDenied", HelperClient.StatusFailure(System.Net.HttpStatusCode.Unauthorized, local).ResourceKey = "desktop.localServerDenied")

        ' ---- BUG-11906: confirm window is a top-level window of its own, in the task bar, centred, not left TopMost,
        ' and in front after it is shown (foreground can be denied by Windows; then the TopMost pulse ran).
        Dim info As String = ""
        Using form As New ConfirmForm("de", False, "Ask Inky mit inky.example.test verbinden?")
            Check("confirm: top level, no owner", form.TopLevel AndAlso form.Owner Is Nothing)
            Check("confirm: in task bar, centred, no min/max", form.ShowInTaskbar AndAlso form.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen AndAlso Not form.MinimizeBox AndAlso Not form.MaximizeBox)
            Dim shown As Boolean = False, topAfter As Boolean = True, visible As Boolean = False, front As Boolean = False
            Dim timer As New System.Windows.Forms.Timer With {.Interval = 1500}
            AddHandler timer.Tick, Sub()
                                       timer.Stop()
                                       visible = form.Visible
                                       topAfter = form.TopMost
                                       front = (GetForegroundWindow() = form.Handle) OrElse form.ContainsFocus
                                       shown = True
                                       form.Close()
                                   End Sub
            AddHandler form.Shown, Sub() timer.Start()
            form.ShowDialog()
            Check("confirm: was shown modally", shown AndAlso visible)
            Check("confirm: TopMost pulse ends (not left always on top)", Not topAfter)
            info = If(front, "in front (foreground)", "foreground denied by Windows in this session")
            Check("confirm: closing without Yes counts as No", form.DialogResult <> System.Windows.Forms.DialogResult.Yes)
        End Using
        System.Console.WriteLine("INFO confirm window: " & info)

        srv.Wait(10000) : srv2.Wait(10000)
        System.Console.WriteLine($"{passed} passed, {failed} failed")
        Return If(failed = 0, 0, 1)
    End Function

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function GetForegroundWindow() As System.IntPtr
    End Function
End Module