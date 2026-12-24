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

    ' ---- W911 end-to-end receiver (tools\p18\w911\e2e_dictation.py starts it; never part of the normal self-test).
    ' Runs the REAL DictationReceiver/DictationTyper/DictationKeys with an in-memory config (the person's Ask Inky
    ' config is never read or written). Credentials come only from the environment and are never printed.
    ' Guard: every 20 ms the foreground window must be the given window (our own Notepad); otherwise the receiver is
    ' stopped at once and the exit code is 3. Prints state words only.
    Private Async Function ConnectToPeer(address As System.Net.IPAddress, port As Integer, ct As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.IO.Stream)
        Dim sock As New System.Net.Sockets.Socket(System.Net.Sockets.SocketType.Stream, System.Net.Sockets.ProtocolType.Tcp)
        Await sock.ConnectAsync(address, port, ct)
        Return New System.Net.Sockets.NetworkStream(sock, True)
    End Function

    Private Function RunDictationE2E() As Integer
        Dim url As String = System.Environment.GetEnvironmentVariable("ASKINKY_E2E_URL")
        Dim user As String = System.Environment.GetEnvironmentVariable("ASKINKY_E2E_USER")
        Dim token As String = System.Environment.GetEnvironmentVariable("ASKINKY_E2E_TOKEN")
        Dim apiKey As String = System.Environment.GetEnvironmentVariable("ASKINKY_E2E_APIKEY")
        Dim hwndText As String = System.Environment.GetEnvironmentVariable("ASKINKY_E2E_HWND")
        Dim seconds As Integer = 60
        Integer.TryParse(System.Environment.GetEnvironmentVariable("ASKINKY_E2E_SECONDS"), seconds)
        Dim target As Long
        If String.IsNullOrEmpty(url) OrElse String.IsNullOrEmpty(user) OrElse String.IsNullOrEmpty(token) OrElse Not Long.TryParse(hwndText, target) Then
            System.Console.WriteLine("e2e missing-environment")
            Return 2
        End If
        Dim config As New ClientConfig With {.HelperUrl = url, .CredentialOrigin = HelperClient.GetOrigin(url), .UserId = user,
            .DeviceTokenProtected = ConfigStore.Protect(token), .DictationReceiver = True,
            .DictationEnter = System.Environment.GetEnvironmentVariable("ASKINKY_E2E_ENTER") = "1"}
        If Not String.IsNullOrEmpty(apiKey) Then config.ApiKeyProtected = ConfigStore.Protect(apiKey)
        config.LicenseUser = user
        token = Nothing : apiKey = Nothing
        ' Optional: connect to this IP (the Helper's LAN address) while keeping the host name for TLS and the URL
        ' (Inky02 cannot reach its own public address; loopback with X-User-Id is refused by design).
        Dim transport As System.Net.Http.HttpClient = Nothing
        Dim peer As String = System.Environment.GetEnvironmentVariable("ASKINKY_E2E_PEER")
        If Not String.IsNullOrEmpty(peer) Then
            Dim handler As New System.Net.Http.SocketsHttpHandler With {.AllowAutoRedirect = False, .UseCookies = False}
            Dim address As System.Net.IPAddress = System.Net.IPAddress.Parse(peer)
            handler.ConnectCallback = Function(ctx As System.Net.Http.SocketsHttpConnectionContext, ct As System.Threading.CancellationToken) _
                                          New System.Threading.Tasks.ValueTask(Of System.IO.Stream)(ConnectToPeer(address, ctx.DnsEndPoint.Port, ct))
            transport = New System.Net.Http.HttpClient(handler) With {.Timeout = System.TimeSpan.FromSeconds(120)}
        End If
        Dim receiver As New DictationReceiver(Function() config, transport)
        AddHandler receiver.StateChanged, Sub(s As String)
                                              System.Console.WriteLine("e2e state " & s)
                                              System.Console.Out.Flush()
                                          End Sub
        If GetForegroundWindow().ToInt64() <> target Then
            System.Console.WriteLine("e2e foreground-not-target")
            Return 3
        End If
        receiver.Start()
        Dim watch = System.Diagnostics.Stopwatch.StartNew()
        Dim code As Integer = 0
        Dim stopFile As String = System.Environment.GetEnvironmentVariable("ASKINKY_E2E_STOPFILE")
        While watch.Elapsed.TotalSeconds < seconds
            If GetForegroundWindow().ToInt64() <> target Then
                receiver.Stop()
                System.Console.WriteLine("e2e guard-stopped foreground-changed")
                code = 3
                Exit While
            End If
            If Not String.IsNullOrEmpty(stopFile) AndAlso System.IO.File.Exists(stopFile) Then Exit While
            System.Threading.Thread.Sleep(20)
        End While
        receiver.Stop()
        System.Threading.Thread.Sleep(1500)                   ' unregister on the Helper
        System.Console.WriteLine("e2e end " & code.ToString(System.Globalization.CultureInfo.InvariantCulture))
        Return code
    End Function

    ' ---- 2.1.16 W914 (BUG-13970): one answer per connection, in order (e.g. /health 200, then /config 429).
    Private Function FakeServerSeq(answers As System.Collections.Generic.List(Of System.Tuple(Of Integer, String)), ByRef port As Integer) As System.Threading.Tasks.Task
        Dim listener As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        listener.Start()
        port = DirectCast(listener.LocalEndpoint, System.Net.IPEndPoint).Port
        Return System.Threading.Tasks.Task.Run(
            Async Function()
                Try
                    For Each answer In answers
                        Dim acceptTask = listener.AcceptTcpClientAsync()
                        If Await System.Threading.Tasks.Task.WhenAny(acceptTask, System.Threading.Tasks.Task.Delay(8000)) IsNot acceptTask Then Exit For
                        Using client As System.Net.Sockets.TcpClient = acceptTask.Result
                            Dim stream = client.GetStream()
                            Dim buf(16383) As Byte
                            Await stream.ReadAsync(buf, 0, buf.Length)
                            Dim payload = System.Text.Encoding.UTF8.GetBytes(answer.Item2)
                            Dim head = System.Text.Encoding.ASCII.GetBytes("HTTP/1.1 " & answer.Item1 & " X" & vbCrLf & "Content-Type: application/json" & vbCrLf &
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

    Private Function ProbeAgainst(configStatus As Integer, configBody As String, config As ClientConfig) As HelperProbe
        Dim port As Integer
        Dim answers As New System.Collections.Generic.List(Of System.Tuple(Of Integer, String)) From {
            System.Tuple.Create(200, "{""status"":""ok"",""version"":""V211226 P18V42""}"), System.Tuple.Create(configStatus, configBody)}
        Dim server = FakeServerSeq(answers, port)
        config.HelperUrl = "http://127.0.0.1:" & port
        Dim probe = HelperClient.ProbeAsync(config, System.Threading.CancellationToken.None).GetAwaiter().GetResult()
        server.Wait(10000)
        Return probe
    End Function

    Private Sub W914Checks()
        Dim remote As New ClientConfig With {.HelperUrl = "https://inky.example.test"}
        Dim device As New ClientConfig With {.HelperUrl = "https://inky.example.test", .UserId = "person@example.test", .DeviceTokenProtected = "x"}
        Dim local As New ClientConfig With {.HelperUrl = "http://127.0.0.1:63863"}
        Check("w914: 402 -> licenseRequired", HelperClient.ConfigRefusalKey(402, remote) = "desktop.licenseRequired")
        Check("w914: 401 remote without device -> authRequired", HelperClient.ConfigRefusalKey(401, remote) = "desktop.authRequired")
        Check("w914: 401 remote with device -> deviceRejected", HelperClient.ConfigRefusalKey(401, device) = "desktop.deviceRejected")
        Check("w914: 403 remote with device -> deviceRejected", HelperClient.ConfigRefusalKey(403, device) = "desktop.deviceRejected")
        Check("w914: 401 loopback -> localServerDenied", HelperClient.ConfigRefusalKey(401, local) = "desktop.localServerDenied")
        Check("w914: 429 (failed sign-in limiter) -> signInLimited", HelperClient.ConfigRefusalKey(429, device) = "desktop.signInLimited" AndAlso HelperClient.ConfigRefusalKey(429, remote) = "desktop.signInLimited")
        Check("w914: 500/503 -> configServerError", HelperClient.ConfigRefusalKey(500, device) = "desktop.configServerError" AndAlso HelperClient.ConfigRefusalKey(503, device) = "desktop.configServerError")
        Check("w914: models/chat 401 with device -> deviceRejected, without -> authRequired, loopback unchanged",
              HelperClient.StatusFailure(System.Net.HttpStatusCode.Unauthorized, device).ResourceKey = "desktop.deviceRejected" AndAlso
              HelperClient.StatusFailure(System.Net.HttpStatusCode.Unauthorized, remote).ResourceKey = "desktop.authRequired" AndAlso
              HelperClient.StatusFailure(System.Net.HttpStatusCode.Forbidden, local).ResourceKey = "desktop.localServerDenied" AndAlso
              HelperClient.StatusFailure(System.Net.HttpStatusCode.TooManyRequests, device).ResourceKey = "desktop.rateLimited")
        Check("w914: 404/302/400 -> configUnavailable", HelperClient.ConfigRefusalKey(404, device) = "desktop.configUnavailable" AndAlso HelperClient.ConfigRefusalKey(302, device) = "desktop.configUnavailable" AndAlso HelperClient.ConfigRefusalKey(400, device) = "desktop.configUnavailable")
        ' real HTTP round trips of 'Testen' (ProbeAsync): /health 200, then /config with the given answer
        Dim p429 = ProbeAgainst(429, "{""detail"":""Too many requests""}", New ClientConfig())
        Check("w914: probe P18V42 429 (no code) -> signInLimited, version kept, status 429", p429.LicenseKey = "desktop.signInLimited" AndAlso p429.Version = "V211226 P18V42" AndAlso p429.HttpStatus = 429 AndAlso Not p429.Authorized)
        Dim p429c = ProbeAgainst(429, "{""detail"":""Too many requests"",""code"":""AUTH_DEVICE_RATE_LIMITED""}", New ClientConfig())
        Check("w914: probe 429 with code -> signInLimited", p429c.LicenseKey = "desktop.signInLimited")
        Dim p503 = ProbeAgainst(503, "{""code"":""license_unavailable""}", New ClientConfig())
        Check("w914: probe 503 -> configServerError, status 503", p503.LicenseKey = "desktop.configServerError" AndAlso p503.HttpStatus = 503)
        Dim p404 = ProbeAgainst(404, "{}", New ClientConfig())
        Check("w914: probe 404 -> configUnavailable, status 404", p404.LicenseKey = "desktop.configUnavailable" AndAlso p404.HttpStatus = 404)
        Check("w914: stale device -> set-up link replaces it (401/403/429), keeps it otherwise",
              Not HelperClient.StoredDeviceAccepted(p429) AndAlso Not HelperClient.StoredDeviceAccepted(New HelperProbe With {.HttpStatus = 401}) AndAlso
              Not HelperClient.StoredDeviceAccepted(New HelperProbe With {.HttpStatus = 403}) AndAlso HelperClient.StoredDeviceAccepted(p503) AndAlso
              HelperClient.StoredDeviceAccepted(p404) AndAlso HelperClient.StoredDeviceAccepted(New HelperProbe With {.HttpStatus = 200, .Authorized = True}))
        Dim p200 = ProbeAgainst(200, "{""config"":{""license"":{""enabled"":true,""ok"":true}}}", New ClientConfig())
        Check("w914: probe 200 -> authorized, licence ok (unchanged)", p200.Authorized AndAlso p200.LicenseKey = "settings.licenseOk")
        For Each lang In {"de", "en", "fr", "it"}
            For Each key In {"desktop.deviceRejected", "desktop.signInLimited", "desktop.configServerError", "desktop.configUnavailable"}
                Dim text As String = Nothing : UiStrings.GetBundle(lang).TryGetValue(key, text)
                Dim needsStatus As Boolean = key = "desktop.configServerError" OrElse key = "desktop.configUnavailable"
                Check("w914: text " & lang & " " & key, Not String.IsNullOrWhiteSpace(text) AndAlso text <> key AndAlso (Not needsStatus OrElse text.Contains("{status}")) AndAlso Not text.Contains(ChrW(&HDF)) AndAlso Not text.Contains(ChrW(&HC3)))
            Next
        Next
        ' ---- 2.1.16 W914 check S4-1: 403 SOURCE_TEMPORARILY_BLOCKED = own neutral text, device kept
        Using blocked As New System.Net.Http.HttpResponseMessage(System.Net.HttpStatusCode.Forbidden)
            blocked.Headers.TryAddWithoutValidation("X-RedInk-Refusal", "SOURCE_TEMPORARILY_BLOCKED")
            Using plain As New System.Net.Http.HttpResponseMessage(System.Net.HttpStatusCode.Forbidden)
                Check("w914 S4-1: header detected only when present", HelperClient.IsSourceBlocked(blocked) AndAlso Not HelperClient.IsSourceBlocked(plain))
                Check("w914 S4-1: 403 blocked -> sourceBlocked (with and without device), plain 403 with device -> deviceRejected",
                      HelperClient.StatusFailure(blocked, device).ResourceKey = "desktop.sourceBlocked" AndAlso
                      HelperClient.StatusFailure(blocked, remote).ResourceKey = "desktop.sourceBlocked" AndAlso
                      HelperClient.StatusFailure(plain, device).ResourceKey = "desktop.deviceRejected" AndAlso
                      HelperClient.ConfigRefusalKey(403, device, True) = "desktop.sourceBlocked" AndAlso
                      HelperClient.ConfigRefusalKey(401, device, True) = "desktop.deviceRejected")
            End Using
        End Using
        Check("w914 S4-1: blocked source keeps the stored device, plain 403 replaces it",
              HelperClient.StoredDeviceAccepted(New HelperProbe With {.HttpStatus = 403, .SourceBlocked = True}) AndAlso
              Not HelperClient.StoredDeviceAccepted(New HelperProbe With {.HttpStatus = 403}))
        For Each lang In {"de", "en", "fr", "it"}
            Dim blockedText As String = Nothing : UiStrings.GetBundle(lang).TryGetValue("desktop.sourceBlocked", blockedText)
            Dim limitText As String = Nothing : UiStrings.GetBundle(lang).TryGetValue("desktop.signInLimited", limitText)
            Check("w914 S4-1: text " & lang & " sourceBlocked", Not String.IsNullOrWhiteSpace(blockedText) AndAlso blockedText <> "desktop.sourceBlocked" AndAlso Not blockedText.Contains(ChrW(&HDF)) AndAlso Not blockedText.Contains(ChrW(&HC3)))
            ' S4-2: after signing in again no waiting is needed; the 10 minutes only apply without a new sign-in
            Check("w914 S4-2: text " & lang & " signInLimited says no wait after new sign-in",
                  Not String.IsNullOrWhiteSpace(limitText) AndAlso limitText.Contains("10") AndAlso
                  Not limitText.Contains("und versuchen Sie es nach 10 Minuten") AndAlso Not limitText.Contains("and try again after 10 minutes") AndAlso
                  Not limitText.Contains("et réessayer dans 10 minutes") AndAlso Not limitText.Contains("e riprovi tra 10 minuti"))
        Next
    End Sub

    ' ---- 2.1.16 BUG-13924: fake keyboard for the receiver (applies backspaces and text to a string; can stop early).
    Private NotInheritable Class FakeKeyboard
        Public ReadOnly Output As New System.Text.StringBuilder()
        Public StopAfterUnits As Integer = -1
        Public StopReason As String = "modifier"
        Public Sends As Integer
        Public Function Send(p As DictationPlan, stopFn As System.Func(Of Boolean), focusFn As System.Func(Of String)) As DictationSendResult
            Sends += 1
            Dim r As New DictationSendResult()
            For i As Integer = 1 To p.Backspaces
                If Output.Length > 0 Then Output.Length -= 1
                r.BackspacesDone += 1
            Next
            Dim text As String = p.Text.Replace(vbLf, " ")
            If StopAfterUnits >= 0 AndAlso StopAfterUnits < text.Length Then
                Output.Append(text.Substring(0, StopAfterUnits))
                r.UnitsDone = StopAfterUnits
                r.Reason = StopReason
                StopAfterUnits = -1                          ' only this one send stops
                Return r
            End If
            Output.Append(text)
            r.UnitsDone = text.Length
            r.Complete = True
            Return r
        End Function
    End Class

    Private Function NewFakeReceiver(kb As FakeKeyboard, focus As String(), modifier As Boolean()) As DictationReceiver
        Dim cfg As New ClientConfig With {.HelperUrl = "http://127.0.0.1:9", .DictationReceiver = True}
        Dim r As New DictationReceiver(Function() cfg)
        r.SendKeys = AddressOf kb.Send
        r.FocusNow = Function() focus(0)
        r.PausedNow = Function() modifier(0)
        Return r
    End Function

    Private Sub W13924Checks()
        Dim none = System.Threading.CancellationToken.None
        ' 1. stopped batch remainder (SendInput refused part): typed on the next retry, nothing twice
        Dim kb1 As New FakeKeyboard With {.StopAfterUnits = 4, .StopReason = "sendinput"}
        Dim f1 = {"10:20:0"} : Dim m1 = {False}
        Dim r1 = NewFakeReceiver(kb1, f1, m1)
        r1.HandleSegmentsForTest("s1", "[{""seg"":1,""text"":""Guten Tag."",""final"":true}]")
        Dim waiting1 = r1.HasPending AndAlso kb1.Output.ToString() = "Gute"
        r1.RetryPending(none)
        Check("13924: rest of a stopped final segment is typed on retry", waiting1 AndAlso kb1.Output.ToString() = "Guten Tag." AndAlso Not r1.HasPending)
        ' 2. modifier held: the rest waits (nothing typed while held), then comes
        Dim kb2 As New FakeKeyboard With {.StopAfterUnits = 2, .StopReason = "modifier"}
        Dim f2 = {"10:20:0"} : Dim m2 = {True}
        Dim r2 = NewFakeReceiver(kb2, f2, m2)
        r2.HandleSegmentsForTest("s2", "[{""seg"":1,""text"":""Zeile eins"",""final"":true}]")
        Dim stillWaiting = r2.RetryPending(none) AndAlso kb2.Output.ToString() = "Ze"
        m2(0) = False
        ' the person pressed and released Ctrl: input count changes, same field -> still typed, nothing deleted
        f2(0) = "10:20:1"
        r2.RetryPending(none)
        Check("13924: modifier held -> rest waits, then is typed in the same field", stillWaiting AndAlso kb2.Output.ToString() = "Zeile eins" AndAlso Not r2.HasPending)
        ' 3. focus moved to another field while stopped: the rest is NOT typed there
        Dim kb3 As New FakeKeyboard With {.StopAfterUnits = 3, .StopReason = "modifier"}
        Dim f3 = {"10:20:0"} : Dim m3 = {False}
        Dim r3 = NewFakeReceiver(kb3, f3, m3)
        r3.HandleSegmentsForTest("s3", "[{""seg"":1,""text"":""geheim weiter"",""final"":true}]")
        f3(0) = "11:30:2"
        r3.RetryPending(none)
        Check("13924: focus changed -> rest dropped, never typed into the other field", kb3.Output.ToString() = "geh" AndAlso Not r3.HasPending)
        ' 4. final=true arrives after a partial interim update: the final text completes the segment exactly
        Dim kb4 As New FakeKeyboard With {.StopAfterUnits = 3, .StopReason = "modifier"}
        Dim f4 = {"10:20:0"} : Dim m4 = {False}
        Dim r4 = NewFakeReceiver(kb4, f4, m4)
        r4.HandleSegmentsForTest("s4", "[{""seg"":1,""text"":""Guten Tach"",""final"":false}]")
        r4.HandleSegmentsForTest("s4", "[{""seg"":1,""text"":""Guten Tag."",""final"":true}]")
        Check("13924: final after a partial interim -> exact final text, no pending", kb4.Output.ToString() = "Guten Tag." AndAlso Not r4.HasPending)
        ' 5. gap: segment 2 never seen, segment 3 comes; and a stopped rest of seg 1 is typed BEFORE seg 3 (order kept)
        Dim kb5 As New FakeKeyboard With {.StopAfterUnits = 5, .StopReason = "sendinput"}
        Dim f5 = {"10:20:0"} : Dim m5 = {False}
        Dim r5 = NewFakeReceiver(kb5, f5, m5)
        r5.HandleSegmentsForTest("s5", "[{""seg"":1,""text"":""Guten Tag."",""final"":true}]")
        r5.HandleSegmentsForTest("s5", "[{""seg"":3,""text"":""fertig"",""final"":true}]")
        Check("13924: segment gap + stopped rest -> rest first, then the newer segment", kb5.Output.ToString() = "Guten Tag. fertig" AndAlso Not r5.HasPending)
        ' 6. the Enter-off run 2 sequence (corrections, second segment with line break and ESC), no stop: exact text
        Dim kb6 As New FakeKeyboard()
        Dim f6 = {"10:20:0"} : Dim m6 = {False}
        Dim r6 = NewFakeReceiver(kb6, f6, m6)
        For Each u In {"[{""seg"":1,""text"":""Guten"",""final"":false}]", "[{""seg"":1,""text"":""Guten Tach"",""final"":false}]",
                       "[{""seg"":1,""text"":""Guten Tag."",""final"":true}]", "[{""seg"":2,""text"":""Zeile eins\nZeile zwei"",""final"":false}]",
                       "[{""seg"":2,""text"":""Zeile eins\nZeile zwei[2J fertig"",""final"":true}]"}
            r6.HandleSegmentsForTest("s6", u)
        Next
        Check("13924: run-2 sequence via the receiver path -> exact text", kb6.Output.ToString() = "Guten Tag. Zeile eins Zeile zwei[2J fertig")
        ' 7. S4-4: give up after the time limit (6 s) while the pause lasts (logged, nothing typed later)
        Dim kb7 As New FakeKeyboard With {.StopAfterUnits = 1, .StopReason = "modifier"}
        Dim f7 = {"10:20:0"} : Dim m7 = {True}
        Dim r7 = NewFakeReceiver(kb7, f7, m7)
        Dim clock7 = {1000L}
        r7.NowMs = Function() clock7(0)
        r7.HandleSegmentsForTest("s7", "[{""seg"":1,""text"":""abc"",""final"":true}]")
        clock7(0) += DictationReceiver.RetryWindowMs - 100
        Dim waits7 = r7.RetryPending(none) AndAlso r7.HasPending
        m7(0) = False
        clock7(0) += 200
        r7.RetryPending(none)
        Check("13924/S4-4: rest dropped after the time limit, not by attempts", waits7 AndAlso Not r7.HasPending AndAlso kb7.Output.ToString() = "a")
        ' 9. S3-1 + S4-5: Ask Inky's own window in front -> nothing typed; a newer segment meanwhile is queued behind the
        ' older rest (not dropped); when the pause ends both are typed in order.
        Dim kb9 As New FakeKeyboard With {.StopAfterUnits = 0, .StopReason = "ownwindow"}
        Dim f9 = {"10:20:0"} : Dim m9 = {True}
        Dim r9 = NewFakeReceiver(kb9, f9, m9)
        r9.HandleSegmentsForTest("s9", "[{""seg"":1,""text"":""Erster Satz."",""final"":true}]")
        r9.HandleSegmentsForTest("s9", "[{""seg"":2,""text"":""Zweiter"",""final"":false}]")
        r9.HandleSegmentsForTest("s9", "[{""seg"":2,""text"":""Zweiter Satz."",""final"":true}]")
        Dim nothingTyped = kb9.Output.Length = 0 AndAlso r9.QueuedCount = 2 AndAlso r9.RetryPending(none) AndAlso kb9.Output.Length = 0
        m9(0) = False
        r9.RetryPending(none)
        Check("S3-1/S4-5: own window in front -> nothing typed, newer segment queued, both typed in order after the pause",
              nothingTyped AndAlso kb9.Output.ToString() = "Erster Satz. Zweiter Satz." AndAlso Not r9.HasPending)
        ' 10. S3-1 real keyboard path: our window about to come to the front (PauseTyping) -> Send types nothing
        WindowFront.PauseTyping(Integer.MaxValue)           ' hold never runs out inside the test: Send can never reach SendInput (no real key)
        Dim plan10 = New DictationTyper().Plan("s10", 1, "x", True, "1:2:0", True)
        Dim reason10 = DictationKeys.PauseReason()
        Dim res10 = DictationKeys.Send(plan10, Nothing, Nothing)
        WindowFront.PauseTyping(0)
        Check("S3-1: pause before our window comes to the front -> Send stops (ownwindow), no key sent",
              (reason10 = "ownwindow" OrElse reason10 = "modifier") AndAlso Not res10.Complete AndAlso res10.UnitsDone = 0 AndAlso
              res10.BackspacesDone = 0 AndAlso Not WindowFront.TypingHeld())
        ' 12. 2.1.17 S4-2: the foreground right goes only to the same program file, not to any process of that name
        Using me12 As System.Diagnostics.Process = System.Diagnostics.Process.GetCurrentProcess()
            Check("2.1.17 S4-2: foreground grant only for the same program file",
                  WindowFront.SameProgram(me12, System.Environment.ProcessPath) AndAlso
                  Not WindowFront.SameProgram(me12, System.IO.Path.Combine(System.Environment.SystemDirectory, "notepad.exe")) AndAlso
                  Not WindowFront.SameProgram(me12, ""))
        End Using
        ' 11. S4-1: blocked source address -> "offline", not "sign in again"
        Check("S4-1: dictation 403 with SOURCE_TEMPORARILY_BLOCKED -> offline; plain 403 -> signIn",
              DictationReceiver.ProblemState(403, True) = "offline" AndAlso DictationReceiver.ProblemState(403, False) = "signIn" AndAlso
              DictationReceiver.ProblemState(404, False) = "helperOff")
        Check("13924: field = window + control, not the input count", DictationReceiver.FieldOf("10:20:5") = "10:20" AndAlso DictationReceiver.FieldOf("10:20:5") = DictationReceiver.FieldOf("10:20:9"))
    End Sub

    ' 8. re-registration keeps the cursor (fake Helper over HTTP): after a 410 the next poll sends the old cursor.
    Private Sub W13924CursorCheck()
        Dim listener As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        listener.Start()
        Dim port As Integer = DirectCast(listener.LocalEndpoint, System.Net.IPEndPoint).Port
        Dim bodies As New System.Collections.Generic.List(Of String)()
        Dim rid As String = "r" & New String("a"c, 24)
        Dim answers As String() = {
            "200|{""receiver"":""" & rid & """}",
            "200|{""state"":""active"",""session"":""s0123456789abcdef"",""segments"":[],""cursor"":""s0123456789abcdef:3""}",
            "410|{""error"":""receiver_gone""}",
            "200|{""receiver"":""" & rid & """}",
            "200|{""state"":""stopped"",""cursor"":""""}"}
        Dim server = System.Threading.Tasks.Task.Run(
            Async Function()
                Try
                    For Each a In answers
                        Dim acceptTask = listener.AcceptTcpClientAsync()
                        If Await System.Threading.Tasks.Task.WhenAny(acceptTask, System.Threading.Tasks.Task.Delay(8000)) IsNot acceptTask Then Exit For
                        Using client As System.Net.Sockets.TcpClient = acceptTask.Result
                            Dim stream = client.GetStream()
                            Dim buf(16383) As Byte
                            Dim n As Integer = Await stream.ReadAsync(buf, 0, buf.Length)
                            Dim req As String = System.Text.Encoding.UTF8.GetString(buf, 0, n)
                            Dim cut As Integer = req.IndexOf(vbCrLf & vbCrLf, System.StringComparison.Ordinal)
                            Dim body As String = If(cut >= 0, req.Substring(cut + 4), "")
                            Dim headers As String = If(cut >= 0, req.Substring(0, cut), req)
                            Dim lenMatch = System.Text.RegularExpressions.Regex.Match(headers, "Content-Length:\s*(\d+)", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
                            If lenMatch.Success Then
                                Dim want As Integer = Integer.Parse(lenMatch.Groups(1).Value)
                                While System.Text.Encoding.UTF8.GetByteCount(body) < want
                                    Dim m As Integer = Await stream.ReadAsync(buf, 0, buf.Length)
                                    If m <= 0 Then Exit While
                                    body &= System.Text.Encoding.UTF8.GetString(buf, 0, m)
                                End While
                            End If
                            SyncLock bodies
                                bodies.Add(body)
                            End SyncLock
                            Dim parts = a.Split("|"c, 2)
                            Dim payload = System.Text.Encoding.UTF8.GetBytes(parts(1))
                            Dim head = System.Text.Encoding.ASCII.GetBytes("HTTP/1.1 " & parts(0) & " X" & vbCrLf & "Content-Type: application/json" & vbCrLf &
                                "Content-Length: " & payload.Length & vbCrLf & "Connection: close" & vbCrLf & vbCrLf)
                            Await stream.WriteAsync(head, 0, head.Length)
                            Await stream.WriteAsync(payload, 0, payload.Length)
                        End Using
                    Next
                Finally
                    listener.Stop()
                End Try
            End Function)
        Dim cfg As New ClientConfig With {.HelperUrl = "http://127.0.0.1:" & port, .DictationReceiver = True}
        Dim receiver As New DictationReceiver(Function() cfg)
        receiver.Start()
        server.Wait(15000)
        System.Threading.Thread.Sleep(300)
        receiver.Stop()
        Dim polls As New System.Collections.Generic.List(Of String)()
        SyncLock bodies
            For Each b In bodies
                If b.Contains("""op"":""poll""") Then polls.Add(b)
            Next
        End SyncLock
        Check("13924: after a 410 the receiver registers again and polls with the OLD cursor",
              polls.Count >= 3 AndAlso polls(0).Contains("""cursor"":""""") AndAlso polls(2).Contains("""cursor"":""s0123456789abcdef:3"""))
    End Sub

    ' ---- 2.1.18 W925 (DARO UID 2258, BUG-14480..14486): DPI sizing, server search reason, Enter switch, line breaks.
    ' No window is shown and no key is sent here (pure rules, page sources, texts, loopback HTTP only).
    Private Sub W925Checks()
        ' BUG-14480: windows scale their logical (96 DPI) sizes by the monitor DPI, capped to 90 % of the work area
        Check("w925 dpi: factor 96 = 1, 240 = 2.5, 0/72 never smaller than 1",
              WindowPlacement.DpiFactor(96) = 1.0 AndAlso WindowPlacement.DpiFactor(240) = 2.5 AndAlso
              WindowPlacement.DpiFactor(0) = 1.0 AndAlso WindowPlacement.DpiFactor(72) = 1.0)
        Dim nc As New System.Drawing.Size(16, 39)
        Dim big As New System.Drawing.Rectangle(0, 0, 3840, 2100)
        Dim s250 = WindowPlacement.ScaledClientSize(New System.Drawing.Size(480, 620), 2.5, big, nc)
        Check("w925 dpi: settings 480 x 620 at 250 % = 1200 x 1550", s250.Width = 1200 AndAlso s250.Height = 1550)
        Dim s100 = WindowPlacement.ScaledClientSize(New System.Drawing.Size(480, 620), 1.0, New System.Drawing.Rectangle(0, 0, 1920, 1040), nc)
        Check("w925 dpi: 100 % unchanged", s100.Width = 480 AndAlso s100.Height = 620)
        Dim s175 = WindowPlacement.ScaledClientSize(New System.Drawing.Size(600, 710), 1.75, New System.Drawing.Rectangle(0, 0, 1920, 1040), nc)
        Check("w925 dpi: 175 % on a 1080p screen capped at 90 % of the work area", s175.Width = 1050 AndAlso s175.Height = CInt(System.Math.Floor(1040 * 0.9)) - 39)
        Dim sq = WindowPlacement.ScaledClientSize(New System.Drawing.Size(120, 120), 2.0, big, nc)
        Check("w925 dpi: small square stays square (OCR progress)", sq.Width = 240 AndAlso sq.Height = 240)
        Dim settingsJs As String = System.Text.Encoding.UTF8.GetString(WebAssets.ReadBytes("settings.js"))
        Check("w925 dpi: welcome page reports its height with devicePixelRatio", settingsJs.Contains("function measureFit()") AndAlso settingsJs.Contains("ui.post('fit', { height, dpr: window.devicePixelRatio || 1 })") AndAlso settingsJs.Contains("if (!welcome) return;"))
        Dim assistantJs As String = System.Text.Encoding.UTF8.GetString(WebAssets.ReadBytes("assistant.js"))
        Check("w925 dpi: question window asks for device pixels", assistantJs.Contains("* (window.devicePixelRatio || 1))"))
        ' BUG-14481: the server search says why nothing was found; the kind stays helperNotFound (server field opens)
        Dim unlisted As New HelperDiscovery With {.Domain = "beispiel.test", .UnlistedHost = "inky.beispiel.test", .AnyReached = True}
        unlisted.Checked.AddRange({"beispiel.test", "redink.beispiel.test", "inky.beispiel.test"})
        Dim fu = unlisted.Failure()
        Dim textU As String = HelperClient.Describe(fu, "de")
        Check("w925 search: Red Ink server without the domain -> named, kind unchanged",
              fu.ResourceKey = "desktop.helperNotFound" AndAlso fu.TextKey = "desktop.helperNotListed" AndAlso
              textU.Contains("inky.beispiel.test") AndAlso textU.Contains("beispiel.test") AndAlso Not textU.Contains("{"))
        Dim far As New HelperDiscovery With {.Domain = "beispiel.test", .AnyReached = False}
        far.Checked.AddRange({"beispiel.test", "redink.beispiel.test", "inky.beispiel.test"})
        Dim textF As String = HelperClient.Describe(far.Failure(), "en")
        Check("w925 search: nothing reachable -> network hint with the checked names",
              far.Failure().TextKey = "desktop.helperNotReachable" AndAlso textF.Contains("redink.beispiel.test, inky.beispiel.test") AndAlso textF.Contains("VPN"))
        Dim none As New HelperDiscovery With {.Domain = "beispiel.test", .AnyReached = True}
        none.Checked.Add("beispiel.test")
        Check("w925 search: reachable but no Red Ink server -> not set up", none.Failure().TextKey = "desktop.helperNotFoundFor")
        Check("w925 search: invalid address -> plain not found", New HelperDiscovery().Failure().TextKey = "desktop.helperNotFound")
        Dim pd As Integer
        Dim srvD = FakeServer(200, "{""product"":""redink-helper"",""domains"":[]}", pd)
        Dim probe = System.Threading.Tasks.Task.Run(Function() HelperModern.LookUpDetailedAsync("http://127.0.0.1:" & pd & "/.well-known/redink-helper", System.Threading.CancellationToken.None, System.Threading.CancellationToken.None)).GetAwaiter().GetResult()
        Check("w925 search: answering host -> reached + document", probe.Reached AndAlso probe.Doc.HasValue AndAlso HelperClient.TextValue(probe.Doc.Value, "product") = "redink-helper")
        srvD.Wait(10000)
        Dim closedUrl As String = "http://127.0.0.1:" & ClosedPort() & "/x"
        Dim probeClosed = System.Threading.Tasks.Task.Run(Function() HelperModern.LookUpDetailedAsync(closedUrl, System.Threading.CancellationToken.None, System.Threading.CancellationToken.None)).GetAwaiter().GetResult()
        Check("w925 search: closed port -> not reached", Not probeClosed.Reached AndAlso Not probeClosed.Doc.HasValue)
        Dim p404 As Integer
        Dim srv404 = FakeServer(404, "{}", p404)
        Dim url404 As String = "http://127.0.0.1:" & p404 & "/x"
        Dim probe404 = System.Threading.Tasks.Task.Run(Function() HelperModern.LookUpDetailedAsync(url404, System.Threading.CancellationToken.None, System.Threading.CancellationToken.None)).GetAwaiter().GetResult()
        Check("w925 search: 404 -> reached, no document", probe404.Reached AndAlso Not probe404.Doc.HasValue)
        srv404.Wait(10000)
        ' BUG-14482: plain texts for the Enter switch in four languages; placeholders in every search text
        For Each lang In {"de", "en", "fr", "it"}
            For Each key In {"desktop.dictation.enter", "desktop.dictation.enterTip", "desktop.dictation.enterOn", "desktop.dictation.enterOff",
                             "desktop.dictation.enterClick", "desktop.dictation.enterNowOn", "desktop.dictation.enterNowOff",
                             "desktop.helperNotListed", "desktop.helperNotReachable", "desktop.helperNotFoundFor"}
                Dim value As String = Nothing : UiStrings.GetBundle(lang).TryGetValue(key, value)
                Check("w925 text " & lang & " " & key, Not String.IsNullOrWhiteSpace(value) AndAlso value <> key)
            Next
            Dim b = UiStrings.GetBundle(lang)
            Check("w925 text " & lang & " placeholders", b("desktop.helperNotListed").Contains("{host}") AndAlso b("desktop.helperNotListed").Contains("{domain}") AndAlso
                  b("desktop.helperNotReachable").Contains("{hosts}") AndAlso b("desktop.helperNotFoundFor").Contains("{hosts}"))
            Check("w925 text " & lang & " Enter state differs", b("desktop.dictation.enterOn") <> b("desktop.dictation.enterOff"))
            ' W925 check S4-6: the search reasons keep the second way of W918 (download page in the online chat)
            Dim pageWords As New System.Collections.Generic.Dictionary(Of String, String) From {
                {"de", "Download-Seite"}, {"en", "download page"}, {"fr", "page de téléchargement"}, {"it", "pagina di download"}}
            Dim pageWord As String = pageWords(lang)
            Dim reasonKeys As String() = New String() {"desktop.helperNotListed", "desktop.helperNotReachable", "desktop.helperNotFoundFor"}
            Check("w925 text " & lang & " download page kept", b("desktop.helperNotFound").Contains(pageWord) AndAlso
                  reasonKeys.All(Function(k) b(k).Contains("Ask Inky") AndAlso b(k).Contains(pageWord)))
        Next
        ' W925 check S4-7: the indicator never takes the keyboard: the Enter switch is a plain Label (a LinkLabel calls
        ' Focus() on a click) and the window answers WM_MOUSEACTIVATE with MA_NOACTIVATE.
        Dim flags As System.Reflection.BindingFlags = System.Reflection.BindingFlags.NonPublic Or System.Reflection.BindingFlags.Instance
        Dim enterField As System.Reflection.FieldInfo = GetType(DictationIndicator).GetField("enterLabel", flags)
        Dim wndProc As System.Reflection.MethodInfo = GetType(DictationIndicator).GetMethod("WndProc", flags)
        Check("w925 indicator switch keeps the target focused", enterField IsNot Nothing AndAlso
              enterField.FieldType Is GetType(System.Windows.Forms.Label) AndAlso
              wndProc IsNot Nothing AndAlso wndProc.DeclaringType Is GetType(DictationIndicator))
        ' BUG-14486: after a dictated line break the next segment starts on the new line without a space
        Dim t As New DictationTyper()
        Dim a1 = t.Plan("s", 1, "Sehr geehrte Damen und Herren" & vbLf, True, "w", True) : t.Commit(a1)
        Dim a2 = t.Plan("s", 2, "Liebe Anna", True, "w", True) : t.Commit(a2)
        Check("w925 enter on: no space at the start of the new line", a1.Text = "Sehr geehrte Damen und Herren" & vbLf AndAlso a2.Text = "Liebe Anna")
        Dim u As New DictationTyper()
        Dim b1 = u.Plan("s", 1, "Herren", True, "w", True) : u.Commit(b1)
        Dim b2 = u.Plan("s", 2, vbLf, True, "w", True) : u.Commit(b2)
        Dim b3 = u.Plan("s", 3, "Liebe", True, "w", True) : u.Commit(b3)
        Check("w925 enter on: command as its own segment -> Enter, then text without space", b2.Text = vbLf AndAlso b3.Text = "Liebe")
        Dim v As New DictationTyper()
        Dim c1 = v.Plan("s", 1, "Herren" & vbLf, True, "w", False) : v.Commit(c1)
        Dim c2 = v.Plan("s", 2, "Liebe", True, "w", False) : v.Commit(c2)
        Check("w925 enter off: one space, not two", c1.Text = "Herren " AndAlso c2.Text = "Liebe")
        Dim x As New DictationTyper()
        Dim d1 = x.Plan("s", 1, "Hallo", True, "w", False) : x.Commit(d1)
        Dim d2 = x.Plan("s", 2, "Welt", True, "w", False) : x.Commit(d2)
        Check("w925: normal segments keep their separating space", d2.Text = " Welt")
        Dim y As New DictationTyper()
        Dim e1 = y.Plan("s", 1, "Herren", True, "w", False) : y.Commit(e1)
        Dim e2 = y.Plan("s", 2, vbLf, True, "w", False) : y.Commit(e2)
        Dim e3 = y.Plan("s", 3, "Liebe", True, "w", False) : y.Commit(e3)
        Check("w925 enter off: command segment alone -> one space between the words", e2.Text = "" AndAlso e3.Text = " Liebe")
    End Sub

    ' ---- 2.1.16 DARO UID 2237 (BUG-13926/13927): dialog sized to content, shared foreground rule
    Private Sub Uid2237Checks()
        Dim wa As New System.Drawing.Rectangle(0, 0, 1920, 1040)
        Dim nc As New System.Drawing.Size(16, 39)
        Dim s100 = WebDialog.FitClientSize(480, 300, 1.0, wa, nc)
        Dim s150 = WebDialog.FitClientSize(480, 300, 1.5, New System.Drawing.Rectangle(0, 0, 2880, 1560), nc)
        Check("2237: fit 100 % = 480 x content+2", s100.Width = 480 AndAlso s100.Height = 302)
        Check("2237: fit 150 % scales CSS px to device px", s150.Width = 720 AndAlso s150.Height = 452)
        Dim tall = WebDialog.FitClientSize(480, 5000, 1.0, wa, nc)
        Check("2237: very long text capped at 85 % of the work area", tall.Height = CInt(System.Math.Floor(1040 * 0.85)) - 39)
        Dim narrow = WebDialog.FitClientSize(480, 300, 1.0, New System.Drawing.Rectangle(0, 0, 400, 700), nc)
        Check("2237: narrow screen capped at 90 % width", narrow.Width = 360 - 16)
        Check("2237: odd dpr values bounded", WebDialog.FitClientSize(480, 100, 0.0, wa, nc).Width = 240 AndAlso WebDialog.FitClientSize(480, 100, Double.NaN, wa, nc).Width = 480)
        Dim js As String = System.Text.Encoding.UTF8.GetString(WebAssets.ReadBytes("confirm.js"))
        Dim css As String = System.Text.Encoding.UTF8.GetString(WebAssets.ReadBytes("desktop.css"))
        Check("2237: confirm page reports its height and wraps host names only after a dot", js.Contains("ui.post('fit'") AndAlso js.Contains("confirm-host-part") AndAlso js.Contains("devicePixelRatio"))
        Check("2237: css keeps host parts whole and never cuts the brand row", css.Contains(".confirm-host-part { white-space: nowrap; }") AndAlso css.Contains(".confirm-main .welcome-intro { margin: auto 0; }"))
        Check("2237: no foreground grant without another Ask Inky running", WindowFront.PassForegroundToRunningInstance() = 0)
        Check("2237: Bring with no window does nothing", WindowFront.Bring(Nothing, True) = "none")
    End Sub

    ' ---- 2.1.16 DARO UID 2237: real UI check. Shows the set-up question with a long fictitious server name and
    ' address, waits 3 s, writes a screenshot of the window and its sizes. Zoom 1.5 = WebView2 at 150 % (the page's
    ' devicePixelRatio becomes 1.5 like on a 150 % monitor; the session's display scaling is not touched).
    ' Usage: AskInky.SelfTest.exe --confirm-shot <png> [zoom] [dark]
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function PrintWindow(hwnd As System.IntPtr, hdc As System.IntPtr, flags As UInteger) As Boolean
    End Function

    Private Function RunConfirmShot(args As String()) As Integer
        Dim i As Integer = System.Array.IndexOf(args, "--confirm-shot")
        Dim png As String = If(args.Length > i + 1, args(i + 1), "confirm.png")
        Dim zoom As Double = 1.0
        If args.Length > i + 2 Then Double.TryParse(args(i + 2), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, zoom)
        Dim dark As Boolean = System.Array.IndexOf(args, "dark") >= 0
        Dim question As String = "Ask Inky mit dem Red-Ink-Server vi-inky01.int.beispiel-kanzlei.ch verbinden, angemeldet als Anna Beispiel " &
            "(anna.beispiel@beispiel-kanzlei.ch)? Klicken Sie auf «Ja», wenn Sie Ask Inky selbst heruntergeladen oder den Link aus Ihrer " &
            "Willkommensmail verwendet haben. Wenn Sie diesen Link nicht erwartet haben, klicken Sie auf «Nein»."
        Dim result As String = ""
        Using form As New ConfirmForm("de", dark, question)
            ' Zoom is set before the page loads, so the first measurement already runs at that devicePixelRatio.
            If zoom <> 1.0 Then DirectCast(form.Controls(0), Microsoft.Web.WebView2.WinForms.WebView2).ZoomFactor = zoom
            AddHandler form.Shown, Sub()
                                       Dim shot As New System.Windows.Forms.Timer With {.Interval = 3500}
                                       AddHandler shot.Tick, Sub()
                                                                 shot.Stop()
                                                                 Dim b As System.Drawing.Rectangle = form.Bounds
                                                                 result &= $"client={form.ClientSize.Width}x{form.ClientSize.Height} bounds={b.Width}x{b.Height} opacity={form.Opacity} front={GetForegroundWindow() = form.Handle} dpi={form.DeviceDpi}"
                                                                 Try
                                                                     ' PrintWindow with PW_RENDERFULLCONTENT: works without a screen DC
                                                                     ' (an agent session has none) and includes the WebView2 content.
                                                                     Using bmp As New System.Drawing.Bitmap(System.Math.Max(1, b.Width), System.Math.Max(1, b.Height))
                                                                         Using g = System.Drawing.Graphics.FromImage(bmp)
                                                                             Dim hdc As System.IntPtr = g.GetHdc()
                                                                             Try
                                                                                 result &= " printwindow=" & PrintWindow(form.Handle, hdc, 2UI).ToString()
                                                                             Finally
                                                                                 g.ReleaseHdc(hdc)
                                                                             End Try
                                                                         End Using
                                                                         bmp.Save(png, System.Drawing.Imaging.ImageFormat.Png)
                                                                     End Using
                                                                 Catch ex As System.Exception
                                                                     result &= " shot-failed " & ex.GetType().Name & ": " & ex.Message
                                                                 End Try
                                                                 form.Close()
                                                             End Sub
                                       shot.Start()
                                   End Sub
            System.Console.WriteLine("shot starting")
            System.Console.Out.Flush()
            form.ShowDialog()
        End Using
        System.Console.WriteLine("shot " & result)
        Return 0
    End Function

    ' ---- 2.1.16 BUG-13927 real check on this desktop: our own Notepad has the foreground; a minimized Ask Inky window
    ' must come to the front through WindowFront.Bring (person action), and a self-opening window must NOT take the
    ' focus while dictation types (held). Only our own Notepad (new empty file, closed without saving) is touched.
    ' Usage: AskInky.SelfTest.exe --front-check <scratch dir>
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function AttachThreadInput(a As UInteger, b As UInteger, attach As Boolean) As Boolean
    End Function
    <System.Runtime.InteropServices.DllImport("kernel32.dll")>
    Private Function GetCurrentThreadId() As UInteger
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function GetWindowThreadProcessId(h As System.IntPtr, ByRef pid As UInteger) As UInteger
    End Function
    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function SetForegroundWindow(h As System.IntPtr) As Boolean
    End Function

    Private Sub ForceFront(h As System.IntPtr)
        Dim pid As UInteger
        Dim fgThread As UInteger = GetWindowThreadProcessId(GetForegroundWindow(), pid)
        Dim own As UInteger = GetCurrentThreadId()
        Dim attached As Boolean = fgThread <> 0UI AndAlso fgThread <> own AndAlso AttachThreadInput(own, fgThread, True)
        SetForegroundWindow(h)
        If attached Then AttachThreadInput(own, fgThread, False)
    End Sub

    Private Function RunFrontCheck(args As String()) As Integer
        Dim i As Integer = System.Array.IndexOf(args, "--front-check")
        Dim dir As String = If(args.Length > i + 1, args(i + 1), System.IO.Path.GetTempPath())
        Dim file As String = System.IO.Path.Combine(dir, "front-check.txt")
        System.IO.File.WriteAllText(file, "")
        Dim pad As System.Diagnostics.Process = System.Diagnostics.Process.Start("notepad.exe", """" & file & """")
        Dim padWindow As System.IntPtr = System.IntPtr.Zero
        Try
            For n As Integer = 1 To 50
                System.Threading.Thread.Sleep(200)
                pad.Refresh()
                If pad.MainWindowHandle <> System.IntPtr.Zero Then padWindow = pad.MainWindowHandle : Exit For
            Next
            If padWindow = System.IntPtr.Zero Then System.Console.WriteLine("front notepad-missing") : Return 2
            ForceFront(padWindow)
            System.Threading.Thread.Sleep(400)
            Dim padFront As Boolean = GetForegroundWindow() = padWindow
            Using f As New System.Windows.Forms.Form With {.Text = "Ask Inky front check", .ShowInTaskbar = True, .Width = 360, .Height = 200,
                                                           .WindowState = System.Windows.Forms.FormWindowState.Minimized}
                f.Show()
                System.Windows.Forms.Application.DoEvents()
                ForceFront(padWindow)
                System.Threading.Thread.Sleep(300)
                Dim before As Boolean = GetForegroundWindow() = padWindow
                WindowFront.DictationTyping = True
                Dim held As String = WindowFront.Bring(f, False)
                System.Windows.Forms.Application.DoEvents()
                Dim heldKept As Boolean = GetForegroundWindow() = padWindow
                WindowFront.DictationTyping = False
                Dim how As String = WindowFront.Bring(f, True)
                System.Windows.Forms.Application.DoEvents()
                System.Threading.Thread.Sleep(300)
                Dim front As Boolean = GetForegroundWindow() = f.Handle
                Dim restored As Boolean = f.WindowState = System.Windows.Forms.FormWindowState.Normal
                System.Console.WriteLine($"front notepadFirst={padFront} notepadBefore={before} held={held} notepadKeptWhileDictation={heldKept} bring={how} windowInFront={front} restored={restored} topMostLeft={f.TopMost}")
                Return If(front AndAlso restored AndAlso heldKept AndAlso held = "held" AndAlso Not f.TopMost, 0, 1)
            End Using
        Finally
            Try
                If Not pad.HasExited Then pad.Kill()          ' our own Notepad, empty file, nothing saved
            Catch
            End Try
        End Try
    End Function

    <System.STAThread>
    Function Main() As Integer
        If System.Array.IndexOf(System.Environment.GetCommandLineArgs(), "--front-check") >= 0 Then Return RunFrontCheck(System.Environment.GetCommandLineArgs())
        If System.Array.IndexOf(System.Environment.GetCommandLineArgs(), "--dictation-e2e") >= 0 Then Return RunDictationE2E()
        If System.Array.IndexOf(System.Environment.GetCommandLineArgs(), "--confirm-shot") >= 0 Then Return RunConfirmShot(System.Environment.GetCommandLineArgs())
        If System.Array.IndexOf(System.Environment.GetCommandLineArgs(), "--w914-only") >= 0 Then
            ' no window is shown in this mode (the confirm-window checks are left out)
            W914Checks()
            System.Console.WriteLine($"{passed} passed, {failed} failed")
            Return If(failed = 0, 0, 1)
        End If
        W914Checks()
        Uid2237Checks()
        W13924Checks()
        W13924CursorCheck()
        W925Checks()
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
        Dim info As String = "skipped (--no-ui)"
        ' W914: --no-ui leaves out the one check that shows a window (for runs while Office/video work owns the screen)
        If System.Array.IndexOf(System.Environment.GetCommandLineArgs(), "--no-ui") < 0 Then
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
        End If
        System.Console.WriteLine("INFO confirm window: " & info)

        srv.Wait(10000) : srv2.Wait(10000)
        DictationChecks()
        DictationRound2Checks()
        System.Console.WriteLine($"{passed} passed, {failed} failed")
        Return If(failed = 0, 0, 1)
    End Function

    ' ---- 2.1.15 W911 (BUG-13915..13917): dictation typer (plans only; no keystroke is sent in the self-test)
    Private Function Step1(t As DictationTyper, s As String, seg As Integer, text As String, fin As Boolean, w As Integer) As DictationPlan
        Dim p As DictationPlan = t.Plan(s, seg, text, fin, "w" & w, False)
        t.Commit(p)
        Return p
    End Function

    ' ---- W911 round 2 (check docs\p18\W911\check.md S2-1, S3-1..S3-5); no keystroke is sent here either
    Private Sub DictationRound2Checks()
        ' S2-1 Enter only with the option
        Dim t As New DictationTyper()
        Dim p = t.Plan("s", 1, "Zeile eins" & vbLf & "Zeile zwei", False, "w", False)
        Check("dictation r2: line break without option = space", p.Text = "Zeile eins Zeile zwei" AndAlso Not p.Enter)
        Dim noEnter As Boolean = True
        For Each k In DictationKeys.Build(p)
            If k.Item1 = 13US Then noEnter = False
        Next
        Check("dictation r2: no VK_RETURN without option", noEnter)
        Check("dictation r2: run of line breaks = one space, none at start", DictationTyper.Sanitize(vbLf & "a" & vbLf & vbLf & "b " & vbLf & "c", False) = "a b c")
        Dim pe = New DictationTyper().Plan("s", 1, "a" & vbLf & "b", False, "w", True)
        Dim keysE = DictationKeys.Build(pe)
        Check("dictation r2: with option line break = VK_RETURN", pe.Enter AndAlso keysE.Count = 6 AndAlso keysE(2).Item1 = 13US)
        Dim guard = DictationKeys.Build(New DictationPlan With {.Text = "a" & vbLf, .Enter = False})
        Check("dictation r2: Build never presses Enter without option (defence)", guard.Count = 4 AndAlso guard(2).Item1 = 0US AndAlso guard(2).Item2 = 32US)
        ' S3-1 client filter
        Dim dirty As String = "a" & ChrW(27) & "[2J" & ChrW(3) & "b" & ChrW(&H85) & ChrW(&H7F) & ChrW(&H200B) & ChrW(&H202E) & ChrW(&HFEFF) & ChrW(&H200E) &
            "c" & vbTab & "d" & ChrW(&HDB40) & ChrW(&HDC41) & "e" & ChrW(&HD83D) & "f" & ChrW(&HD83D) & ChrW(&HDC69) & ChrW(&H200D) & ChrW(&HD83D) & ChrW(&HDCBB)
        Dim clean As String = DictationTyper.Sanitize(dirty, False)
        Check("dictation r2: client drops C0/C1/DEL/Cf/lone surrogate, tab = space, ZWJ emoji kept",
              clean = "a[2Jbc def" & ChrW(&HD83D) & ChrW(&HDC69) & ChrW(&H200D) & ChrW(&HD83D) & ChrW(&HDCBB))
        Dim ctl = DictationKeys.Build(New DictationPlan With {.Text = ChrW(27) & ChrW(3) & ChrW(&H9B)})
        Check("dictation r2: Build types no control character (defence)", ctl.Count = 0)
        ' S3-2 focus: other control in the same window -> no backspace
        Dim f As New DictationTyper()
        f.Commit(f.Plan("s", 1, "Guten", False, "100:200:0", False))
        Dim pf = f.Plan("s", 1, "Gute", False, "100:201:0", False)
        Check("dictation r2: other focused control = no backspace", pf.Backspaces = 0 AndAlso pf.Text = "")
        Dim pg = f.Plan("s", 1, "Gute", False, "100:200:1", False)
        Check("dictation r2: input of the person since last keystroke = no backspace", pg.Backspaces = 0)
        Dim sentFocus = DictationKeys.Send(New DictationPlan With {.Backspaces = 2, .NextFocus = "A"}, Function() False, Function() "B")
        Check("dictation r2: Send stops before backspaces when focus changed", Not sentFocus.Complete AndAlso sentFocus.Reason = "focus" AndAlso sentFocus.BackspacesDone = 0)
        ' S3-3 strokes never split a character; S3-4 "Aus" stops before the next batch
        Dim strokes = DictationKeys.Strokes(New DictationPlan With {.Text = "a" & ChrW(&HD83D) & ChrW(&HDE00)})
        Check("dictation r2: emoji = one stroke with 4 key events", strokes.Count = 2 AndAlso strokes(1).Units = 2 AndAlso strokes(1).Keys.Count = 4)
        Dim stopped = DictationKeys.Send(New DictationPlan With {.Text = "abc"}, Function() True, Nothing)
        Check("dictation r2: Aus = nothing more typed", Not stopped.Complete AndAlso stopped.Reason = "stopped" AndAlso stopped.UnitsDone = 0)
        ' partial commit: typed part kept and never deleted, rest follows
        Dim c As New DictationTyper()
        Dim pc = c.Plan("s", 1, "Hallo Welt", False, "w", False)
        c.CommitPartial(pc, 0, 5)
        Dim pn = c.Plan("s", 1, "Hallo Welt", False, "w", False)
        Check("dictation r2: after partial send the rest follows", pn.Backspaces = 0 AndAlso pn.Text = " Welt")
        Dim pm = c.Plan("s", 1, "Hal", False, "w", False)
        Check("dictation r2: text typed before a pause is never deleted", pm.Backspaces = 0)
        ' S3-5 code points
        Dim emoji As String = ""
        For i As Integer = 1 To 2000
            emoji &= ChrW(&HD83D) & ChrW(&HDE00)
        Next
        Check("dictation r2: 2000 emoji = 2000 code points (within the Helper limit)", DictationTyper.CodePoints(emoji) = DictationTyper.MaxCodePoints AndAlso emoji.Length = 4000)
        For Each lang In {"de", "en", "fr", "it"}
            For Each key In {"desktop.dictation.enter", "desktop.dictation.enterOn", "desktop.dictation.enterOff"}
                Dim text As String = Nothing : UiStrings.GetBundle(lang).TryGetValue(key, text)
                Check("dictation r2: text " & lang & " " & key, Not String.IsNullOrWhiteSpace(text) AndAlso text <> key)
            Next
        Next
        Check("dictation r2: Enter option off by default", Not New ClientConfig().DictationEnter)
    End Sub

    Private Sub DictationChecks()
        Dim t As New DictationTyper()
        Dim p = Step1(t, "s1", 1, "Guten", False, 7)
        Check("dictation: first text typed as is", p.Backspaces = 0 AndAlso p.Text = "Guten")
        p = Step1(t, "s1", 1, "Guten Tag", False, 7)
        Check("dictation: growing text types only the new part", p.Backspaces = 0 AndAlso p.Text = " Tag")
        p = Step1(t, "s1", 1, "Guten Tach", False, 7)
        Check("dictation: correction deletes only own changed tail", p.Backspaces = 1 AndAlso p.Text = "ch")
        p = Step1(t, "s1", 1, "Guten Tag.", True, 7)
        Check("dictation: final correction", p.Backspaces = 2 AndAlso p.Text = "g.")
        p = Step1(t, "s1", 1, "anders", False, 7)
        Check("dictation: a final segment is never touched again", p.Seg < 0)
        p = Step1(t, "s1", 2, "Wie", False, 7)
        Check("dictation: next segment gets one space", p.Backspaces = 0 AndAlso p.Text = " Wie")
        p = Step1(t, "s1", 3, ", gut", False, 7)
        Check("dictation: no space before punctuation", p.Text = ", gut")
        p = Step1(t, "s1", 2, "Wieso", False, 7)
        Check("dictation: older segment ignored", p.Seg < 0)
        p = Step1(t, "s1", 3, ", gut so", False, 9)
        Check("dictation: focus moved: no backspace, rest typed in new window", p.Backspaces = 0 AndAlso p.Text = " so")
        p = Step1(t, "s1", 3, ", hm", False, 9)
        Check("dictation: after focus move only text typed there may be deleted", p.Backspaces = 3 AndAlso p.Text = "")
        p = Step1(t, "s2", 1, "Neu", False, 9)
        Check("dictation: new session starts without separator", p.Backspaces = 0 AndAlso p.Text = "Neu")
        Dim u As New DictationTyper()
        Step1(u, "s", 1, New String("x"c, 400), False, 1)
        p = Step1(u, "s", 1, "y", False, 1)
        Check("dictation: never more than 300 backspaces (gives up on that segment)", p.Backspaces = 0 AndAlso p.Text = "")
        Dim e As New DictationTyper()
        Step1(e, "s", 1, "a" & ChrW(&HD83D) & ChrW(&HDE00), False, 1)
        p = Step1(e, "s", 1, "a", False, 1)
        Check("dictation: emoji (surrogate pair) removed with one backspace", p.Backspaces = 1 AndAlso p.Text = "")
        Dim keys = DictationKeys.Build(New DictationPlan With {.Backspaces = 1, .Text = "a" & vbLf & "b" & vbCr, .Enter = True})
        Check("dictation: keystrokes = back, unicode a, enter, unicode b; CR dropped", keys.Count = 8 AndAlso keys(0).Item1 = 8US AndAlso
              keys(2).Item2 = AscW("a"c) AndAlso keys(2).Item3 = 4UI AndAlso keys(4).Item1 = 13US AndAlso keys(6).Item2 = AscW("b"c))
        Dim onlyUnicode As Boolean = True
        For Each k In DictationKeys.Build(New DictationPlan With {.Text = "Hallo ^%~+{} Welt"})
            If k.Item1 <> 0US OrElse (k.Item3 And 4UI) = 0UI Then onlyUnicode = False
        Next
        Check("dictation: text never becomes virtual keys or combinations", onlyUnicode)
    End Sub

    <System.Runtime.InteropServices.DllImport("user32.dll")>
    Private Function GetForegroundWindow() As System.IntPtr
    End Function
End Module