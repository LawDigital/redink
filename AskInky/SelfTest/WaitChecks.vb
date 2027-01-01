' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.40 W1040 (BUG-19210, BUG-19211): faults while a question is sent and while its answer is awaited. No window, no key; talks only
' to its own loopback listener.
Imports AskInky
Imports RedInk.AskInky

Module WaitChecks
    Private Const Run1 As String = "11111111-2222-3333-4444-555555555555"
    Private Const Accepted As String = "{""run_id"":""" & Run1 & """,""thread_id"":""t-9""}"
    Private Const Running As String = "{""status"":""RUNNING""}"
    Private Const Done As String = "{""status"":""COMPLETED"",""result"":""Antwort""}"

    ' One reply of the test server. Status 0 = the connection is closed without a reply, -1 = no reply at all, -2 = it breaks in the middle of the reply.
    Private Structure Reply
        Public Status As Integer
        Public Body As String
        Public Header As String
        Public Sub New(status As Integer, body As String, Optional header As String = "")
            Me.Status = status : Me.Body = body : Me.Header = header
        End Sub
    End Structure

    ' Status queries take the replies in order, the last one stays. Every other request (question, cancel) has its own fixed reply.
    Private NotInheritable Class Server
        Implements System.IDisposable
        Private ReadOnly listener As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        Private ReadOnly replies As Reply()
        Private ReadOnly question As Reply
        Private ReadOnly silent As New System.Collections.Generic.List(Of System.Net.Sockets.TcpClient)()
        Private ReadOnly gate As New Object()
        Public Asked As Integer
        Public Cancelled As Integer
        Public Queries As Integer
        Public ReadOnly Go As New System.Threading.ManualResetEventSlim(True)        ' the reply to the first question waits for this
        Public CancelPath As String = ""

        Public Sub New(question As Reply, ParamArray replies As Reply())
            Me.question = question
            Me.replies = replies
            listener.Start()
            Dim loopTask = System.Threading.Tasks.Task.Run(AddressOf AcceptAsync)
        End Sub

        Public ReadOnly Property Url As String
            Get
                Return "http://127.0.0.1:" & DirectCast(listener.LocalEndpoint, System.Net.IPEndPoint).Port
            End Get
        End Property

        Private Async Function AcceptAsync() As System.Threading.Tasks.Task
            Try
                Do
                    Dim client = Await listener.AcceptTcpClientAsync()
                    Dim handling = System.Threading.Tasks.Task.Run(Function() HandleAsync(client))
                Loop
            Catch ex As System.Exception          ' stopped
            End Try
        End Function

        Private Async Function HandleAsync(client As System.Net.Sockets.TcpClient) As System.Threading.Tasks.Task
            Try
                Dim stream = client.GetStream()
                Dim received As New System.IO.MemoryStream()
                Dim buf(8191) As Byte
                Dim head As String = ""
                Do
                    Dim n = Await stream.ReadAsync(buf, 0, buf.Length)
                    If n = 0 Then Exit Do
                    received.Write(buf, 0, n)
                    Dim raw = System.Text.Encoding.Latin1.GetString(received.ToArray())
                    Dim split = raw.IndexOf(vbCrLf & vbCrLf, System.StringComparison.Ordinal)
                    If split < 0 Then Continue Do
                    head = raw.Substring(0, split)
                    Dim length = System.Text.RegularExpressions.Regex.Match(head, "(?i)content-length:\s*(\d+)")
                    If Not length.Success OrElse raw.Length >= split + 4 + Integer.Parse(length.Groups(1).Value) Then Exit Do
                Loop
                Dim answer As Reply
                Dim waits As Boolean = False
                SyncLock gate
                    If head.StartsWith("GET ", System.StringComparison.Ordinal) Then
                        answer = replies(System.Math.Min(Queries, replies.Length - 1))
                        Queries += 1
                    ElseIf head.Contains("/cancel ", System.StringComparison.Ordinal) Then
                        answer = New Reply(200, "{}")
                        Cancelled += 1
                        CancelPath = head.Split(" "c)(1)
                    Else
                        answer = question
                        Asked += 1
                        waits = Asked = 1
                    End If
                    If answer.Status = -1 Then silent.Add(client)
                End SyncLock
                If answer.Status = -1 Then Return
                If waits Then Await System.Threading.Tasks.Task.Run(Sub() Go.Wait(20000))
                If answer.Status = -2 Then Await stream.WriteAsync(System.Text.Encoding.ASCII.GetBytes("HTTP/1.1 200 X" & vbCrLf & "Content-Le"))
                If answer.Status > 0 Then
                    Dim payload = System.Text.Encoding.UTF8.GetBytes(answer.Body)
                    Dim top = System.Text.Encoding.ASCII.GetBytes("HTTP/1.1 " & answer.Status & " X" & vbCrLf & "Content-Type: application/json" & vbCrLf & answer.Header &
                        "Content-Length: " & payload.Length & vbCrLf & "Connection: close" & vbCrLf & vbCrLf)
                    Await stream.WriteAsync(top, 0, top.Length)
                    Await stream.WriteAsync(payload, 0, payload.Length)
                End If
                client.Close()
            Catch ex As System.Exception          ' the client gave up
            End Try
        End Function

        Public Sub Dispose() Implements System.IDisposable.Dispose
            listener.Stop()
            SyncLock gate
                For Each client In silent
                    client.Close()
                Next
            End SyncLock
        End Sub
    End Class

    Private Function Quick() As RunWait
        Return New RunWait With {.PollFirst = System.TimeSpan.FromMilliseconds(5), .PollMax = System.TimeSpan.FromMilliseconds(10), .FaultFirst = System.TimeSpan.FromMilliseconds(5),
            .FaultMax = System.TimeSpan.FromMilliseconds(20), .ReplyLimit = System.TimeSpan.FromSeconds(8), .FaultLimit = System.TimeSpan.FromSeconds(90)}     ' a slow reply of the test server on a full computer is no fault
    End Function

    Private NotInheritable Class Outcome
        Public Text As String = ""
        Public Key As String = ""
        Public Message As String = ""
        Public Run As String = ""
        Public Thread As String = ""
        Public States As New System.Collections.Generic.List(Of Boolean)()
    End Class

    Private Function Ask(server As Server, Optional fetch As String = "", Optional cancelAfter As Integer = 60000, Optional stopRun As RunStop = RunStop.CancelAndWait) As Outcome
        Dim result As New Outcome()
        Dim config As New ClientConfig With {.HelperUrl = server.Url, .UiLanguage = "de"}
        config.CredentialOrigin = HelperClient.GetOrigin(config.HelperUrl)
        Dim options As New AskOptions With {.ConversationId = "askinky-test", .StopRun = Function() stopRun,
            .Started = Sub(run As String, thread As String)
                           result.Run = run : result.Thread = thread
                       End Sub}
        Dim progress As System.Action(Of Integer, Boolean) = Sub(seconds As Integer, interrupted As Boolean)
                                                                 SyncLock result.States
                                                                     result.States.Add(interrupted)
                                                                 End SyncLock
                                                             End Sub
        Using limit As New System.Threading.CancellationTokenSource(cancelAfter)
            If cancelAfter = -1 Then                    ' no time: stopped as soon as the question has arrived
                Dim stopper = limit
                Dim watching = System.Threading.Tasks.Task.Run(Sub()
                                                                   System.Threading.SpinWait.SpinUntil(Function() System.Threading.Volatile.Read(server.Asked) > 0, 20000)
                                                                   stopper.Cancel()
                                                               End Sub)
            End If
            Try
                Dim answer As AskOutcome = System.Threading.Tasks.Task.Run(
                    Function() If(fetch.Length > 0, HelperModern.WaitForRunAsync(config, fetch, options, progress, limit.Token),
                        HelperModern.AskAsync(config, New HelperCapabilities With {.DesktopVersion = 1}, "Frage", "", options, progress, limit.Token))).GetAwaiter().GetResult()
                If answer Is Nothing Then result.Key = "nothing" Else result.Text = answer.Text
            Catch ex As System.OperationCanceledException
                result.Key = "cancelled"
            Catch ex As HelperFailure
                result.Key = ex.ResourceKey
                result.Message = HelperClient.Describe(ex, "de")
            Catch ex As System.Exception
                result.Key = ex.GetType().Name
            End Try
        End Using
        Return result
    End Function

    ' The rule itself with a clock that only the pauses and queries move: minutes pass at once.
    Private NotInheritable Class Scripted
        Inherits System.Net.Http.HttpMessageHandler
        Public Now As System.TimeSpan
        Public Pauses As New System.Collections.Generic.List(Of Double)()
        Public Answer As System.Func(Of System.TimeSpan, System.Net.Http.HttpResponseMessage)
        Public Asleep As System.Func(Of Integer, System.TimeSpan) = Function(n) System.TimeSpan.Zero

        Protected Overrides Function SendAsync(request As System.Net.Http.HttpRequestMessage, ct As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.Net.Http.HttpResponseMessage)
            Return System.Threading.Tasks.Task.FromResult(Answer(Now))
        End Function

        Public Function Go(ct As System.Threading.CancellationToken) As RunReply
            Dim wait As New RunWait With {.Clock = Function() Now, .Pause = Function(span, token)
                                                                                Pauses.Add(span.TotalSeconds)
                                                                                Now += span + Asleep(Pauses.Count)
                                                                                Return System.Threading.Tasks.Task.CompletedTask
                                                                            End Function}
            Using http As New System.Net.Http.HttpClient(Me, False)
                Return wait.WaitAsync(http, Function() New System.Net.Http.HttpRequestMessage(System.Net.Http.HttpMethod.Get, "http://127.0.0.1/x"),
                    Function(res) System.Threading.Tasks.Task.FromResult(Of System.Exception)(New HelperFailure("refused", CInt(res.StatusCode))), Nothing, ct).GetAwaiter().GetResult()
            End Using
        End Function
    End Class

    Private Function Http(status As Integer, body As String, Optional retryAfter As Integer = 0) As System.Net.Http.HttpResponseMessage
        Dim res As New System.Net.Http.HttpResponseMessage(CType(status, System.Net.HttpStatusCode)) With {.Content = New System.Net.Http.StringContent(body)}
        If retryAfter > 0 Then res.Headers.RetryAfter = New System.Net.Http.Headers.RetryConditionHeaderValue(System.TimeSpan.FromSeconds(retryAfter))
        Return res
    End Function

    Public Sub Run(check As System.Action(Of String, Boolean))
        Dim before = HelperModern.NewRunWait
        HelperModern.NewRunWait = AddressOf Quick
        Try
            Paths(check)
        Finally
            HelperModern.NewRunWait = before
        End Try
        Rule(check)
        Kept(check)
        Texts(check)
    End Sub

    Private Sub Paths(check As System.Action(Of String, Boolean))
        check("w1040 wait: the self-test has its own folder for log and session", Not String.Equals(StoragePaths.Root,
            System.IO.Path.Combine(System.Environment.GetFolderPath(System.Environment.SpecialFolder.LocalApplicationData), "AskInky"), System.StringComparison.OrdinalIgnoreCase))
        ' BUG-19210: the question itself
        For Each status In {500, 502, 503}
            Using server As New Server(New Reply(status, "{""errorCode"":""X""}"), New Reply(200, Done))
                Dim r = Ask(server)
                check("w1040 ask: HTTP " & status & " on the question -> own sentence, sent only once", r.Key = "desktop.serverErrorQuestion" AndAlso r.Message.Contains("Ihre Frage ist noch da") AndAlso
                      r.Message.Contains("(HTTP" & ChrW(160) & status & ")") AndAlso server.Asked = 1 AndAlso server.Queries = 0 AndAlso r.Run = "")
            End Using
        Next
        Using server As New Server(New Reply(400, "{}"), New Reply(200, Done))
            check("w1040 ask: HTTP 400 stays a refusal", Ask(server).Key = "desktop.httpError")
        End Using
        ' BUG-19211: the query for the answer
        Dim faults As New System.Collections.Generic.Dictionary(Of String, Reply) From {
            {"HTTP 500", New Reply(500, "{""errorCode"":""X""}")}, {"HTTP 503 of a proxy", New Reply(503, "<html></html>")}, {"HTTP 429", New Reply(429, "{}")},
            {"HTTP 404 of an older Helper with its own fault", New Reply(404, "{""errorCode"":""CHANNEL_COMPATIBILITY_ERROR""}")}, {"HTTP 404 without a code", New Reply(404, "<html></html>")},
            {"connection lost in the middle of the reply", New Reply(-2, "")}, {"no reply in time", New Reply(-1, "")}}
        For Each fault In faults
            Using server As New Server(New Reply(200, Accepted), New Reply(200, Running), fault.Value, fault.Value, New Reply(200, Running), New Reply(200, Done))
                Dim r = Ask(server)
                check("w1040 wait: " & fault.Key & " -> the answer still arrives, asked once", r.Text = "Antwort" AndAlso r.Key = "" AndAlso server.Asked = 1 AndAlso server.Cancelled = 0)
                check("w1040 wait: " & fault.Key & " -> interrupted is shown and taken back", r.States.SequenceEqual({False, True, True, False}))
            End Using
        Next
        For Each status In {401, 402, 403}
            Using server As New Server(New Reply(200, Accepted), New Reply(status, "{}"))
                Dim r = Ask(server)
                check("w1040 wait: HTTP " & status & " ends at once, run id known", server.Queries = 1 AndAlso r.Key.Length > 0 AndAlso r.Key <> "cancelled" AndAlso r.Run = Run1 AndAlso r.Thread = "t-9" AndAlso server.Cancelled = 0)
            End Using
        Next
        Using server As New Server(New Reply(200, Accepted), New Reply(404, "{""errorCode"":""ORCHESTRATOR_RUN_NOT_FOUND"",""detail"":""x""}"))
            Dim r = Ask(server)
            check("w1040 wait: the Helper does not know the run -> ends at once", r.Key = "desktop.runGone" AndAlso server.Queries = 1)
        End Using
        ' .NET repeats a GET by itself when a connection closes without a single byte; the question must never be repeated that way.
        Using server As New Server(New Reply(200, Accepted), New Reply(200, Running), New Reply(0, ""), New Reply(200, Done))
            Dim r = Ask(server)
            check("w1040 wait: connection closed without a reply -> the answer still arrives, asked once", r.Text = "Antwort" AndAlso server.Asked = 1)
        End Using
        For Each status In {0, -2, -1}
            Using server As New Server(New Reply(status, ""), New Reply(200, Done))
                Dim r = Ask(server, cancelAfter:=8000)
                check("w1040 ask: the question is sent only once when its connection breaks (case " & status & ")", server.Asked = 1 AndAlso server.Queries = 0 AndAlso r.Text = "" AndAlso r.Key.Length > 0)
            End Using
        Next
        ' the limit: the run is kept and fetched later without asking again
        HelperModern.NewRunWait = Function()
                                      Dim w = Quick()
                                      w.FaultLimit = System.TimeSpan.FromSeconds(4)      ' time enough for more than three queries on a full computer
                                      Return w
                                  End Function
        Using server As New Server(New Reply(200, Accepted), New Reply(500, "{}"))
            Dim r = Ask(server)
            check("w1040 wait: the limit ends the waiting, the run is not cancelled", r.Key = "desktop.interruptedKept" AndAlso r.Run = Run1 AndAlso server.Queries > 3 AndAlso server.Asked = 1 AndAlso server.Cancelled = 0)
        End Using
        HelperModern.NewRunWait = AddressOf Quick
        Using server As New Server(New Reply(200, Accepted), New Reply(200, Done))
            Dim r = Ask(server, fetch:=Run1)
            check("w1040 fetch: the finished answer without a second question", r.Text = "Antwort" AndAlso server.Asked = 0 AndAlso server.Queries = 1)
        End Using
        Using server As New Server(New Reply(200, Accepted), New Reply(404, "{""errorCode"":""ORCHESTRATOR_RUN_NOT_FOUND""}"))
            check("w1040 fetch: unknown run -> the caller asks anew", Ask(server, fetch:=Run1).Key = "nothing")
        End Using
        ' stop
        Using server As New Server(New Reply(200, Accepted), New Reply(500, "{}"))
            Dim r = Ask(server, cancelAfter:=5000)
            check("w1040 stop: also while the connection is interrupted, the run is cancelled", r.Key = "cancelled" AndAlso server.Cancelled = 1)
        End Using
        Using server As New Server(New Reply(200, Accepted), New Reply(200, Running))
            Dim r = Ask(server, cancelAfter:=5000, stopRun:=RunStop.Keep)
            check("w1040 stop: an installation keeps the run", r.Key = "cancelled" AndAlso server.Cancelled = 0)
        End Using
        Using server As New Server(New Reply(200, Accepted), New Reply(200, Running))
            Dim r = Ask(server, cancelAfter:=5000, stopRun:=RunStop.Cancel)
            For i As Integer = 1 To 100
                If System.Threading.Volatile.Read(server.Cancelled) > 0 Then Exit For
                System.Threading.Thread.Sleep(50)
            Next
            check("w1040 stop: by the person, the run is cancelled in the background", r.Key = "cancelled" AndAlso server.Cancelled = 1)
        End Using
        EarlyStop(check)
    End Sub

    ' BUG-19412: stopped before the Helper has told the number of the run.
    Private Sub EarlyStop(check As System.Action(Of String, Boolean))
        Dim finish = Sub(seconds As Integer) RunStart.FinishAsync(System.TimeSpan.FromSeconds(seconds)).Wait()
        finish(40)
        For Each kind In {RunStop.Cancel, RunStop.CancelAndWait, RunStop.Keep}
            Using server As New Server(New Reply(200, Accepted), New Reply(200, Done))
                server.Go.Reset()
                Dim r = Ask(server, cancelAfter:=-1, stopRun:=kind)     ' comes back although the server has not replied
                Dim free = r.Key = "cancelled" AndAlso server.Cancelled = 0 AndAlso RunStart.Stopping
                Dim again = Ask(server)                                 ' the next question does not wait for the stopped one
                server.Go.Set()
                finish(60)
                check("w1081 stop before the number (" & kind.ToString() & "): free at once, the run is cancelled when the number arrives", free AndAlso r.Run = "" AndAlso
                      server.Cancelled = 1 AndAlso server.CancelPath = "/runtime/v1/interactive/runs/" & Run1 & "/cancel" AndAlso Not RunStart.Stopping)
                check("w1081 stop before the number (" & kind.ToString() & "): the next question goes its own way", again.Text = "Antwort" AndAlso server.Asked = 2)
            End Using
        Next
        Using server As New Server(New Reply(503, "{}"), New Reply(200, Done))
            server.Go.Reset()
            Dim r = Ask(server, cancelAfter:=-1)
            server.Go.Set()
            finish(60)
            check("w1081 stop before the number: a refused question has no run to cancel", r.Key = "cancelled" AndAlso server.Asked = 1 AndAlso server.Cancelled = 0 AndAlso Not RunStart.Stopping)
        End Using
        Dim before = RunStart.Grace
        RunStart.Grace = System.TimeSpan.FromMilliseconds(300)
        Try
            Using server As New Server(New Reply(200, Accepted), New Reply(200, Done))
                server.Go.Reset()
                Dim r = Ask(server, cancelAfter:=-1)
                finish(60)
                check("w1081 stop before the number: gives up after the time limit", r.Key = "cancelled" AndAlso server.Cancelled = 0 AndAlso Not RunStart.Stopping)
                server.Go.Set()
            End Using
        Finally
            RunStart.Grace = before
        End Try
        Using server As New Server(New Reply(200, Accepted), New Reply(200, Done))
            server.Go.Reset()
            Dim r = Ask(server, cancelAfter:=-1)
            finish(1)                                               ' comes back although the server has not replied
            check("w1081 end of the program: waits only for the given time", r.Key = "cancelled" AndAlso server.Cancelled = 0 AndAlso RunStart.Stopping)
            server.Go.Set()
            finish(60)
        End Using
        ' H5: the number is known; the program ends right after the stop, without any code of the caller.
        Using server As New Server(New Reply(200, Accepted), New Reply(200, Running))
            Using person As New System.Threading.CancellationTokenSource()
                Dim config As New ClientConfig With {.HelperUrl = server.Url, .UiLanguage = "de"}
                config.CredentialOrigin = HelperClient.GetOrigin(config.HelperUrl)
                Dim options As New AskOptions With {.ConversationId = "askinky-test", .StopRun = Function() RunStop.CancelAndWait}
                Dim asking = System.Threading.Tasks.Task.Run(Function() HelperModern.WaitForRunAsync(config, Run1, options, Nothing, person.Token))
                System.Threading.SpinWait.SpinUntil(Function() System.Threading.Volatile.Read(server.Queries) > 0, 60000)
                person.Cancel()
                finish(60)
                check("w1081 end of the program: a run with a known number is cancelled before the end", server.Cancelled = 1 AndAlso Not RunStart.Stopping)
                Try
                    asking.Wait()
                Catch ex As System.AggregateException
                    check("w1081 end of the program: the waiting ends as cancelled", TypeOf ex.InnerException Is System.OperationCanceledException)
                End Try
            End Using
        End Using
        LateConnection(check).GetAwaiter().GetResult()
        HalfSent(check).GetAwaiter().GetResult()
    End Sub

    Private Function QuestionTo(port As Integer, text As String) As System.Net.Http.HttpRequestMessage
        Return New System.Net.Http.HttpRequestMessage(System.Net.Http.HttpMethod.Post, "http://127.0.0.1:" & port & "/runs") With {.Content = New System.Net.Http.StringContent(text)}
    End Function

    Private Async Function ReadAllAsync(client As System.Net.Sockets.TcpClient) As System.Threading.Tasks.Task(Of Long)
        Dim total As Long = 0
        Dim buf(65535) As Byte
        Try
            Do
                Dim n = Await client.GetStream().ReadAsync(buf, 0, buf.Length)
                If n = 0 Then Exit Do
                total += n
            Loop
        Catch ex As System.IO.IOException            ' the connection was dropped
        End Try
        Return total
    End Function

    ' H1: the server accepts the connection only after the person has stopped. Nothing of the question may arrive.
    Private Async Function LateConnection(check As System.Action(Of String, Boolean)) As System.Threading.Tasks.Task
        Dim listener As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        listener.Start()
        Try
            Dim port = DirectCast(listener.LocalEndpoint, System.Net.IPEndPoint).Port
            Dim connecting As New System.Threading.Tasks.TaskCompletionSource(Of System.Net.Sockets.Socket)(System.Threading.Tasks.TaskCreationOptions.RunContinuationsAsynchronously)
            Dim accepted As New System.Threading.Tasks.TaskCompletionSource(System.Threading.Tasks.TaskCreationOptions.RunContinuationsAsynchronously)
            Dim cancelled As Integer = 0
            Dim handler As New System.Net.Http.SocketsHttpHandler() With {.UseProxy = False}
            handler.ConnectCallback = Function(context, token) New System.Threading.Tasks.ValueTask(Of System.IO.Stream)(ConnectLateAsync(port, connecting, accepted.Task))
            Using http As New System.Net.Http.HttpClient(handler)
                Using person As New System.Threading.CancellationTokenSource()
                    Dim asking = RunStart.SendAsync(http, Function() QuestionTo(port, "geheim"), Sub(run) cancelled += 1, person.Token)
                    Dim connection = Await connecting.Task                           ' the server has not accepted it yet
                    person.Cancel()
                    Dim stopped = False
                    Try
                        Await asking
                    Catch ex As System.OperationCanceledException
                        stopped = True
                    End Try
                    Await RunStart.FinishAsync(System.TimeSpan.FromSeconds(60))      ' the request is over although no connection exists
                    Dim dropped = Not RunStart.Stopping
                    Using client = Await listener.AcceptTcpClientAsync()              ' the server accepts only now
                        Dim reading = ReadAllAsync(client)
                        accepted.SetResult()
                        http.Dispose()
                        Try
                            connection.Shutdown(System.Net.Sockets.SocketShutdown.Send)          ' the reading ends after everything that was sent
                        Catch ex As System.Exception When TypeOf ex Is System.ObjectDisposedException OrElse TypeOf ex Is System.Net.Sockets.SocketException
                        End Try
                        Dim arrived As Long = Await reading
                        check("w1081 stop before the connection stands: nothing of the question leaves the computer", stopped AndAlso dropped AndAlso arrived = 0 AndAlso cancelled = 0)
                    End Using
                End Using
            End Using
        Finally
            listener.Stop()
        End Try
    End Function

    Private Async Function ConnectLateAsync(port As Integer, connecting As System.Threading.Tasks.TaskCompletionSource(Of System.Net.Sockets.Socket), accepted As System.Threading.Tasks.Task) As System.Threading.Tasks.Task(Of System.IO.Stream)
        Dim socket As New System.Net.Sockets.Socket(System.Net.Sockets.SocketType.Stream, System.Net.Sockets.ProtocolType.Tcp)
        Await socket.ConnectAsync(System.Net.IPAddress.Loopback, port)
        connecting.TrySetResult(socket)
        Await accepted
        Return New System.Net.Sockets.NetworkStream(socket, True)
    End Function

    ' H1: stopped while the question is being sent: the rest stays here, and the server never gets a complete question.
    Private Async Function HalfSent(check As System.Action(Of String, Boolean)) As System.Threading.Tasks.Task
        Dim listener As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        listener.Start()
        Try
            Dim port = DirectCast(listener.LocalEndpoint, System.Net.IPEndPoint).Port
            Dim length As Integer = 64 * 1024 * 1024                                  ' more than the buffers of a connection hold
            Dim text As New String("x"c, length)
            Dim cancelled As Integer = 0
            Using http As New System.Net.Http.HttpClient(New System.Net.Http.SocketsHttpHandler() With {.UseProxy = False})
                Using person As New System.Threading.CancellationTokenSource()
                    Dim asking = RunStart.SendAsync(http, Function() QuestionTo(port, text), Sub(run) cancelled += 1, person.Token)
                    Using client = Await listener.AcceptTcpClientAsync()
                        Dim first(0) As Byte
                        Await client.GetStream().ReadExactlyAsync(first, 0, 1)        ' the sending has begun
                        person.Cancel()
                        Dim stopped = False
                        Try
                            Await asking
                        Catch ex As System.OperationCanceledException
                            stopped = True
                        End Try
                        Await RunStart.FinishAsync(System.TimeSpan.FromSeconds(60))
                        Dim dropped = Not RunStart.Stopping
                        Dim arrived As Long = Await ReadAllAsync(client)
                        check("w1081 stop while the question is being sent: the rest stays here", stopped AndAlso dropped AndAlso arrived < length AndAlso cancelled = 0)
                    End Using
                End Using
            End Using
        Finally
            listener.Stop()
        End Try
    End Function

    Private Sub Rule(check As System.Action(Of String, Boolean))
        Dim none = System.Threading.CancellationToken.None
        Dim restart As New Scripted()
        restart.Answer = Function(now)
                             If now.TotalSeconds < 5 Then Return Http(200, Running)
                             If now.TotalSeconds < 100 Then Throw New System.Net.Http.HttpRequestException("refused")
                             Return Http(200, Done)
                         End Function
        check("w1040 rule: a Helper restart of 95 seconds", restart.Go(none).Outcome = RunEnd.Finished AndAlso restart.Now.TotalSeconds < 120)
        Dim dead As New Scripted() With {.Answer = Function(now) Http(500, "{}")}
        check("w1040 rule: gives up after about ten minutes", dead.Go(none).Outcome = RunEnd.Interrupted AndAlso dead.Now.TotalMinutes > 9.5 AndAlso dead.Now.TotalMinutes <= 10)
        check("w1040 rule: the pauses grow to 15 seconds", dead.Pauses.Skip(1).Take(6).SequenceEqual({1.0, 2.0, 4.0, 8.0, 15.0, 15.0}))
        Dim busy As New Scripted()
        busy.Answer = Function(now) If(busy.Pauses.Count = 1, Http(429, "{}", 60), Http(200, Done))
        check("w1040 rule: Retry-After is respected", busy.Go(none).Outcome = RunEnd.Finished AndAlso busy.Pauses.SequenceEqual({0.7, 60.0}))
        Dim tooLong As New Scripted() With {.Answer = Function(now) Http(429, "{}", 3600)}
        check("w1040 rule: Retry-After beyond the limit -> kept at once", tooLong.Go(none).Outcome = RunEnd.Interrupted AndAlso tooLong.Pauses.Count = 1)
        Dim slow As New Scripted() With {.Answer = Function(now) Http(200, Running)}
        check("w1040 rule: still running after 30 minutes", slow.Go(none).Outcome = RunEnd.Unfinished AndAlso slow.Now.TotalMinutes >= 30 AndAlso slow.Now.TotalMinutes < 31)
        Dim laptop As New Scripted() With {.Asleep = Function(n) If(n = 20, System.TimeSpan.FromHours(8), System.TimeSpan.Zero)}
        Dim woken As Integer = 0
        laptop.Answer = Function(now)
                            If now.TotalHours < 8 Then Return Http(200, Running)
                            woken += 1
                            If woken <= 5 Then Throw New System.Net.Http.HttpRequestException("no network yet")
                            Return Http(200, Done)
                        End Function
        check("w1040 rule: eight hours asleep, then no network for a moment", laptop.Go(none).Outcome = RunEnd.Finished AndAlso woken = 6)
        Dim offline As New Scripted() With {.Asleep = Function(n) If(n = 35, System.TimeSpan.FromHours(1), System.TimeSpan.Zero)}
        offline.Answer = Function(now) If(now.TotalHours < 1, Http(503, "{}"), If(now.TotalMinutes < 75, Http(503, "{}"), Http(200, Done)))
        check("w1040 rule: asleep during an interruption -> the limit starts anew", offline.Go(none).Outcome = RunEnd.Finished)
        Dim refusedKey As String = ""
        Try
            Dim refused = New Scripted() With {.Answer = Function(now) Http(403, "{}")}.Go(none)
        Catch ex As HelperFailure
            refusedKey = ex.ResourceKey & ex.HttpStatus
        End Try
        check("w1040 rule: 403 ends at once", refusedKey = "refused403")
    End Sub

    Private Sub Kept(check As System.Action(Of String, Boolean))
        Dim settings As New ClientConfig With {.Model = "m1", .ThinkingLevel = "low", .WebSearch = True}
        Dim choice As String = PendingRun.ChoiceOf(settings, "")
        Dim pending As New PendingRun With {.RunId = Run1, .ThreadId = "t", .ConversationId = "c", .Question = "Frage?", .Text = "Text", .Choice = choice}
        check("w1040 kept: only the same question fits", pending.Fits("Frage?", "Text", choice) AndAlso Not pending.Fits("Frage", "Text", choice) AndAlso Not pending.Fits("Frage?", "text", choice))
        Dim others As String() = {PendingRun.ChoiceOf(New ClientConfig With {.Model = "m2", .ThinkingLevel = "low", .WebSearch = True}, ""),
            PendingRun.ChoiceOf(New ClientConfig With {.Model = "m1", .ThinkingLevel = "high", .WebSearch = True}, ""),
            PendingRun.ChoiceOf(New ClientConfig With {.Model = "m1", .ThinkingLevel = "low", .WebSearch = False}, ""), PendingRun.ChoiceOf(settings, "c")}
        check("w1040 kept: another model, level, web search or conversation is a new question", Not others.Any(Function(c) pending.Fits("Frage?", "Text", c)))
        Dim path As String = System.IO.Path.Combine(StoragePaths.Root, "wait-session.bin")
        SavedSession.Save(New SavedSession With {.Question = "Frage?", .Selection = "Text", .Pending = pending}, path)
        Dim back = SavedSession.Take(path)
        check("w1040 kept: survives an update", back IsNot Nothing AndAlso back.Pending IsNot Nothing AndAlso back.Pending.Fits("Frage?", "Text", choice) AndAlso back.Pending.RunId = Run1 AndAlso
              back.Pending.ThreadId = "t" AndAlso back.Pending.ConversationId = "c")
        SavedSession.Save(New SavedSession With {.Question = "Frage?"}, path)
        back = SavedSession.Take(path)
        check("w1040 kept: a session without a run", back IsNot Nothing AndAlso back.Pending Is Nothing)
    End Sub

    Private Sub Texts(check As System.Action(Of String, Boolean))
        Dim keys = {"desktop.serverError", "desktop.serverErrorQuestion", "desktop.interrupted", "desktop.interruptedKept", "desktop.stillRunning", "desktop.runGone", "desktop.stopTip", "desktop.keptRefused"}
        For Each key In keys
            Dim values = {"de", "en", "fr", "it"}.Select(Function(lang) UiStrings.GetText(key, lang)).ToArray()
            check("w1040 text " & key & " in four languages", values.Distinct().Count() = 4 AndAlso values.All(Function(v) v.Length > 0 AndAlso v <> key AndAlso Not v.Contains("ß"c)))
        Next
        check("w1040 text: a server fault without a question", HelperClient.StatusFailure(System.Net.HttpStatusCode.InternalServerError, New ClientConfig()).ResourceKey = "desktop.serverError")
        Dim describe = Function(status As Integer) HelperClient.Describe(New HelperFailure("desktop.serverError", status), "it")
        check("w1040 text: the bracket with the number stays in one piece", describe(500).EndsWith("(HTTP" & ChrW(160) & "500)") AndAlso Not describe(0).Contains("HTTP"))
        check("w1040 kept: only a refusal of the question itself is told", {400, 404, 409, 410}.All(Function(s) HelperClient.RefusesKept(New HelperFailure("x", s))) AndAlso
              Not {0, 401, 403, 408, 429, 500, 503}.Any(Function(s) HelperClient.RefusesKept(New HelperFailure("x", s))) AndAlso Not HelperClient.RefusesKept(Nothing))
        ' The clicks themselves and the real style: tools page_check.py (browser without a window).
        Dim style As String = System.Text.Encoding.UTF8.GetString(WebAssets.ReadBytes("desktop.css"))
        check("w1040 page: the stop button reacts to the mouse", style.Contains("body.is-busy #send-button.is-stop:not(:disabled) { opacity: 1; pointer-events: auto; }"))
        check("w1040 page: Cancel of a running sign-in reacts to the mouse", style.Contains("body.is-busy #btn-signin-cancel:not(:disabled) { opacity: 1; pointer-events: auto; }"))
        Dim area As New System.Drawing.Rectangle(0, 40, 1600, 1000)
        check("w1040 height: the content decides, between the own height and the screen", AssistantForm.HeightFor(500, 710, 940) = 710 AndAlso AssistantForm.HeightFor(800, 710, 940) = 800 AndAlso
              AssistantForm.HeightFor(3000, 710, 940) = 940 AndAlso AssistantForm.HeightFor(500, 990, 940) = 990)
        check("w1040 height: moved up only as far as needed, never down", AssistantForm.TopFor(300, 700, area) = 300 AndAlso AssistantForm.TopFor(300, 900, area) = 128 AndAlso
              AssistantForm.TopFor(300, 1030, area) = 46 AndAlso AssistantForm.TopFor(40, 700, area) = 40)
        Dim page As String = System.Text.Encoding.UTF8.GetString(WebAssets.ReadBytes("assistant.js"))
        check("w1040 page: the send button stops a question", page.Contains("ui.post('stop')") AndAlso page.Contains("event.detail > 1") AndAlso page.Contains("stoppable = busy && !!message.stoppable"))
    End Sub
End Module
