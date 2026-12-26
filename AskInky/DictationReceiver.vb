' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: DictationReceiver.vb
' Purpose: 2.1.15 W911 (DARO UID 2225, BUG-13916): receives the person's dictation from the Helper and types it.
' Architecture: Windows native host; long poll on POST /v1/prompter/dictation with Ask Inky's own device sign-in.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Only while the person switched "Diktat empfangen" on. The dictated text is never written to the client log, a file
' or the clipboard; the log gets state words only. Stops at once on "Aus", sign-out, exit or when the Helper ends the
' dictation (phone stopped, signed out, idle).
Friend NotInheritable Class DictationReceiver
    ' State keys (UiStrings "desktop.dictation.<state>"): ready, active, helperOff, signIn, offline
    Public Event StateChanged(state As String)

    Private ReadOnly getConfig As System.Func(Of ClientConfig)
    Private ReadOnly typer As New DictationTyper()
    Private cancel As System.Threading.CancellationTokenSource
    Private loopTask As System.Threading.Tasks.Task
    Private currentState As String = ""

    Private ReadOnly http As System.Net.Http.HttpClient

    ' transport = Nothing: the normal shared Ask Inky client. Only the W911 end-to-end harness passes its own (it
    ' connects to the Helper's LAN address under the Helper's own host name; everything else stays the same).
    Public Sub New(configSource As System.Func(Of ClientConfig), Optional transport As System.Net.Http.HttpClient = Nothing)
        getConfig = configSource
        http = If(transport, HelperClient.Http)
    End Sub

    ' 2.1.16 (BUG-13924): seams for the self-test (fake Helper + fake keyboard). Normal use: the real keyboard.
    Friend Property SendKeys As System.Func(Of DictationPlan, System.Func(Of Boolean), System.Func(Of String), DictationSendResult) =
        New System.Func(Of DictationPlan, System.Func(Of Boolean), System.Func(Of String), DictationSendResult)(AddressOf DictationKeys.Send)
    Friend Property FocusNow As System.Func(Of String) = New System.Func(Of String)(AddressOf DictationKeys.FocusKey)
    ' Pause = modifier held or an Ask Inky window in front (W911 check S3-1); nothing is typed while it lasts.
    Friend Property PausedNow As System.Func(Of Boolean) = New System.Func(Of Boolean)(AddressOf DictationKeys.TypingPaused)
    Friend Property NowMs As System.Func(Of Long) = Function() System.Environment.TickCount64
    ' 2.1.22 W978 round 2 (S2-1): kind of safe line break of the focused field (soft | cell | space).
    Friend Property LineBreakNow As System.Func(Of String) = New System.Func(Of String)(AddressOf DictationKeys.LineBreakKind)
    Friend Property RetryDelayMs As Integer = 300
    Friend Const RetryWindowMs As Integer = 6000            ' S4-4: a waiting rest is typed within 6 s or dropped
    Friend Const MaxQueued As Integer = 64

    ' 2.1.16 (BUG-13924): the rest of a segment whose typing stopped (modifier held, own window, SendInput refused).
    ' Before, it was typed only if the phone sent another update of that segment; after the last (final) update it was
    ' lost silently. S4-5: newer segments that come while one waits are queued behind it (order kept), not dropped.
    Private NotInheritable Class PendingSegment
        Public Session As String
        Public Seg As Integer
        Public Text As String
        Public Final As Boolean
        Public Field As String = ""                         ' window + control when it stopped ("" = not typed yet)
        Public Deadline As Long
    End Class
    Private ReadOnly queue As New System.Collections.Generic.List(Of PendingSegment)()

    Friend Shared Function FieldOf(focusKey As String) As String
        Return DictationTyper.FieldOf(focusKey)
    End Function

    ' 2.1.20 W951 (P43-P010, BUG-16041): the rest of a segment was not typed because another field has the focus now.
    ' Raised once per segment (on the receiver's thread); the dictation window shows a short hint.
    Public Event RestDropped()
    Private lastDroppedKey As String = ""
    Friend Property RestDroppedCount As Integer               ' self-test seam

    Private Sub NoteRestDropped(session As String, seg As Integer, why As String)
        Dim inv As System.Globalization.CultureInfo = System.Globalization.CultureInfo.InvariantCulture
        ClientLog.Write("dictation.seg." & seg.ToString(inv) & ".restDropped." & why)
        Dim key As String = If(session, "") & "#" & seg.ToString(inv)
        If key = lastDroppedKey Then Return
        lastDroppedKey = key
        RestDroppedCount += 1
        RaiseEvent RestDropped()
    End Sub

    Friend ReadOnly Property HasPending As Boolean
        Get
            Return queue.Count > 0
        End Get
    End Property

    Friend ReadOnly Property QueuedCount As Integer
        Get
            Return queue.Count
        End Get
    End Property

    Private Sub DropQueue()
        queue.Clear()
    End Sub

    Public ReadOnly Property Running As Boolean
        Get
            Return cancel IsNot Nothing
        End Get
    End Property

    Public Sub Start()
        If cancel IsNot Nothing Then Return
        cancel = New System.Threading.CancellationTokenSource()
        typer.Reset()
        ResetLedger("")
        Dim token As System.Threading.CancellationToken = cancel.Token
        loopTask = System.Threading.Tasks.Task.Run(Function() RunAsync(token))
        ClientLog.Write("dictation.receiver.on")
    End Sub

    Public Sub [Stop]()
        Dim c As System.Threading.CancellationTokenSource = cancel
        If c Is Nothing Then Return
        cancel = Nothing
        Try
            c.Cancel()
        Catch
        End Try
        typer.Reset()
        ResetLedger("")
        ClientLog.Write("dictation.receiver.off")
    End Sub

    Private Sub SetState(state As String)
        If state = currentState Then Return
        currentState = state
        ClientLog.Write("dictation.state." & state)
        RaiseEvent StateChanged(state)
    End Sub

    Private Shared Function MachineLabel() As String
        Dim name As String = System.Text.RegularExpressions.Regex.Replace(System.Environment.MachineName, "[^\p{L}\p{N} ._-]", "")
        Return If(name.Length > 60, name.Substring(0, 60), name)
    End Function

    ' 2.1.22 W978 (contract section 2): the registration announces "ops-v1" (steps of AI dictation are understood).
    Friend Shared Function RegisterBody() As System.Collections.Generic.Dictionary(Of String, Object)
        Return New System.Collections.Generic.Dictionary(Of String, Object) From {
            {"op", "register"}, {"name", MachineLabel()}, {"kind", "desktop"}, {"features", New String() {"ops-v1"}}}
    End Function

    ' Item3 = the Helper refused this source address for a while (X-RedInk-Refusal SOURCE_TEMPORARILY_BLOCKED, S4-1).
    Private Async Function PostAsync(body As Object, waitSeconds As Integer, token As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.Tuple(Of Integer, String, Boolean))
        Dim config As ClientConfig = getConfig()
        Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(token)
            timeout.CancelAfter(System.TimeSpan.FromSeconds(waitSeconds + 15))
            Using req As System.Net.Http.HttpRequestMessage = HelperClient.CreateRequest(config, System.Net.Http.HttpMethod.Post, "v1/prompter/dictation")
                req.Content = New System.Net.Http.StringContent(System.Text.Json.JsonSerializer.Serialize(body), System.Text.Encoding.UTF8, "application/json")
                Using res As System.Net.Http.HttpResponseMessage = Await http.SendAsync(req, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, timeout.Token)
                    Dim text As String = Await HelperModern.ReadCappedUtf8Async(res.Content, 512 * 1024, timeout.Token)
                    Return System.Tuple.Create(CInt(res.StatusCode), text, HelperClient.IsSourceBlocked(res))
                End Using
            End Using
        End Using
    End Function

    Private Async Function RunAsync(token As System.Threading.CancellationToken) As System.Threading.Tasks.Task
        Dim backoff As Integer = 2
        Dim receiver As String = ""
        Dim cursor As String = ""
        Dim lastSession As String = ""
        Dim problem As Boolean = False
        Try
            While Not token.IsCancellationRequested
                Try
                    If receiver.Length = 0 Then
                        Dim reg = Await PostAsync(RegisterBody(), 0, token)
                        If reg.Item1 <> 200 Then
                            DropQueue()
                            Await WaitForProblemAsync(reg.Item1, reg.Item3, token, backoff)
                            backoff = System.Math.Min(30, backoff * 2)
                            Continue While
                        End If
                        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(reg.Item2)
                            receiver = HelperClient.TextValue(doc.RootElement, "receiver")
                        End Using
                        If Not System.Text.RegularExpressions.Regex.IsMatch(receiver, "^r[A-Za-z0-9_-]{24}$") Then Throw New HelperFailure("desktop.invalidResponse")
                        ' 2.1.16 (BUG-13924): the cursor is kept. The Helper hands a NEW receiver only text newer than
                        ' the moment it registered; with the old cursor of the same dictation it gets everything after
                        ' what was typed, so a short break (410, network) no longer drops the text that came meanwhile.
                        SetState("ready")
                        backoff = 2
                    End If
                    If queue.Count > 0 Then
                        Await System.Threading.Tasks.Task.Delay(RetryDelayMs, token)
                        If RetryPending(token) Then Continue While   ' rest still waiting (pause): no long poll yet, max 6 s
                    End If
                    Dim res = Await PostAsync(New System.Collections.Generic.Dictionary(Of String, Object) From {
                        {"op", "poll"}, {"receiver", receiver}, {"cursor", cursor}}, 25, token)
                    If res.Item1 = 410 Then
                        ClientLog.Write("dictation.receiver.reregister.410")
                        receiver = ""                             ' Helper forgot this receiver (restart, idle): register again
                        Continue While
                    End If
                    If res.Item1 <> 200 Then
                        ClientLog.Write("dictation.receiver.reregister." & res.Item1.ToString(System.Globalization.CultureInfo.InvariantCulture))
                        receiver = ""
                        DropQueue()                               ' S4-4: no rest is typed after a longer break
                        Await WaitForProblemAsync(res.Item1, res.Item3, token, backoff)
                        backoff = System.Math.Min(30, backoff * 2)
                        Continue While
                    End If
                    backoff = 2
                    Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(res.Item2)
                        Dim root As System.Text.Json.JsonElement = doc.RootElement
                        Dim state As String = HelperClient.TextValue(root, "state")
                        cursor = HelperClient.TextValue(root, "cursor")
                        If Not System.Text.RegularExpressions.Regex.IsMatch(cursor, "^(s[0-9a-f]{16}:[0-9]{1,9})?$") Then cursor = ""
                        If state = "active" Then
                            Dim session As String = HelperClient.TextValue(root, "session")
                            If session <> lastSession Then typer.Reset() : DropQueue() : ResetLedger(session)
                            lastSession = session
                            SetState("active")
                            Dim segments As System.Text.Json.JsonElement
                            If root.TryGetProperty("segments", segments) AndAlso segments.ValueKind = System.Text.Json.JsonValueKind.Array Then
                                For Each item As System.Text.Json.JsonElement In segments.EnumerateArray()
                                    If token.IsCancellationRequested Then Exit For
                                    TypeSegment(session, item, token)
                                Next
                            End If
                        Else
                            If state = "stopped" OrElse lastSession.Length > 0 Then typer.Reset() : DropQueue() : ResetLedger("")
                            lastSession = ""
                            SetState("ready")
                        End If
                    End Using
                Catch ex As System.OperationCanceledException When token.IsCancellationRequested
                    Exit While
                Catch ex As System.Exception
                    ' Never the text: only the kind of problem.
                    ClientLog.Write("dictation.receiver.problem " & ex.GetType().Name)
                    receiver = ""
                    DropQueue()
                    problem = True
                End Try
                If problem Then
                    problem = False
                    SetState("offline")
                    Try
                        Await System.Threading.Tasks.Task.Delay(backoff * 1000, token)
                    Catch ex As System.OperationCanceledException
                        Exit While
                    End Try
                    backoff = System.Math.Min(30, backoff * 2)
                End If
            End While
        Catch ex As System.Exception
            ClientLog.Write("dictation.receiver.ended " & ex.GetType().Name)
        End Try
        If receiver.Length > 0 Then
            Try
                Using quick As New System.Threading.CancellationTokenSource(System.TimeSpan.FromSeconds(3))
                    Await PostAsync(New System.Collections.Generic.Dictionary(Of String, Object) From {{"op", "unregister"}, {"receiver", receiver}}, 0, quick.Token)
                End Using
            Catch ex As System.Exception
                ClientLog.Write("dictation.receiver.unregister.failed " & ex.GetType().Name)
            End Try
        End If
        typer.Reset()
        DropQueue()
        currentState = ""
        RaiseEvent StateChanged("off")
    End Function

    ' Round 2: limit in code points like the Helper (S3-5); Enter only with the person's option (S2-1); "Aus" stops
    ' between two batches and drops the rest (S3-4); modifier and focus checked before every batch (S3-2, S3-3).
    Private Sub TypeSegment(session As String, item As System.Text.Json.JsonElement, token As System.Threading.CancellationToken)
        If item.ValueKind <> System.Text.Json.JsonValueKind.Object OrElse token.IsCancellationRequested Then Return
        Dim segValue As System.Text.Json.JsonElement
        Dim seg As Integer
        If Not item.TryGetProperty("seg", segValue) OrElse Not segValue.TryGetInt32(seg) OrElse seg < 1 Then Return
        ' 2.1.22 W978 (ops-v1): a final AI segment with "steps" -> the steps in order, "text" is only the fallback for
        ' receivers without ops-v1 (contract section 3).
        Dim stepsValue As System.Text.Json.JsonElement
        If item.TryGetProperty("steps", stepsValue) AndAlso stepsValue.ValueKind = System.Text.Json.JsonValueKind.Array Then
            TypeSteps(session, seg, stepsValue, token)
            Return
        End If
        Dim text As String = HelperClient.TextValue(item, "text")
        If DictationTyper.CodePoints(text) > DictationTyper.MaxCodePoints Then
            ClientLog.Write("dictation.segment.tooLong")
            Return
        End If
        TypeText(session, seg, text, HelperClient.IsTrue(item, "final"), token)
    End Sub

    ' One update of one segment. A newer update of a waiting segment replaces its text; any other segment that comes
    ' while one waits is queued behind it (S4-5), so the order stays right and nothing older is dropped.
    Private Sub TypeText(session As String, seg As Integer, text As String, isFinal As Boolean, token As System.Threading.CancellationToken)
        Dim found As PendingSegment = queue.Find(Function(q) q.Session = session AndAlso q.Seg = seg)
        If found IsNot Nothing Then
            found.Text = text
            found.Final = isFinal
        ElseIf queue.Count > 0 Then
            If queue.Count >= MaxQueued Then
                queue.RemoveAt(0)
                ClientLog.Write("dictation.retry.dropped.full")
            End If
            queue.Add(New PendingSegment With {.Session = session, .Seg = seg, .Text = text, .Final = isFinal,
                                               .Deadline = NowMs.Invoke() + RetryWindowMs})
            ClientLog.Write("dictation.retry.queued")
        Else
            TypeOne(session, seg, text, isFinal, Nothing, token)
            Return
        End If
        Flush(token)
    End Sub

    ' Types one segment update. The log line has numbers only (segment, final, keys), never the text.
    ' Returns False when its typing stopped and the rest now waits at the front of the queue.
    Private Function TypeOne(session As String, seg As Integer, text As String, isFinal As Boolean, waiting As PendingSegment,
                             token As System.Threading.CancellationToken) As Boolean
        Dim config As ClientConfig = getConfig()
        Dim enter As Boolean = config IsNot Nothing AndAlso config.DictationEnter
        Dim focus As String = FocusNow.Invoke()
        Dim plan As DictationPlan = typer.Plan(session, seg, text, isFinal, focus, enter)
        Dim inv As System.Globalization.CultureInfo = System.Globalization.CultureInfo.InvariantCulture
        If plan.Dropped Then
            ' W951: the field changed since this segment started typing: its rest is not typed in the new field.
            typer.Commit(plan)
            NoteRestDropped(session, seg, "plan")
            Return True
        End If
        If plan.Seg < 0 Then
            ClientLog.Write("dictation.seg." & seg.ToString(inv) & ".skipped")
            Return True
        End If
        Dim result As DictationSendResult = SendKeys.Invoke(plan, Function() token.IsCancellationRequested, FocusNow)
        ' 2.1.22 W978 round 2 (S3-2): text typed without steps is not in the step bookkeeping -> it starts again empty
        ' (a later delete/undo/case/cursor step never counts over it).
        If result.Complete OrElse result.UnitsDone > 0 OrElse result.BackspacesDone > 0 Then ResetLedger(session)
        ClientLog.Write("dictation.seg." & seg.ToString(inv) & If(isFinal, ".final", "") & " bs=" & plan.Backspaces.ToString(inv) &
                        " units=" & plan.Text.Length.ToString(inv) & " " & If(result.Complete, "ok", "stopped." & result.Reason))
        If result.Complete Then
            typer.Commit(plan)
            Return True
        End If
        If token.IsCancellationRequested Then Return True
        ' W951: "started" = some text of this segment is already in a field (earlier updates or this one).
        Dim started As Boolean = plan.Typed.Length > 0 OrElse result.UnitsDone > 0 OrElse result.BackspacesDone > 0
        If result.Reason = "focus" AndAlso started Then
            ' Another field has the focus now: the rest is not typed there (it would land in the wrong place). The
            ' segment is closed; the next segment follows the cursor.
            typer.CommitPartial(plan, result.BackspacesDone, result.UnitsDone, dropRest:=True)
            NoteRestDropped(session, seg, "focus")
            Return True
        End If
        ' W951 round 2 (F3): only an input of the person protects everything typed so far; after a stop without it
        ' (SendInput partial, modifier, own window) the retry may finish the correction exactly.
        typer.CommitPartial(plan, result.BackspacesDone, result.UnitsDone, protectAll:=(result.Reason = "input"))
        Dim entry As PendingSegment = If(waiting, New PendingSegment With {.Session = session, .Seg = seg, .Text = text,
                                                                            .Final = isFinal, .Deadline = NowMs.Invoke() + RetryWindowMs})
        ' Started: the rest may only go into the same field. Not started yet (nothing of it typed anywhere): it follows
        ' the cursor when it is typed (W951, like a new segment).
        entry.Field = If(started, FieldOf(plan.NextFocus), "")
        queue.Insert(0, entry)
        Return False
    End Function

    ' Types what waits, oldest first: only while no pause (modifier, own window) and in the field where it stopped;
    ' a rest older than RetryWindowMs is dropped (S4-4, logged, never typed later). True while something still waits.
    Private Function Flush(token As System.Threading.CancellationToken) As Boolean
        While queue.Count > 0 AndAlso Not token.IsCancellationRequested
            Dim p As PendingSegment = queue(0)
            If NowMs.Invoke() > p.Deadline Then
                queue.RemoveAt(0)
                ClientLog.Write("dictation.retry.gaveUp")
                Continue While
            End If
            If PausedNow.Invoke() Then Return True
            If p.Field.Length > 0 AndAlso FieldOf(FocusNow.Invoke()) <> p.Field Then
                queue.RemoveAt(0)
                ClientLog.Write("dictation.retry.dropped.focus")
                typer.MarkDropped(p.Session, p.Seg)          ' W951: later updates of it are not typed either
                NoteRestDropped(p.Session, p.Seg, "retry")
                Continue While
            End If
            queue.RemoveAt(0)
            If Not TypeOne(p.Session, p.Seg, p.Text, p.Final, p, token) Then Return True
        End While
        Return queue.Count > 0
    End Function

    ' BUG-13924: the loop calls this every RetryDelayMs while something waits. True while a rest still waits.
    Friend Function RetryPending(token As System.Threading.CancellationToken) As Boolean
        If token.IsCancellationRequested Then Return False
        Return Flush(token)
    End Function
    ' ---- 2.1.22 W978 (BUG-16490, contract receiver-ops.md "ops-v1"): steps of a final AI segment.
    ' What this receiver typed in the current dictation and field (destructive ops act only on that).
    Private ledger As New DictationLedger()

    Friend ReadOnly Property LedgerForTest As DictationLedger              ' self-test seam
        Get
            Return ledger
        End Get
    End Property

    Private Sub ResetLedger(session As String)
        ledger = New DictationLedger With {.Session = If(session, "")}
    End Sub

    ' Executes the steps IN ORDER, each as its own small plan through the same SendKeys path as dictated text (pause,
    ' field and "Aus" checks before every batch). A skipped step (unknown op, not our text, cursor moved) changes
    ' nothing; a step that stops halfway (other field, modifier held too long, Windows refused keys) ends the segment and
    ' the bookkeeping starts again (never a blind retry). The log has op names, counts and outcomes only, never text.
    Private Sub TypeSteps(session As String, seg As Integer, stepsValue As System.Text.Json.JsonElement, token As System.Threading.CancellationToken)
        Dim inv As System.Globalization.CultureInfo = System.Globalization.CultureInfo.InvariantCulture
        Dim tag As String = "dictation.seg." & seg.ToString(inv) & ".steps"
        If typer.IsClosed(session, seg) Then                                 ' a segment is executed once (section 5.4)
            ClientLog.Write(tag & ".skipped")
            Return
        End If
        If queue.Count > 0 Then
            Flush(token)
            If queue.Count > 0 Then
                ClientLog.Write("dictation.retry.dropped.steps")             ' an older rest never comes after newer steps
                DropQueue()
            End If
        End If
        Dim skipped As Integer
        Dim steps As System.Collections.Generic.List(Of DictationStep) = DictationOps.ParseSteps(stepsValue, skipped)
        Dim config As ClientConfig = getConfig()
        Dim enterSends As Boolean = config IsNot Nothing AndAlso config.DictationEnter
        Dim lineBreak As String = Nothing                                     ' read once, when the first line break comes
        Dim start As String = FocusNow.Invoke()
        Dim field As String = FieldOf(start)
        If ledger.Session <> session Then ResetLedger(session)
        If ledger.FieldKey.Length > 0 AndAlso FieldOf(ledger.FieldKey) <> field Then
            ledger.Clear()                                                  ' another field: nothing typed before is ours there
            ledger.FieldKey = ""
        End If
        Dim previousNeedsSpace As Boolean = typer.PreviousNeedsSpace(session, start)
        Dim done As Integer = 0, skips As Integer = skipped
        For Each s As DictationStep In steps
            If token.IsCancellationRequested Then Exit For
            Dim now As String = FocusNow.Invoke()
            If FieldOf(now) <> field Then
                NoteRestDropped(session, seg, "steps")                       ' the rest never goes into the new field
                ResetLedger(session)
                Exit For
            End If
            Dim plan As New DictationPlan With {.Session = session, .Seg = seg, .Enter = enterSends, .NextFocus = now}
            Dim after As DictationLedger = Nothing
            Dim name As String = If(s.Kind = "text", "text", s.Op)
            If lineBreak Is Nothing AndAlso (s.Op = "newLine" OrElse s.Op = "paragraph") Then
                lineBreak = If(enterSends, DictationOps.ChordEnter, LineBreakNow.Invoke())
                If Not enterSends Then ClientLog.Write(tag & ".lineBreak." & lineBreak)
            End If
            Dim baseReset As Boolean
            Dim why As String = DictationOps.PlanStep(s, seg, ledger, now, If(lineBreak, DictationOps.LineSpace), previousNeedsSpace, plan, after, baseReset)
            If baseReset Then ClientLog.Write(tag & ".ledger.reset")
            If why.Length > 0 Then
                ClientLog.Write(tag & "." & name & ".skipped." & why)
                skips += 1
                Continue For
            End If
            Dim result As DictationSendResult = SendKeys.Invoke(plan, Function() token.IsCancellationRequested, FocusNow)
            If Not result.Complete Then
                ClientLog.Write(tag & "." & name & ".stopped." & result.Reason)
                If result.Reason = "focus" Then NoteRestDropped(session, seg, "steps")
                ResetLedger(session)                                        ' unsure where the cursor is: nothing is ours any more
                Exit For
            End If
            ' W978 round 2 (S1-1): the person typed or clicked while our keys went out -> where the cursor is now is not
            ' known: nothing typed so far stays deletable (the input is never "laundered" into the stored key).
            Dim afterKey As String = FocusNow.Invoke()
            If afterKey <> plan.NextFocus Then
                after.Clear()
                ClientLog.Write(tag & ".ledger.inputDuringSend")
            End If
            ledger = after
            ledger.Session = session
            ledger.FieldKey = afterKey
            previousNeedsSpace = False
            done += 1
        Next
        DictationOps.EndSegment(ledger)
        ClientLog.Write(tag & " done=" & done.ToString(inv) & " skipped=" & skips.ToString(inv))
        typer.CommitExternal(session, seg, If(ledger.Moved, "", ledger.Text()), FocusNow.Invoke())
    End Sub

    ' Self-test entry: one poll answer as the loop handles it.
    Friend Sub HandleSegmentsForTest(session As String, json As String)
        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(json)
            For Each item As System.Text.Json.JsonElement In doc.RootElement.EnumerateArray()
                TypeSegment(session, item, System.Threading.CancellationToken.None)
            Next
        End Using
    End Sub

    ' S4-1 (like W914 S4-1): a source address the Helper blocks for a while is "offline", not "sign in again".
    Friend Shared Function ProblemState(status As Integer, sourceBlocked As Boolean) As String
        If sourceBlocked Then Return "offline"
        Select Case status
            Case 404 : Return "helperOff"
            Case 401, 402, 403 : Return "signIn"
            Case Else : Return "offline"
        End Select
    End Function

    Private Async Function WaitForProblemAsync(status As Integer, sourceBlocked As Boolean, token As System.Threading.CancellationToken, backoff As Integer) As System.Threading.Tasks.Task
        If sourceBlocked Then
            SetState(ProblemState(status, True))
            ClientLog.Write("dictation.receiver.sourceBlocked")
            Await System.Threading.Tasks.Task.Delay(60000, token)
            Return
        End If
        Select Case status
            Case 404
                SetState("helperOff")          ' dictation (or the Prompter) switched off in the Helper
                Await System.Threading.Tasks.Task.Delay(60000, token)
            Case 401, 402, 403
                SetState("signIn")
                Await System.Threading.Tasks.Task.Delay(60000, token)
            Case 429
                SetState("offline")
                Await System.Threading.Tasks.Task.Delay(10000, token)
            Case Else
                SetState("offline")
                Await System.Threading.Tasks.Task.Delay(System.Math.Min(30, backoff) * 1000, token)
        End Select
    End Function
End Class
