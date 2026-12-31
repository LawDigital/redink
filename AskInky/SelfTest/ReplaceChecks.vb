' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.30 (W1040 check round 8): the one rule of "Ersetzen" (ReplaceRule.vb). No window, no key, no clipboard.
Imports AskInky

Partial Module Program
    ' A marked text as the program itself tells it.
    Private Function Told(Optional text As String = "Wort", Optional place As String = "n/10/4", Optional field As String = "10:20", Optional id As String = "42.7", Optional window As Integer = 10) As SelectionResult
        Return New SelectionResult With {.SourceWindow = New System.IntPtr(window), .Field = field, .ElementId = id, .Text = text, .Place = place, .Method = "uia"}
    End Function

    ' A marked cell; text = what the copy command gives.
    Private Function Cell(Optional copied As String = "alt" & vbCrLf, Optional id As String = "42.9.1", Optional method As String = "clipboard") As SelectionResult
        Return New SelectionResult With {.SourceWindow = New System.IntPtr(10), .Field = "10:20", .ElementId = id, .Text = copied, .InCell = True, .Method = method}
    End Function

    ' Text only from the copy command, the program says "nothing marked" and always names the same place.
    Private Function Hidden(Optional place As String = "n/0/0") As SelectionResult
        Dim r = Told(place:=place) : r.NothingSelected = True : r.Method = "clipboard"
        Return r
    End Function

    Private Function Rule(before As SelectionResult, now As SelectionResult, wanted As PasteOutcome, Optional answer As String = "neu") As Boolean
        Return ReplaceRule.Decide(before, now, answer) = wanted
    End Function

    ' 2.1.37: one chain from the reading to the paste command. No real window, no real input, own clock. The message of Windows never comes,
    ' except where CameToFront is called.
    Private Function Watched(Optional window As Integer = 10) As SelectionResult
        Dim r = Told(window:=window) : r.Alone = True
        Return r
    End Function

    Private Sub SourceWatchChecks()
        Dim front = SourceWatch.FrontWindow, program = SourceWatch.ProgramOf, open = SourceWatch.IsOpen, clock = SourceWatch.Clock, pause = SourceWatch.Pause, own = SourceWatch.OwnProgram, input = LastInput.At, pointer = LastInput.Pointer, button = LastInput.ButtonUsed
        Dim ours As New System.IntPtr(99), other As New System.IntPtr(77), page As New System.IntPtr(10), sibling As New System.IntPtr(11)
        Try
            SourceWatch.ProgramOf = Function(w) If(w = page OrElse w = sibling, 5UI, CUInt(w.ToInt64()))      ' two windows of one program
            SourceWatch.OwnProgram = Function() 99UI
            LastInput.At = Function() 0L
            LastInput.Pointer = Function() 0L
            LastInput.ButtonUsed = Function() False

            Dim chain As New FrontChain(5UI, 99UI, 0, 0)
            For t As Long = 50 To 2000 Step 50 : chain.See(99UI, 0, t, t) : Next
            Check("watch: an unbroken chain without the source is the proof", chain.Doubt(2050) = "" AndAlso chain.Doubt(2300) = "" AndAlso chain.Doubt(2301) = "gap")
            chain.See(99UI, 0, 2400, 2400)
            Check("watch: a gap is never healed by later looks", chain.Doubt(2400) = "gap")
            Dim still1 As New FrontChain(5UI, 99UI, 0, 1000), still2 As New FrontChain(5UI, 99UI, 0, 1000), still3 As New FrontChain(5UI, 99UI, 0, 1000)
            still1.See(99UI, 0, 2000, 2000, Function() 900L) : still2.See(99UI, 0, 2000, 2000, Function() 990L) : still3.See(99UI, 0, 2000, 2000, Function() -1L)
            Check("watch: a gap after the last input of all is harmless; an input in it, too close to it or not told is not", still1.Doubt(2000) = "" AndAlso still2.Doubt(2000) = "gap" AndAlso still3.Doubt(2000) = "gap")
            Dim blind As New FrontChain(5UI, 99UI, 0, 0)
            For t As Long = 50 To 400 Step 50 : blind.See(0UI, 0, t, t) : Next
            Check("watch: Windows names no window -> no look, so a gap", blind.Doubt(400) = "gap")
            Dim held As New FrontChain(5UI, 99UI, 0, 0)
            held.See(99UI, 0, 200, 250) : held.See(99UI, 0, 300, 501)
            Check("watch: held up in the middle of a look -> a gap", held.Doubt(501) = "gap")
            Dim stuck As New FrontChain(5UI, 99UI, 0, 0)
            For t As Long = 50 To 15050 Step 50 : stuck.See(5UI, 0, t, t) : Next
            Check("watch: a reading without an end is no proof, the looks end", stuck.Doubt(15050) = "gap")
            Dim message As New FrontChain(5UI, 99UI, 0, 0)
            message.CameToFront() : message.See(99UI, 0, 50, 50)
            Dim early As Boolean = message.Doubt(60) = ""
            message.CameToFront()
            Check("watch: the message of Windows is a visit only after Ask Inky was in front", early AndAlso message.Doubt(60) = "visited")

            ' the time of the last input
            Dim last As Long = 100, clockNow As Long = 5000
            SourceWatch.Clock = Function() clockNow
            LastInput.At = Function() last
            Dim n0 As Integer = LastInput.Look()
            last = 200 : Dim n1 As Integer = LastInput.Look()
            Check("input: every new time counts once", n1 = n0 + 1 AndAlso LastInput.Look() = n1)
            LastInput.BeginOwn() : last = 5005 : clockNow = 5010 : LastInput.EndOwn()
            Dim n2 As Integer = LastInput.Look()
            last = 5041 : Dim n3 As Integer = LastInput.Look()
            Check("input: our own copy command does not count, an input after it does", n2 = n1 AndAlso n3 = n2 + 1)
            last = 5990 : clockNow = 6000 : LastInput.BeginOwn() : last = 6001 : LastInput.EndOwn()
            Check("input: one right before our own copy command is not hidden by it", LastInput.Look() = n3 + 1)
            last = -1
            Check("input: Windows does not tell -> counts each time", LastInput.Look() = n3 + 2 AndAlso LastInput.Look() = n3 + 3)
            ' movement and buttons
            Dim spot As Long = 1, pressed As Boolean = False
            LastInput.Pointer = Function() spot
            LastInput.ButtonUsed = Function()
                                       Dim was As Boolean = pressed
                                       pressed = False
                                       Return was
                                   End Function
            last = 7000 : spot = 2 : Dim m0 As Integer = LastInput.Look(), a0 As Integer = LastInput.LookAll()
            last = 7100 : spot = 3
            Check("input: a movement alone is no use of key or button, but the mark is read again", LastInput.Look() = m0 AndAlso LastInput.LookAll() = a0 + 1)
            last = 7200
            Check("input: a new time without a new place of the pointer (key, wheel) counts", LastInput.Look() = m0 + 1)
            last = 7300 : spot = 4 : pressed = True
            Check("input: a movement with a mouse button counts, once", LastInput.Look() = m0 + 2 AndAlso LastInput.Look() = m0 + 2)
            pressed = True
            Check("input: a mouse button counts even when the time was read just before it", LastInput.Look() = m0 + 3)
            last = 7400 : spot = -1 : Dim m4 As Integer = LastInput.Look()
            last = 7500 : spot = 5
            Check("input: Windows does not tell the place -> no movement", m4 = m0 + 4 AndAlso LastInput.Look() = m0 + 5)
            Dim turn As Integer = 0, start As Long = 7600
            LastInput.At = Function() start + System.Math.Min(turn, 1)
            LastInput.Pointer = Function()
                                    turn += 1
                                    Return 11
                                End Function
            Dim m6 As Integer = LastInput.Look()
            Check("input: time and place are taken from the same moment, the end of a movement is no key", m6 = m0 + 5 AndAlso LastInput.Look() = m6)
            LastInput.At = Function() last
            LastInput.Pointer = Function() 0L
            last = clockNow - 200
            Dim still As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
            LastInput.QuietAsync(120, 1000).Wait()
            Dim atOnce As Boolean = still.ElapsedMilliseconds < 900       ' the limit is 1000
            SourceWatch.Clock = Function() System.Threading.Interlocked.Add(clockNow, 50)
            LastInput.At = Function() clockNow
            Check("input: the wait for quiet ends at once when it is quiet, and at its limit when it is not", atOnce AndAlso LastInput.QuietAsync(120, 1000).Wait(60000))
            LastInput.Pointer = Function() clockNow
            Dim before As Long = clockNow
            Check("input: a moving hand is not waited for up to the limit", LastInput.QuietAsync(120, 100000).Wait(60000) AndAlso clockNow - before < 2000)
            LastInput.Pointer = Function() 0L
            LastInput.At = Function() 0L

            ' the real thread from the reading to the paste: 60 looks, Ask Inky in front from look 10, the click at look 40 (source in front from 44)
            Dim usual As System.Func(Of Integer, System.IntPtr) = Function(n) If(n < 10 OrElse n >= 44, page, ours)
            Dim calm As System.Func(Of Integer, Integer) = Function(n) 50
            Dim nothingPressed As System.Func(Of Integer, Boolean) = Function(n) False
            Check("watch: nobody was in the source, nobody pressed anything -> written", Looked(usual, calm, nothingPressed) = "written")
            Check("watch: other programs in front are no visit", Looked(Function(n) If(n > 15 AndAlso n < 35 AndAlso n Mod 7 = 0, other, usual(n)), calm, nothingPressed) = "written")
            Check("watch: typing in Ask Inky is no visit", Looked(usual, calm, Function(n) n > 12 AndAlso n < 40) = "written")
            Check("watch S2 of 2.1.35: the person was in the source, no event came -> not written", Looked(Function(n) If(n >= 20 AndAlso n < 24, page, usual(n)), calm, nothingPressed) = "click")
            Check("watch: the same with another window of the source program", Looked(Function(n) If(n = 20, sibling, usual(n)), calm, nothingPressed) = "click")
            Check("watch X1: an input during the reading -> not written", Looked(usual, calm, Function(n) n = 5) = "click" AndAlso Looked(usual, calm, Function(n) n = 10) = "click")
            Check("watch X2, X3, Y1: an input during the writing -> not written", Looked(usual, calm, Function(n) n = 42) = "paste" AndAlso Looked(usual, calm, Function(n) n = 44) = "paste" AndAlso Looked(usual, calm, Function(n) n = 50) = "paste")
            Check("watch: held up in between, somebody moved or typed meanwhile -> not written", Looked(usual, Function(n) If(n = 30, 400, 50), Function(n) n = 31) = "click" AndAlso
                  Looked(usual, Function(n) If(n = 30, 400, 50), nothingPressed, movedAt:=Function(n) n = 31) = "click")
            Check("watch: held up while reading or writing and somebody moved the mouse -> not written", Looked(usual, Function(n) If(n = 5, 400, 50), nothingPressed, movedAt:=Function(n) n = 6) = "click" AndAlso
                  Looked(usual, Function(n) If(n = 50, 400, 50), nothingPressed, movedAt:=Function(n) n = 51) = "paste")
            Check("watch: held up, but no input at all since before -> written", Looked(usual, Function(n) If(n = 5, 400, 50), nothingPressed) = "written" AndAlso
                  Looked(usual, Function(n) If(n = 30, 4000, 50), nothingPressed) = "written" AndAlso Looked(usual, Function(n) If(n = 50, 400, 50), nothingPressed) = "written")
            Dim unnamed As System.Func(Of Integer, System.IntPtr) = Function(n) If(n >= 20 AndAlso n < 30, System.IntPtr.Zero, usual(n))
            Check("watch: Windows named no window for a while -> not written after an input, written without one", Looked(unnamed, calm, Function(n) n >= 24 AndAlso n < 30) = "click" AndAlso Looked(unnamed, calm, nothingPressed) = "written")
            Check("watch: the mouse moves all the time -> written", Looked(usual, calm, nothingPressed, movedAt:=Function(n) True) = "written")
            Check("watch: the mouse moves and a button is pressed while Ask Inky reads or writes -> not written", Looked(usual, calm, nothingPressed, movedAt:=Function(n) True, buttonAt:=Function(n) n = 5) = "click" AndAlso
                  Looked(usual, calm, nothingPressed, movedAt:=Function(n) True, buttonAt:=Function(n) n = 45) = "paste")
            Dim askedAt As New System.Collections.Concurrent.ConcurrentBag(Of Integer)()
            Check("watch: the click on the button itself does not count, and in between no button is asked for", Looked(usual, calm, nothingPressed, movedAt:=Function(n) True, buttonAt:=Function(n) n = 40, askedAt:=askedAt) = "written" AndAlso
                  askedAt.Count > 10 AndAlso Not System.Linq.Enumerable.Any(askedAt, Function(n) n > 11 AndAlso n < 40))
            Check("watch: looking failed -> not written", Looked(Function(n)
                                                                     If n = 20 AndAlso System.Threading.Thread.CurrentThread.Name = "SourceWatch" Then Throw New System.InvalidOperationException("test")
                                                                     Return usual(n)
                                                                 End Function, calm, nothingPressed) = "click")
            Check("watch Y4: another program in front while Ask Inky reads or writes -> not written, the looks end", Looked(Function(n) If(n = 5, other, usual(n)), calm, nothingPressed) = "click" AndAlso
                  Looked(Function(n) If(n = 50, other, usual(n)), calm, nothingPressed) = "paste")
            Check("watch: the question window was closed -> not written", Looked(usual, calm, nothingPressed, closedAt:=20) = "click")

            ' who is watched
            Dim now As Long = 1000
            SourceWatch.Clock = Function() System.Threading.Volatile.Read(now)
            SourceWatch.FrontWindow = Function() ours
            SourceWatch.Pause = Sub() System.Threading.Thread.Sleep(1)
            SourceWatch.IsOpen = Function(w) True
            Dim gone = Watched(window:=0) : SourceWatch.Begin(gone) : SourceWatch.Opened(gone, ours)
            Check("watch: the program of the source is not known, or nobody watched -> no proof", SourceWatch.WasThere(gone) AndAlso SourceWatch.WasThere(Watched()))
            Dim withNeighbours = Told() : SourceWatch.Begin(withNeighbours) : SourceWatch.Opened(withNeighbours, ours)
            Check("watch: text with neighbours is not watched any longer", withNeighbours.Watch Is Nothing)
            Dim retry = Watched() : SourceWatch.Begin(retry) : SourceWatch.Opened(retry, ours)
            Dim first As Boolean = Not SourceWatch.WasThere(retry)
            SourceWatch.Finish(retry, False)
            Dim second As Boolean = Not SourceWatch.WasThere(retry)
            SourceWatch.Finish(retry, True)
            Check("watch: nothing was written -> a second click may write; the proof is good for one paste", first AndAlso second AndAlso SourceWatch.WasThere(retry))
            Dim event1 = Watched() : SourceWatch.Begin(event1) : SourceWatch.Opened(event1, ours) : System.Threading.Thread.Sleep(200) : SourceWatch.CameToFront(sibling)
            Check("watch: the event counts too, for every window of the source program", SourceWatch.WasThere(event1))
        Finally
            SourceWatch.Opened(Nothing, ours)
            System.Threading.Thread.Sleep(120)                     ' the last thread sees that it is no longer asked
            SourceWatch.FrontWindow = front : SourceWatch.ProgramOf = program : SourceWatch.IsOpen = open : SourceWatch.Clock = clock : SourceWatch.Pause = pause : SourceWatch.OwnProgram = own : LastInput.At = input : LastInput.Pointer = pointer : LastInput.ButtonUsed = button
        End Try
    End Sub

    ' Runs the real watching thread with a clock of its own through one reading, one question and one paste. "written" = proven to the end,
    ' "click" = refused at the click (look 40), "paste" = refused right before the paste command (look 60).
    Private Function Looked(frontAt As System.Func(Of Integer, System.IntPtr), pauseAt As System.Func(Of Integer, Integer), pressedAt As System.Func(Of Integer, Boolean), Optional closedAt As Integer = 0,
                            Optional movedAt As System.Func(Of Integer, Boolean) = Nothing, Optional buttonAt As System.Func(Of Integer, Boolean) = Nothing,
                            Optional askedAt As System.Collections.Concurrent.ConcurrentBag(Of Integer) = Nothing) As String
        Dim now As Long = 5000, step1 As Integer = 1
        Dim opened As New System.Threading.ManualResetEventSlim(False), atClick As New System.Threading.ManualResetEventSlim(False), clicked As New System.Threading.ManualResetEventSlim(False), atEnd As New System.Threading.ManualResetEventSlim(False), ended As New System.Threading.ManualResetEventSlim(False)
        Dim ours As New System.IntPtr(99)
        SourceWatch.Clock = Function() System.Threading.Volatile.Read(now)
        SourceWatch.IsOpen = Function(w) closedAt = 0 OrElse System.Threading.Volatile.Read(step1) < closedAt
        SourceWatch.FrontWindow = Function() frontAt(System.Threading.Volatile.Read(step1))
        Dim lastAt As Long = 0, spot As Long = 1, buttonSeen As Integer = 0
        LastInput.At = Function()
                           Dim n As Integer = System.Threading.Volatile.Read(step1)
                           If pressedAt(n) OrElse (movedAt IsNot Nothing AndAlso movedAt(n)) Then System.Threading.Volatile.Write(lastAt, System.Threading.Volatile.Read(now))
                           Return System.Threading.Volatile.Read(lastAt)
                       End Function
        LastInput.Pointer = Function()
                                Dim n As Integer = System.Threading.Volatile.Read(step1)
                                If movedAt IsNot Nothing AndAlso movedAt(n) Then System.Threading.Volatile.Write(spot, CLng(n) + 1000)
                                Return System.Threading.Volatile.Read(spot)
                            End Function
        LastInput.ButtonUsed = Function()                           ' each press is told once, like Windows does
                                   Dim n As Integer = System.Threading.Volatile.Read(step1)
                                   If askedAt IsNot Nothing Then askedAt.Add(n)
                                   Return buttonAt IsNot Nothing AndAlso buttonAt(n) AndAlso System.Threading.Interlocked.Exchange(buttonSeen, n) <> n
                               End Function
        SourceWatch.Pause = Sub()                                   ' the time goes on; at the click and at the end the thread waits for the test
                                System.Threading.Interlocked.Add(now, pauseAt(step1))
                                Dim n As Integer = System.Threading.Interlocked.Increment(step1)
                                If n = 10 Then opened.Wait(10000)
                                If n = 40 Then atClick.Set() : clicked.Wait(10000)
                                If n = 60 Then atEnd.Set() : ended.Wait(10000)
                            End Sub
        Dim source = Watched()
        SourceWatch.Begin(source)
        SourceWatch.Opened(source, ours) : opened.Set()
        Try
            ' a thread that ended early never comes to look 40 or 60: the time goes on without it
            If Not Waited(atClick, source) Then System.Threading.Interlocked.Add(now, 1000)
            System.Threading.Volatile.Write(lastAt, System.Threading.Volatile.Read(now))      ' the click is an input too
            If SourceWatch.WasThere(source) Then Return "click"
            clicked.Set()
            If Not Waited(atEnd, source) Then System.Threading.Interlocked.Add(now, 1000)
            Return If(SourceWatch.Proven(source, "paste"), "written", "paste")
        Finally
            SourceWatch.Finish(source, True)
            clicked.Set() : ended.Set()
        End Try
    End Function

    Private Function Waited(point As System.Threading.ManualResetEventSlim, source As SelectionResult) As Boolean
        Dim watch As System.Diagnostics.Stopwatch = System.Diagnostics.Stopwatch.StartNew()
        Do While watch.ElapsedMilliseconds < 3000
            If point.Wait(20) Then Return True
            If source.Watch.Lost Then Return False
        Loop
        Return False
    End Function

    ' All program files of Ask Inky for Windows (not the tests), VB and C#.
    Private Function ProgramFiles() As String()
        Dim dir As String = System.AppContext.BaseDirectory
        Do While dir IsNot Nothing AndAlso Not System.IO.File.Exists(System.IO.Path.Combine(dir, "AskInky.vbproj"))
            dir = System.IO.Path.GetDirectoryName(dir.TrimEnd(System.IO.Path.DirectorySeparatorChar))
        Loop
        Return System.Linq.Enumerable.ToArray(System.Linq.Enumerable.Concat(System.IO.Directory.GetFiles(dir, "*.vb"), System.IO.Directory.GetFiles(System.IO.Path.Combine(dir, "Lesedienst.Core"), "*.cs")))
    End Function

    Private Sub ReplaceChecks()
        ' 1 and 2: target and button
        Check("rule: marked text whose place the program tells -> offered", ReplaceRule.Offered(Told()))
        Check("rule: no source, no window, no field, no text, no place -> not offered", Not ReplaceRule.Offered(Nothing) AndAlso Not ReplaceRule.Offered(Told(window:=0)) AndAlso
              Not ReplaceRule.Offered(Told(field:="")) AndAlso Not ReplaceRule.Offered(Told(text:="")) AndAlso Not ReplaceRule.Offered(Told(place:="")))
        Check("rule E1: text only from the copy command, program says nothing is marked -> not offered", Not ReplaceRule.Offered(Hidden()))
        Dim cursor = Told(text:="") : cursor.NothingSelected = True : cursor.Reason = "none"
        Check("rule: only a cursor -> not offered", Not ReplaceRule.Offered(cursor))
        Dim locked = Told() : locked.Editable = False
        Dim writable = Told() : writable.Editable = True
        Check("rule: read-only source -> not offered", Not ReplaceRule.Offered(locked) AndAlso ReplaceRule.Offered(writable))
        Check("rule: no identity -> only a control with a window of its own", ReplaceRule.Offered(Told(id:="")) AndAlso Not ReplaceRule.Offered(Told(id:="", field:="10:0")))
        Check("rule: a cell needs an identity and the text of the copy command", ReplaceRule.Offered(Cell()) AndAlso Not ReplaceRule.Offered(Cell(id:="")) AndAlso Not ReplaceRule.Offered(Cell(method:="uia")))

        ' 3: writing
        Check("rule: same window, field, place and text -> written", Rule(Told(), Told(), PasteOutcome.Replaced))
        Check("rule: only the kind of line break may differ", Rule(Told("a" & vbCrLf & "b"), Told("a" & vbLf & "b"), PasteOutcome.Replaced) AndAlso Rule(Told("a b"), Told("a" & vbLf & "b"), PasteOutcome.Changed))
        Check("rule: other window, control, element, text or nothing marked -> not", Rule(Told(), Told(window:=11), PasteOutcome.Changed) AndAlso Rule(Told(), Told(field:="10:21"), PasteOutcome.Changed) AndAlso
              Rule(Told(), Told(id:="42.8"), PasteOutcome.Changed) AndAlso Rule(Told(), Told("Wor"), PasteOutcome.Changed) AndAlso Rule(Told(), Told(""), PasteOutcome.Changed))
        Check("rule E3: same neighbours at another position -> not; position known in one reading only -> not", Rule(Told(place:="n/10/4"), Told(place:="n/90/4"), PasteOutcome.Changed) AndAlso
              Rule(Told(place:="n/10/4"), Told(place:="n//4"), PasteOutcome.Changed) AndAlso Rule(Told(place:="n//4"), Told(place:="n//4"), PasteOutcome.Replaced))
        Check("rule: place no longer told -> own message", Rule(Told(), Told(place:=""), PasteOutcome.Unproven))
        Check("rule E1: at the capture, at the second reading, both times -> never written", Rule(Hidden(), Hidden(), PasteOutcome.Unproven) AndAlso
              Rule(Told(place:="n/0/0"), Hidden(), PasteOutcome.Unproven) AndAlso Rule(Hidden(), Told(place:="n/0/0"), PasteOutcome.Unproven))
        Check("rule: nothing without both readings", Rule(Nothing, Told(), PasteOutcome.Unproven) AndAlso Rule(Told(), Nothing, PasteOutcome.Unproven))

        ' cells
        Check("rule E2: one cell takes one line", Rule(Cell(), Cell(), PasteOutcome.Replaced) AndAlso Rule(Cell(), Cell(), PasteOutcome.Replaced, "neu" & vbCrLf) AndAlso
              Rule(Cell(), Cell(), PasteOutcome.Cells, "neu" & vbLf & "mehr") AndAlso Rule(Cell(), Cell(), PasteOutcome.Cells, "neu" & vbTab & "mehr"))
        Dim several = {"a" & vbCrLf & "b" & vbCrLf & "c" & vbCrLf, "a" & vbTab & "b" & vbCrLf, "a" & vbCrLf & vbCrLf, vbTab & vbCrLf}
        Check("rule E2: several cells -> never written, whatever the answer looks like", System.Linq.Enumerable.All(several, Function(s) Rule(Cell(s), Cell(s), PasteOutcome.Cells) AndAlso
              Rule(Cell(s), Cell(s), PasteOutcome.Cells, "1" & vbLf & "2" & vbLf & "3") AndAlso Rule(Cell(s), Cell(s), PasteOutcome.Cells, "1" & vbTab & "2")))
        Check("rule: an empty cell is one cell; line breaks, tabs and marks inside a cell are no further cells", ReplaceRule.IsOneCell(vbCrLf) AndAlso ReplaceRule.IsOneCell("""a" & vbLf & "b""" & vbCrLf) AndAlso
              ReplaceRule.IsOneCell("""a """"b""""" & vbTab & "c""" & vbCrLf) AndAlso ReplaceRule.IsOneCell("a ""b""" & vbCrLf) AndAlso Not ReplaceRule.IsOneCell("""a""" & vbCrLf & """b""" & vbCrLf))
        Check("rule: other cell with the same text -> not; cell and text are never the same target", Rule(Cell(), Cell(id:="42.9.2"), PasteOutcome.Changed) AndAlso
              Rule(Cell("Wort", "42.7"), Told(), PasteOutcome.Changed) AndAlso Rule(Told(), Cell("Wort", "42.7"), PasteOutcome.Changed))

        ' what is pasted
        Dim hiddenMark = Told() : hiddenMark.LastBreaks = 1
        Dim copiedMark = Told("eins" & vbCrLf & "zwei" & vbCrLf) : copiedMark.LastBreaks = 1
        Dim last = Told("Wort" & vbCrLf) : last.LastBreaks = 1 : last.AtEnd = True
        Check("rule: program tells line breaks at the end -> they stay in the document, also when the copied text has them (Word)", ReplaceRule.LeavesBreaks(hiddenMark) AndAlso ReplaceRule.LeavesBreaks(copiedMark) AndAlso
              ReplaceRule.TextFor(hiddenMark, "neu") = "neu" AndAlso ReplaceRule.TextFor(copiedMark, "neu" & vbCrLf) = "neu" AndAlso ReplaceRule.TextFor(copiedMark, "a" & vbLf & "b") = "a" & vbLf & "b")
        Check("rule: only the text has them, or end of the document -> added to the answer", Not ReplaceRule.LeavesBreaks(last) AndAlso ReplaceRule.TextFor(last, "neu") = "neu" & vbCrLf AndAlso
              ReplaceRule.TextFor(Told("Wort" & vbLf), "neu") = "neu" & vbCrLf AndAlso ReplaceRule.TextFor(Told("Wort" & vbLf), "neu" & vbLf) = "neu" & vbLf)
        Check("rule: no line break added without one or in a cell", ReplaceRule.TextFor(Told(), "neu") = "neu" AndAlso Not ReplaceRule.LeavesBreaks(Cell()) AndAlso ReplaceRule.TextFor(Cell(), "neu" & vbCrLf) = "neu")

        ' after the paste
        Dim owner As System.Func(Of System.IntPtr, UInteger) = Function(w) If(w.ToInt64() < 20, 7UI, 8UI)
        Check("rule: a window of the same program after the paste = it asks; same window, none, or another program = not", ReplaceRule.IsQuestion(New System.IntPtr(10), New System.IntPtr(11), owner) AndAlso
              Not ReplaceRule.IsQuestion(New System.IntPtr(10), New System.IntPtr(10), owner) AndAlso Not ReplaceRule.IsQuestion(New System.IntPtr(10), System.IntPtr.Zero, owner) AndAlso
              Not ReplaceRule.IsQuestion(New System.IntPtr(10), New System.IntPtr(30), owner) AndAlso AssistantForm.ReplaceTextKey(PasteOutcome.Asked) = "desktop.replaceAsked")
        Dim longAnswer As String = New String("x"c, 5000) & vbCrLf & "end"
        Check("rule: replaced only when the new text is directly before the cursor", ReplaceRule.Holds("before neu", "neu", False) AndAlso ReplaceRule.Holds("a" & vbLf & "b" & vbLf, "a" & vbCrLf & "b" & vbCrLf, False) AndAlso
              ReplaceRule.Holds(longAnswer.Substring(3000), longAnswer, False) AndAlso Not ReplaceRule.Holds("neu later", "neu", False) AndAlso Not ReplaceRule.Holds("", "neu", False) AndAlso Not ReplaceRule.Holds("x", "", False))
        Check("rule: a cell must hold exactly the new text", ReplaceRule.Holds("neu", "neu", True) AndAlso Not ReplaceRule.Holds("alt neu", "neu", True) AndAlso Not ReplaceRule.Holds("alt", "neu", True) AndAlso
              AssistantForm.ReplaceTextKey(PasteOutcome.Unconfirmed) = "desktop.replaceUnconfirmed")
        Check("rule: a cell that shows the value in its own form took it; an unchanged, empty or before unknown cell is no proof", ReplaceRule.CellTook("alt", "0.45", "45%") AndAlso ReplaceRule.CellTook("", "neu", "neu") AndAlso
              Not ReplaceRule.CellTook("alt", "alt", "45%") AndAlso Not ReplaceRule.CellTook("", "0.45", "45%") AndAlso Not ReplaceRule.CellTook("alt", "", "45%"))

        ' 2.1.34: nothing beside the marked text
        Dim alone = Told() : alone.Alone = True
        Dim aloneVisited = Told() : aloneVisited.Alone = True : aloneVisited.Visited = True
        Dim visited = Told() : visited.Visited = True
        Dim cellVisited = Cell() : cellVisited.Visited = True : cellVisited.Alone = True
        Check("rule: nothing beside the selection -> offered; written only when nobody was in the source again", ReplaceRule.Offered(alone) AndAlso Rule(alone, alone, PasteOutcome.Replaced) AndAlso
              Rule(alone, aloneVisited, PasteOutcome.Visited) AndAlso Rule(Told(), aloneVisited, PasteOutcome.Visited) AndAlso Rule(alone, visited, PasteOutcome.Visited))
        Check("rule: with neighbours, or in a cell, a visit does not matter; another place stays another place", Rule(Told(), visited, PasteOutcome.Replaced) AndAlso Rule(Cell(), cellVisited, PasteOutcome.Replaced) AndAlso
              Rule(Told(place:="n/9/4"), aloneVisited, PasteOutcome.Changed))
        Check("rule: spaces and line breaks are no neighbours", ReplaceRule.StandsAlone("", "") AndAlso ReplaceRule.StandsAlone(" ", vbCrLf) AndAlso Not ReplaceRule.StandsAlone("a", "") AndAlso Not ReplaceRule.StandsAlone("", vbLf & "b"))

        SourceWatchChecks()

        ' why the button is missing
        Dim noReason = Told()
        Dim nothingCopied = Told(text:="") : nothingCopied.Reason = SelectionService.ReasonNone
        Check("missing: no sentence without marked text (only a cursor, nothing copied, no other program)", ReplaceRule.MissingTextKey(cursor) = "" AndAlso ReplaceRule.MissingTextKey(nothingCopied) = "" AndAlso ReplaceRule.MissingTextKey(Nothing) = "")
        Check("missing: marked text could not be read -> the general sentence", System.Linq.Enumerable.All({SelectionService.ReasonElevated, SelectionService.ReasonCopyBlocked, SelectionService.ReasonForeground}, Function(why)
                  Dim unread = Told(text:="", field:="") : unread.Reason = why
                  Return ReplaceRule.MissingTextKey(unread) = "desktop.replaceNoText"
              End Function))
        Check("missing: text kept over an update -> its place is no longer known; a new reading counts alone", ReplaceRule.MissingTextKey(Nothing, True) = "desktop.replacePlaceLost" AndAlso ReplaceRule.MissingTextKey(Told(), True) = "")
        Check("missing: one sentence for each cause, none when offered", ReplaceRule.MissingTextKey(noReason) = "" AndAlso
              ReplaceRule.MissingTextKey(locked) = "desktop.replaceReadOnly" AndAlso ReplaceRule.MissingTextKey(Hidden()) = "desktop.replaceNoPlace" AndAlso ReplaceRule.MissingTextKey(Told(place:="")) = "desktop.replaceNoPlace")
        Check("missing: a word of its own for each cause in the log", String.Join(",", {ReplaceRule.NotOffered(Nothing), ReplaceRule.NotOffered(Told(window:=0)), ReplaceRule.NotOffered(Told(field:="")), ReplaceRule.NotOffered(Told(text:="")),
              ReplaceRule.NotOffered(Cell(id:="")), ReplaceRule.NotOffered(Cell(method:="uia")), ReplaceRule.NotOffered(Hidden()), ReplaceRule.NotOffered(Told(place:="")), ReplaceRule.NotOffered(Told(id:="", field:="10:0")), ReplaceRule.NotOffered(locked)}) =
              "no-source,no-window,no-field,no-text,cell-without-identity,cell-not-copied,nothing-marked,no-place,no-identity,read-only")

        ' the readings
        Dim lines As String = "Alder" & vbCrLf & "middle" & vbCrLf & "Alder"
        Check("rule: classic edit control, same word in another line -> other place", UiaCom.PlaceIn(lines, 0, 5) <> UiaCom.PlaceIn(lines, 15, 20) AndAlso UiaCom.PlaceIn(lines, 0, 5) = UiaCom.PlaceIn(lines, 0, 5))
        Dim block As String = New String("x"c, 300) & "Wort" & New String("x"c, 300)
        Check("rule E3: identical blocks -> other place", UiaCom.PlaceIn(block & block, 300, 304) <> UiaCom.PlaceIn(block & block, 904, 908))
        Dim none = Told(text:="") : none.NothingSelected = True
        Dim inCell = Cell() : inCell.NothingSelected = True
        Dim marked = Told(place:="n/10/6") : marked.LastBreaks = 1
        Check("rule 2.1.43: a position that is not told or too far away is no position", ReplaceRule.KnowsPosition(UiaCom.PlaceText("n", "0", 4)) AndAlso ReplaceRule.KnowsPosition("n/1999999/4") AndAlso
              Not ReplaceRule.KnowsPosition(UiaCom.PlaceText("n", "", 4)) AndAlso Not ReplaceRule.KnowsPosition(UiaCom.PlaceText("n", "far", 4)) AndAlso Not ReplaceRule.KnowsPosition(""))
        Check("rule: the mark read again after an input: the same, or shorter by its line breaks at the same position; nothing else", ReplaceRule.SameMark(Told(), Told()) AndAlso ReplaceRule.SameMark(marked, Told(place:="m/10/5")) AndAlso
              ReplaceRule.SameMark(marked, Told(place:="m/10/4")) AndAlso Not ReplaceRule.SameMark(marked, Told(place:="m/11/5")) AndAlso Not ReplaceRule.SameMark(marked, Told(place:="m/10/3")) AndAlso
              Not ReplaceRule.SameMark(Told(place:="n//4"), Told(place:="m//4")) AndAlso Not ReplaceRule.SameMark(Told(), Told(place:="")) AndAlso Not ReplaceRule.SameMark(Told(), Told(id:="42.8")) AndAlso
              Not ReplaceRule.SameMark(Told(), Told(place:="n/10/3")) AndAlso ReplaceRule.SameMark(Cell(), Cell()) AndAlso Not ReplaceRule.SameMark(Cell(), Cell(id:="42.9.2")) AndAlso Not ReplaceRule.SameMark(Cell("Wort", "42.7"), Told()))
        Dim oneWord = Told() : oneWord.ToldText = "Wort"
        Dim otherWord = Told() : otherWord.ToldText = "Mond"
        Dim longMark = Told(place:="n/10/6") : longMark.LastBreaks = 1 : longMark.ToldText = "Worte" & vbCrLf
        Dim shortMark = Told(place:="m/10/5") : shortMark.ToldText = "Worte"
        Dim cellNow = Cell() : cellNow.ToldText = "alt"
        Dim cellNew = Cell() : cellNew.ToldText = "neu"
        Check("rule A2: other words of the same length at the same place, or a cell with new content -> not the same mark", ReplaceRule.SameMark(oneWord, oneWord) AndAlso Not ReplaceRule.SameMark(oneWord, otherWord) AndAlso
              ReplaceRule.SameMark(longMark, shortMark) AndAlso ReplaceRule.SameMark(cellNow, cellNow) AndAlso Not ReplaceRule.SameMark(cellNow, cellNew) AndAlso Not ReplaceRule.SameMark(cellNow, Cell()))
        Check("rule R4: nothing marked -> the second reading sends no Ctrl+C; a cell is not marked text", SelectionService.MayCopyAgain(Told()) AndAlso Not SelectionService.MayCopyAgain(none) AndAlso SelectionService.MayCopyAgain(inCell))
        Check("rule: each outcome has its own text", AssistantForm.ReplaceTextKey(PasteOutcome.Changed) = "desktop.replaceChanged" AndAlso AssistantForm.ReplaceTextKey(PasteOutcome.Unproven) = "desktop.replaceUnproven" AndAlso AssistantForm.ReplaceTextKey(PasteOutcome.Visited) = "desktop.replaceVisited" AndAlso
              AssistantForm.ReplaceTextKey(PasteOutcome.Cells) = "desktop.replaceCells" AndAlso AssistantForm.ReplaceTextKey(PasteOutcome.Blocked) = "desktop.replaceBlocked" AndAlso
              AssistantForm.ReplaceTextKey(PasteOutcome.Failed) = "desktop.replaceFailed" AndAlso AssistantForm.ReplaceTextKey(PasteOutcome.Replaced) = "desktop.replaced")
        Dim form As String = ProjectFile("AssistantForm.vb"), service As String = ProjectFile("SelectionService.vb"), context As String = ProjectFile("AssistantContext.vb")
        If form.Length > 0 Then
            Check("rule source: button and writing ask only the rule", form.Contains("AndAlso ReplaceRule.Offered(origin)") AndAlso service.Contains("Return ReplaceRule.Decide(original, now, answer)") AndAlso
                  form.Contains(vbLf & "        origin = capture") AndAlso form.Contains("PasteBackAsync(origin, plainAnswer)"))
            Check("missing source: the lost place is set with the kept text and ends with the next reading or a new account", form.Contains("placeLost = selection.Length > 0") AndAlso form.Split({"placeLost = False"}, System.StringSplitOptions.None).Length = 3 AndAlso
                  form.Contains("ReplaceRule.MissingTextKey(origin, placeLost)"))
            Dim asked As Integer = service.IndexOf("now.Visited = SourceWatch.WasThere(original)"), begun As Integer = service.IndexOf("SourceWatch.Begin(result)")
            Dim paste As Integer = service.IndexOf("Not SourceWatch.Proven(original, ""paste"")")
            Check("rule source: one chain, begun right before the reading, asked before our own step to the front and once more right before the paste", begun > 0 AndAlso
                  service.IndexOf("Await ReadSelectionAsync(expectedWindow, processId, result)") > begun AndAlso service.IndexOf("Native.SetForegroundWindow(target)") > asked AndAlso asked > 0 AndAlso
                  paste > 0 AndAlso service.IndexOf("If Not SendChord(NativeCapture.VK_CONTROL_U, NativeCapture.VK_V, False)") > paste AndAlso service.Contains("SourceWatch.Finish(original, commandSent)") AndAlso
                  context.IndexOf("WindowFront.Bring(form, True)") > 0 AndAlso context.IndexOf("If capture Then form.SourceIsBehind()") > context.IndexOf("WindowFront.Bring(form, True)"))
            ' Decision of main, 27.12.2026: no key state and no hook, in the whole program. Only Ctrl, Alt, Shift and the Windows key are asked (shortcut and
            ' dictation) and the five mouse buttons (SourceWatch.vb, through a type that knows nothing else).
            Dim all As String = String.Concat(System.Linq.Enumerable.Select(ProgramFiles(), Function(f) System.IO.File.ReadAllText(f)))
            Dim allowed As Integer = 0
            For Each part As String In {"Public Function GetAsyncKeyState(key As Integer) As Short", "Native.GetAsyncKeyState(Native.VK_CONTROL)", "Native.GetAsyncKeyState(Native.VK_MENU)", "Native.GetAsyncKeyState(Native.VK_SHIFT)", "Native.GetAsyncKeyState(vk)",
                                     "<System.Runtime.InteropServices.DllImport(""user32.dll"", EntryPoint:=""GetAsyncKeyState"")>"}
                allowed += If(all.Split({part}, System.StringSplitOptions.None).Length = 2, 1, 100)
            Next
            Dim watchSource As String = ProjectFile("SourceWatch.vb").Replace(vbCrLf, vbLf)
            Check("no key logger: the watch asks for exactly the five mouse buttons", all.Split({"MouseButtonState("}, System.StringSplitOptions.None).Length = 3 AndAlso
                  watchSource.Contains("    Private Function MouseButtonState(button As MouseButton) As Short" & vbLf) AndAlso watchSource.Contains("            If MouseButtonState(button) <> 0 Then used = True" & vbLf) AndAlso
                  watchSource.Contains("For Each button As MouseButton In {MouseButton.Left, MouseButton.Right, MouseButton.Middle, MouseButton.Side1, MouseButton.Side2}" & vbLf) AndAlso
                  watchSource.Contains("    Private Enum MouseButton As Integer" & vbLf & "        Left = 1" & vbLf & "        Right = 2" & vbLf & "        Middle = 4" & vbLf & "        Side1 = 5" & vbLf & "        Side2 = 6" & vbLf & "    End Enum" & vbLf) AndAlso
                  watchSource.Split({"KeyState"}, System.StringSplitOptions.None).Length = 2 AndAlso watchSource.Split({"MouseButton)"}, System.StringSplitOptions.None).Length = 2)
            Check("no key logger: no key state except Ctrl, Alt, Shift and Windows key, no hook, no raw input", allowed = 6 AndAlso all.Split({"GetAsyncKeyState"}, System.StringSplitOptions.None).Length = 7 AndAlso
                  all.Split({"SetWinEventHook"}, System.StringSplitOptions.None).Length = 3 AndAlso all.Contains("SetWinEventHook(3UI, 3UI, ") AndAlso
                  all.Contains("For Each vk As Integer In {Native.VK_CONTROL, Native.VK_MENU, VK_LWIN, VK_RWIN}") AndAlso
                  System.Linq.Enumerable.All({"GetKeyState", "GetKeyboardState", "SetWindowsHook", "RegisterRawInput", "GetRawInput"}, Function(word) Not all.Contains(word)))
            Check("rule source: any input since the check, also a movement -> text and place are read once more, before the proof and the paste", service.Contains("now.InputsBefore = LastInput.LookAll()") AndAlso
                  service.IndexOf("If sameElement AndAlso LastInput.LookAll() <> checkedNow.InputsBefore Then sameElement = Await StillMarkedAsync(checkedNow)") > 0 AndAlso
                  service.IndexOf("LastInput.LookAll() <> checkedNow.InputsBefore") < paste)
            Check("reading source: a text only from the copy command and no word from the program -> asked again", service.Contains("If uiaText.Length = 0 AndAlso Not result.NothingSelected AndAlso Not result.InCell Then Await AskAgainAsync(window, result)"))
            Check("round 8 E4 source: a closing request keeps the question for the next window; then no file stays", form.Contains("context.KeepSession(session)") AndAlso context.Contains("If session IsNot Nothing Then SavedSession.Discard(SavedSession.DefaultPath)"))
        End If
    End Sub
End Module
