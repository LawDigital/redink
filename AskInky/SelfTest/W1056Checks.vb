' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.28 W1056: P44-P001 / P002 / P003 / P025 / P031 / P040 and the open points of the W1040 check. No window is shown, no key
' is sent, the clipboard is not touched.
Imports AskInky

Partial Module Program
    Private Function ProjectFile(name As String) As String
        Dim dir As String = System.AppContext.BaseDirectory
        For i As Integer = 0 To 8
            Dim candidate As String = System.IO.Path.Combine(dir, name)
            If System.IO.File.Exists(System.IO.Path.Combine(dir, "AskInky.vbproj")) AndAlso System.IO.File.Exists(candidate) Then Return System.IO.File.ReadAllText(candidate)
            dir = System.IO.Path.GetDirectoryName(dir.TrimEnd(System.IO.Path.DirectorySeparatorChar))
            If dir Is Nothing Then Exit For
        Next
        Return ""
    End Function

    Private Sub W1056Checks()
        W1056Paste()
        ReplaceChecks()
        W1056Fields()
        W1056Waiting()
        W1056Limits()
        W1056Connection()
        UpdateChecks()
        Round5Checks()
        For Each lang In {"de", "en", "fr", "it"}
            For Each key In {"desktop.replaceAsked", "desktop.replaceUnconfirmed", "desktop.replaceCells", "desktop.replaceUnproven", "desktop.replaceVisited", "desktop.replaceNoText", "desktop.replacePlaceLost", "desktop.replaceReadOnly", "desktop.replaceNoPlace", "desktop.replaceChanged", "desktop.replaceBlocked", "desktop.dictation.restLost"}
                Dim value As String = Nothing : UiStrings.GetBundle(lang).TryGetValue(key, value)
                Check("w1056 text " & lang & " " & key, Not String.IsNullOrWhiteSpace(value) AndAlso value <> key AndAlso Not value.Contains(ChrW(&HDF)) AndAlso Not value.Contains(ChrW(&HC3)))
            Next
        Next
    End Sub

    ' ---- P44-P002 (P44-P001: ReplaceChecks.vb)
    Private Sub W1056Paste()
        Dim real = SelectionService.SendEvents
        Try
            Dim results As New System.Collections.Generic.List(Of Boolean)()
            Dim released As New System.Collections.Generic.List(Of Integer)()
            For Each accepted As Integer In {0, 1, 2, 3, 4}
                Dim calls As Integer = 0
                Dim extra As Integer = 0
                SelectionService.SendEvents = Function(events)
                                                  calls += 1
                                                  If calls = 1 Then Return accepted
                                                  extra = events.Length
                                                  Return events.Length
                                              End Function
                results.Add(SelectionService.SendChord(NativeCapture.VK_CONTROL_U, NativeCapture.VK_V, False))
                released.Add(extra)
            Next
            Check("w1056 P002: the paste counts only when Windows took both key-downs; pressed keys are released",
                  Not results(0) AndAlso Not results(1) AndAlso results(2) AndAlso results(3) AndAlso results(4) AndAlso
                  released(0) = 0 AndAlso released(1) = 1 AndAlso released(2) = 2 AndAlso released(3) = 1 AndAlso released(4) = 0)
        Finally
            SelectionService.SendEvents = real
        End Try
        Check("w1040 r4 S3-1: rich text control characters", SelectionService.CleanUiaText("a" & vbCr & "b" & ChrW(11) & "c" & vbCrLf & "d" & ChrW(7) & "e" & ChrW(&HFFFC) & ChrW(&HFFF9) & "f" & ChrW(&HFFFB) & vbLf & "g") =
              "a" & vbCrLf & "b" & vbCrLf & "c" & vbCrLf & "d" & vbTab & "ef" & vbLf & "g" AndAlso SelectionService.CleanUiaText(Nothing) = "")
    End Sub

    ' ---- W1040 check round 5: R2, R3, D1 (R1, R4, R5: ReplaceChecks.vb)
    Private Sub Round5Checks()
        Dim lineHtml As String = ResponseClipboard.Render("one" & vbLf & "two" & vbLf & vbLf & "- a" & vbLf & "- b")
        Check("w1040 2.1.29: a single line break of the answer stays a line", lineHtml.Contains("one<br") AndAlso lineHtml.Contains("<li>a</li>"))
        Check("w1040 2.1.29: the X is the person, a closing request alone is not", AssistantForm.IsPersonClosing(&H112, &HF060) AndAlso AssistantForm.IsPersonClosing(&H112, &HF063) AndAlso
              Not AssistantForm.IsPersonClosing(&H10, 0) AndAlso Not AssistantForm.IsPersonClosing(&H112, &HF020))
        Check("w1040 r5 R2: only a window handle and no text field = no identity", UiaCom.IsHandleOnly({42, 1234}) AndAlso Not UiaCom.IsHandleOnly({42, 1234, 4, 7}) AndAlso Not UiaCom.IsHandleOnly({7, 1234}) AndAlso
              Not UiaCom.IsHandleOnly(Nothing) AndAlso UiaCom.IdText({42, 1234}, True) = "" AndAlso UiaCom.IdText({42, 1234}, False) = "42.1234" AndAlso UiaCom.IdText(Nothing, False) = "")
        Dim asked As Integer = 0
        Dim answers As SelectionResult() = {Nothing, New SelectionResult With {.ElementId = "42.7.1"}}
        Dim ask As System.Func(Of System.Threading.Tasks.Task(Of SelectionResult)) = Function()
                                                                                        asked += 1
                                                                                        Return System.Threading.Tasks.Task.FromResult(answers((asked - 1) Mod 2))
                                                                                    End Function
        Check("w1040 r5 R3: element read once more, repeated once when there is no answer", SelectionService.StillSameElementAsync("42.7.1", ask).Result AndAlso asked = 2 AndAlso
              Not SelectionService.StillSameElementAsync("42.7.2", ask).Result AndAlso SelectionService.StillSameElementAsync("", ask).Result AndAlso asked = 4 AndAlso
              Not SelectionService.StillSameElementAsync("42.7.1", Function() System.Threading.Tasks.Task.FromResult(Of SelectionResult)(Nothing)).Result)
        Dim times As New System.Collections.Generic.List(Of Integer)()
        Dim second = SelectionReader.ReadTwice("F"c, Function(o, ms)
                                                         times.Add(ms)
                                                         Return If(times.Count = 2, New SelectionResult With {.ElementId = "x"}, Nothing)
                                                     End Function)
        Dim once As Integer = 0
        SelectionReader.ReadTwice("F"c, Function(o, ms)
                                            once += 1
                                            Return New SelectionResult()
                                        End Function)
        Check("w1040 r5 D1: a missed field read of the dictation is repeated once, a good one not", second.ElementId = "x" AndAlso times.Count = 2 AndAlso times(1) > times(0) AndAlso once = 1 AndAlso
              SelectionReader.ReadTwice("F"c, Function(o, ms) CType(Nothing, SelectionResult)) Is Nothing)
        Dim source1 As String = ProjectFile("SelectionService.vb")
        If source1.Length > 0 Then
            Dim check1 As Integer = source1.IndexOf("Await StillSameElementAsync(original.ElementId", System.StringComparison.Ordinal)
            Check("w1040 r5 R3 source: element, then keys and window, then the paste", check1 > 0 AndAlso check1 < source1.IndexOf("If Not sameElement OrElse Not PasteStillAllowed(", System.StringComparison.Ordinal) AndAlso
                  source1.Contains("Await ReadSelectionAsync(target, processId, now, again:=True)"))
        End If
    End Sub

    ' ---- P44-P003: a field that could not be recognised is not "unchanged"; two fields of a web page are two fields
    Private Sub W1056Fields()
        Check("w1056 P003: known field stays the same after an input of the person", DictationTyper.SameField("1:2#42.7:0", "1:2#42.7:5") AndAlso DictationTyper.SameField("1:2:0", "1:2:5"))
        Check("w1056 P003: two fields behind one handle differ", Not DictationTyper.SameField("1:2#42.7:0", "1:2#42.8:0"))
        Check("w1056 P003: unknown field = the same only while the person did nothing", DictationTyper.SameField("1:0:3", "1:0:3") AndAlso Not DictationTyper.SameField("1:0:3", "1:0:4") AndAlso
              DictationTyper.SameField("1:2#?:3", "1:2#42.7:3") AndAlso Not DictationTyper.SameField("1:2#42.7:3", "1:2#?:4"))
        Check("w1056 P003: an identity makes a field without handle known", DictationTyper.SameField("1:0#42.7:3", "1:0#42.7:4") AndAlso Not DictationTyper.SameField("1:0#42.7:3", "1:0#42.9:4"))
        Dim long1 As String = New String("a"c, 100)
        For Each c In {System.Tuple.Create("1:0:0", "1:0:1", "unknown field"), System.Tuple.Create("1:2#42.7:0", "1:2#42.8:1", "other field of the web page")}
            Dim f As New FakeFields With {.SwitchAfterEvents = 64, .SwitchTo = c.Item2}
            f.Focus(0) = c.Item1
            Dim r = f.Send(PlanFor(long1, c.Item1), Function() False, Function() f.Focus(0))
            Check("w1056 P003 keys: " & c.Item3 & ", person did something -> rest not typed", r.Reason = "focus" AndAlso r.UnitsDone = 32)
            Dim g As New FakeFields() : g.Focus(0) = c.Item1
            Dim rc = NewW951Receiver(g)
            rc.HandleSegmentsForTest("p3", "[{""seg"":1,""text"":""Sehr geehrte"",""final"":false}]")
            g.Focus(0) = c.Item2
            rc.HandleSegmentsForTest("p3", "[{""seg"":1,""text"":""Sehr geehrte Frau"",""final"":true}]")
            Dim all As String = String.Concat(System.Linq.Enumerable.Select(g.Typed.Values, Function(b) b.ToString()))
            Check("w1056 P003 text: " & c.Item3 & " -> rest dropped with a hint", all = "Sehr geehrte" AndAlso rc.RestDroppedCount = 1)
            Dim h As New FakeFields() : h.Focus(0) = c.Item1
            Dim rs = NewW951Receiver(h)
            Dim sent As Integer = 0
            rs.SendKeys = Function(p, s, fo)
                              Dim one = h.Send(p, s, fo)
                              sent += 1
                              If sent = 1 Then h.Focus(0) = c.Item2
                              Return one
                          End Function
            rs.HandleSegmentsForTest("p3s", StepSeg(1, "[" & T("Eins.") & "," & T("Zwei.") & "]"))
            all = String.Concat(System.Linq.Enumerable.Select(h.Typed.Values, Function(b) b.ToString()))
            Check("w1056 P003 steps: " & c.Item3 & " -> rest dropped with a hint", all = "Eins." AndAlso rs.RestDroppedCount = 1)
        Next
        Dim calls As Integer = 0
        Dim real = DictationKeys.ReadIdentity
        Try
            DictationKeys.ReadIdentity = Function()
                                             calls += 1
                                             Return "42." & calls
                                         End Function
            Dim a As String = DictationKeys.FocusKey(), b As String = DictationKeys.FocusKey()
            Check("w1056 P003: the identity is in the key and read again only after a change", a.Contains("#42.") AndAlso (calls = 1 OrElse a <> b))
        Finally
            DictationKeys.ReadIdentity = real
        End Try
    End Sub

    ' ---- P44-P040: steps that stopped wait like text; what is given up is told
    Private Sub W1056Waiting()
        Dim none = System.Threading.CancellationToken.None
        For Each reason In {"modifier", "ownwindow"}
            Dim f As New FakeFields With {.Paused = reason}
            Dim r = NewW951Receiver(f)
            r.HandleSegmentsForTest("a", StepSeg(1, "[" & T("Eins.") & "," & T("Zwei.") & "]"))
            r.HandleSegmentsForTest("a", StepSeg(2, "[" & T("Drei.") & "]"))
            r.HandleSegmentsForTest("a", StepSeg(1, "[" & T("Eins.") & "," & T("Zwei.") & "]"))      ' the same answer again
            Dim waits As Boolean = r.QueuedCount = 2 AndAlso f.Injects = 0
            f.Paused = "" : f.Focus(0) = "100:200:4"                                              ' key released: input count changed
            r.RetryPending(none)
            Check("w1056 P040: steps held by " & reason & " -> typed afterwards, in order, once", waits AndAlso f.Field("100:200") = "Eins. Zwei. Drei." AndAlso Not r.HasPending AndAlso r.RestLostCount = 0)
        Next
        ' the pause begins between two steps: no space is lost, nothing twice
        Dim f2 As New FakeFields()
        Dim r2 = NewW951Receiver(f2)
        r2.SendKeys = Function(p, s, fo)
                          Dim one = f2.Send(p, s, fo)
                          If f2.Injects = 1 Then f2.Paused = "modifier"
                          Return one
                      End Function
        r2.HandleSegmentsForTest("b", StepSeg(1, "[" & T("Hallo") & "," & T("Welt") & "]"))
        Dim mid2 As String = f2.Field("100:200")
        f2.Paused = "" : f2.Focus(0) = "100:200:1"
        r2.RetryPending(none)
        Check("w1056 P040: pause between two steps -> second step with its space", mid2 = "Hallo" AndAlso f2.Field("100:200") = "Hallo Welt")
        ' partial acceptance inside a text step: only the rest
        Dim f3 As New FakeFields With {.AcceptNext = 9}
        Dim r3 = NewW951Receiver(f3)
        r3.HandleSegmentsForTest("c", StepSeg(1, "[" & T("Guten Tag") & "," & O("deleteLastWord") & "," & T("Abend") & "]"))
        Dim mid3 As String = f3.Field("100:200")
        r3.RetryPending(none)
        Check("w1056 P040: Windows took part of a text step -> rest, then the next steps act on the whole text", mid3 = "Guten" AndAlso f3.Field("100:200") = "Guten Abend" AndAlso Not r3.HasPending)
        ' partial deletion, no input of the person: the deletion is finished
        Dim f4 As New FakeFields()
        Dim r4 = NewW951Receiver(f4)
        r4.HandleSegmentsForTest("d", StepSeg(1, "[" & T("Guten Morgen") & "]"))
        f4.AcceptNext = 3
        r4.HandleSegmentsForTest("d", StepSeg(2, "[" & O("deleteLastWord") & "," & T("Abend") & "]"))
        Dim mid4 As String = f4.Field("100:200")
        r4.RetryPending(none)
        Check("w1056 P040: half a deletion is finished before the replacement", mid4 = "Guten Morg" AndAlso f4.Field("100:200") = "Guten Abend")
        ' partial deletion, then the person types: nothing more is deleted, the person is told, the text comes
        Dim f5 As New FakeFields()
        Dim r5 = NewW951Receiver(f5)
        r5.HandleSegmentsForTest("e", StepSeg(1, "[" & T("Guten Morgen") & "]"))
        f5.AcceptNext = 3
        r5.HandleSegmentsForTest("e", StepSeg(2, "[" & O("deleteLastWord") & "," & T("Abend") & "]"))
        f5.Focus(0) = "100:200:1"
        r5.RetryPending(none)
        Check("w1056 P040: input of the person during half a deletion -> no further deletion, hint", f5.Field("100:200").StartsWith("Guten Morg", System.StringComparison.Ordinal) AndAlso r5.RestLostCount = 1 AndAlso f5.Field("100:200").EndsWith("Abend", System.StringComparison.Ordinal))
        ' case change half done, then input: the characters taken back are typed again
        Dim f6 As New FakeFields()
        Dim r6 = NewW951Receiver(f6)
        r6.HandleSegmentsForTest("g", StepSeg(1, "[" & T("herr müller.") & "]"))
        f6.AcceptNext = 5
        r6.HandleSegmentsForTest("g", StepSeg(2, "[" & O("uppercaseLastWord") & "]"))
        Dim mid6 As String = f6.Field("100:200")
        f6.Focus(0) = "100:200:1"
        r6.RetryPending(none)
        Check("w1056 P040: half a case change + input -> no character missing", mid6 = "herr müll" AndAlso String.Equals(f6.Field("100:200"), "herr müller.", System.StringComparison.OrdinalIgnoreCase))
        ' line break chords go on after an input
        Dim f7 As New FakeFields With {.Paused = "modifier"}
        Dim r7 = NewW951Receiver(f7)
        r7.LineBreakNow = Function() DictationOps.LineSoft
        r7.HandleSegmentsForTest("h", StepSeg(1, "[" & O("paragraph") & "," & T("Neu") & "]"))
        f7.Paused = "" : f7.Focus(0) = "100:200:9"
        r7.RetryPending(none)
        Check("w1056 P040: line breaks after the pause", f7.Field("100:200") = vbLf & vbLf & "Neu")
        ' a destructive step that waited while the person typed is left out and told
        Dim f8 As New FakeFields()
        Dim r8 = NewW951Receiver(f8)
        r8.HandleSegmentsForTest("i", StepSeg(1, "[" & T("Mein Text") & "]"))
        f8.Paused = "modifier"
        r8.HandleSegmentsForTest("i", StepSeg(2, "[" & O("deleteLastWord") & "]"))
        f8.Paused = "" : f8.Focus(0) = "100:200:1"
        r8.RetryPending(none)
        Check("w1056 P040: deletion after an input -> nothing deleted, hint", f8.Field("100:200") = "Mein Text" AndAlso r8.RestLostCount = 1)
        ' other field during the wait
        Dim f9 As New FakeFields With {.AcceptNext = 9}
        Dim r9 = NewW951Receiver(f9)
        r9.HandleSegmentsForTest("j", StepSeg(1, "[" & T("Guten Tag") & "," & T("Ende") & "]"))
        f9.Focus(0) = "300:400:1"
        r9.RetryPending(none)
        Check("w1056 P040: other field during the wait -> rest never typed there, hint", f9.Field("300:400") = "" AndAlso r9.RestDroppedCount = 1 AndAlso Not r9.HasPending)
        ' given up after the time limit: told for steps and for final text, not for an interim text
        For Each c In {System.Tuple.Create(StepSeg(1, "[" & T("weg") & "]"), 1, "steps"), System.Tuple.Create("[{""seg"":1,""text"":""weg"",""final"":true}]", 1, "final text"),
                       System.Tuple.Create("[{""seg"":1,""text"":""weg"",""final"":false}]", 0, "interim text")}
            Dim g As New FakeFields With {.Paused = "ownwindow"}
            Dim rg = NewW951Receiver(g)
            Dim clock = {1000L}
            rg.NowMs = Function() clock(0)
            rg.HandleSegmentsForTest("k", c.Item1)
            clock(0) += DictationReceiver.RetryWindowMs + 1
            rg.RetryPending(none)
            Check("w1056 P040: given up -> hint for " & c.Item3 & " = " & c.Item2, Not rg.HasPending AndAlso rg.RestLostCount = c.Item2 AndAlso g.Injects = 0)
            g.Paused = ""
            rg.HandleSegmentsForTest("k", If(c.Item2 = 0, "[{""seg"":1,""text"":""weg."",""final"":true}]", StepSeg(2, "[" & T("Neu.") & "]")))
            Check("w1056 P040: ... the dictation goes on (" & c.Item3 & ")", g.Field("100:200") = If(c.Item2 = 0, "weg.", "Neu."))
        Next
        ' the queue is full
        Dim fq As New FakeFields With {.Paused = "modifier"}
        Dim rq = NewW951Receiver(fq)
        For i As Integer = 1 To DictationReceiver.MaxQueued + 1
            rq.HandleSegmentsForTest("l", StepSeg(i, "[" & T("x") & "]"))
        Next
        Check("w1056 P040: queue full -> the oldest is told as lost", rq.QueuedCount = DictationReceiver.MaxQueued AndAlso rq.RestLostCount = 1)
    End Sub

    ' ---- P44-P031: NFC code points, all or nothing
    Private Sub W1056Limits()
        Dim f = {"10:20:0"}
        Dim emoji As String = String.Concat(System.Linq.Enumerable.Repeat(ChrW(&HD83D) & ChrW(&HDE00), 1000))
        Dim e1 As New SimEditor()
        Dim r1 = NewOpsReceiver(e1, f)
        r1.HandleSegmentsForTest("a", StepSeg(1, "[" & T(emoji) & "," & O("newLine") & "," & T(emoji) & "]"))
        Check("w1056 P031: 2000 characters outside the basic plane in two steps -> all typed", e1.ToString() = emoji & vbLf & emoji)
        Dim e2 As New SimEditor()
        Dim r2 = NewOpsReceiver(e2, f)
        r2.HandleSegmentsForTest("a", StepSeg(1, "[" & T(emoji) & "," & O("deleteLastWord") & "," & T(emoji & "x") & "]"))
        Check("w1056 P031: 2001 -> no step, only the spoken words", e2.ToString() = "(fallback)" AndAlso e2.Plans = 1)
        Dim decomposed As String = String.Concat(System.Linq.Enumerable.Repeat("a" & ChrW(&H308), 2000))
        Dim e3 As New SimEditor()
        Dim r3 = NewOpsReceiver(e3, f)
        r3.HandleSegmentsForTest("a", StepSeg(1, "[" & T(decomposed) & "]"))
        r3.HandleSegmentsForTest("a", "[{""seg"":2,""text"":" & System.Text.Json.JsonSerializer.Serialize(decomposed) & ",""final"":true}]")
        Dim composed As String = New String(ChrW(&HE4), 2000)
        Check("w1056 P031: a + U+0308 counts as one (steps and plain text)", e3.ToString() = composed & " " & composed)
        Dim e4 As New SimEditor()
        Dim r4 = NewOpsReceiver(e4, f)
        r4.HandleSegmentsForTest("a", StepSeg(1, "[" & T(New String("w"c, 2000)) & "," & O("deleteLastWord") & "]"))
        r4.HandleSegmentsForTest("a", StepSeg(2, "[" & T("neu") & "]"))
        Check("w1056 P031: an own text of 2000 characters can be deleted", e4.ToString() = "neu")
        Dim ops As New System.Collections.Generic.List(Of String)(System.Linq.Enumerable.Repeat(O("newLine"), 20)) From {T("x")}
        Dim e5 As New SimEditor()
        Dim r5 = NewOpsReceiver(e5, f)
        r5.HandleSegmentsForTest("a", StepSeg(1, "[" & String.Join(",", ops) & "]"))
        ops.Add(O("newLine"))
        Dim e6 As New SimEditor()
        Dim r6 = NewOpsReceiver(e6, f)
        r6.HandleSegmentsForTest("a", StepSeg(1, "[" & String.Join(",", ops) & "]"))
        Check("w1056 P031: 20 operations run, 21 -> no step", e5.ChordsSeen.Count = 20 AndAlso e6.ChordsSeen.Count = 0 AndAlso e6.ToString() = "(fallback)")
        Dim e7 As New SimEditor()
        Dim r7 = NewOpsReceiver(e7, f)
        r7.HandleSegmentsForTest("a", "[{""seg"":1,""text"":""" & New String("x"c, 2001) & """,""final"":true}]")
        Check("w1056 P040: a finished text beyond the limit is not dropped silently", e7.Plans = 0 AndAlso r7.RestLostCount = 1)
    End Sub

    ' ---- P44-P025: only 410 ends a registration (fake Helper over HTTP, fake keyboard)
    Private Sub W1056Connection()
        Check("w1056 P025: waiting time of a 429", DictationReceiver.RetryAfterMs("{""error"":""rate_limited"",""retryAfterMs"":4200}") = 4200 AndAlso DictationReceiver.RetryAfterMs("{}") = 10000 AndAlso
              DictationReceiver.RetryAfterMs("") = 10000 AndAlso DictationReceiver.RetryAfterMs("[1]") = 10000 AndAlso DictationReceiver.RetryAfterMs("{""retryAfterMs"":5}") = 1000 AndAlso
              DictationReceiver.RetryAfterMs("{""retryAfterMs"":1e99}") = 60000 AndAlso DictationReceiver.RetryAfterMs("{""retryAfterMs"":""5""}") = 10000)
        Check("w1056 P025: only these answers keep the registration", DictationReceiver.KeepsRegistration(429) AndAlso DictationReceiver.KeepsRegistration(500) AndAlso DictationReceiver.KeepsRegistration(503) AndAlso
              Not DictationReceiver.KeepsRegistration(410) AndAlso Not DictationReceiver.KeepsRegistration(401) AndAlso Not DictationReceiver.KeepsRegistration(404))
        Dim rid As String = "r" & New String("a"c, 24), rid2 As String = "r" & New String("b"c, 24)
        Dim s1 As String = "s0123456789abcdef", s2 As String = "s1111111111111111"
        Dim segs = Function(session As String, cursor As Integer, items As String) "200|{""state"":""active"",""session"":""" & session & """,""segments"":[" & items & "],""cursor"":""" & session & ":" & cursor & """}"
        Dim seg = Function(n As Integer, text As String) "{""seg"":" & n & ",""text"":""" & text & """,""final"":true}"
        Dim answers As String() = {
            "200|{""receiver"":""" & rid & """}",
            segs(s1, 1, seg(1, "Eins.")),
            "429|{""error"":""rate_limited"",""retryAfterMs"":1000}",
            segs(s1, 4, seg(2, "Zwei.") & "," & seg(3, "Drei.") & "," & seg(4, "Vier.")),
            "500|{}",
            "DROP|",
            segs(s2, 1, seg(1, "Neu.")),
            "410|{""error"":""receiver_gone""}",
            "200|{""receiver"":""" & rid2 & """}",
            "200|{""state"":""stopped"",""cursor"":""""}"}
        Dim typed As New FakeFields()
        Dim states As New System.Collections.Generic.List(Of String)()
        Dim bodies = RunAgainst(answers, typed, states)
        Dim polls = System.Linq.Enumerable.ToList(System.Linq.Enumerable.Where(bodies, Function(b) b.Contains("""op"":""poll""")))
        Dim registers As Integer = System.Linq.Enumerable.Count(bodies, Function(b) b.Contains("""op"":""register"""))
        Check("w1056 P025: after 429, 500 and a broken connection the same id and cursor; one new registration, after the 410", registers = 2 AndAlso polls.Count >= 8 AndAlso
              polls(2).Contains(rid) AndAlso polls(2).Contains(s1 & ":1") AndAlso polls(4).Contains(rid) AndAlso polls(4).Contains(s1 & ":4") AndAlso
              polls(5).Contains(rid) AndAlso polls(5).Contains(s1 & ":4") AndAlso polls(7).Contains(rid2) AndAlso polls(7).Contains(s2 & ":1"))
        Check("w1056 P025/P026: every finished piece typed once, in order, also with a new session and no 'stopped'", typed.Field("100:200") = "Eins. Zwei. Drei. Vier.Neu.")
        Check("w1056 P025: a short wait does not turn the display to offline before the 500", states.IndexOf("offline") < 0 OrElse states.IndexOf("offline") > states.IndexOf("active"))
        ' a rest that still waits when the phone stops is typed, not thrown away
        Dim held As New FakeFields With {.Paused = "modifier"}
        System.Threading.Tasks.Task.Run(Sub()
                                            System.Threading.Thread.Sleep(3500)
                                            held.Paused = ""
                                        End Sub)
        RunAgainst({"200|{""receiver"":""" & rid & """}", segs(s1, 1, seg(1, "Letzter Satz.")), "200|{""state"":""stopped"",""cursor"":""""}"}, held, New System.Collections.Generic.List(Of String)(), 5000)
        Check("w1056 P040: the last sentence waits and is typed although the phone stopped", held.Field("100:200") = "Letzter Satz.")
    End Sub

    Private Function RunAgainst(answers As String(), typed As FakeFields, states As System.Collections.Generic.List(Of String), Optional lastWaitMs As Integer = 300) As System.Collections.Generic.List(Of String)
        Dim listener As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        listener.Start()
        Dim bodies As New System.Collections.Generic.List(Of String)()
        Dim server = System.Threading.Tasks.Task.Run(
            Sub()
                Try
                    For Each a In answers
                        Dim accept = listener.AcceptTcpClientAsync()
                        If Not accept.Wait(15000) Then Exit For
                        Using client = accept.Result
                            Dim stream = client.GetStream()
                            Dim data As New System.IO.MemoryStream()
                            Dim buf(16383) As Byte
                            Dim want As Integer = -1, body As String = ""
                            Do
                                Dim n As Integer = stream.Read(buf, 0, buf.Length)
                                If n <= 0 Then Exit Do
                                data.Write(buf, 0, n)
                                Dim all As String = System.Text.Encoding.UTF8.GetString(data.ToArray())
                                Dim cut As Integer = all.IndexOf(vbCrLf & vbCrLf, System.StringComparison.Ordinal)
                                If cut < 0 Then Continue Do
                                Dim m = System.Text.RegularExpressions.Regex.Match(all.Substring(0, cut), "Content-Length:\s*(\d+)", System.Text.RegularExpressions.RegexOptions.IgnoreCase)
                                want = If(m.Success, Integer.Parse(m.Groups(1).Value), 0)
                                body = all.Substring(cut + 4)
                            Loop Until want >= 0 AndAlso System.Text.Encoding.UTF8.GetByteCount(body) >= want
                            SyncLock bodies
                                bodies.Add(body)
                            End SyncLock
                            Dim parts = a.Split("|"c, 2)
                            If parts(0) = "DROP" Then Continue For
                            Dim payload = System.Text.Encoding.UTF8.GetBytes(parts(1))
                            Dim head = System.Text.Encoding.ASCII.GetBytes("HTTP/1.1 " & parts(0) & " X" & vbCrLf & "Content-Type: application/json" & vbCrLf & "Content-Length: " & payload.Length & vbCrLf & "Connection: close" & vbCrLf & vbCrLf)
                            stream.Write(head, 0, head.Length)
                            stream.Write(payload, 0, payload.Length)
                        End Using
                    Next
                Finally
                    listener.Stop()
                End Try
            End Sub)
        Dim cfg As New ClientConfig With {.HelperUrl = "http://127.0.0.1:" & DirectCast(listener.LocalEndpoint, System.Net.IPEndPoint).Port, .DictationReceiver = True}
        Dim receiver As New DictationReceiver(Function() cfg)
        receiver.SendKeys = AddressOf typed.Send
        receiver.FocusNow = Function() typed.Focus(0)
        receiver.PausedNow = Function() typed.Paused.Length > 0
        receiver.LineBreakNow = Function() DictationOps.LineSoft
        AddHandler receiver.StateChanged, Sub(s) states.Add(s)
        receiver.Start()
        server.Wait(60000)
        System.Threading.Thread.Sleep(lastWaitMs)
        receiver.Stop()
        SyncLock bodies
            Return New System.Collections.Generic.List(Of String)(bodies)
        End SyncLock
    End Function
End Module
