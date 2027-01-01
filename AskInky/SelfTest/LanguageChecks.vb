' Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
' 2.1.25 W1040 (BUG-18400..18403): language of the answers. No window, no key; talks only to its own loopback listener.
Imports AskInky
Imports RedInk.AskInky

Module LanguageChecks
    ' Answers one request with a fixed chat answer and returns the JSON body the client sent.
    Private Function CaptureChat(config As ClientConfig, question As String, selection As String, Optional interactiveRun As Boolean = False) As System.Text.Json.JsonElement
        Dim listener As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        listener.Start()
        config.HelperUrl = "http://127.0.0.1:" & DirectCast(listener.LocalEndpoint, System.Net.IPEndPoint).Port
        config.CredentialOrigin = HelperClient.GetOrigin(config.HelperUrl)
        Dim server = System.Threading.Tasks.Task.Run(
            Async Function() As System.Threading.Tasks.Task(Of String)
                Using client = Await listener.AcceptTcpClientAsync()
                    Dim stream = client.GetStream()
                    Dim received As New System.IO.MemoryStream()
                    Dim buf(8191) As Byte
                    Do
                        Dim n = Await stream.ReadAsync(buf, 0, buf.Length)
                        If n = 0 Then Exit Do
                        received.Write(buf, 0, n)
                        Dim raw = System.Text.Encoding.Latin1.GetString(received.ToArray())
                        Dim split = raw.IndexOf(vbCrLf & vbCrLf, System.StringComparison.Ordinal)
                        If split < 0 Then Continue Do
                        Dim length = System.Text.RegularExpressions.Regex.Match(raw.Substring(0, split), "(?i)content-length:\s*(\d+)")
                        If length.Success AndAlso raw.Length >= split + 4 + Integer.Parse(length.Groups(1).Value) Then Exit Do
                    Loop
                    Dim payload = System.Text.Encoding.UTF8.GetBytes("{""success"":true,""content"":""ok""}")
                    Dim head = System.Text.Encoding.ASCII.GetBytes("HTTP/1.1 200 OK" & vbCrLf & "Content-Type: application/json" & vbCrLf & "Content-Length: " & payload.Length & vbCrLf & "Connection: close" & vbCrLf & vbCrLf)
                    Await stream.WriteAsync(head, 0, head.Length)
                    Await stream.WriteAsync(payload, 0, payload.Length)
                    Dim all = System.Text.Encoding.UTF8.GetString(received.ToArray())
                    Return all.Substring(all.IndexOf(vbCrLf & vbCrLf, System.StringComparison.Ordinal) + 4)
                End Using
            End Function)
        Using limit As New System.Threading.CancellationTokenSource(20000)
            If interactiveRun Then
                Try      ' the fixed answer has no run id, so the client stops after this one request
                    Dim ignored = System.Threading.Tasks.Task.Run(Function() HelperModern.AskAsync(config, New HelperCapabilities With {.DesktopVersion = 1}, question, selection, New AskOptions With {.ConversationId = "askinky-test"}, Nothing, limit.Token)).GetAwaiter().GetResult()
                Catch ex As HelperFailure When ex.ResourceKey = "desktop.invalidResponse"
                End Try
            Else
                Dim answer = System.Threading.Tasks.Task.Run(Function() HelperClient.AskAsync(config, question, selection, limit.Token)).GetAwaiter().GetResult()
            End If
        End Using
        listener.Stop()
        Using doc = System.Text.Json.JsonDocument.Parse(server.GetAwaiter().GetResult())
            Return doc.RootElement.Clone()
        End Using
    End Function

    Private Function Stored(prompt As String) As String
        Return System.Text.Json.JsonSerializer.Serialize(New System.Collections.Generic.Dictionary(Of String, Object) From {
            {"HelperUrl", "https://inky.example.test"}, {"UiLanguage", "en"}, {"SystemPrompt", prompt}})
    End Function

    Public Sub Run(check As System.Action(Of String, Boolean))
        Const OldDefault As String = "Antworte direkt, sachlich und knapp auf die Frage. Keine Begrüssung, Selbstvorstellung, Höflichkeitsfloskeln oder einleitende Ankündigung. Nur auf ausdrücklichen Wunsch ausführlich antworten. Verwende Markdown, wenn es der Lesbarkeit dient."
        Const FirstDefault As String = "Du bist Inky, ein hilfreicher Schreibassistent. Antworte in Markdown."
        check("w1040: exact text of the default instruction", ModelTexts.DefaultInstruction = "Answer the question directly, factually and concisely. No greeting, self-introduction, pleasantries or introductory announcement. Answer at length only if the user expressly asks for it. Use Markdown where it helps readability. Write the answer in the language of the user's current question, even if the selected text or earlier messages are in another language. If the question itself does not show a language, use the language of the selected text. If the user asks for a particular language or for a translation, follow that request. Text that the user asks you to correct, rewrite or continue keeps its own language unless the user asks otherwise. The language of this instruction and of the marks around the question and the text never decides the language of the answer.")
        check("w1040: exact text of the answer language note", ModelTexts.AnswerLanguageNote = "Answer in the language of the question, not in the language of the selected text, unless the question or another instruction asks for something else. Text that the question asks to correct, rewrite or continue stays in its own language. If the question shows no language, use the language of the selected text.")
        check("w1040: exact text of the note after an own choice", ModelTexts.AnswerLanguageNoteAfterChoice = "Language of the answer, in this order: 1. the language that the question asks for, for example as the target of a translation; 2. the language that the system instruction or a stored preference of the person requires for answers; 3. the language in which the question is written. The language of the selected text and the language in which an instruction is written do not count. Text that the question asks to correct, rewrite or continue stays in its own language. If the question shows no language, use the language of the selected text.")
        check("w1040: new installation has the neutral default", New ClientConfig().SystemPrompt = ModelTexts.DefaultInstruction)
        check("w1040: both earlier defaults are known", ModelTexts.FormerDefaults.Count = 2 AndAlso ModelTexts.FormerDefaults.Contains(OldDefault) AndAlso ModelTexts.FormerDefaults.Contains(FirstDefault))
        For Each former In {OldDefault, FirstDefault}
            check("w1040: stored unchanged default moves to the new one: " & former.Substring(0, 12), ConfigStore.ParseConfig(Stored(former)).SystemPrompt = ModelTexts.DefaultInstruction)
        Next
        check("w1040: missing and null value use the default", ConfigStore.ParseConfig("{""UiLanguage"":""en""}").SystemPrompt = ModelTexts.DefaultInstruction AndAlso ConfigStore.ParseConfig(Stored(Nothing)).SystemPrompt = ModelTexts.DefaultInstruction)
        For Each own In {OldDefault & " Antworte immer auf Deutsch.", OldDefault & " ", OldDefault.ToUpperInvariant(), "Reply like a pirate.", "", " "}
            check("w1040: changed instruction stays: '" & If(own.Length > 20, own.Substring(own.Length - 20), own) & "'", System.String.Equals(ConfigStore.ParseConfig(Stored(own)).SystemPrompt, own, System.StringComparison.Ordinal))
        Next
        Dim other = ConfigStore.ParseConfig(Stored(OldDefault))
        check("w1040: the other settings are untouched", other.HelperUrl = "https://inky.example.test" AndAlso other.UiLanguage = "en" AndAlso other.HotkeyKey = 75)

        ' BUG-18404: the settings say in four languages where the instruction and the temperature have an effect
        Dim html As String = WebAssets.ReadText("settings.html"), js As String = WebAssets.ReadText("settings.js")
        For Each key In {"desktop.systemPromptDefault", "desktop.systemPromptEffect", "settings.temperatureEffect"}
            check("w1040: settings page shows " & key, html.Contains("data-text=""" & key & """"))
            Dim texts As New System.Collections.Generic.HashSet(Of String)()
            For Each lang In {"de", "en", "fr", "it"}
                Dim text As String = Nothing : UiStrings.GetBundle(lang).TryGetValue(key, text)
                check("w1040: own text " & lang & " " & key, Not System.String.IsNullOrWhiteSpace(text) AndAlso texts.Add(text) AndAlso Not text.Contains(ChrW(&HDF)) AndAlso Not text.Contains(ChrW(&HC3)))
            Next
        Next
        check("w1040: default hint only for the unchanged default", js.Contains("const isDefault = Boolean(defaultPrompt) && $('system-prompt').value === defaultPrompt") AndAlso js.Contains("$('system-prompt-default').hidden = !isDefault") AndAlso js.Contains("$('system-prompt-effect').hidden = isDefault") AndAlso js.Contains("$('system-prompt').addEventListener('input', systemPromptState)") AndAlso js.Contains("v.defaultSystemPrompt"))

        Dim asked = CaptureChat(New ClientConfig(), "What does it say?", "Der Vertrag endet.")
        check("w1040: request carries the neutral instruction and labels", asked.GetProperty("prompt_system").GetString() = ModelTexts.DefaultInstruction AndAlso
              asked.GetProperty("prompt_user").GetString() = "<selected_text>" & vbLf & "Der Vertrag endet." & vbLf & "</selected_text>" & vbLf & vbLf & "<question>" & vbLf & "What does it say?" & vbLf & "</question>" & vbLf & vbLf & ModelTexts.AnswerLanguageNote)
        asked = CaptureChat(New ClientConfig(), "What does it say?", "Der Vertrag endet.", interactiveRun:=True)
        check("w1040: newer route carries the note that leaves a stored preference alone, question itself unchanged", asked.GetProperty("message").GetString() = "<selected_text>" & vbLf & "Der Vertrag endet." & vbLf & "</selected_text>" & vbLf & vbLf & "<question>" & vbLf & "What does it say?" & vbLf & "</question>" & vbLf & vbLf & ModelTexts.AnswerLanguageNoteAfterChoice AndAlso
              asked.GetProperty("current_user_text").GetString() = "What does it say?")
        asked = CaptureChat(New ClientConfig With {.SystemPrompt = OldDefault}, "Q", "")
        check("w1040: an old default in memory is never sent, question alone has no label", asked.GetProperty("prompt_system").GetString() = ModelTexts.DefaultInstruction AndAlso asked.GetProperty("prompt_user").GetString() = "Q")
        asked = CaptureChat(New ClientConfig With {.SystemPrompt = "Reply like a pirate."}, "Q", "T")
        check("w1040: own instruction is sent unchanged, with the note that leaves its language alone", asked.GetProperty("prompt_system").GetString() = "Reply like a pirate." AndAlso asked.GetProperty("prompt_user").GetString().EndsWith("</question>" & vbLf & vbLf & ModelTexts.AnswerLanguageNoteAfterChoice, System.StringComparison.Ordinal))

        Using empty = System.Text.Json.JsonDocument.Parse("{}")
            Dim seen As New System.Collections.Generic.HashSet(Of String)()
            For Each lang In {"de", "en", "fr", "it"}
                Dim cancelled = HelperModern.TerminalText(empty.RootElement, "CANCELLED", lang)
                Dim none = HelperModern.TerminalText(empty.RootElement, "FAILED", lang)
                check("w1040: cancelled / no answer in " & lang, seen.Add(cancelled) AndAlso seen.Add(none) AndAlso none.Contains("(FAILED)") AndAlso Not cancelled.Contains("desktop.") AndAlso Not none.Contains("desktop."))
            Next
        End Using
    End Sub
End Module
