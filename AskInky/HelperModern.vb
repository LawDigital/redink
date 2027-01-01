' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: HelperModern.vb
' Purpose: Ask Inky 2 features of newer Helpers: capability negotiation, agent mode, thinking level,
'          web search, sign-in without a link, Microsoft sign-in, file text and self-update.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Part of Red Ink (AskInky). P18 W367 compatibility rule: every new request field is sent ONLY when the
' Helper announced it (capabilities desktopClientVersion >= 1, discovery, /auth/entra/status). Older and
' "mini" Helpers keep the unchanged /llm/chat path; they never receive an unknown field.
Public NotInheritable Class HelperModelCapability
    Public Property Key As String = ""
    Public Property ThinkingLevels As New System.Collections.Generic.List(Of String)()
    Public Property ThinkingStart As String = ""
    Public Property WebGrounding As Boolean
End Class

Public NotInheritable Class HelperCapabilities
    Public Property DesktopVersion As Integer
    Public Property AgentAvailable As Boolean
    Public Property WebSearchAvailable As Boolean
    Public Property DefaultModelKey As String = ""
    Public Property Models As New System.Collections.Generic.List(Of HelperModelCapability)()
    Public Function ModelFor(key As String) As HelperModelCapability
        Dim wanted As String = If(String.IsNullOrWhiteSpace(key), DefaultModelKey, key.Trim())
        Return Models.FirstOrDefault(Function(m) String.Equals(m.Key, wanted, System.StringComparison.Ordinal))
    End Function
End Class

Public NotInheritable Class AskOptions
    Public Property Agent As Boolean
    Public Property ThinkingLevel As String = ""
    Public Property Web As Boolean
    Public Property ConversationId As String = ""
    Public Property ThreadId As String = ""
    ' 2.1.40 (BUG-19211): run id and thread id, as soon as the Helper has accepted the question.
    Public Property Started As System.Action(Of String, String)
    ' What happens to the run on the Helper when the waiting is stopped.
    Public Property StopRun As System.Func(Of RunStop)
End Class

Public Enum RunStop
    Cancel                  ' the person stopped: at once, without holding up the window
    CancelAndWait           ' Ask Inky ends: up to five seconds
    Keep                    ' the question goes on after an installation
End Enum

Public NotInheritable Class AskOutcome
    Public Property Text As String = ""
    Public Property ThreadId As String = ""
    Public Property Status As String = ""
End Class

Public NotInheritable Class PairingStart
    Public Property Handle As String = ""
    Public Property Code As String = ""
    Public Property PollAfterSeconds As Integer = 3
    Public Property ExpiresIn As Integer = 900
End Class

Public NotInheritable Class SignInOffer
    Public Property MailPairing As Boolean
    Public Property Microsoft As Boolean
    ' 2.1.13 (BUG-11901): False when the server did not answer at all (wrong address or not reachable).
    Public Property Reachable As Boolean
End Class

' 2.1.18 W925 (BUG-14481): result of the server search from the e-mail address.
Friend NotInheritable Class HelperDiscovery
    Public Property Url As String = ""
    Public Property Domain As String = ""
    Public Property UnlistedHost As String = ""     ' a Red Ink server answered, but its list does not name the domain
    Public Property AnyReached As Boolean           ' at least one checked host answered (any HTTP status)
    Public ReadOnly Property Checked As New System.Collections.Generic.List(Of String)()

    ' The failure the person sees (kind stays desktop.helperNotFound, so the server field opens as before).
    Friend Function Failure() As HelperFailure
        Dim values As New System.Collections.Generic.Dictionary(Of String, String) From {
            {"domain", Domain}, {"host", UnlistedHost}, {"hosts", String.Join(", ", Checked)}}
        If UnlistedHost.Length > 0 Then Return New HelperFailure("desktop.helperNotFound", "desktop.helperNotListed", values)
        If Domain.Length = 0 Then Return New HelperFailure("desktop.helperNotFound")
        If Not AnyReached Then Return New HelperFailure("desktop.helperNotFound", "desktop.helperNotReachable", values)
        Return New HelperFailure("desktop.helperNotFound", "desktop.helperNotFoundFor", values)
    End Function
End Class

Friend NotInheritable Class DiscoveryProbe
    Public Property Doc As System.Text.Json.JsonElement?
    Public Property Reached As Boolean
End Class

Public NotInheritable Class ClientUpdateInfo
    Public Property Version As String = ""
    Public Property FileName As String = ""
    Public Property Sha256 As String = ""
    Public Property Size As Long
    Public Property SignerOrganization As String = ""
    Public Property DownloadPath As String = ""
End Class

Public NotInheritable Class HelperModern
    ' P18 W430 (BUG-4880): the running version comes from the assembly (vbproj <Version>), never from a constant
    ' that has to be raised by hand (it stayed at 2.0.4 in 2.1.0-2.1.2, so a 2.1.2 would have updated to itself).
    Public Shared ReadOnly ClientVersion As String = ReadClientVersion()

    Private Shared Function ReadClientVersion() As String
        Try
            Dim asm As System.Reflection.Assembly = GetType(HelperModern).Assembly
            Dim info As System.Reflection.AssemblyInformationalVersionAttribute = CType(System.Attribute.GetCustomAttribute(asm, GetType(System.Reflection.AssemblyInformationalVersionAttribute)), System.Reflection.AssemblyInformationalVersionAttribute)
            Dim text As String = If(info IsNot Nothing, info.InformationalVersion, "")
            Dim plus As Integer = text.IndexOf("+"c)
            If plus >= 0 Then text = text.Substring(0, plus)
            If System.Text.RegularExpressions.Regex.IsMatch(text, "^\d{1,4}\.\d{1,4}\.\d{1,6}$") Then Return text
            Dim v As System.Version = asm.GetName().Version
            If v IsNot Nothing Then Return String.Format(System.Globalization.CultureInfo.InvariantCulture, "{0}.{1}.{2}", v.Major, v.Minor, v.Build)
        Catch ex As System.Exception
            ClientLog.Write("version.read.failed", ex)
        End Try
        Return "0.0.0"
    End Function
    ' The final states of a run: see RunWait (shared with macOS).
    ' Organisations whose Authenticode signature Ask Inky accepts for a self-update.
    Private Shared ReadOnly AllowedSigners As String() = {"VISCHER AG", "LawDigital AG"}

    ' ---------------------------------------------------------------- capabilities

    ' Nothing = old or mini Helper (no interactive channel, or no desktop host kind): stay on /llm/chat.
    Public Shared Async Function GetCapabilitiesAsync(config As ClientConfig, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of HelperCapabilities)
        Try
            Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
                timeout.CancelAfter(System.TimeSpan.FromSeconds(20))
                Using req As System.Net.Http.HttpRequestMessage = HelperClient.CreateRequest(config, System.Net.Http.HttpMethod.Get, "runtime/v1/interactive/capabilities?channel=office_web")
                    Using res As System.Net.Http.HttpResponseMessage = Await HelperClient.Http.SendAsync(req, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, timeout.Token)
                        If Not res.IsSuccessStatusCode Then Return Nothing
                        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(Await ReadMetadataAsync(res, timeout.Token))
                            Return ParseCapabilities(doc.RootElement)
                        End Using
                    End Using
                End Using
            End Using
        Catch ex As System.OperationCanceledException When Not cancellation.IsCancellationRequested
            ClientLog.Write("helper.capabilities.timeout")
            Return Nothing
        Catch ex As HelperFailure
            Throw
        Catch ex As System.Exception
            ClientLog.Write("helper.capabilities.unavailable", ex)
            Return Nothing
        End Try
    End Function

    Friend Shared Function ParseCapabilities(root As System.Text.Json.JsonElement) As HelperCapabilities
        If root.ValueKind <> System.Text.Json.JsonValueKind.Object Then Return Nothing
        Dim version As System.Text.Json.JsonElement
        Dim desktop As Integer = 0
        If root.TryGetProperty("desktopClientVersion", version) AndAlso version.ValueKind = System.Text.Json.JsonValueKind.Number Then version.TryGetInt32(desktop)
        If desktop < 1 Then Return Nothing
        Dim result As New HelperCapabilities With {.DesktopVersion = desktop, .DefaultModelKey = HelperClient.TextValue(root, "default_model_key")}
        Dim modes As System.Text.Json.JsonElement
        If root.TryGetProperty("supported_interaction_modes", modes) AndAlso modes.ValueKind = System.Text.Json.JsonValueKind.Array Then
            For Each mode As System.Text.Json.JsonElement In modes.EnumerateArray()
                If mode.ValueKind = System.Text.Json.JsonValueKind.String AndAlso mode.GetString() = "AGENT" Then result.AgentAvailable = True
            Next
        End If
        result.WebSearchAvailable = HelperClient.IsTrue(root, "webSearchAvailable")
        Dim models As System.Text.Json.JsonElement
        If root.TryGetProperty("available_models", models) AndAlso models.ValueKind = System.Text.Json.JsonValueKind.Array Then
            For Each item As System.Text.Json.JsonElement In models.EnumerateArray()
                Dim key As String = HelperClient.TextValue(item, "key")
                If key.Length = 0 OrElse key.Length > 256 Then Continue For
                Dim model As New HelperModelCapability With {.Key = key, .WebGrounding = HelperClient.IsTrue(item, "webGrounding"), .ThinkingStart = HelperClient.TextValue(item, "thinkingStart")}
                Dim levels As System.Text.Json.JsonElement
                If item.TryGetProperty("thinkingLevels", levels) AndAlso levels.ValueKind = System.Text.Json.JsonValueKind.Array Then
                    For Each level As System.Text.Json.JsonElement In levels.EnumerateArray()
                        If level.ValueKind = System.Text.Json.JsonValueKind.String AndAlso level.GetString().Length <= 24 Then model.ThinkingLevels.Add(level.GetString())
                    Next
                End If
                result.Models.Add(model)
            Next
        End If
        Return result
    End Function

    ' ---------------------------------------------------------------- asking (interactive runs)

    Private Shared Sub AddDesktopHeaders(req As System.Net.Http.HttpRequestMessage, conversationId As String)
        req.Headers.Add("X-RedInk-Office-Host", "desktop")
        If Not String.IsNullOrEmpty(conversationId) Then req.Headers.Add("X-RedInk-Office-Conversation-Document", conversationId)
    End Sub

    Public Shared Function NewConversationId() As String
        Return "askinky-" & System.Guid.NewGuid().ToString("N")
    End Function

    Public Shared Async Function AskAsync(config As ClientConfig, caps As HelperCapabilities, prompt As String, text As String, options As AskOptions,
                                          progress As System.Action(Of Integer, Boolean), cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of AskOutcome)
        Dim userContent As String = RedInk.AskInky.ModelTexts.UserContent(prompt, text, True)
        Dim body As New System.Collections.Generic.Dictionary(Of String, Object) From {
            {"channel", "office_web"},
            {"interaction_mode", If(options.Agent AndAlso caps.AgentAvailable, "AGENT", "STANDARD")},
            {"message", userContent},
            {"current_user_text", prompt},
            {"interface_language", config.UiLanguage},
            {"client_request_id", System.Guid.NewGuid().ToString()},
            {"host_context", New System.Collections.Generic.Dictionary(Of String, Object) From {
                {"host_kind", "desktop"}, {"client_version", "askinky-" & ClientVersion}, {"conversation_document_id", options.ConversationId}}}}
        If Not options.Agent AndAlso Not String.IsNullOrWhiteSpace(config.Model) Then body("model_selection") = config.Model.Trim()
        If Not String.IsNullOrEmpty(options.ThreadId) Then body("thread_id") = options.ThreadId
        Dim model As HelperModelCapability = caps.ModelFor(config.Model)
        If Not String.IsNullOrEmpty(options.ThinkingLevel) AndAlso options.ThinkingLevel <> "default" AndAlso model IsNot Nothing AndAlso model.ThinkingLevels.Contains(options.ThinkingLevel) Then
            body("thinking_level") = options.ThinkingLevel
        End If
        If options.Web AndAlso Not options.Agent Then body("web_grounding") = True
        Dim json As String = System.Text.Json.JsonSerializer.Serialize(body)
        HelperClient.LastRequest = If(config.ShowLlmDebug, json, "")
        HelperClient.LastResponse = ""
        Dim runId As String
        Dim outcome As New AskOutcome()
        ' 2.1.42 (BUG-19412): stopped before the Helper has told the number of the run: the run is cancelled as soon as the number is
        ' known. That holds for every kind of stop: without its number a run cannot be kept for later either.
        Using res As System.Net.Http.HttpResponseMessage = Await RedInk.AskInky.RunStart.SendAsync(HelperClient.Http,
            Function() As System.Net.Http.HttpRequestMessage
                Dim req As System.Net.Http.HttpRequestMessage = HelperClient.CreateRequest(config, System.Net.Http.HttpMethod.Post, "runtime/v1/interactive/runs")
                AddDesktopHeaders(req, options.ConversationId)
                req.Content = New System.Net.Http.StringContent(json, System.Text.Encoding.UTF8, "application/json")
                Return req
            End Function,
            Sub(started As String) CancelQuietly(config, started, options.ConversationId), cancellation)
            Dim answer As String = Await res.Content.ReadAsStringAsync()
            If Not res.IsSuccessStatusCode Then
                If CInt(res.StatusCode) = 413 Then Throw New HelperFailure("desktop.historyTooLong", 413)
                Throw HelperClient.QuestionFailure(res, config)
            End If
            Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(answer)
                runId = HelperClient.TextValue(doc.RootElement, "run_id")
                outcome.ThreadId = HelperClient.TextValue(doc.RootElement, "thread_id")
            End Using
        End Using
        If Not System.Text.RegularExpressions.Regex.IsMatch(runId, "^[0-9a-fA-F-]{36}$") Then Throw New HelperFailure("desktop.invalidResponse")
        If options.Started IsNot Nothing Then options.Started.Invoke(runId, outcome.ThreadId)
        Dim finished As AskOutcome = Await WaitForRunAsync(config, runId, options, progress, cancellation)
        If finished Is Nothing Then Throw New HelperFailure("desktop.runGone", 404)
        finished.ThreadId = outcome.ThreadId
        Return finished
    End Function

    ' Replaced in the self-test only (shorter pauses).
    Friend Shared NewRunWait As System.Func(Of RedInk.AskInky.RunWait) = Function() New RedInk.AskInky.RunWait()

    ' Waits for a run the Helper has accepted, also for one of an earlier try. Nothing = the Helper does not know it (any more).
    ' progress: seconds, and whether the connection is interrupted at the moment.
    Public Shared Async Function WaitForRunAsync(config As ClientConfig, runId As String, options As AskOptions, progress As System.Action(Of Integer, Boolean),
                                                 cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of AskOutcome)
        Dim reply As RedInk.AskInky.RunReply
        Dim ending As RunStop = RunStop.Keep
        Dim cancelling As System.Threading.Tasks.Task = System.Threading.Tasks.Task.CompletedTask
        Dim noted As Boolean = False
        ' 2.1.42: decided and noted within the stop itself. The code after the waiting may come too late when Ask Inky ends.
        Dim note As System.Action =
            Sub()
                If noted Then Return
                noted = True
                ending = If(options.StopRun Is Nothing, RunStop.CancelAndWait, options.StopRun.Invoke())
                If ending = RunStop.Keep Then Return
                cancelling = RedInk.AskInky.RunStart.InBackground(
                    Function() As System.Threading.Tasks.Task
                        CancelQuietly(config, runId, options.ConversationId)
                        Return System.Threading.Tasks.Task.CompletedTask
                    End Function)
            End Sub
        Dim watch As System.Threading.CancellationTokenRegistration = cancellation.Register(note)
        Try
            reply = Await NewRunWait().WaitAsync(HelperClient.Http,
                Function() As System.Net.Http.HttpRequestMessage
                    Dim req As System.Net.Http.HttpRequestMessage = HelperClient.CreateRequest(config, System.Net.Http.HttpMethod.Get, "runtime/v1/interactive/runs/" & runId)
                    AddDesktopHeaders(req, options.ConversationId)
                    Return req
                End Function,
                Function(res As System.Net.Http.HttpResponseMessage) System.Threading.Tasks.Task.FromResult(Of System.Exception)(HelperClient.StatusFailure(res, config)),
                progress, cancellation)
        Catch ex As System.OperationCanceledException          ' only when the person or the end of Ask Inky stopped the waiting
            watch.Dispose()                                      ' from here on the stop has been noted, or it never will be
            note()
            If ending = RunStop.CancelAndWait Then cancelling.Wait()
            Throw
        Finally
            watch.Dispose()
        End Try
        Select Case reply.Outcome
            Case RedInk.AskInky.RunEnd.Gone : Return Nothing
            Case RedInk.AskInky.RunEnd.Interrupted : Throw New HelperFailure("desktop.interruptedKept")
            Case RedInk.AskInky.RunEnd.Unfinished : Throw New HelperFailure("desktop.stillRunning")
        End Select
        If config.ShowLlmDebug Then HelperClient.LastResponse = reply.Body
        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(reply.Body)
            Return New AskOutcome With {.Status = reply.Status, .Text = TerminalText(doc.RootElement, reply.Status, config.UiLanguage)}
        End Using
    End Function

    Private Shared Sub CancelQuietly(config As ClientConfig, runId As String, conversationId As String)
        Try
            Using req As System.Net.Http.HttpRequestMessage = HelperClient.CreateRequest(config, System.Net.Http.HttpMethod.Post, "runtime/v1/interactive/runs/" & runId & "/cancel")
                AddDesktopHeaders(req, conversationId)
                req.Content = New System.Net.Http.StringContent("{}", System.Text.Encoding.UTF8, "application/json")
                HelperClient.Http.SendAsync(req).Wait(5000)
            End Using
        Catch ex As System.Exception
            ClientLog.Write("helper.run.cancel.failed", ex)
        End Try
    End Sub

    ' The Helper's terminal projection: 'result' is the answer; failures carry a user 'presentation'.
    Friend Shared Function TerminalText(root As System.Text.Json.JsonElement, status As String, language As String) As String
        Dim answer As String = HelperClient.TextValue(root, "result")
        Dim presentation As String = ""
        Dim value As System.Text.Json.JsonElement
        If root.TryGetProperty("presentation", value) Then
            If value.ValueKind = System.Text.Json.JsonValueKind.String Then
                presentation = value.GetString()
            ElseIf value.ValueKind = System.Text.Json.JsonValueKind.Object Then
                For Each name As String In {"text", "markdown", "content", "message"}
                    Dim candidate As String = HelperClient.TextValue(value, name)
                    If candidate.Length > 0 Then presentation = candidate : Exit For
                Next
            End If
        End If
        If status = "COMPLETED" AndAlso answer.Trim().Length > 0 Then Return answer
        If answer.Trim().Length > 0 AndAlso presentation.Trim().Length > 0 AndAlso Not presentation.Contains(answer.Trim()) Then Return presentation & vbLf & vbLf & answer
        If presentation.Trim().Length > 0 Then Return presentation
        If answer.Trim().Length > 0 Then Return answer
        Return "*" & If(status = "CANCELLED", UiStrings.GetText("desktop.cancelled", language), UiStrings.GetText("desktop.noAnswer", language).Replace("{status}", status)) & "*"
    End Function

    ' ---------------------------------------------------------------- finding the Helper from the e-mail address

    ' P18 W367 (DARO UID 551): the same zero-configuration discovery as the Office add-in (W248).
    ' Candidates: https://<domain>/.well-known/redink-helper (a pointer {helper} or a discovery document),
    ' https://redink.<domain>, https://inky.<domain>. A candidate counts only when ITS OWN discovery document
    ' says product redink-helper AND lists the e-mail domain (so a foreign server cannot claim the domain).
    Public Shared Async Function DiscoverHelperAsync(email As String, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of String)
        Return (Await DiscoverHelperDetailedAsync(email, cancellation)).Url
    End Function

    ' 2.1.18 W925 (DARO UID 2258, BUG-14481): the same search, but it also tells WHY nothing was found: which host
    ' names were checked, whether any of them answered, and whether a Red Ink server answered that does not list the
    ' e-mail domain (on Inky02 the admin switched the domain list off, OfficeDiscoveryDomainsMode=off, so the person
    ' only read "kein Server gefunden"). Such a server is NEVER taken automatically (a foreign or test server must not
    ' claim a domain); the person only gets its name and may type it as the server address.
    Friend Shared Async Function DiscoverHelperDetailedAsync(email As String, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of HelperDiscovery)
        Dim result As New HelperDiscovery()
        Dim at As Integer = If(email, "").LastIndexOf("@"c)
        If at < 1 Then Return result
        Dim domain As String = email.Substring(at + 1).Trim().ToLowerInvariant()
        If Not System.Text.RegularExpressions.Regex.IsMatch(domain, "^[a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?(\.[a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?)+$") Then Return result
        result.Domain = domain
        Dim candidates As New System.Collections.Generic.List(Of String)()
        Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
            timeout.CancelAfter(System.TimeSpan.FromSeconds(25))
            result.Checked.Add(domain)
            Dim first As DiscoveryProbe = Await LookUpDetailedAsync("https://" & domain & "/.well-known/redink-helper", timeout.Token, cancellation)
            If first.Reached Then result.AnyReached = True
            Dim pointer As System.Text.Json.JsonElement? = first.Doc
            If pointer.HasValue Then
                Dim helper As String = HelperClient.TextValue(pointer.Value, "helper")
                If helper.Length = 0 Then helper = HelperClient.TextValue(pointer.Value, "origin")
                If helper.Length > 0 Then candidates.Add(helper)
            End If
            candidates.Add("https://redink." & domain)
            candidates.Add("https://inky." & domain)
            For Each candidate As String In candidates.Distinct(System.StringComparer.OrdinalIgnoreCase)
                Dim root As String
                Try
                    root = HelperClient.NormalizeHelperUrl(candidate)
                Catch
                    Continue For
                End Try
                If Not root.StartsWith("https://", System.StringComparison.OrdinalIgnoreCase) Then Continue For
                Dim host As String = root
                Try
                    host = New System.Uri(root).Host
                Catch
                End Try
                If Not result.Checked.Contains(host, System.StringComparer.OrdinalIgnoreCase) Then result.Checked.Add(host)
                Dim probe As DiscoveryProbe = Await LookUpDetailedAsync(root & "/.well-known/redink-helper", timeout.Token, cancellation)
                If probe.Reached Then result.AnyReached = True
                Dim doc As System.Text.Json.JsonElement? = probe.Doc
                If Not doc.HasValue OrElse HelperClient.TextValue(doc.Value, "product") <> "redink-helper" Then Continue For
                Dim domains As System.Text.Json.JsonElement
                If doc.Value.TryGetProperty("domains", domains) AndAlso domains.ValueKind = System.Text.Json.JsonValueKind.Array AndAlso
                   domains.EnumerateArray().Any(Function(d) d.ValueKind = System.Text.Json.JsonValueKind.String AndAlso String.Equals(d.GetString(), domain, System.StringComparison.OrdinalIgnoreCase)) Then
                    Dim origin As String = HelperClient.TextValue(doc.Value, "origin")
                    ClientLog.Write("helper.discovery.found")
                    result.Url = If(origin.StartsWith("https://", System.StringComparison.OrdinalIgnoreCase), HelperClient.NormalizeHelperUrl(origin), root)
                    Return result
                End If
                If result.UnlistedHost.Length = 0 Then result.UnlistedHost = host
            Next
        End Using
        ClientLog.Write(If(result.UnlistedHost.Length > 0, "helper.discovery.unlisted", If(result.AnyReached, "helper.discovery.none", "helper.discovery.unreachable")))
        Return result
    End Function

    ' One discovery request: the document (if any) and whether the host answered at all (any HTTP status).
    Friend Shared Async Function LookUpDetailedAsync(url As String, overall As System.Threading.CancellationToken, caller As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of DiscoveryProbe)
        caller.ThrowIfCancellationRequested()
        Dim probe As New DiscoveryProbe()
        If overall.IsCancellationRequested Then Return probe
        Using one As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(overall)
            one.CancelAfter(System.TimeSpan.FromSeconds(LookUpSeconds))
            Try
                Using res As System.Net.Http.HttpResponseMessage = Await HelperClient.Http.GetAsync(url, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, one.Token)
                    probe.Reached = True
                    If res.IsSuccessStatusCode Then
                        Dim text As String = Await ReadMetadataAsync(res, one.Token)
                        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(text)
                            If doc.RootElement.ValueKind = System.Text.Json.JsonValueKind.Object Then probe.Doc = doc.RootElement.Clone()
                        End Using
                    End If
                End Using
            Catch ex As System.OperationCanceledException When Not caller.IsCancellationRequested
                ClientLog.Write("helper.discovery.timeout")
            Catch ex As System.Exception When Not (TypeOf ex Is System.OperationCanceledException)
                ' not reachable, no TLS, not JSON: not a Red Ink server
            End Try
        End Using
        Return probe
    End Function

    ' 2.1.14 (BUG-13348, P41-O006): the search has its own time limits (8 s per address, 25 s in total). When one of
    ' them ends, the address counts as not found, so the person can type it; only a real cancel stops the sign-in.
    Friend Shared Property LookUpSeconds As Double = 8

    Friend Shared Async Function LookUpAsync(url As String, overall As System.Threading.CancellationToken, caller As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.Text.Json.JsonElement?)
        caller.ThrowIfCancellationRequested()
        If overall.IsCancellationRequested Then Return Nothing
        Using one As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(overall)
            one.CancelAfter(System.TimeSpan.FromSeconds(LookUpSeconds))
            Try
                Return Await GetJsonAsync(url, one.Token)
            Catch ex As System.OperationCanceledException When Not caller.IsCancellationRequested
                ClientLog.Write("helper.discovery.timeout")
                Return Nothing
            End Try
        End Using
    End Function

    Private Shared Async Function GetJsonAsync(url As String, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.Text.Json.JsonElement?)
        Try
            ' P18 W594 (BUG-7968, P32-056): only the headers are awaited; the body is read as a stream with a hard
            ' cap, so an oversized discovery answer is refused without being loaded into memory first.
            Using res As System.Net.Http.HttpResponseMessage = Await HelperClient.Http.GetAsync(url, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, cancellation)
                If Not res.IsSuccessStatusCode Then Return Nothing
                Dim text As String = Await ReadMetadataAsync(res, cancellation)
                Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(text)
                    If doc.RootElement.ValueKind <> System.Text.Json.JsonValueKind.Object Then Return Nothing
                    Return doc.RootElement.Clone()
                End Using
            End Using
        Catch ex As System.OperationCanceledException When Not cancellation.IsCancellationRequested
            Return Nothing
        Catch ex As System.Exception When Not (TypeOf ex Is System.OperationCanceledException)
            Return Nothing
        End Try
    End Function

    Friend Const DiscoveryMaxBytes As Integer = 65536
    ' BUG-10097: discovery, status, options and update metadata are small JSON documents. They share one bounded
    ' reader (announced length checked first, then at most 64 KiB read from the stream, UTF-8 with or without BOM).
    ' Chat answers and file transfers keep their own limits.
    Friend Const MetadataMaxBytes As Integer = 65536

    ''' <summary>Reads a small metadata answer. Throws HelperFailure("desktop.answerTooLarge") when the Helper sends
    ''' more than MetadataMaxBytes.</summary>
    Friend Shared Function ReadMetadataAsync(res As System.Net.Http.HttpResponseMessage, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of String)
        Return ReadMetadataAsync(res, MetadataMaxBytes, cancellation)
    End Function

    ' The /config document of the connection check may carry a larger settings block: 1 MiB there.
    Friend Const ConfigMaxBytes As Integer = 1048576

    Friend Shared Async Function ReadMetadataAsync(res As System.Net.Http.HttpResponseMessage, maxBytes As Integer, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of String)
        Dim announced As Long? = res.Content.Headers.ContentLength
        If announced.HasValue AndAlso announced.Value > maxBytes Then Throw New HelperFailure("desktop.answerTooLarge")
        Dim text As String = Await ReadCappedUtf8Async(res.Content, maxBytes, cancellation)
        If text Is Nothing Then Throw New HelperFailure("desktop.answerTooLarge")
        Return text
    End Function

    ' Reads at most maxBytes + 1 bytes; returns Nothing when the body is larger than maxBytes.
    Friend Shared Async Function ReadCappedUtf8Async(content As System.Net.Http.HttpContent, maxBytes As Integer, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of String)
        ' BUG-10350: callers send with ResponseHeadersRead, so the HttpClient timeout no longer covers the body.
        ' The body read keeps the same 120-second bound (or the caller's shorter one).
        Using bodyTimeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
            bodyTimeout.CancelAfter(HelperClient.Http.Timeout)
            Return Await ReadCappedUtf8CoreAsync(content, maxBytes, bodyTimeout.Token)
        End Using
    End Function

    Private Shared Async Function ReadCappedUtf8CoreAsync(content As System.Net.Http.HttpContent, maxBytes As Integer, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of String)
        Using stream As System.IO.Stream = Await content.ReadAsStreamAsync(cancellation)
            Dim buffer(maxBytes) As Byte
            Dim total As Integer = 0
            While total <= maxBytes
                Dim read As Integer = Await stream.ReadAsync(buffer.AsMemory(total, maxBytes + 1 - total), cancellation)
                If read = 0 Then Exit While
                total += read
            End While
            If total > maxBytes Then Return Nothing
            Return System.Text.Encoding.UTF8.GetString(buffer, 0, total).TrimStart(ChrW(&HFEFF))
        End Using
    End Function

    ' True for the factory default address (nothing configured yet).
    Public Shared Function IsUnconfigured(helperUrl As String) As Boolean
        Dim value As String = If(helperUrl, "").Trim().TrimEnd("/"c)
        Return value.Length = 0 OrElse String.Equals(value, "http://localhost", System.StringComparison.OrdinalIgnoreCase)
    End Function

    ' ---------------------------------------------------------------- sign-in offers

    ' Unauthenticated discovery on the candidate Helper. Old Helpers answer 404: nothing offered.
    Public Shared Async Function GetSignInOfferAsync(helperUrl As String, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of SignInOffer)
        Dim offer As New SignInOffer()
        Dim root As String = HelperClient.NormalizeHelperUrl(helperUrl)
        Try
            Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
                timeout.CancelAfter(System.TimeSpan.FromSeconds(10))
                Using res As System.Net.Http.HttpResponseMessage = Await HelperClient.Http.GetAsync(root & "/.well-known/redink-helper", System.Net.Http.HttpCompletionOption.ResponseHeadersRead, timeout.Token)
                    offer.Reachable = True
                    If res.IsSuccessStatusCode Then
                        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(Await ReadMetadataAsync(res, timeout.Token))
                            Dim signIn, pairing As System.Text.Json.JsonElement
                            offer.MailPairing = doc.RootElement.TryGetProperty("signIn", signIn) AndAlso signIn.TryGetProperty("mailPairing", pairing) AndAlso HelperClient.IsTrue(pairing, "enabled")
                        End Using
                    End If
                End Using
            End Using
        Catch ex As System.Exception
            ClientLog.Write("signin.offer.discovery.unavailable", ex)
        End Try
        ' 2.0.3: the Microsoft check runs even when the discovery document is missing (separate request).
        Try
            Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
                timeout.CancelAfter(System.TimeSpan.FromSeconds(10))
                Using res As System.Net.Http.HttpResponseMessage = Await HelperClient.Http.GetAsync(root & "/auth/entra/status", System.Net.Http.HttpCompletionOption.ResponseHeadersRead, timeout.Token)
                    offer.Reachable = True
                    If res.IsSuccessStatusCode Then
                        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(Await ReadMetadataAsync(res, timeout.Token))
                            Dim desktop As System.Text.Json.JsonElement
                            offer.Microsoft = HelperClient.IsTrue(doc.RootElement, "enabled") AndAlso doc.RootElement.TryGetProperty("desktopSso", desktop) AndAlso desktop.ValueKind = System.Text.Json.JsonValueKind.Number
                        End Using
                    End If
                End Using
            End Using
        Catch ex As System.Exception
            ClientLog.Write("signin.offer.unavailable", ex)
        End Try
        Return offer
    End Function

    ' 2.1.13 (BUG-11903): a licence refusal of a sign-in says WHY (seats full, licence not set up, licence server
    ' not reachable ...). The Helper sends the reason as licenseReason (Microsoft) or reason (confirmation mail).
    Friend Shared Function LicenseFailure(body As String) As HelperFailure
        Dim reason As String = ""
        Try
            Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(If(body, ""))
                If doc.RootElement.ValueKind = System.Text.Json.JsonValueKind.Object Then
                    reason = HelperClient.TextValue(doc.RootElement, "licenseReason")
                    If reason.Length = 0 Then reason = HelperClient.TextValue(doc.RootElement, "reason")
                End If
            End Using
        Catch ex As System.Exception
            reason = ""
        End Try
        Dim key As String
        Select Case reason.Trim().ToUpperInvariant()
            Case "SEATS_FULL" : key = "desktop.license.seatsFull"
            Case "NOT_CONFIGURED" : key = "desktop.license.notConfigured"
            Case "IDENTITY" : key = "desktop.license.identity"
            Case "SERVER_UNREACHABLE" : key = "desktop.license.serverUnreachable"
            Case "ACTIVATION_UNCERTAIN" : key = "desktop.license.uncertain"
            Case "CHANGED" : key = "desktop.license.changed"
            Case Else : key = "desktop.license.refused"
        End Select
        Return New HelperFailure(key, 402)
    End Function

    Private Shared Async Function PostJsonAsync(url As String, payload As Object, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.Tuple(Of Integer, String))
        Using req As New System.Net.Http.HttpRequestMessage(System.Net.Http.HttpMethod.Post, url)
            req.Headers.Accept.Add(New System.Net.Http.Headers.MediaTypeWithQualityHeaderValue("application/json"))
            req.Content = New System.Net.Http.StringContent(System.Text.Json.JsonSerializer.Serialize(payload), System.Text.Encoding.UTF8, "application/json")
            Using res As System.Net.Http.HttpResponseMessage = Await HelperClient.Http.SendAsync(req, cancellation)
                Return System.Tuple.Create(CInt(res.StatusCode), Await res.Content.ReadAsStringAsync(cancellation))
            End Using
        End Using
    End Function

    Public Shared Async Function StartPairingAsync(helperUrl As String, email As String, language As String, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of PairingStart)
        Dim root As String = HelperClient.NormalizeHelperUrl(helperUrl)
        Dim answer As System.Tuple(Of Integer, String) = Await PostJsonAsync(root & "/auth/office-pairing/start", New With {.email = email, .hostApp = "askinky", .language = language}, cancellation)
        If answer.Item1 = 429 Then Throw New HelperFailure("desktop.rateLimited", 429)
        If answer.Item1 = 404 Then Throw New HelperFailure("desktop.pairingUnavailable", 404)
        If answer.Item1 <> 202 Then Throw New HelperFailure("desktop.pairingFailed", answer.Item1)
        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(answer.Item2)
            Dim result As New PairingStart With {.Handle = HelperClient.TextValue(doc.RootElement, "handle"), .Code = HelperClient.TextValue(doc.RootElement, "code")}
            Dim value As System.Text.Json.JsonElement
            If doc.RootElement.TryGetProperty("pollAfterSeconds", value) AndAlso value.ValueKind = System.Text.Json.JsonValueKind.Number Then result.PollAfterSeconds = System.Math.Max(2, System.Math.Min(30, value.GetInt32()))
            If doc.RootElement.TryGetProperty("expiresIn", value) AndAlso value.ValueKind = System.Text.Json.JsonValueKind.Number Then result.ExpiresIn = System.Math.Max(60, System.Math.Min(3600, value.GetInt32()))
            If result.Handle.Length = 0 OrElse result.Code.Length = 0 Then Throw New HelperFailure("desktop.invalidResponse")
            Return result
        End Using
    End Function

    ' Polls until the person confirmed the mail (or it expired). Returns the configuration with credentials.
    Public Shared Async Function CompletePairingAsync(helperUrl As String, pairing As PairingStart, current As ClientConfig, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of ClientConfig)
        Dim root As String = HelperClient.NormalizeHelperUrl(helperUrl)
        Dim deadline As System.DateTime = System.DateTime.UtcNow.AddSeconds(pairing.ExpiresIn + 30)
        Do While System.DateTime.UtcNow < deadline
            Await System.Threading.Tasks.Task.Delay(pairing.PollAfterSeconds * 1000, cancellation)
            Dim answer As System.Tuple(Of Integer, String) = Await PostJsonAsync(root & "/auth/office-pairing/poll", New With {.handle = pairing.Handle}, cancellation)
            If answer.Item1 = 202 Then Continue Do
            If answer.Item1 = 402 Then Throw LicenseFailure(answer.Item2)
            If answer.Item1 = 410 Then
                Throw New HelperFailure(If(answer.Item2.Contains("DECLINED"), "desktop.pairingDeclined", "desktop.pairingExpired"), 410)
            End If
            If answer.Item1 = 429 Then Continue Do
            If answer.Item1 <> 200 Then Throw New HelperFailure("desktop.pairingFailed", answer.Item1)
            Return ApplyIssuedDevice(answer.Item2, root, current)
        Loop
        Throw New HelperFailure("desktop.pairingExpired")
    End Function

    Friend Shared Function ApplyIssuedDevice(json As String, root As String, current As ClientConfig) As ClientConfig
        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(json)
            Dim payload As System.Text.Json.JsonElement = doc.RootElement
            Dim user As String = HelperClient.TextValue(payload, "userId").Trim()
            Dim token As String = HelperClient.TextValue(payload, "deviceToken").Trim()
            If HelperClient.TextValue(payload, "status") <> "ok" OrElse Not HelperClient.IsTrue(payload, "registered") OrElse user.Length = 0 OrElse token.Length = 0 Then Throw New HelperFailure("desktop.registrationFailed")
            Dim result As ClientConfig = ConfigStore.Clone(current)
            Dim origin As String = New System.Uri(root).GetLeftPart(System.UriPartial.Authority)
            If Not String.Equals(current.CredentialOrigin, origin, System.StringComparison.OrdinalIgnoreCase) Then result.ApiKeyProtected = ""
            result.HelperUrl = root
            result.CredentialOrigin = origin
            result.UserId = user
            result.DeviceTokenProtected = ConfigStore.Protect(token)
            Dim apiKey As String = HelperClient.TextValue(payload, "apiKey").Trim()
            If apiKey.Length > 0 Then result.ApiKeyProtected = ConfigStore.Protect(apiKey)
            If String.IsNullOrEmpty(result.LicenseUser) Then result.LicenseUser = user
            Return result
        End Using
    End Function

    ' ---------------------------------------------------------------- P18 W625: set-up link from the welcome mail

    Public NotInheritable Class SetupPreview
        Public Property Helper As String = ""
        Public Property Account As String = ""
        Public Property DisplayName As String = ""
        Public Property SignIn As String = "link"
        ' "" = usable; used | expired | revoked | forbidden | invalid | unreachable
        Public Property Problem As String = ""
    End Class

    ' The installer's Mark-of-the-Web: HostUrl = https://<helper>/askinky/get/<file>?setup_token=<token>.
    ' Accepted only for https and exactly that path form; anything else is ignored (normal first start).
    Public Shared Function SetupFromDownloadMark(installerPath As String, ByRef helper As String, ByRef token As String) As Boolean
        helper = "" : token = ""
        If String.IsNullOrWhiteSpace(installerPath) Then Return False
        Dim mark As String
        Try
            mark = System.IO.File.ReadAllText(installerPath & ":Zone.Identifier")
        Catch
            Return False
        End Try
        Return SetupFromHostUrl(mark, helper, token)
    End Function

    Public Shared Function SetupFromHostUrl(zoneIdentifier As String, ByRef helper As String, ByRef token As String) As Boolean
        helper = "" : token = ""
        For Each line As String In If(zoneIdentifier, "").Split({vbCr, vbLf}, System.StringSplitOptions.RemoveEmptyEntries)
            If Not line.StartsWith("HostUrl=", System.StringComparison.OrdinalIgnoreCase) Then Continue For
            Dim uri As System.Uri = Nothing
            If Not System.Uri.TryCreate(line.Substring(8).Trim(), System.UriKind.Absolute, uri) Then Return False
            If uri.Scheme <> System.Uri.UriSchemeHttps OrElse Not uri.AbsolutePath.StartsWith("/askinky/get/", System.StringComparison.Ordinal) Then Return False
            For Each pair As String In uri.Query.TrimStart("?"c).Split("&"c)
                Dim kv As String() = pair.Split("="c, 2)
                If kv.Length = 2 AndAlso kv(0) = "setup_token" Then token = System.Uri.UnescapeDataString(kv(1)).Trim()
            Next
            If token.Length = 0 OrElse token.Length > 200 Then token = "" : Return False
            helper = uri.GetLeftPart(System.UriPartial.Authority)
            Return True
        Next
        Return False
    End Function

    Public Shared Async Function GetSetupPreviewAsync(helperUrl As String, token As String, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of SetupPreview)
        Dim root As String = HelperClient.NormalizeHelperUrl(helperUrl)
        Dim result As New SetupPreview With {.Helper = root}
        Try
            Using res As System.Net.Http.HttpResponseMessage = Await HelperClient.Http.GetAsync(root & "/askinky/setup/preview?setup_token=" & System.Uri.EscapeDataString(token), System.Net.Http.HttpCompletionOption.ResponseHeadersRead, cancellation)
                Dim text As String = Await ReadCappedUtf8Async(res.Content, DiscoveryMaxBytes, cancellation)
                Dim status As Integer = CInt(res.StatusCode)
                If status = 200 AndAlso text IsNot Nothing Then
                    Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(text)
                        result.Account = HelperClient.TextValue(doc.RootElement, "account")
                        result.DisplayName = HelperClient.TextValue(doc.RootElement, "displayName")
                        result.SignIn = If(HelperClient.TextValue(doc.RootElement, "signIn") = "microsoft", "microsoft", "link")
                    End Using
                    If result.Account.Length = 0 Then result.Problem = "invalid"
                    Return result
                End If
                Dim body As String = If(text, "")
                result.Problem = If(status = 409, "used", If(status = 410, If(body.Contains("REVOKED"), "revoked", "expired"), If(status = 403, "forbidden", If(status = 429 OrElse status >= 500, "unreachable", "invalid"))))
            End Using
        Catch ex As System.Exception
            ' Includes our own deadline: a server that does not answer is "unreachable" for the person.
            result.Problem = "unreachable"
        End Try
        Return result
    End Function

    Public Shared Async Function RedeemSetupAsync(helperUrl As String, token As String, deviceName As String, current As ClientConfig, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of ClientConfig)
        Dim root As String = HelperClient.NormalizeHelperUrl(helperUrl)
        Dim answer As System.Tuple(Of Integer, String) = Await PostJsonAsync(root & "/auth/askinky/setup-redeem", New With {.setupToken = token, .deviceName = deviceName}, cancellation)
        If answer.Item1 = 402 Then Throw LicenseFailure(answer.Item2)
        If answer.Item1 = 409 Then Throw New HelperFailure("desktop.setup.used", 409)
        If answer.Item1 = 410 Then Throw New HelperFailure(If(answer.Item2.Contains("REVOKED"), "desktop.setup.revoked", "desktop.setup.expired"), 410)
        If answer.Item1 = 403 Then Throw New HelperFailure("desktop.setup.forbidden", 403)
        If answer.Item1 <> 200 Then Throw New HelperFailure("desktop.setup.failed", answer.Item1)
        Return ApplyIssuedDevice(answer.Item2, root, current)
    End Function


    ' ---------------------------------------------------------------- Microsoft sign-in (RFC 8252)

    ' Opens the system browser, receives the one-time code on a loopback port and exchanges it with the
    ' PKCE verifier. The browser never sees the device token; the code is useless without the verifier.
    Public Shared Async Function SignInWithMicrosoftAsync(helperUrl As String, current As ClientConfig, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of ClientConfig)
        Dim root As String = HelperClient.NormalizeHelperUrl(helperUrl)
        Dim verifier As String = Base64Url(System.Security.Cryptography.RandomNumberGenerator.GetBytes(48))
        Dim challenge As String = Base64Url(System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.ASCII.GetBytes(verifier)))
        Dim state As String = Base64Url(System.Security.Cryptography.RandomNumberGenerator.GetBytes(24))
        Dim listener As New System.Net.Sockets.TcpListener(System.Net.IPAddress.Loopback, 0)
        listener.Start()
        Try
            Dim port As Integer = DirectCast(listener.LocalEndpoint, System.Net.IPEndPoint).Port
            Dim redirect As String = "http://127.0.0.1:" & port.ToString(System.Globalization.CultureInfo.InvariantCulture) & "/askinky/callback"
            Dim start As String = root & "/auth/entra/start?purpose=desktop&lang=" & System.Uri.EscapeDataString(current.UiLanguage) &
                "&desktop_redirect=" & System.Uri.EscapeDataString(redirect) & "&desktop_challenge=" & challenge & "&desktop_state=" & state
            System.Diagnostics.Process.Start(New System.Diagnostics.ProcessStartInfo(start) With {.UseShellExecute = True})
            Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
                timeout.CancelAfter(System.TimeSpan.FromMinutes(5))
                Do
                    Using client As System.Net.Sockets.TcpClient = Await listener.AcceptTcpClientAsync(timeout.Token)
                        Dim stream As System.Net.Sockets.NetworkStream = client.GetStream()
                        Dim buffer(16383) As Byte
                        Dim read As Integer = Await stream.ReadAsync(buffer, 0, buffer.Length, timeout.Token)
                        Dim requestLine As String = System.Text.Encoding.ASCII.GetString(buffer, 0, read).Split({vbCrLf}, System.StringSplitOptions.None)(0)
                        Dim parts As String() = requestLine.Split(" "c)
                        If parts.Length < 2 OrElse parts(0) <> "GET" OrElse Not parts(1).StartsWith("/askinky/callback?", System.StringComparison.Ordinal) Then
                            Await WriteHtmlAsync(stream, 404, "<!doctype html><title>404</title>")
                            Continue Do
                        End If
                        Dim query As New System.Collections.Generic.Dictionary(Of String, String)(System.StringComparer.Ordinal)
                        For Each pair As String In parts(1).Substring(parts(1).IndexOf("?"c) + 1).Split("&"c)
                            Dim kv As String() = pair.Split("="c, 2)
                            If kv.Length = 2 Then query(System.Uri.UnescapeDataString(kv(0))) = System.Uri.UnescapeDataString(kv(1).Replace("+", " "))
                        Next
                        Dim received As String = ""
                        If Not query.TryGetValue("state", received) OrElse Not System.Security.Cryptography.CryptographicOperations.FixedTimeEquals(System.Text.Encoding.ASCII.GetBytes(received), System.Text.Encoding.ASCII.GetBytes(state)) OrElse Not query.ContainsKey("code") Then
                            Await WriteHtmlAsync(stream, 400, RedInkPage.SignInResult(current.UiLanguage, False))
                            Throw New HelperFailure("desktop.microsoftFailed")
                        End If
                        Await WriteHtmlAsync(stream, 200, RedInkPage.SignInResult(current.UiLanguage, True))
                        Dim answer As System.Tuple(Of Integer, String) = Await PostJsonAsync(root & "/auth/entra/desktop-exchange", New With {.code = query("code"), .code_verifier = verifier}, cancellation)
                        If answer.Item1 = 402 Then Throw LicenseFailure(answer.Item2)
                        If answer.Item1 = 403 Then Throw New HelperFailure("desktop.microsoftNotLinked", 403)
                        If answer.Item1 <> 200 Then Throw New HelperFailure("desktop.microsoftFailed", answer.Item1)
                        Return ApplyIssuedDevice(answer.Item2, root, current)
                    End Using
                Loop
            End Using
        Finally
            listener.Stop()
        End Try
    End Function

    Private Shared Function Base64Url(bytes As Byte()) As String
        Return System.Convert.ToBase64String(bytes).TrimEnd("="c).Replace("+"c, "-"c).Replace("/"c, "_"c)
    End Function

    ' 2.0.4: html is a complete page (RedInkPage, Red Ink design); no script, inline style and data-URL logo only.
    Private Shared Async Function WriteHtmlAsync(stream As System.Net.Sockets.NetworkStream, status As Integer, html As String) As System.Threading.Tasks.Task
        Dim body As Byte() = System.Text.Encoding.UTF8.GetBytes(html)
        Dim head As String = "HTTP/1.1 " & status.ToString(System.Globalization.CultureInfo.InvariantCulture) & If(status = 200, " OK", " Error") & vbCrLf &
            "Content-Type: text/html; charset=utf-8" & vbCrLf & "Cache-Control: no-store" & vbCrLf & "Referrer-Policy: no-referrer" & vbCrLf &
            "Content-Security-Policy: default-src 'none'; img-src data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'" & vbCrLf & "X-Content-Type-Options: nosniff" & vbCrLf &
            "Content-Length: " & body.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) & vbCrLf & "Connection: close" & vbCrLf & vbCrLf
        Dim headBytes As Byte() = System.Text.Encoding.ASCII.GetBytes(head)
        Await stream.WriteAsync(headBytes, 0, headBytes.Length)
        Await stream.WriteAsync(body, 0, body.Length)
        Await stream.FlushAsync()
    End Function

    ' ---------------------------------------------------------------- file drop

    ' Same route as the screenshot OCR (/files/upload), also present on older Helpers.
    Public Shared Async Function FileTextAsync(config As ClientConfig, fileName As String, bytes As Byte(), cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of String)
        If bytes Is Nothing OrElse bytes.Length = 0 OrElse bytes.Length > 25000000 Then Throw New HelperFailure("desktop.fileTooLarge")
        Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
            timeout.CancelAfter(System.TimeSpan.FromMinutes(5))
            Using req As System.Net.Http.HttpRequestMessage = HelperClient.CreateRequest(config, System.Net.Http.HttpMethod.Post, "files/upload")
                Using form As New System.Net.Http.MultipartFormDataContent()
                    Dim content As New System.Net.Http.ByteArrayContent(bytes)
                    content.Headers.ContentType = New System.Net.Http.Headers.MediaTypeHeaderValue("application/octet-stream")
                    form.Add(content, "file", System.IO.Path.GetFileName(fileName))
                    form.Add(New System.Net.Http.StringContent("true"), "allow_ocr")
                    req.Content = form
                    Using res As System.Net.Http.HttpResponseMessage = Await HelperClient.Http.SendAsync(req, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, timeout.Token)
                        If Not res.IsSuccessStatusCode Then Throw HelperClient.StatusFailure(res, config)
                        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(Await res.Content.ReadAsStringAsync(timeout.Token))
                            Dim success As System.Text.Json.JsonElement
                            If doc.RootElement.TryGetProperty("success", success) AndAlso success.ValueKind = System.Text.Json.JsonValueKind.False Then Throw New HelperFailure("desktop.fileUnreadable")
                            Dim text As String = HelperClient.TextValue(doc.RootElement, "content")
                            If String.IsNullOrWhiteSpace(text) Then Throw New HelperFailure("desktop.fileUnreadable")
                            Return text
                        End Using
                    End Using
                End Using
            End Using
        End Using
    End Function

    ' ---------------------------------------------------------------- self-update

    ' Only when the admin switched it on (404 otherwise, also on every older Helper).
    ' P18 W430 (BUG-4883): Answered = the Helper gave a real answer (200 or 404 'nothing offered'); only then the
    ' 20-hour pause starts. Network errors and other statuses retry within the hour.
    Public Shared Async Function CheckUpdateAsync(config As ClientConfig, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of ClientUpdateInfo)
        Dim result As UpdateCheckResult = Await CheckUpdateDetailedAsync(config, cancellation)
        Return result.Info
    End Function

    Public NotInheritable Class UpdateCheckResult
        Public Property Answered As Boolean
        Public Property Info As ClientUpdateInfo
    End Class

    Public Shared Async Function CheckUpdateDetailedAsync(config As ClientConfig, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of UpdateCheckResult)
        Dim outcome As New UpdateCheckResult()
        Try
            Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
                timeout.CancelAfter(System.TimeSpan.FromSeconds(20))
                Using req As System.Net.Http.HttpRequestMessage = HelperClient.CreateRequest(config, System.Net.Http.HttpMethod.Get, "askinky/update.json")
                    Using res As System.Net.Http.HttpResponseMessage = Await HelperClient.Http.SendAsync(req, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, timeout.Token)
                        If CInt(res.StatusCode) = 404 Then outcome.Answered = True
                        If Not res.IsSuccessStatusCode Then Return outcome
                        outcome.Answered = True
                        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(Await ReadMetadataAsync(res, timeout.Token))
                            outcome.Info = ParseUpdate(doc.RootElement)
                            Return outcome
                        End Using
                    End Using
                End Using
            End Using
        Catch ex As System.Exception
            ClientLog.Write("update.check.failed", ex)
            Return outcome
        End Try
    End Function

    Friend Shared Function ParseUpdate(root As System.Text.Json.JsonElement) As ClientUpdateInfo
        Dim info As New ClientUpdateInfo With {
            .Version = HelperClient.TextValue(root, "version"),
            .FileName = HelperClient.TextValue(root, "file"),
            .Sha256 = HelperClient.TextValue(root, "sha256").ToLowerInvariant(),
            .SignerOrganization = HelperClient.TextValue(root, "signerOrganization"),
            .DownloadPath = HelperClient.TextValue(root, "downloadPath")}
        If info.FileName.Length = 0 Then info.FileName = HelperClient.TextValue(root, "fileName")
        Dim size As System.Text.Json.JsonElement
        If root.TryGetProperty("size", size) AndAlso size.ValueKind = System.Text.Json.JsonValueKind.Number Then info.Size = size.GetInt64()
        If Not System.Text.RegularExpressions.Regex.IsMatch(info.Version, "^\d{1,4}\.\d{1,4}\.\d{1,6}$") OrElse
           Not System.Text.RegularExpressions.Regex.IsMatch(info.FileName, "^[A-Za-z0-9][A-Za-z0-9._-]{0,119}\.msi$") OrElse
           Not System.Text.RegularExpressions.Regex.IsMatch(info.Sha256, "^[0-9a-f]{64}$") OrElse info.Size <= 0 OrElse info.Size > 512L * 1024 * 1024 Then Return Nothing
        If info.DownloadPath.Length = 0 Then info.DownloadPath = "askinky/download/" & info.FileName
        If Not System.Text.RegularExpressions.Regex.IsMatch(info.DownloadPath, "^/?askinky/download/[A-Za-z0-9._-]{1,120}$") Then Return Nothing
        Return info
    End Function

    Public Shared Function IsNewer(candidate As String, installed As String) As Boolean
        Dim a As System.Version = Nothing
        Dim b As System.Version = Nothing
        Return System.Version.TryParse(candidate, a) AndAlso System.Version.TryParse(installed, b) AndAlso a > b
    End Function

    ' Downloads, checks size + SHA-256 + Authenticode signer, and returns the verified local path.
    Public Shared Async Function DownloadUpdateAsync(config As ClientConfig, info As ClientUpdateInfo, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of String)
        Dim folder As String = System.IO.Path.Combine(StoragePaths.Root, "updates")
        System.IO.Directory.CreateDirectory(folder)
        Dim target As String = System.IO.Path.Combine(folder, info.FileName)
        Dim temporary As String = target & ".part"
        Using req As System.Net.Http.HttpRequestMessage = HelperClient.CreateRequest(config, System.Net.Http.HttpMethod.Get, info.DownloadPath.TrimStart("/"c))
            Using res As System.Net.Http.HttpResponseMessage = Await HelperClient.Http.SendAsync(req, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, cancellation)
                If Not res.IsSuccessStatusCode Then Throw HelperClient.StatusFailure(res, config)
                Using input As System.IO.Stream = Await res.Content.ReadAsStreamAsync(cancellation)
                    Using output As New System.IO.FileStream(temporary, System.IO.FileMode.Create, System.IO.FileAccess.Write)
                        Dim buffer(81919) As Byte
                        Dim total As Long = 0
                        Do
                            Dim read As Integer = Await input.ReadAsync(buffer, 0, buffer.Length, cancellation)
                            If read = 0 Then Exit Do
                            total += read
                            If total > info.Size Then Throw New HelperFailure("desktop.updateInvalid")
                            Await output.WriteAsync(buffer, 0, read, cancellation)
                        Loop
                    End Using
                End Using
            End Using
        End Using
        Dim actual As String
        Using stream As System.IO.FileStream = System.IO.File.OpenRead(temporary)
            actual = System.Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(stream)).ToLowerInvariant()
        End Using
        If New System.IO.FileInfo(temporary).Length <> info.Size OrElse actual <> info.Sha256 Then
            System.IO.File.Delete(temporary)
            Throw New HelperFailure("desktop.updateInvalid")
        End If
        Dim signer As String = AuthenticodeVerifier.TrustedSignerOrganization(temporary)
        If signer.Length = 0 OrElse Not AllowedSigners.Contains(signer, System.StringComparer.Ordinal) OrElse
           (info.SignerOrganization.Length > 0 AndAlso Not String.Equals(info.SignerOrganization, signer, System.StringComparison.Ordinal)) Then
            System.IO.File.Delete(temporary)
            ClientLog.Write("update.signature.refused")
            Throw New HelperFailure("desktop.updateUnsigned")
        End If
        System.IO.File.Move(temporary, target, True)
        Return target
    End Function

    ' P18 W430: removes downloaded installers of versions that are not newer than the running one (they are no longer
    ' needed once the update is installed). Never throws.
    Public Shared Sub CleanupUpdates(Optional helperToo As Boolean = False)
        Try
            Dim folder As String = System.IO.Path.Combine(StoragePaths.Root, "updates")
            If Not System.IO.Directory.Exists(folder) Then Return
            For Each file As String In System.IO.Directory.GetFiles(folder)
                Dim name As String = System.IO.Path.GetFileName(file)
                Dim m As System.Text.RegularExpressions.Match = System.Text.RegularExpressions.Regex.Match(name, "^AskInky-(\d{1,4}\.\d{1,4}\.\d{1,6})-x64\.msi$")
                Dim age As System.TimeSpan = System.DateTime.UtcNow - System.IO.File.GetLastWriteTimeUtc(file)
                Dim stale As Boolean = (name.EndsWith(".part", System.StringComparison.OrdinalIgnoreCase) AndAlso age > System.TimeSpan.FromMinutes(10)) OrElse
                    (m.Success AndAlso Not IsNewer(m.Groups(1).Value, ClientVersion) AndAlso age > System.TimeSpan.FromMinutes(10)) OrElse
                    (name.EndsWith(".install.log", System.StringComparison.OrdinalIgnoreCase) AndAlso age > System.TimeSpan.FromDays(30)) OrElse
                    (helperToo AndAlso String.Equals(name, UpdateWatch.ProgramName, System.StringComparison.OrdinalIgnoreCase))
                If stale Then
                    Try
                        System.IO.File.Delete(file)
                    Catch ex As System.Exception
                        ClientLog.Write("update.cleanup.file.failed", ex)
                    End Try
                End If
            Next
        Catch ex As System.Exception
            ClientLog.Write("update.cleanup.failed", ex)
        End Try
    End Sub
End Class

' WinVerifyTrust (full chain, revocation by the system policy) plus the O= of the signing certificate.
Friend NotInheritable Class AuthenticodeVerifier
    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential, CharSet:=System.Runtime.InteropServices.CharSet.Unicode)>
    Private Structure WINTRUST_FILE_INFO
        Public cbStruct As Integer
        Public pcwszFilePath As String
        Public hFile As System.IntPtr
        Public pgKnownSubject As System.IntPtr
    End Structure

    <System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential)>
    Private Structure WINTRUST_DATA
        Public cbStruct As Integer
        Public pPolicyCallbackData As System.IntPtr
        Public pSIPClientData As System.IntPtr
        Public dwUIChoice As Integer
        Public fdwRevocationChecks As Integer
        Public dwUnionChoice As Integer
        Public pFile As System.IntPtr
        Public dwStateAction As Integer
        Public hWVTStateData As System.IntPtr
        Public pwszURLReference As System.IntPtr
        Public dwProvFlags As Integer
        Public dwUIContext As Integer
        Public pSignatureSettings As System.IntPtr
    End Structure

    <System.Runtime.InteropServices.DllImport("wintrust.dll", CharSet:=System.Runtime.InteropServices.CharSet.Unicode)>
    Private Shared Function WinVerifyTrust(hwnd As System.IntPtr, <System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.LPStruct)> action As System.Guid, ByRef data As WINTRUST_DATA) As Integer
    End Function

    Private Shared ReadOnly GenericVerifyV2 As New System.Guid("00AAC56B-CD44-11d0-8CC2-00C04FC295EE")

    Public Shared Function TrustedSignerOrganization(path As String) As String
        Dim fileInfo As New WINTRUST_FILE_INFO With {.cbStruct = System.Runtime.InteropServices.Marshal.SizeOf(Of WINTRUST_FILE_INFO)(), .pcwszFilePath = path}
        Dim filePtr As System.IntPtr = System.Runtime.InteropServices.Marshal.AllocHGlobal(fileInfo.cbStruct)
        Try
            System.Runtime.InteropServices.Marshal.StructureToPtr(fileInfo, filePtr, False)
            ' UI none, revocation whole chain, choice file, verify, revocation check by cache only offline-tolerant.
            Dim data As New WINTRUST_DATA With {.cbStruct = System.Runtime.InteropServices.Marshal.SizeOf(Of WINTRUST_DATA)(), .dwUIChoice = 2, .fdwRevocationChecks = 1, .dwUnionChoice = 1, .pFile = filePtr, .dwStateAction = 0, .dwProvFlags = &H1000}
            Dim status As Integer = WinVerifyTrust(New System.IntPtr(-1), GenericVerifyV2, data)
            If status <> 0 Then
                ClientLog.Write("update.authenticode.status=0x" & status.ToString("X8", System.Globalization.CultureInfo.InvariantCulture))
                Return ""
            End If
        Finally
            System.Runtime.InteropServices.Marshal.FreeHGlobal(filePtr)
        End Try
        Try
            Using certificate As New System.Security.Cryptography.X509Certificates.X509Certificate2(System.Security.Cryptography.X509Certificates.X509Certificate.CreateFromSignedFile(path))
                Return OrganizationOf(certificate)
            End Using
        Catch ex As System.Exception
            ClientLog.Write("update.authenticode.certificate.unreadable", ex)
            Return ""
        End Try
    End Function

    Private Shared Function OrganizationOf(certificate As System.Security.Cryptography.X509Certificates.X509Certificate2) As String
        For Each part As String In certificate.SubjectName.Decode(System.Security.Cryptography.X509Certificates.X500DistinguishedNameFlags.UseNewLines).Split({vbCr, vbLf}, System.StringSplitOptions.RemoveEmptyEntries)
            Dim item As String = part.Trim()
            If item.StartsWith("O=", System.StringComparison.Ordinal) Then Return item.Substring(2).Trim(""""c)
        Next
        Return ""
    End Function
End Class
