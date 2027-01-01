' Part of "Red Ink" (Ask Inky)
' Copyright (c) LawDigital AG, Switzerland. All rights reserved. For license to use see https://redink.ai.
' =============================================================================
' File: HelperClient.vb
' Purpose: Helper transport, authentication and AI model selection.
' Architecture: Windows native host with embedded Office Web-based interface.
' Notes: Red Ink License and Ask Inky third-party attributions are embedded in LICENSE.txt.
' =============================================================================
' Part of Red Ink (AskInky). Office Web Helper contracts; transport stays outside the WebView.
Friend NotInheritable Class HelperFailure
    Inherits System.Exception
    Public ReadOnly Property ResourceKey As String
    Public ReadOnly Property HttpStatus As Integer
    ' 2.1.18 W925 (BUG-14481): a more precise text for the same failure kind, with {name} values (e.g. the server
    ' search says which addresses were checked). ResourceKey stays the kind the callers test for.
    Public ReadOnly Property TextKey As String
    Public ReadOnly Property Args As System.Collections.Generic.IReadOnlyDictionary(Of String, String)
    Public Sub New(key As String, Optional status As Integer = 0)
        MyBase.New(key)
        ResourceKey = key
        TextKey = key
        HttpStatus = status
    End Sub

    Public Sub New(key As String, textKey As String, values As System.Collections.Generic.IReadOnlyDictionary(Of String, String))
        MyBase.New(key)
        ResourceKey = key
        Me.TextKey = If(String.IsNullOrEmpty(textKey), key, textKey)
        Args = values
    End Sub

    Friend Function Text(language As String) As String
        Dim value As String = UiStrings.GetText(TextKey, language)
        If Args IsNot Nothing Then
            For Each pair As System.Collections.Generic.KeyValuePair(Of String, String) In Args
                value = value.Replace("{" & pair.Key & "}", If(pair.Value, ""))
            Next
        End If
        Return value
    End Function
End Class

Friend NotInheritable Class HelperProbe
    Public Property Version As String = ""
    Public Property LicenseKey As String = "desktop.licenseUnknown"
    Public Property LicenseProduct As String = ""
    Public Property Authorized As Boolean
    Public Property HttpStatus As Integer
    Public Property SourceBlocked As Boolean          ' 403 carried X-RedInk-Refusal SOURCE_TEMPORARILY_BLOCKED
End Class

Public NotInheritable Class HelperModelOption
    Public Property Id As String = ""
    Public Property Name As String = ""
End Class

Public NotInheritable Class HelperClient
    Friend Shared ReadOnly Http As New System.Net.Http.HttpClient(New System.Net.Http.HttpClientHandler With {.AllowAutoRedirect = False, .UseCookies = False}) With {.Timeout = System.TimeSpan.FromSeconds(120)}
    Friend Shared ReadOnly SessionId As String = System.Guid.NewGuid().ToString("N")
    Friend Shared Property LastRequest As String = ""
    Friend Shared Property LastResponse As String = ""

    Public Shared Function NormalizeHelperUrl(value As String) As String
        Dim raw As String = If(value, "").Trim()
        If raw.Length = 0 Then raw = "http://localhost"
        If Not raw.Contains("://", System.StringComparison.Ordinal) Then
            Dim candidate As System.Uri = Nothing
            If Not System.Uri.TryCreate("http://" & raw, System.UriKind.Absolute, candidate) Then Throw New HelperFailure("desktop.invalidUrl")
            raw = If(candidate.IsLoopback, "http://", "https://") & raw
        End If
        Dim result As System.Uri = Nothing
        If Not System.Uri.TryCreate(raw, System.UriKind.Absolute, result) Then Throw New HelperFailure("desktop.invalidUrl")
        If result.Scheme <> System.Uri.UriSchemeHttps AndAlso Not (result.Scheme = System.Uri.UriSchemeHttp AndAlso result.IsLoopback) Then Throw New HelperFailure("desktop.httpsRequired")
        If result.Host.Length = 0 OrElse result.UserInfo.Length <> 0 OrElse result.Query.Length <> 0 OrElse result.Fragment.Length <> 0 Then Throw New HelperFailure("desktop.invalidUrl")
        Return result.GetLeftPart(System.UriPartial.Path).TrimEnd("/"c)
    End Function

    Public Shared Function GetOrigin(value As String) As String
        Return New System.Uri(NormalizeHelperUrl(value)).GetLeftPart(System.UriPartial.Authority)
    End Function

    Friend Shared Function CreateRequest(config As ClientConfig, method As System.Net.Http.HttpMethod, path As String) As System.Net.Http.HttpRequestMessage
        Dim root As String = NormalizeHelperUrl(config.HelperUrl)
        Dim req As New System.Net.Http.HttpRequestMessage(method, New System.Uri(New System.Uri(root & "/"), path))
        Try
            req.Headers.Accept.Add(New System.Net.Http.Headers.MediaTypeWithQualityHeaderValue("application/json"))
            req.Headers.Add("X-RedInk-Session", SessionId)
            If Not String.IsNullOrWhiteSpace(config.LicenseUser) Then req.Headers.Add("X-License-User", config.LicenseUser.Trim())
            Dim hasSecrets As Boolean = Not String.IsNullOrEmpty(config.ApiKeyProtected) OrElse Not String.IsNullOrEmpty(config.DeviceTokenProtected)
            If hasSecrets AndAlso Not String.Equals(config.CredentialOrigin, GetOrigin(root), System.StringComparison.OrdinalIgnoreCase) Then Throw New HelperFailure("desktop.credentialsDifferentServer")
            If Not String.IsNullOrWhiteSpace(config.UserId) AndAlso Not String.IsNullOrEmpty(config.DeviceTokenProtected) Then
                req.Headers.Add("X-User-Id", config.UserId)
                req.Headers.Add("X-Device-Token", ConfigStore.Reveal(config.DeviceTokenProtected))
            End If
            Dim apiKey As String = ConfigStore.Reveal(config.ApiKeyProtected)
            If Not String.IsNullOrWhiteSpace(apiKey) Then req.Headers.Authorization = New System.Net.Http.Headers.AuthenticationHeaderValue("Bearer", apiKey.Trim())
            Return req
        Catch ex As System.Exception
            req.Dispose()
            Throw
        End Try
    End Function

    ' Enumerate the models actually configured on this Helper. No provider-specific hardcoded list.
    Public Shared Async Function GetModelsAsync(config As ClientConfig, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.Collections.Generic.List(Of HelperModelOption))
        Dim result As New System.Collections.Generic.List(Of HelperModelOption)()
        Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
            timeout.CancelAfter(System.TimeSpan.FromSeconds(15))
            Using req As System.Net.Http.HttpRequestMessage = CreateRequest(config, System.Net.Http.HttpMethod.Get, "llm/models")
                Using response As System.Net.Http.HttpResponseMessage = Await Http.SendAsync(req, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, timeout.Token)
                    If Not response.IsSuccessStatusCode Then Throw StatusFailure(response, config)
                    Dim content As String = Await HelperModern.ReadMetadataAsync(response, timeout.Token)
                    Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(content)
                        Dim records As System.Text.Json.JsonElement
                        If Not doc.RootElement.TryGetProperty("models", records) OrElse records.ValueKind <> System.Text.Json.JsonValueKind.Array Then Throw New HelperFailure("desktop.invalidResponse")
                        Dim seen As New System.Collections.Generic.HashSet(Of String)(System.StringComparer.Ordinal)
                        For Each record As System.Text.Json.JsonElement In records.EnumerateArray()
                            If record.ValueKind <> System.Text.Json.JsonValueKind.Object Then Continue For
                            Dim modelId As String = TextValue(record, "id").Trim()
                            If modelId.Length = 0 OrElse modelId.Length > 256 OrElse Not seen.Add(modelId) Then Continue For
                            Dim displayName As String = TextValue(record, "name").Trim()
                            result.Add(New HelperModelOption With {.Id = modelId, .Name = If(displayName.Length > 0, displayName, modelId)})
                        Next
                    End Using
                End Using
            End Using
        End Using
        Return result
    End Function

    Friend Shared Function TextValue(root As System.Text.Json.JsonElement, name As String) As String
        Dim value As System.Text.Json.JsonElement
        If root.ValueKind = System.Text.Json.JsonValueKind.Object AndAlso root.TryGetProperty(name, value) AndAlso value.ValueKind = System.Text.Json.JsonValueKind.String Then Return If(value.GetString(), "")
        Return ""
    End Function

    Friend Shared Function IsTrue(root As System.Text.Json.JsonElement, name As String) As Boolean
        Dim value As System.Text.Json.JsonElement
        Return root.ValueKind = System.Text.Json.JsonValueKind.Object AndAlso root.TryGetProperty(name, value) AndAlso value.ValueKind = System.Text.Json.JsonValueKind.True
    End Function

    Private Shared Function IsLoopbackHelper(config As ClientConfig) As Boolean
        Return New System.Uri(NormalizeHelperUrl(config.HelperUrl)).IsLoopback
    End Function

    ' 2.1.16 (W914, BUG-13970): reason for a refused GET /config in 'Testen'. Before, everything except 401/402/403 was
    ' 'configuration unavailable' - also the Helper's 429 after repeated failed device sign-ins (10 per 10 min and IP).
    ' On /config the Helper answers 429 only from that sign-in limiter (P18V42 without a code, later with
    ' code AUTH_DEVICE_RATE_LIMITED), so every 429 here means: sign in again, then wait.
    Friend Shared Function ConfigRefusalKey(status As Integer, config As ClientConfig, Optional sourceBlocked As Boolean = False) As String
        ' 2.1.16 (W914 check S4-1): 403 with X-RedInk-Refusal SOURCE_TEMPORARILY_BLOCKED = the Helper briefly blocks
        ' this computer's address; the device itself is not the problem (own neutral text, device kept).
        If status = 403 AndAlso sourceBlocked Then Return "desktop.sourceBlocked"
        Select Case status
            Case 402 : Return "desktop.licenseRequired"
            Case 401, 403
                If IsLoopbackHelper(config) Then Return "desktop.localServerDenied"
                If Not String.IsNullOrWhiteSpace(config.UserId) AndAlso Not String.IsNullOrEmpty(config.DeviceTokenProtected) Then Return "desktop.deviceRejected"
                Return "desktop.authRequired"
            Case 429 : Return "desktop.signInLimited"
        End Select
        If status >= 500 Then Return "desktop.configServerError"
        Return "desktop.configUnavailable"
    End Function

    ' 2.1.16 (W914, BUG-13972): /config refused with 401/403 (device rejected) or 429 (failed sign-in limiter; a
    ' valid device is never limited) = the stored device is no longer accepted. Anything else keeps it.
    Friend Shared Function StoredDeviceAccepted(probe As HelperProbe) As Boolean
        If probe Is Nothing OrElse probe.SourceBlocked Then Return True
        Return Not (probe.HttpStatus = 401 OrElse probe.HttpStatus = 403 OrElse probe.HttpStatus = 429)
    End Function

    ' S4-1: the Helper marks a temporary block of the source address with this header (main.py, 403).
    Friend Shared Function IsSourceBlocked(res As System.Net.Http.HttpResponseMessage) As Boolean
        Dim values As System.Collections.Generic.IEnumerable(Of String) = Nothing
        If res Is Nothing OrElse Not res.Headers.TryGetValues("X-RedInk-Refusal", values) Then Return False
        For Each v As String In values
            If String.Equals(If(v, "").Trim(), "SOURCE_TEMPORARILY_BLOCKED", System.StringComparison.OrdinalIgnoreCase) Then Return True
        Next
        Return False
    End Function

    Friend Shared Function StatusFailure(res As System.Net.Http.HttpResponseMessage, config As ClientConfig) As HelperFailure
        Return StatusFailure(res.StatusCode, config, IsSourceBlocked(res))
    End Function

    Friend Shared Function StatusFailure(status As System.Net.HttpStatusCode, config As ClientConfig, Optional sourceBlocked As Boolean = False) As HelperFailure
        Dim key As String = "desktop.httpError"
        Select Case CInt(status)
            ' 2.1.16 (W914): same reason as 'Testen' for a rejected device sign-in (shared rule ConfigRefusalKey).
            Case 401, 403 : key = ConfigRefusalKey(CInt(status), config, sourceBlocked)
            Case 402 : key = "desktop.licenseRequired"
            Case 429 : key = "desktop.rateLimited"
            Case Is >= 500 : key = "desktop.serverError"        ' BUG-19210: a fault of the server is not a refusal
        End Select
        Return New HelperFailure(key, CInt(status))
    End Function

    ' The same for a question that was not accepted: it is still in the window and is never sent again by itself (the Helper would make
    ' a second run, also for the same client_request_id).
    Friend Shared Function QuestionFailure(res As System.Net.Http.HttpResponseMessage, config As ClientConfig) As HelperFailure
        If CInt(res.StatusCode) >= 500 Then Return New HelperFailure("desktop.serverErrorQuestion", CInt(res.StatusCode))
        Return StatusFailure(res, config)
    End Function

    ' Office Web-compatible connection link: host, api_key, uid and lang are independent
    ' of device registration. Only an explicit auth/invite token consumes a GET.
    Friend Shared Function IsDeviceInvite(link As String) As Boolean
        Dim uri As System.Uri = ValidateConnectionLink(link)
        For Each pair As System.Collections.Generic.KeyValuePair(Of String, String) In ConnectionParameters(uri)
            If String.Equals(pair.Key, "auth", System.StringComparison.OrdinalIgnoreCase) AndAlso pair.Value.Trim().Length > 0 Then Return True
        Next
        Return False
    End Function

    Private Shared Function ValidateConnectionLink(link As String) As System.Uri
        Dim uri As System.Uri = Nothing
        If String.IsNullOrWhiteSpace(link) OrElse link.Length > 32768 OrElse
           Not System.Uri.TryCreate(link.Trim(), System.UriKind.Absolute, uri) OrElse
           uri.UserInfo.Length <> 0 OrElse uri.Fragment.Length <> 0 OrElse
           (uri.Scheme <> System.Uri.UriSchemeHttps AndAlso Not (uri.Scheme = System.Uri.UriSchemeHttp AndAlso uri.IsLoopback)) Then
            Throw New HelperFailure("desktop.invalidInvite")
        End If
        Return uri
    End Function

    Private Shared Function ConnectionParameters(uri As System.Uri) As System.Collections.Generic.List(Of System.Collections.Generic.KeyValuePair(Of String, String))
        Dim pairs As New System.Collections.Generic.List(Of System.Collections.Generic.KeyValuePair(Of String, String))()
        For Each item As String In uri.Query.TrimStart("?"c).Split("&"c, System.StringSplitOptions.RemoveEmptyEntries)
            Dim parts As String() = item.Split("="c, 2)
            Try
                Dim name As String = System.Net.WebUtility.UrlDecode(parts(0))
                Dim value As String = System.Net.WebUtility.UrlDecode(If(parts.Length = 2, parts(1), ""))
                pairs.Add(New System.Collections.Generic.KeyValuePair(Of String, String)(name, value))
            Catch ex As System.ArgumentException
                Throw New HelperFailure("desktop.invalidInvite")
            End Try
        Next
        Return pairs
    End Function

    Friend Shared Function ApplyConnectionLink(link As String, current As ClientConfig) As ClientConfig
        Dim uri As System.Uri = ValidateConnectionLink(link)
        Dim result As ClientConfig = ConfigStore.Clone(current)
        Dim origin As String = uri.GetLeftPart(System.UriPartial.Authority)
        If Not String.Equals(current.CredentialOrigin, origin, System.StringComparison.OrdinalIgnoreCase) Then
            result.UserId = ""
            result.DeviceTokenProtected = ""
            result.ApiKeyProtected = ""
        End If
        result.HelperUrl = origin
        result.CredentialOrigin = origin
        For Each pair As System.Collections.Generic.KeyValuePair(Of String, String) In ConnectionParameters(uri)
            Select Case pair.Key.ToLowerInvariant()
                Case "api_key"
                    If pair.Value.Trim().Length > 0 Then result.ApiKeyProtected = ConfigStore.Protect(pair.Value.Trim())
                Case "uid"
                    If pair.Value.Trim().Length > 0 Then result.LicenseUser = pair.Value.Trim()
                Case "lang"
                    If UiStrings.IsSupported(pair.Value.Trim()) Then result.UiLanguage = UiStrings.NormalizeLanguage(pair.Value.Trim())
            End Select
        Next
        Return result
    End Function

    Public Shared Async Function RegisterAsync(link As String, current As ClientConfig, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of ClientConfig)
        Dim raw As String = If(link, "").Trim()
        Dim invite As System.Uri = Nothing
        If Not System.Uri.TryCreate(raw, System.UriKind.Absolute, invite) Then Throw New HelperFailure("desktop.invalidInvite")
        If invite.UserInfo.Length <> 0 OrElse invite.Fragment.Length <> 0 OrElse (invite.Scheme <> System.Uri.UriSchemeHttps AndAlso Not (invite.Scheme = System.Uri.UriSchemeHttp AndAlso invite.IsLoopback)) Then Throw New HelperFailure("desktop.invalidInvite")
        ' Exact single-use URL; no probes, automatic redirects, cookies or retries.
        Using req As New System.Net.Http.HttpRequestMessage(System.Net.Http.HttpMethod.Get, raw)
            req.Headers.Accept.Add(New System.Net.Http.Headers.MediaTypeWithQualityHeaderValue("application/json"))
            Using response As System.Net.Http.HttpResponseMessage = Await Http.SendAsync(req, cancellation)
                If Not response.IsSuccessStatusCode Then Throw New HelperFailure("desktop.registrationFailed", CInt(response.StatusCode))
                If response.Content.Headers.ContentType Is Nothing OrElse Not String.Equals(response.Content.Headers.ContentType.MediaType, "application/json", System.StringComparison.OrdinalIgnoreCase) Then Throw New HelperFailure("desktop.registrationFailed")
                Dim json As String = Await response.Content.ReadAsStringAsync(cancellation)
                Using document As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(json)
                    Dim payload As System.Text.Json.JsonElement = document.RootElement
                    Dim user As String = TextValue(payload, "userId").Trim()
                    Dim token As String = TextValue(payload, "deviceToken").Trim()
                    If Not String.Equals(TextValue(payload, "status").Trim(), "ok", System.StringComparison.OrdinalIgnoreCase) OrElse Not IsTrue(payload, "registered") OrElse user.Length = 0 OrElse token.Length = 0 Then Throw New HelperFailure("desktop.registrationFailed")
                    Dim result As ClientConfig = ApplyConnectionLink(link, current)
                    result.UserId = user
                    result.DeviceTokenProtected = ConfigStore.Protect(token)
                    If String.IsNullOrEmpty(result.LicenseUser) Then result.LicenseUser = user
                    Return result
                End Using
            End Using
        End Using
    End Function

    Friend Shared Async Function ProbeAsync(config As ClientConfig, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of HelperProbe)
        Dim result As New HelperProbe()
        Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
            timeout.CancelAfter(System.TimeSpan.FromSeconds(15))
            Using req As System.Net.Http.HttpRequestMessage = CreateRequest(config, System.Net.Http.HttpMethod.Get, "health")
                Using res As System.Net.Http.HttpResponseMessage = Await Http.SendAsync(req, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, timeout.Token)
                    If Not res.IsSuccessStatusCode Then Throw StatusFailure(res, config)
                    Dim json As String = Await HelperModern.ReadMetadataAsync(res, timeout.Token)
                    Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(json)
                        If TextValue(doc.RootElement, "status") <> "ok" Then Throw New HelperFailure("desktop.invalidResponse")
                        result.Version = TextValue(doc.RootElement, "version")
                    End Using
                End Using
            End Using
            ' Like Office Web: /health proves connectivity, /config checks access and licensing.
            Using req As System.Net.Http.HttpRequestMessage = CreateRequest(config, System.Net.Http.HttpMethod.Get, "config")
                Using res As System.Net.Http.HttpResponseMessage = Await Http.SendAsync(req, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, timeout.Token)
                    result.HttpStatus = CInt(res.StatusCode)
                    If Not res.IsSuccessStatusCode Then
                        ' 2.1.16 (W914, BUG-13970): every refusal of /config gets its own reason; the status is logged
                        ' (diagnostics.log, no body/URL/credential) and shown in the generic text.
                        result.SourceBlocked = IsSourceBlocked(res)
                        result.LicenseKey = ConfigRefusalKey(CInt(res.StatusCode), config, result.SourceBlocked)
                        ClientLog.Write("probe.config.refused." & result.HttpStatus.ToString(System.Globalization.CultureInfo.InvariantCulture) & "." & result.LicenseKey)
                        Return result
                    End If
                    Dim json As String = Await HelperModern.ReadMetadataAsync(res, HelperModern.ConfigMaxBytes, timeout.Token)
                    Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(json)
                        result.Authorized = True
                        Dim settings As System.Text.Json.JsonElement
                        Dim license As System.Text.Json.JsonElement
                        If doc.RootElement.TryGetProperty("config", settings) AndAlso settings.ValueKind = System.Text.Json.JsonValueKind.Object AndAlso settings.TryGetProperty("license", license) AndAlso license.ValueKind = System.Text.Json.JsonValueKind.Object Then
                            If Not IsTrue(license, "enabled") Then
                                result.LicenseKey = "settings.licenseDisabled"
                            Else
                                result.LicenseKey = If(IsTrue(license, "ok"), "settings.licenseOk", "settings.licenseNotConfirmed")
                                Dim product As System.Text.Json.JsonElement
                                If license.TryGetProperty("product_id", product) Then result.LicenseProduct = product.ToString()
                            End If
                        End If
                    End Using
                End Using
            End Using
        End Using
        Return result
    End Function

    ' Office Web already uses POST /files/upload for image-to-text. No Helper modifications.
    Public Shared Async Function OcrImageAsync(config As ClientConfig, imageBytes As Byte(), cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of String)
        If imageBytes Is Nothing OrElse imageBytes.Length = 0 OrElse imageBytes.Length > 16000000 Then Throw New System.InvalidOperationException("Screenshot size is unsupported (maximum 16 MB PNG).")
        Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
            timeout.CancelAfter(System.TimeSpan.FromMinutes(5))
            Using req As System.Net.Http.HttpRequestMessage = CreateRequest(config, System.Net.Http.HttpMethod.Post, "files/upload")
                Using form As New System.Net.Http.MultipartFormDataContent()
                    Dim image As New System.Net.Http.ByteArrayContent(imageBytes)
                    image.Headers.ContentType = New System.Net.Http.Headers.MediaTypeHeaderValue("image/png")
                    form.Add(image, "file", "selection.png")
                    form.Add(New System.Net.Http.StringContent("true"), "allow_ocr")
                    req.Content = form
                    Using res As System.Net.Http.HttpResponseMessage = Await Http.SendAsync(req, timeout.Token)
                        If Not res.IsSuccessStatusCode Then Throw StatusFailure(res, config)
                        Dim content As String = Await res.Content.ReadAsStringAsync(timeout.Token)
                        Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(content)
                            Dim payload As System.Text.Json.JsonElement = doc.RootElement
                            Dim text As String = TextValue(payload, "content")
                            Dim success As System.Text.Json.JsonElement
                            If payload.TryGetProperty("success", success) AndAlso success.ValueKind = System.Text.Json.JsonValueKind.False Then Throw New System.InvalidOperationException(If(TextValue(payload, "error"), "OCR failed"))
                            If System.String.IsNullOrWhiteSpace(text) OrElse text.StartsWith("[LLM vision", System.StringComparison.OrdinalIgnoreCase) OrElse text.StartsWith("[Image files require", System.StringComparison.OrdinalIgnoreCase) Then Throw New System.InvalidOperationException("OCR returned no usable text: " & text)
                            Return text
                        End Using
                    End Using
                End Using
            End Using
        End Using
    End Function

    ' Advisory capability, not a substitute for server validation. Unknown => false.
    Public Shared Async Function SupportsOcrAsync(config As ClientConfig, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of Boolean)
        Using timeout As System.Threading.CancellationTokenSource = System.Threading.CancellationTokenSource.CreateLinkedTokenSource(cancellation)
            timeout.CancelAfter(System.TimeSpan.FromSeconds(10))
            Using req As System.Net.Http.HttpRequestMessage = CreateRequest(config, System.Net.Http.HttpMethod.Get, "config")
                Using res As System.Net.Http.HttpResponseMessage = Await Http.SendAsync(req, System.Net.Http.HttpCompletionOption.ResponseHeadersRead, timeout.Token)
                    If Not res.IsSuccessStatusCode Then Return False
                    Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(Await HelperModern.ReadMetadataAsync(res, HelperModern.ConfigMaxBytes, timeout.Token))
                        Dim cfg As System.Text.Json.JsonElement
                        Return doc.RootElement.TryGetProperty("config", cfg) AndAlso cfg.ValueKind = System.Text.Json.JsonValueKind.Object AndAlso IsTrue(cfg, "object_capable")
                    End Using
                End Using
            End Using
        End Using
    End Function

    Public Shared Async Function AskAsync(config As ClientConfig, prompt As String, text As String, cancellation As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of String)
        ' Helper decides whether device registration/licensing is necessary; no local prompt.
        Dim effectiveSystemPrompt As String = RedInk.AskInky.ModelTexts.EffectiveInstruction(config.SystemPrompt)
        Dim userContent As String = RedInk.AskInky.ModelTexts.UserContent(prompt, text, Not System.String.Equals(effectiveSystemPrompt, RedInk.AskInky.ModelTexts.DefaultInstruction, System.StringComparison.Ordinal))
        Dim body As String = System.Text.Json.JsonSerializer.Serialize(New With {.prompt_system = effectiveSystemPrompt, .prompt_user = userContent, .temperature = config.Temperature, .model = If(System.String.IsNullOrWhiteSpace(config.Model), Nothing, config.Model.Trim())})
        LastRequest = If(config.ShowLlmDebug, body, "")
        LastResponse = ""
        Using req As System.Net.Http.HttpRequestMessage = CreateRequest(config, System.Net.Http.HttpMethod.Post, "llm/chat")
            req.Content = New System.Net.Http.StringContent(body, System.Text.Encoding.UTF8, "application/json")
            Using res As System.Net.Http.HttpResponseMessage = Await Http.SendAsync(req, cancellation)
                If Not res.IsSuccessStatusCode Then Throw StatusFailure(res, config)
                Dim response As String = Await res.Content.ReadAsStringAsync(cancellation)
                If config.ShowLlmDebug Then LastResponse = response
                Using doc As System.Text.Json.JsonDocument = System.Text.Json.JsonDocument.Parse(response)
                    Dim payload As System.Text.Json.JsonElement = doc.RootElement
                    Dim content As System.Text.Json.JsonElement
                    If Not IsTrue(payload, "success") OrElse Not payload.TryGetProperty("content", content) OrElse content.ValueKind <> System.Text.Json.JsonValueKind.String Then Throw New HelperFailure("desktop.invalidResponse")
                    Return If(content.GetString(), "")
                End Using
            End Using
        End Using
    End Function

    ' 401 and 403 have their own sentence (sign in again); 408, 429 and 5xx pass.
    Friend Shared Function RefusesKept(known As HelperFailure) As Boolean
        Return known IsNot Nothing AndAlso known.HttpStatus >= 400 AndAlso known.HttpStatus < 500 AndAlso {401, 403, 408, 429}.Contains(known.HttpStatus) = False
    End Function

    Friend Shared Function Describe(failure As System.Exception, language As String) As String
        Dim known As HelperFailure = TryCast(failure, HelperFailure)
        If known IsNot Nothing Then Return known.Text(language) & If(known.HttpStatus > 0, " (HTTP" & ChrW(160) & known.HttpStatus.ToString(System.Globalization.CultureInfo.InvariantCulture) & ")", "")
        If TypeOf failure Is System.OperationCanceledException Then Return UiStrings.GetText("desktop.timeout", language)
        If TypeOf failure Is System.Net.Http.HttpRequestException Then Return UiStrings.GetText("desktop.networkError", language)
        If TypeOf failure Is System.Security.Cryptography.CryptographicException Then Return UiStrings.GetText("desktop.decryptFailed", language)
        If TypeOf failure Is System.Text.Json.JsonException Then Return UiStrings.GetText("desktop.invalidResponse", language)
        Return UiStrings.GetText("desktop.error", language)
    End Function
End Class
