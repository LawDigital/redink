' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: SharedMethods.MCP.vb
' Purpose: Provides shared runtime helpers for executing MCP tool calls over
'          SSE transport, including session endpoint discovery, initialize
'          handshake, request dispatch, and SSE response collection.
'
' Contains:
'  - Transport constants:
'      - `MCP_SSE_PREFIX`
'      - `MCP_PROTOCOL_VERSION`
'  - Session bootstrap:
'      - `AcquireMCPSSESessionEndpoint` opens the SSE stream, reads the
'        advertised POST endpoint, and performs the MCP initialize handshake.
'  - Tool execution:
'      - `ExecuteMCPSSEToolCall` performs a complete SSE-based MCP round-trip.
'  - SSE helpers:
'      - Reads endpoint and response events from the event stream.
'      - Resolves relative SSE endpoints and validates transport responses.
'
' Notes:
'  - These helpers bypass `LLM(...)` because SSE transport returns the effective
'    tool result on the GET stream rather than in the POST response body.
'
' Architecture:
'   - Surface: SharedMethods, MCPStreamableSessionState (VB implementation).
'   - Entry points/helpers: AcquireMCPSSESessionEndpoint, WriteMCPDebugFile,
'     ExecuteMCPSSEToolCall.
' =============================================================================

Option Explicit On
Option Strict On

Imports System.IO
Imports System.Net.Http
Imports System.Text
Imports System.Threading.Tasks
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq
Imports SharedLibrary.SharedLibrary.SharedContext

Namespace SharedLibrary

    Partial Public Class SharedMethods

        ''' <summary>
        ''' Marker prefix for INI Endpoint values that require an SSE session handshake.
        ''' When the Endpoint starts with "sse:", the caller must strip this prefix and
        ''' call <see cref="AcquireMCPSSESessionEndpoint"/> to obtain the actual POST URL
        ''' before passing it to LLM().
        ''' </summary>
        Public Const MCP_SSE_PREFIX As String = "sse:"

        ''' <summary>MCP protocol version used in the initialize handshake.</summary>
        Public Const MCP_PROTOCOL_VERSION As String = "2025-03-26"

        ''' <summary>
        ''' Performs an SSE handshake against the given base URL:
        '''   1. GET the SSE URL with Accept: text/event-stream
        '''   2. Read SSE events until "event: endpoint" + "data: ..." arrives
        '''   3. Resolve the relative endpoint to an absolute URL
        '''   4. POST the MCP "initialize" + "notifications/initialized" handshake
        '''   5. Return the session POST endpoint (e.g. https://server/messages?sessionId=abc)
        '''
        ''' The returned URL is ephemeral — it is valid only for the current session.
        ''' </summary>
        ''' <param name="sseBaseUrl">The base SSE URL (e.g. https://server/sse).</param>
        ''' <param name="headerA">Auth header name (e.g. "Authorization"), or empty.</param>
        ''' <param name="headerB">Auth header value with {apikey} already resolved, or empty.</param>
        ''' <param name="timeoutMs">Timeout in milliseconds for the handshake.</param>
        ''' <returns>The fully-qualified session POST endpoint URL.</returns>
        ''' <exception cref="Exception">Thrown when the handshake fails or times out.</exception>
        Public Shared Async Function AcquireMCPSSESessionEndpoint(
                sseBaseUrl As String,
                headerA As String,
                headerB As String,
                Optional timeoutMs As Integer = 30000) As Task(Of String)

            EnsureTls12()

            Dim handler As New HttpClientHandler()
            ConfigureMCPHandler(handler, headerA)

            Dim client As New HttpClient(handler)
            client.Timeout = TimeSpan.FromMilliseconds(timeoutMs)
            client.DefaultRequestHeaders.Accept.Clear()
            client.DefaultRequestHeaders.Accept.Add(
                New Headers.MediaTypeWithQualityHeaderValue("text/event-stream"))

            If Not String.IsNullOrWhiteSpace(headerA) AndAlso Not String.IsNullOrWhiteSpace(headerB) Then
                client.DefaultRequestHeaders.TryAddWithoutValidation(headerA, headerB)
            End If

            Dim sseResponse As HttpResponseMessage = Nothing
            Dim reader As StreamReader = Nothing
            Dim postEndpoint As String = ""

            Try
                ' ── Step 1: GET the SSE stream ───────────────────────────────
                Dim request As New HttpRequestMessage(HttpMethod.Get, sseBaseUrl)
                sseResponse = Await client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead).ConfigureAwait(False)

                If Not sseResponse.IsSuccessStatusCode Then
                    Dim preview = Await sseResponse.Content.ReadAsStringAsync().ConfigureAwait(False)
                    Throw New MCPHttpRequestException(sseResponse.StatusCode,
                        $"SSE handshake GET {CInt(sseResponse.StatusCode)} ({sseResponse.ReasonPhrase}): " &
                        preview)
                End If

                Dim stream = Await sseResponse.Content.ReadAsStreamAsync().ConfigureAwait(False)
                reader = New StreamReader(stream, Encoding.UTF8)

                ' ── Step 2: Read until "event: endpoint" ─────────────────────
                postEndpoint = Await ReadSSEEndpointEvent(reader, timeoutMs).ConfigureAwait(False)

                If String.IsNullOrWhiteSpace(postEndpoint) Then
                    Throw New Exception($"SSE stream at {sseBaseUrl} did not return an endpoint event within {timeoutMs}ms.")
                End If

                ' ── Step 3: Resolve relative URL ─────────────────────────────
                postEndpoint = ResolveSSEEndpoint(sseBaseUrl, postEndpoint)
                If Not System.String.IsNullOrEmpty(headerA) Then ValidateMCPCredentialOrigin(sseBaseUrl, postEndpoint)

                ' ── Step 4: POST initialize handshake ────────────────────────
                Await PostMCPInitializeHandshake(postEndpoint, headerA, headerB, timeoutMs).ConfigureAwait(False)

                Return postEndpoint

            Finally
                Try : reader?.Dispose() : Catch : End Try
                Try : sseResponse?.Dispose() : Catch : End Try
                Try : client.Dispose() : Catch : End Try
            End Try
        End Function


        Private Shared Sub WriteMCPDebugFile(fileName As String, content As String)
            Try
                Dim desktopPath As String = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
                Dim debugFilePath As String = Path.Combine(desktopPath, fileName)
                File.WriteAllText(debugFilePath, RedactSensitiveDebugText(If(content, "")))
            Catch
            End Try
        End Sub

        ''' <summary>
        ''' Performs a complete MCP tool call over SSE transport:
        '''   1. GET the SSE base URL → read "event: endpoint" → obtain session POST URL
        '''   2. POST "initialize" + "notifications/initialized" handshake
        '''   3. POST the actual JSON-RPC request (the tool call)
        '''   4. Read the JSON-RPC response from the SSE GET stream
        '''   5. Return the raw JSON response string
        '''
        ''' This bypasses LLM() entirely because SSE transport returns the real response
        ''' on the GET stream, not in the POST response body (which is just "Accepted").
        ''' </summary>
        ''' <param name="sseBaseUrl">The base SSE URL (e.g. https://server/sse).</param>
        ''' <param name="requestBody">The JSON-RPC request body to send (tools/call payload).</param>
        ''' <param name="headerA">Auth header name (e.g. "Authorization"), or empty.</param>
        ''' <param name="headerB">Auth header value with {apikey} already resolved, or empty.</param>
        ''' <param name="timeoutMs">Timeout in milliseconds for the entire operation.</param>
        ''' <returns>The raw JSON response string from the MCP server.</returns>
        ''' <exception cref="Exception">Thrown when the handshake, request, or response reading fails.</exception>
        Public Shared Function ExecuteMCPSSEToolCall(
                context As ISharedContext,
                sseBaseUrl As System.String,
                requestBody As System.String,
                headerA As System.String,
                headerB As System.String,
                Optional timeoutMs As System.Int32 = 60000) As System.Threading.Tasks.Task(Of System.String)
            Return ExecuteSseAttemptAsync(context, sseBaseUrl, requestBody, headerA, headerB, timeoutMs,
                New McpSseProgress(), System.Threading.CancellationToken.None)
        End Function

        ' Per logical call, including any existing credential refresh. Retain only
        ' bounded phase codes and flags. Never retain a URL, response body or token.
        Public NotInheritable Class McpSseProgress
            Friend Phase As System.String = "sse_connect"
            Friend DispatchStarted As System.Boolean
            Friend Reopened As System.Boolean
            Friend NotificationFailed As System.Boolean
            Friend Attempts As System.Int32

            Public ReadOnly Property FailurePhase As System.String
                Get
                    Return Phase
                End Get
            End Property

            Public Function Describe(failure As System.Exception) As System.String
                Dim httpError = TryCast(failure, MCPHttpRequestException)
                Dim status = If(httpError Is Nothing, 0, CInt(httpError.ResponseStatusCode))
                Return "MCP transport; phase=" & Phase & "; attempt=" & Attempts.ToString() &
                    "; httpStatus=" & status.ToString() & "; dispatchStarted=" & DispatchStarted.ToString() &
                    "; init404Retry=" & Reopened.ToString() & "; notificationFailed=" & NotificationFailed.ToString()
            End Function
        End Class

        Public Shared Async Function ExecuteTrackedMCPSSEToolCall(
                context As ISharedContext, sseBaseUrl As System.String, requestBody As System.String,
                headerA As System.String, headerB As System.String, timeoutMs As System.Int32,
                progress As McpSseProgress, cancellationToken As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.String)
            Dim clock = System.Diagnostics.Stopwatch.StartNew()
            Dim remaining = timeoutMs
            Do
                cancellationToken.ThrowIfCancellationRequested()
                Try
                    Return Await ExecuteSseAttemptAsync(context, sseBaseUrl, requestBody, headerA, headerB,
                        remaining, progress, cancellationToken).ConfigureAwait(False)
                Catch ex As MCPHttpRequestException
                    If ex.ResponseStatusCode <> System.Net.HttpStatusCode.NotFound OrElse progress.Phase <> "sse_initialize" OrElse
                       progress.Reopened OrElse progress.DispatchStarted OrElse clock.ElapsedMilliseconds >= timeoutMs Then Throw
                    remaining = timeoutMs - CInt(clock.ElapsedMilliseconds)
                    If remaining <= 0 Then Throw
                    progress.Reopened = True
                End Try
            Loop
        End Function

        Private Shared Async Function ExecuteSseAttemptAsync(
                context As ISharedContext, sseBaseUrl As System.String, requestBody As System.String,
                headerA As System.String, headerB As System.String, timeoutMs As System.Int32,
                progress As McpSseProgress, cancellationToken As System.Threading.CancellationToken) As System.Threading.Tasks.Task(Of System.String)
            progress.Attempts += 1
            progress.Phase = "sse_connect"
            EnsureTls12()
            Await Agents.AgentGate.EnterAsync().ConfigureAwait(False)
            Try

                cancellationToken.ThrowIfCancellationRequested()
                EnsureTls12()
                Dim expectedId As Newtonsoft.Json.Linq.JToken = Newtonsoft.Json.Linq.JObject.Parse(requestBody)("id")?.DeepClone()

                Dim handler As New HttpClientHandler()
                ConfigureMCPHandler(handler, headerA)

                Dim client As New HttpClient(handler)
                client.Timeout = TimeSpan.FromMilliseconds(timeoutMs)
                client.DefaultRequestHeaders.Accept.Clear()
                client.DefaultRequestHeaders.Accept.Add(
                    New Headers.MediaTypeWithQualityHeaderValue("text/event-stream"))

                If Not String.IsNullOrWhiteSpace(headerA) AndAlso Not String.IsNullOrWhiteSpace(headerB) Then
                    client.DefaultRequestHeaders.TryAddWithoutValidation(headerA, headerB)
                End If

                Dim sseResponse As HttpResponseMessage = Nothing
                Dim reader As StreamReader = Nothing

                Try
                    ' ── Step 1: GET the SSE stream → obtain session endpoint ──────
                    Dim request As New HttpRequestMessage(HttpMethod.Get, sseBaseUrl)
                    sseResponse = Await client.SendAsync(request, HttpCompletionOption.ResponseHeadersRead).ConfigureAwait(False)

                    If Not sseResponse.IsSuccessStatusCode Then
                        Dim preview = Await sseResponse.Content.ReadAsStringAsync().ConfigureAwait(False)
                        Throw New MCPHttpRequestException(sseResponse.StatusCode,
                            $"SSE GET {CInt(sseResponse.StatusCode)} ({sseResponse.ReasonPhrase}): " &
                            preview)
                    End If

                    Dim stream = Await sseResponse.Content.ReadAsStreamAsync().ConfigureAwait(False)
                    reader = New StreamReader(stream, Encoding.UTF8)

                    progress.Phase = "sse_endpoint"
                    Dim postEndpoint As System.String = Await ReadSSEEndpointEvent(reader, timeoutMs).ConfigureAwait(False)

                    If String.IsNullOrWhiteSpace(postEndpoint) Then
                        Throw New Exception($"SSE stream at {sseBaseUrl} did not return an endpoint event.")
                    End If

                    postEndpoint = ResolveSSEEndpoint(sseBaseUrl, postEndpoint)
                    If Not System.String.IsNullOrEmpty(headerA) Then ValidateMCPCredentialOrigin(sseBaseUrl, postEndpoint)

                    If context IsNot Nothing AndAlso context.INI_APIDebug Then
                        Dim sentDebug As New StringBuilder()
                        sentDebug.AppendLine($"SENT TO API (SSE GET): {sseBaseUrl}")
                        sentDebug.AppendLine($"SSE POST ENDPOINT: {postEndpoint}")
                        sentDebug.AppendLine($"HeaderA: {headerA}")
                        sentDebug.AppendLine("SSE TOOL REQUEST:")
                        sentDebug.AppendLine(requestBody)

                        Debug.WriteLine(sentDebug.ToString())
                        WriteMCPDebugFile("RI_Debug_Sent.json", sentDebug.ToString())
                    End If

                    ' ── Step 2: POST initialize handshake ────────────────────────
                    Using postHandler As New HttpClientHandler()
                        ConfigureMCPHandler(postHandler, headerA)

                        Using postClient As New HttpClient(postHandler)
                            postClient.Timeout = TimeSpan.FromMilliseconds(timeoutMs)
                            If Not String.IsNullOrWhiteSpace(headerA) AndAlso Not String.IsNullOrWhiteSpace(headerB) Then
                                postClient.DefaultRequestHeaders.TryAddWithoutValidation(headerA, headerB)
                            End If

                            ' initialize
                            Dim initPayload As New JObject From {
                                {"jsonrpc", "2.0"}, {"id", 1}, {"method", "initialize"},
                                {"params", New JObject From {
                                    {"protocolVersion", MCP_PROTOCOL_VERSION},
                                    {"capabilities", New JObject()},
                                    {"clientInfo", New JObject From {{"name", "RedInk"}, {"version", "1.0"}}}
                                }}
                            }
                            Dim initContent As New StringContent(initPayload.ToString(Formatting.None), Encoding.UTF8, "application/json")
                            progress.Phase = "sse_initialize"
                            Dim initResp = Await postClient.PostAsync(postEndpoint, initContent).ConfigureAwait(False)
                            If Not initResp.IsSuccessStatusCode Then
                                Dim err = Await initResp.Content.ReadAsStringAsync().ConfigureAwait(False)
                                Throw New MCPHttpRequestException(initResp.StatusCode, $"SSE initialize POST {CInt(initResp.StatusCode)}: {err}")
                            End If

                            progress.Phase = "sse_initialize_response"
                            ' Wait for initialize response on SSE stream (consume it)
                            Dim initResult As Newtonsoft.Json.Linq.JObject = Await WaitForSSEResponse(reader, New Newtonsoft.Json.Linq.JValue(1), timeoutMs).ConfigureAwait(False)
                            CheckJsonRpcError(initResult)

                            ' notifications/initialized
                            Dim notifPayload As New JObject From {{"jsonrpc", "2.0"}, {"method", "notifications/initialized"}}
                            Dim notifContent As New StringContent(notifPayload.ToString(Formatting.None), Encoding.UTF8, "application/json")
                            progress.Phase = "sse_notification"
                            Try
                                Using notice = Await postClient.PostAsync(postEndpoint, notifContent).ConfigureAwait(False)
                                    If Not notice.IsSuccessStatusCode Then progress.NotificationFailed = True
                                End Using
                            Catch ex As System.Exception
                                progress.NotificationFailed = True
                            End Try

                            ' ── Step 3: POST the actual tool call ────────────────────
                            Dim toolContent As New StringContent(requestBody, Encoding.UTF8, "application/json")
                            cancellationToken.ThrowIfCancellationRequested()
                            progress.Phase = "sse_dispatch"
                            progress.DispatchStarted = True
                            Dim toolResp = Await postClient.PostAsync(postEndpoint, toolContent).ConfigureAwait(False)
                            progress.Phase = "sse_tool_response"

                            If Not toolResp.IsSuccessStatusCode Then
                                Dim err = Await toolResp.Content.ReadAsStringAsync().ConfigureAwait(False)
                                Throw New MCPHttpRequestException(toolResp.StatusCode, $"SSE tool POST {CInt(toolResp.StatusCode)}: {err}")
                            End If

                            ' Check if the POST response itself contains a JSON-RPC result
                            Dim postBody = Await toolResp.Content.ReadAsStringAsync().ConfigureAwait(False)
                            If Not String.IsNullOrWhiteSpace(postBody) AndAlso postBody.TrimStart().StartsWith("{") Then
                                Try
                                    Dim directResult = JObject.Parse(postBody)
                                    If IsMatchingMCPResponse(directResult, expectedId) Then
                                        Dim directResultText As String = directResult.ToString(Formatting.None)

                                        If context IsNot Nothing AndAlso context.INI_APIDebug Then
                                            Debug.WriteLine($"RECEIVED FROM API (SSE):{Environment.NewLine}{directResultText}")
                                            WriteMCPDebugFile("RI_Debug_Received.json", directResultText)
                                        End If

                                        Return directResultText
                                    End If
                                Catch ex As Newtonsoft.Json.JsonReaderException
                                    System.Diagnostics.Trace.TraceWarning("Invalid JSON in direct SSE response: " & ex.Message)
                                End Try
                            End If
                        End Using
                    End Using

                    progress.Phase = "sse_stream_response"
                    ' ── Step 4: Read the tool call response from the SSE stream ──
                    Dim responseJson = Await WaitForSSEResponse(reader, expectedId, timeoutMs).ConfigureAwait(False)
                    Dim responseJsonText As String = responseJson.ToString(Formatting.None)

                    If context IsNot Nothing AndAlso context.INI_APIDebug Then
                        Debug.WriteLine($"RECEIVED FROM API (SSE):{Environment.NewLine}{responseJsonText}")
                        WriteMCPDebugFile("RI_Debug_Received.json", responseJsonText)
                    End If

                    Return responseJsonText

                Finally
                    Try : reader?.Dispose() : Catch : End Try
                    Try : sseResponse?.Dispose() : Catch : End Try
                    Try : client.Dispose() : Catch : End Try
                End Try
            Finally
                Agents.AgentGate.Release()
            End Try
        End Function

        ''' <summary>
        ''' Reads SSE events from the stream until a JSON-RPC response with a matching id arrives.
        ''' </summary>
        Private Shared Async Function WaitForSSEResponse(reader As System.IO.StreamReader,
                                                         expectedId As Newtonsoft.Json.Linq.JToken,
                                                         timeoutMs As System.Int32) As System.Threading.Tasks.Task(Of Newtonsoft.Json.Linq.JObject)
            Dim currentEvent As System.String = System.String.Empty
            Dim deadline As System.DateTime = System.DateTime.UtcNow.AddMilliseconds(timeoutMs)
            While System.DateTime.UtcNow < deadline
                Dim remaining As System.Int32 = System.Math.Max(1, CInt((deadline - System.DateTime.UtcNow).TotalMilliseconds))
                Dim line As System.String = Await ReadLineWithTimeout(reader, remaining).ConfigureAwait(False)
                If line Is Nothing Then Throw New System.IO.EndOfStreamException("The SSE stream ended before the matching response arrived.")
                If line.StartsWith("event:", System.StringComparison.OrdinalIgnoreCase) Then
                    currentEvent = line.Substring(6).Trim()
                ElseIf line.StartsWith("data:", System.StringComparison.OrdinalIgnoreCase) Then
                    Dim data As System.String = line.Substring(5).Trim()
                    If data = System.String.Empty OrElse currentEvent.Equals("endpoint", System.StringComparison.OrdinalIgnoreCase) Then Continue While
                    If Not data.StartsWith("{", System.StringComparison.Ordinal) Then Continue While
                    Dim message As Newtonsoft.Json.Linq.JObject = Nothing
                    Try
                        message = Newtonsoft.Json.Linq.JObject.Parse(data)
                    Catch ex As Newtonsoft.Json.JsonReaderException
                        System.Diagnostics.Trace.TraceWarning("Invalid JSON in SSE data: " & ex.Message)
                        Continue While
                    End Try
                    ' Correlate before accepting either success or error. Service errors are
                    ' returned intact; only the initialize caller turns them into exceptions.
                    If IsMatchingMCPResponse(message, expectedId) Then Return message
                End If
            End While
            Throw New System.TimeoutException("Timeout waiting for the matching SSE response.")
        End Function

        Private Shared Function IsMatchingMCPResponse(message As Newtonsoft.Json.Linq.JObject,
                                                      expectedId As Newtonsoft.Json.Linq.JToken) As System.Boolean
            If message Is Nothing OrElse (message("result") Is Nothing AndAlso message("error") Is Nothing) Then Return False
            If expectedId Is Nothing Then Return True
            Dim responseId As Newtonsoft.Json.Linq.JToken = message("id")
            If responseId Is Nothing Then Return False
            If Newtonsoft.Json.Linq.JToken.DeepEquals(responseId, expectedId) Then Return True
            ' The protocol permits a null id if a request could not be identified.
            ' Surface that uncorrelated failure explicitly; never accept it as task success.
            If responseId.Type = Newtonsoft.Json.Linq.JTokenType.Null AndAlso
               TypeOf message("error") Is Newtonsoft.Json.Linq.JObject Then
                Throw New System.InvalidOperationException("Uncorrelated JSON-RPC error: " & message.ToString(Newtonsoft.Json.Formatting.None))
            End If
            Return False
        End Function

        ' ─────────────────────────────────────────────────────────────────
        '  MCP SSE private helpers
        ' ─────────────────────────────────────────────────────────────────

        ''' <summary>Ensures TLS 1.2 is enabled.</summary>
        Private Shared Sub EnsureTls12()
            If (System.Net.ServicePointManager.SecurityProtocol And System.Net.SecurityProtocolType.Tls12) = 0 Then
                System.Net.ServicePointManager.SecurityProtocol =
                    System.Net.ServicePointManager.SecurityProtocol Or System.Net.SecurityProtocolType.Tls12
            End If
        End Sub

        ''' <summary>Configures an HttpClientHandler with proxy and decompression settings.</summary>
        Private Shared Sub ConfigureMCPHandler(handler As HttpClientHandler, headerName As System.String)
            handler.AllowAutoRedirect = System.String.IsNullOrEmpty(headerName)
            handler.AutomaticDecompression = System.Net.DecompressionMethods.GZip Or System.Net.DecompressionMethods.Deflate
            handler.UseProxy = True
            handler.Proxy = System.Net.WebRequest.DefaultWebProxy
            If handler.Proxy IsNot Nothing Then
                handler.Proxy.Credentials = System.Net.CredentialCache.DefaultCredentials
            End If
        End Sub

        ''' <summary>Reads SSE events until an "endpoint" event arrives; returns the data value.</summary>
        Private Shared Async Function ReadSSEEndpointEvent(reader As StreamReader, timeoutMs As Integer) As Task(Of String)
            Dim currentEvent As String = ""
            Dim deadline = DateTime.UtcNow.AddMilliseconds(timeoutMs)

            While DateTime.UtcNow < deadline
                Dim remaining As System.Int32 = System.Math.Max(1, CInt((deadline - System.DateTime.UtcNow).TotalMilliseconds))
                Dim line As System.String = Await ReadLineWithTimeout(reader, remaining).ConfigureAwait(False)
                If line Is Nothing Then Throw New System.IO.EndOfStreamException("The SSE stream ended before the endpoint event arrived.")

                If line.StartsWith("event:", StringComparison.OrdinalIgnoreCase) Then
                    currentEvent = line.Substring(6).Trim()
                ElseIf line.StartsWith("data:", StringComparison.OrdinalIgnoreCase) Then
                    Dim data = line.Substring(5).Trim()
                    If currentEvent.Equals("endpoint", StringComparison.OrdinalIgnoreCase) AndAlso
                       Not String.IsNullOrWhiteSpace(data) Then
                        Return data
                    End If
                End If
            End While

            Return Nothing
        End Function

        ''' <summary>Checks the destination before forwarding an authentication header.</summary>
        Public Shared Sub ValidateMCPCredentialOrigin(baseUrl As System.String, endpoint As System.String)
            Dim origin As New System.Uri(baseUrl)
            Dim target As New System.Uri(endpoint)
            If Not System.String.Equals(origin.Scheme, target.Scheme, System.StringComparison.OrdinalIgnoreCase) OrElse
               Not System.String.Equals(origin.IdnHost, target.IdnHost, System.StringComparison.OrdinalIgnoreCase) OrElse origin.Port <> target.Port Then
                Throw New System.InvalidOperationException("The MCP server requested credentials at another origin. Check its configured endpoint.")
            End If
        End Sub

        Private Shared Function ResolveSSEEndpoint(sseBaseUrl As String, postEndpoint As String) As String
            If postEndpoint.StartsWith("/") Then
                Dim uri As New Uri(sseBaseUrl)
                Return $"{uri.Scheme}://{uri.Authority}{postEndpoint}"
            ElseIf Not postEndpoint.StartsWith("http", StringComparison.OrdinalIgnoreCase) Then
                Return sseBaseUrl.TrimEnd("/"c) & "/" & postEndpoint
            End If
            Return postEndpoint
        End Function

        ''' <summary>POSTs the MCP initialize + notifications/initialized handshake.</summary>
        Private Shared Async Function PostMCPInitializeHandshake(
                postEndpoint As String, headerA As String, headerB As String,
                timeoutMs As Integer) As Task

            Using postHandler As New HttpClientHandler()
                ConfigureMCPHandler(postHandler, headerA)

                Using postClient As New HttpClient(postHandler)
                    postClient.Timeout = TimeSpan.FromMilliseconds(timeoutMs)
                    If Not String.IsNullOrWhiteSpace(headerA) AndAlso Not String.IsNullOrWhiteSpace(headerB) Then
                        postClient.DefaultRequestHeaders.TryAddWithoutValidation(headerA, headerB)
                    End If

                    Dim initPayload As New JObject From {
                        {"jsonrpc", "2.0"}, {"id", 1}, {"method", "initialize"},
                        {"params", New JObject From {
                            {"protocolVersion", MCP_PROTOCOL_VERSION},
                            {"capabilities", New JObject()},
                            {"clientInfo", New JObject From {{"name", "RedInk"}, {"version", "1.0"}}}
                        }}
                    }
                    Dim initContent As New StringContent(initPayload.ToString(Formatting.None), Encoding.UTF8, "application/json")
                    Dim initResp = Await postClient.PostAsync(postEndpoint, initContent).ConfigureAwait(False)
                    If Not initResp.IsSuccessStatusCode Then
                        Dim err = Await initResp.Content.ReadAsStringAsync().ConfigureAwait(False)
                        Throw New MCPHttpRequestException(initResp.StatusCode, $"SSE initialize POST {CInt(initResp.StatusCode)}: {err}")
                    End If

                    Dim notifPayload As New JObject From {{"jsonrpc", "2.0"}, {"method", "notifications/initialized"}}
                    Dim notifContent As New StringContent(notifPayload.ToString(Formatting.None), Encoding.UTF8, "application/json")
                    Try
                        Await postClient.PostAsync(postEndpoint, notifContent).ConfigureAwait(False)
                    Catch
                    End Try
                End Using
            End Using
        End Function

        ''' <summary>
        ''' Validates a JSON-RPC response and throws if it contains an error object.
        ''' </summary>
        Private Shared Sub CheckJsonRpcError(result As Newtonsoft.Json.Linq.JObject)
            If result Is Nothing Then Return
            Dim code As System.String = System.String.Empty
            Dim kind As System.String = System.String.Empty
            If TypeOf result("error") Is Newtonsoft.Json.Linq.JObject OrElse
               Agents.SubAgentRuntimeHardening.TryGetEnvelopeErrorInfo(result.ToString(Newtonsoft.Json.Formatting.None), code, kind) Then
                Throw New System.InvalidOperationException("JSON-RPC error: " & result.ToString(Newtonsoft.Json.Formatting.None))
            End If
        End Sub

        ''' <summary>Reads a single line from a StreamReader with a timeout.</summary>
        Private Shared Async Function ReadLineWithTimeout(reader As System.IO.StreamReader, timeoutMs As System.Int32) As System.Threading.Tasks.Task(Of System.String)
            Using delayCancellation As New System.Threading.CancellationTokenSource()
                Dim lineTask As System.Threading.Tasks.Task(Of System.String) = reader.ReadLineAsync()
                Dim completed As System.Threading.Tasks.Task = Await System.Threading.Tasks.Task.WhenAny(
                    lineTask, System.Threading.Tasks.Task.Delay(timeoutMs, delayCancellation.Token)).ConfigureAwait(False)
                If completed Is lineTask Then
                    delayCancellation.Cancel()
                    Return Await lineTask.ConfigureAwait(False)
                End If
                ' The owning transport disposes the stream in Finally. Observe any read fault
                ' caused by that disposal, without turning an I/O failure into successful EOF.
                Dim observer As System.Threading.Tasks.Task = lineTask.ContinueWith(
                    Sub(failed As System.Threading.Tasks.Task(Of System.String))
                        Dim observed As System.AggregateException = failed.Exception
                    End Sub,
                    System.Threading.CancellationToken.None,
                    System.Threading.Tasks.TaskContinuationOptions.OnlyOnFaulted Or System.Threading.Tasks.TaskContinuationOptions.ExecuteSynchronously,
                    System.Threading.Tasks.TaskScheduler.Default)
                Throw New System.TimeoutException("Timeout reading an SSE event line.")
            End Using
        End Function

        ''' <summary>
        ''' Marker prefix for INI Endpoint values that require MCP Streamable HTTP
        ''' initialization before the actual tools/call request is sent.
        ''' </summary>
        Public Const MCP_STREAMABLE_PREFIX As String = "mcp:"

        ''' <summary>Ephemeral Streamable HTTP state; never persist session IDs in INI files.</summary>
        Public NotInheritable Class MCPStreamableSessionState
            Private _endpoint As System.String = System.String.Empty
            Private _sessionId As System.String = System.String.Empty
            Private _protocolVersion As System.String = System.String.Empty

            Public Sub ApplyHeaders(client As System.Net.Http.HttpClient, endpoint As System.String)
                If _endpoint.Length > 0 AndAlso Not System.String.Equals(_endpoint, endpoint, System.StringComparison.Ordinal) Then
                    Throw New System.InvalidOperationException("MCP session cannot be reused for a different endpoint.")
                End If
                client.DefaultRequestHeaders.Remove("Mcp-Session-Id")
                client.DefaultRequestHeaders.Remove("MCP-Protocol-Version")
                If _sessionId.Length > 0 Then client.DefaultRequestHeaders.Add("Mcp-Session-Id", _sessionId)
                If _protocolVersion.Length > 0 Then client.DefaultRequestHeaders.Add("MCP-Protocol-Version", _protocolVersion)
            End Sub

            Public Sub CaptureInitialization(endpoint As System.String,
                                             response As System.Net.Http.HttpResponseMessage,
                                             payload As Newtonsoft.Json.Linq.JObject)
                Dim result As Newtonsoft.Json.Linq.JObject = TryCast(payload("result"), Newtonsoft.Json.Linq.JObject)
                Dim protocol As System.String = result?.Value(Of System.String)("protocolVersion")
                If System.String.IsNullOrWhiteSpace(protocol) OrElse protocol.Any(Function(ch As System.Char) ch < "!"c OrElse ch > "~"c) Then
                    Throw New System.IO.InvalidDataException("MCP initialize returned no valid protocol version.")
                End If
                Dim values As System.Collections.Generic.IEnumerable(Of System.String) = Nothing
                Dim sessionId As System.String = System.String.Empty
                If response.Headers.TryGetValues("Mcp-Session-Id", values) Then
                    Dim ids As System.String() = values.ToArray()
                    If ids.Length <> 1 OrElse System.String.IsNullOrEmpty(ids(0)) OrElse
                       ids(0).Any(Function(ch As System.Char) ch < "!"c OrElse ch > "~"c) Then
                        Throw New System.IO.InvalidDataException("MCP initialize returned an invalid session ID.")
                    End If
                    sessionId = ids(0)
                End If
                _endpoint = endpoint
                _sessionId = sessionId
                _protocolVersion = protocol
            End Sub
        End Class

        Public NotInheritable Class MCPHttpRequestException
            Inherits System.Net.Http.HttpRequestException

            Public ReadOnly Property ResponseStatusCode As System.Net.HttpStatusCode

            Public Sub New(statusCode As System.Net.HttpStatusCode, message As System.String)
                MyBase.New(message)
                ResponseStatusCode = statusCode
            End Sub
        End Class

        ''' <summary>
        ''' Performs a complete MCP tool call over Streamable HTTP transport:
        '''   1. POST "initialize"
        '''   2. POST "notifications/initialized"
        '''   3. POST the actual JSON-RPC tool request
        '''   4. Return the raw JSON-RPC response string
        ''' </summary>
        Public Shared Async Function ExecuteMCPStreamableToolCall(
                mcpUrl As String,
                requestBody As String,
                headerA As String,
                headerB As String,
                Optional timeoutMs As Integer = 60000) As System.Threading.Tasks.Task(Of System.String)

            EnsureTls12()

            Await Agents.AgentGate.EnterAsync().ConfigureAwait(False)
            Try

                Using handler As New HttpClientHandler()
                    ConfigureMCPHandler(handler, headerA)

                    Using client As New HttpClient(handler)
                        client.Timeout = TimeSpan.FromMilliseconds(timeoutMs)
                        client.DefaultRequestHeaders.Accept.Clear()
                        client.DefaultRequestHeaders.Accept.Add(
                            New Headers.MediaTypeWithQualityHeaderValue("application/json"))
                        client.DefaultRequestHeaders.Accept.Add(
                            New Headers.MediaTypeWithQualityHeaderValue("text/event-stream"))

                        If Not String.IsNullOrWhiteSpace(headerA) AndAlso Not String.IsNullOrWhiteSpace(headerB) Then
                            client.DefaultRequestHeaders.TryAddWithoutValidation(headerA, headerB)
                        End If

                        Dim initPayload As New JObject From {
                            {"jsonrpc", "2.0"},
                            {"id", 1},
                            {"method", "initialize"},
                            {"params", New JObject From {
                                {"protocolVersion", MCP_PROTOCOL_VERSION},
                                {"capabilities", New JObject()},
                                {"clientInfo", New JObject From {
                                    {"name", "RedInk"},
                                    {"version", "1.0"}
                                }}
                            }}
                        }

                        Dim session As New MCPStreamableSessionState()
                        Await PostMCPStreamableRequest(
                            client,
                            mcpUrl,
                            initPayload,
                            timeoutMs,
                            expectResponse:=True,
                            session:=session).ConfigureAwait(False)

                        Dim notifPayload As New JObject From {
                            {"jsonrpc", "2.0"},
                            {"method", "notifications/initialized"}
                        }

                        Await PostMCPStreamableRequest(
                            client,
                            mcpUrl,
                            notifPayload,
                            timeoutMs,
                            expectResponse:=False,
                            session:=session).ConfigureAwait(False)

                        Dim toolPayload As JObject = JObject.Parse(requestBody)
                        Dim toolResult As JObject =
                            Await PostMCPStreamableRequest(
                                client,
                                mcpUrl,
                                toolPayload,
                                timeoutMs,
                                expectResponse:=True,
                                preserveRpcError:=True,
                                session:=session).ConfigureAwait(False)

                        Return toolResult.ToString(Formatting.None)
                    End Using
                End Using
            Finally
                Agents.AgentGate.Release()
            End Try
        End Function

        ''' <summary>
        ''' Sends a single JSON-RPC POST to a Streamable HTTP MCP endpoint and returns the parsed JSON response.
        ''' </summary>
        Public Shared Async Function PostMCPStreamableRequest(
                client As HttpClient,
                mcpUrl As String,
                payload As JObject,
                timeoutMs As Integer,
                Optional expectResponse As System.Boolean = True,
                Optional preserveRpcError As System.Boolean = False,
                Optional session As MCPStreamableSessionState = Nothing) As System.Threading.Tasks.Task(Of Newtonsoft.Json.Linq.JObject)

            If session IsNot Nothing Then session.ApplyHeaders(client, mcpUrl)
            Using content As New StringContent(payload.ToString(Formatting.None), Encoding.UTF8, "application/json")
                Using response As HttpResponseMessage = Await client.PostAsync(mcpUrl, content).ConfigureAwait(False)
                    Dim responseText As String = Await response.Content.ReadAsStringAsync().ConfigureAwait(False)

                    If Not response.IsSuccessStatusCode Then
                        Throw New MCPHttpRequestException(response.StatusCode,
                            $"MCP Streamable HTTP POST returned HTTP {CInt(response.StatusCode)}." &
                            If(response.StatusCode = System.Net.HttpStatusCode.Unauthorized OrElse
                               response.StatusCode = System.Net.HttpStatusCode.Forbidden, "", " " & responseText))
                    End If

                    If Not expectResponse Then
                        Return New JObject()
                    End If

                    responseText = ExtractJsonFromMCPResponse(
                        responseText,
                        If(response.Content.Headers.ContentType?.MediaType, ""), payload("id"))

                    If System.String.IsNullOrWhiteSpace(responseText) Then
                        Throw New System.InvalidOperationException("MCP returned an empty body for a request that requires a response.")
                    End If

                    Dim result As Newtonsoft.Json.Linq.JObject = Newtonsoft.Json.Linq.JObject.Parse(responseText)
                    If Not IsMatchingMCPResponse(result, payload("id")) Then
                        Throw New System.InvalidOperationException("MCP response id does not match the request: " & responseText)
                    End If
                    If Not preserveRpcError Then CheckJsonRpcError(result)
                    If session IsNot Nothing AndAlso System.String.Equals(payload.Value(Of System.String)("method"), "initialize", System.StringComparison.Ordinal) Then
                        session.CaptureInitialization(mcpUrl, response, result)
                    End If
                    Return result
                End Using
            End Using
        End Function

        ''' <summary>
        ''' Extracts a JSON-RPC message from a body that may be plain JSON or SSE-framed text.
        ''' </summary>
        Private Shared Function ExtractJsonFromMCPResponse(responseText As System.String, contentType As System.String,
                                                           Optional expectedId As Newtonsoft.Json.Linq.JToken = Nothing) As System.String
            If String.IsNullOrWhiteSpace(responseText) Then
                Return responseText
            End If

            Dim trimmed As String = responseText.TrimStart()
            Dim mediaType As String = If(contentType, "")

            Dim looksLikeSse As Boolean =
                mediaType.IndexOf("text/event-stream", StringComparison.OrdinalIgnoreCase) >= 0 OrElse
                trimmed.StartsWith("data:", StringComparison.OrdinalIgnoreCase) OrElse
                trimmed.StartsWith("event:", StringComparison.OrdinalIgnoreCase) OrElse
                trimmed.StartsWith(":", StringComparison.Ordinal)

            If Not looksLikeSse Then
                Return responseText
            End If

            Dim lastJson As String = Nothing

            For Each rawLine As String In responseText.Split(
                New String() {vbCrLf, vbLf, vbCr},
                StringSplitOptions.None)

                Dim line As String = If(rawLine, "").Trim()

                If line.StartsWith("data:", StringComparison.OrdinalIgnoreCase) Then
                    Dim data As String = line.Substring(5).Trim()

                    If data.Length > 0 AndAlso
                       Not data.Equals("[DONE]", StringComparison.OrdinalIgnoreCase) AndAlso
                       data.TrimStart().StartsWith("{") Then

                        Try
                            Dim candidate As JObject = JObject.Parse(data)
                            If IsMatchingMCPResponse(candidate, expectedId) Then lastJson = data
                        Catch ex As Newtonsoft.Json.JsonReaderException
                            System.Diagnostics.Trace.TraceWarning("Invalid JSON in MCP event data: " & ex.Message)
                        End Try
                    End If
                End If
            Next

            Return If(lastJson, responseText)
        End Function


    End Class

End Namespace