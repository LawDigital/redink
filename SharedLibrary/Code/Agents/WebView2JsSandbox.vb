' Part of "Red Ink" (SharedLibrary)
' Copyright (c) LawDigital Ltd., Switzerland. All rights reserved. For license to use see https://redink.ai.
'
' =============================================================================
' File: WebView2JsSandbox.vb
' Purpose: Run each JavaScript job in a separate private WebView2 profile.
'          Serialize access to the UI thread and revoke each job on completion.
'
' Threading & Security:
'  - WebView2 lives on host UI (STA) thread; Initialize(...) called once by host.
'  - Require network controls before script execution. Deny network access by default.
'    One interactive grant covers only one public HTTPS origin for the current job.
'  - DevTools/context-menus/host-objects disabled.
'  - User code wrapped: console.log captured, exceptions become error, timeouts
'    return timeout error.
'  - Return value JSON-stringified by wrapper, then unwrapped here.
'
' Architecture:
'   - Surface: WebView2JsSandbox (VB implementation).
'   - Entry points/helpers: Initialize, RunAsync, PrepareDocumentAsync.
' =============================================================================

Option Strict On
Option Explicit On

Imports System.Drawing
Imports System.IO
Imports System.Threading
Imports System.Threading.Tasks
Imports System.Windows.Forms
Imports Microsoft.Web.WebView2.Core
Imports Microsoft.Web.WebView2.WinForms
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq
Imports System.Net
Imports System.Net.Sockets

Namespace Agents

    Public NotInheritable Class WebView2JsSandbox

        Private Sub New()
        End Sub

        Private Shared ReadOnly _gate As New SemaphoreSlim(1, 1)
        Private Shared _uiSync As SynchronizationContext = Nothing
        Private Shared _userDataDir As String = Nothing
        Private Shared _hostForm As Form = Nothing
        Private Shared _wv As WebView2 = Nothing

        ''' <summary>Host call (UI thread). syncContext must be a WindowsFormsSynchronizationContext.</summary>
        Public Shared Sub Initialize(syncContext As SynchronizationContext, Optional userDataDir As String = Nothing)
            _uiSync = syncContext
            _userDataDir = If(String.IsNullOrWhiteSpace(userDataDir),
                              SharedLibrary.SharedMethods.GetWebView2UserDataFolder(),
                              userDataDir)
        End Sub

        Public Shared ReadOnly Property IsConfigured As Boolean
            Get
                Return _uiSync IsNot Nothing
            End Get
        End Property

        ''' <summary>
        ''' Runs the supplied JS source. Returns the inner JSON envelope produced by the wrapper:
        '''   { "ok": true|false, "result": ..., "logs": [...], "error"?: "..." }
        ''' On timeout returns { "error": "timeout", "timeout_ms": N }.
        ''' </summary>
        Public Shared Async Function RunAsync(code As String,
                                              Optional timeoutMs As Integer = 15000,
                                              Optional allowNetwork As Boolean = False,
                                              Optional navigateUrl As String = "",
                                              Optional waitAfterLoadMs As Integer = 1500,
                                              Optional waitForSelector As String = "",
                                              Optional cancellationToken As CancellationToken = Nothing,
                                              Optional networkOrigin As System.String = "") As System.Threading.Tasks.Task(Of System.String)

            Dim resultJson As String = ""

            If String.IsNullOrWhiteSpace(code) Then
                Return JsonConvert.SerializeObject(New With {Key .error = "missing_code"})
            End If

            If _uiSync Is Nothing Then
                Return JsonConvert.SerializeObject(New With {
                    Key .error = "sandbox_uninitialized",
                    Key .message = "WebView2JsSandbox.Initialize must be called by the host at startup."})
            End If

            If timeoutMs < 500 Then timeoutMs = 500
            If timeoutMs > 120000 Then timeoutMs = 120000

            If waitAfterLoadMs < 0 Then waitAfterLoadMs = 0
            If waitAfterLoadMs > 30000 Then waitAfterLoadMs = 30000

            navigateUrl = If(navigateUrl, "").Trim()
            waitForSelector = If(waitForSelector, "").Trim()

            Dim origin As System.Uri = Nothing
            If navigateUrl <> "" AndAlso Not allowNetwork Then Return JsonConvert.SerializeObject(New With {.ok = False, .error = "network_required"})
            If allowNetwork Then
                If SharedLibrary.SharedMethods.IsHeadlessExecution Then Return JsonConvert.SerializeObject(New With {.ok = False, .error = "interactive_network_approval_required"})
                Dim requested = If(navigateUrl <> "", navigateUrl, If(networkOrigin, "").Trim())
                If Not TryNetworkOrigin(requested, origin) Then Return JsonConvert.SerializeObject(New With {.ok = False, .error = "explicit_public_https_target_required"})
                cancellationToken.ThrowIfCancellationRequested()
                Dim target As System.String = origin.GetLeftPart(System.UriPartial.Authority)
                Dim answer = Await SharedLibrary.SharedMethods.PostToHostUiAsync(Of System.Int32)(
                    Function() SharedLibrary.SharedMethods.ShowCustomYesNoBox(
                        "Allow this JavaScript job to send and receive data at " & target & "?" & System.Environment.NewLine &
                        "The script can send input data to this origin. This choice applies to this run only.",
                        "Deny", "Allow once", "Red Ink — JavaScript network access")).ConfigureAwait(False)
                If answer <> 2 Then Return JsonConvert.SerializeObject(New With {.ok = False, .error = "network_denied"})
                If Not IsSafeNavigationUrl(requested) Then Return JsonConvert.SerializeObject(New With {.ok = False, .error = "unsafe_navigate_url"})
            End If

            Dim grant As New NetworkGrant(origin, cancellationToken)
            Await _gate.WaitAsync(cancellationToken).ConfigureAwait(False)

            Try
                Await EnsureInitialized(grant).ConfigureAwait(False)

                Dim prepareError As String = Await RunOnUiAsync(Of String)(
                    Function() PrepareDocumentAsync(
                        navigateUrl,
                        waitAfterLoadMs,
                        waitForSelector,
                        timeoutMs,
                        cancellationToken)).ConfigureAwait(False)

                If Not String.IsNullOrWhiteSpace(prepareError) Then
                    resultJson = JsonConvert.SerializeObject(New With {
                        Key .error = "navigation_failed",
                        Key .message = prepareError
                    })
                Else
                    cancellationToken.ThrowIfCancellationRequested()
                    If Not grant.Ready OrElse grant.Revoked Then Throw New System.InvalidOperationException("Script network controls unavailable.")
                    Dim wrapped = BuildWrappedScript(code)

                    Dim execTask = RunOnUiAsync(Of System.String)(Function()
                        cancellationToken.ThrowIfCancellationRequested()
                        If Not grant.Ready OrElse grant.Revoked Then Throw New System.InvalidOperationException("Script network controls unavailable.")
                        Return ExecuteScriptAwaitPromiseAsync(wrapped)
                    End Function)
                    Dim delay = Task.Delay(timeoutMs, cancellationToken)
                    Dim winner = Await Task.WhenAny(execTask, delay).ConfigureAwait(False)

                    If winner Is delay Then
                        grant.Revoked = True
                        cancellationToken.ThrowIfCancellationRequested()
                        resultJson = JsonConvert.SerializeObject(New With {
                            Key .error = "timeout",
                            Key .timeout_ms = timeoutMs
                        })
                    Else
                        Dim inner As String = Await execTask.ConfigureAwait(False)

                        If String.IsNullOrWhiteSpace(inner) Then
                            inner = JsonConvert.SerializeObject(New With {
                                Key .ok = True,
                                Key .result = CType(Nothing, Object)
                            })
                        End If

                        If grant.Revoked Then Throw New System.InvalidOperationException("Script network controls failed.")
                        resultJson = inner
                    End If
                End If

            Catch oce As OperationCanceledException
                resultJson = JsonConvert.SerializeObject(New With {Key .error = "cancelled"})
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("WebView2 script stopped. Failure type {0}", ex.GetType().Name)
                resultJson = JsonConvert.SerializeObject(New With {.ok = False, .error = If(grant.Ready, "js_run_failed", "network_policy_unavailable")})
            End Try
            grant.Revoked = True
            Try
                Await RunOnUiAsync(Sub() DisposeJob(grant)).ConfigureAwait(False)
            Catch ex As System.Exception
                System.Diagnostics.Trace.TraceWarning("WebView2 script profile cleanup failed.")
                resultJson = JsonConvert.SerializeObject(New With {.ok = False, .error = "sandbox_cleanup_failed"})
            Finally
                _gate.Release()
            End Try
            Return resultJson
        End Function

        Private Shared Async Function PrepareDocumentAsync(navigateUrl As String,
                                                           waitAfterLoadMs As Integer,
                                                           waitForSelector As String,
                                                           timeoutMs As Integer,
                                                           cancellationToken As CancellationToken) As Task(Of String)
            If _wv Is Nothing OrElse _wv.CoreWebView2 Is Nothing Then
                Return "Sandbox browser is not initialized."
            End If

            If String.IsNullOrWhiteSpace(navigateUrl) Then
                Await ResetDocumentAsync().ConfigureAwait(True)
                Return ""
            End If

            Return Await NavigateAndWaitAsync(
                navigateUrl,
                waitAfterLoadMs,
                waitForSelector,
                Math.Min(timeoutMs, 45000),
                cancellationToken).ConfigureAwait(True)
        End Function

        Private Shared Async Function ResetDocumentAsync() As Task
            If _wv Is Nothing OrElse _wv.CoreWebView2 Is Nothing Then
                Return
            End If

            Dim tcs As New TaskCompletionSource(Of Boolean)(TaskCreationOptions.RunContinuationsAsynchronously)
            Dim handler As EventHandler(Of CoreWebView2NavigationCompletedEventArgs) = Nothing

            handler =
                Sub(sender, e)
                    Try
                        RemoveHandler _wv.CoreWebView2.NavigationCompleted, handler
                    Catch
                    End Try

                    tcs.TrySetResult(e.IsSuccess)
                End Sub

            AddHandler _wv.CoreWebView2.NavigationCompleted, handler
            _wv.CoreWebView2.Navigate("about:blank")

            Dim completed = Await Task.WhenAny(tcs.Task, Task.Delay(2000)).ConfigureAwait(True)

            If completed IsNot tcs.Task Then
                Try
                    RemoveHandler _wv.CoreWebView2.NavigationCompleted, handler
                Catch
                End Try
                Throw New System.TimeoutException("WebView2 did not initialize the offline page.")
            End If
            If Not Await tcs.Task.ConfigureAwait(True) Then Throw New System.InvalidOperationException("WebView2 rejected the offline page.")
        End Function

        Private Shared Async Function NavigateAndWaitAsync(url As String,
                                                           waitAfterLoadMs As Integer,
                                                           waitForSelector As String,
                                                           timeoutMs As Integer,
                                                           cancellationToken As CancellationToken) As Task(Of String)
            Dim tcs As New TaskCompletionSource(Of String)(TaskCreationOptions.RunContinuationsAsynchronously)
            Dim handler As EventHandler(Of CoreWebView2NavigationCompletedEventArgs) = Nothing

            handler =
                Sub(sender, e)
                    Try
                        RemoveHandler _wv.CoreWebView2.NavigationCompleted, handler
                    Catch
                    End Try

                    If e.IsSuccess Then
                        tcs.TrySetResult("")
                    Else
                        tcs.TrySetResult("Navigation failed: " & e.WebErrorStatus.ToString())
                    End If
                End Sub

            AddHandler _wv.CoreWebView2.NavigationCompleted, handler
            _wv.CoreWebView2.Navigate(url)

            Dim winner = Await Task.WhenAny(
                tcs.Task,
                Task.Delay(Math.Max(1000, timeoutMs), cancellationToken)).ConfigureAwait(True)

            If winner IsNot tcs.Task Then
                Try
                    RemoveHandler _wv.CoreWebView2.NavigationCompleted, handler
                Catch
                End Try

                Return "Navigation timed out."
            End If

            Dim navError As String = Await tcs.Task.ConfigureAwait(True)
            If Not String.IsNullOrWhiteSpace(navError) Then
                Return navError
            End If

            If waitAfterLoadMs > 0 Then
                Await Task.Delay(waitAfterLoadMs, cancellationToken).ConfigureAwait(True)
            End If

            If Not String.IsNullOrWhiteSpace(waitForSelector) Then
                Dim found As Boolean = Await WaitForSelectorAsync(
                    waitForSelector,
                    Math.Min(timeoutMs, 15000),
                    cancellationToken).ConfigureAwait(True)

                If Not found Then
                    Return "Selector did not appear before timeout: " & waitForSelector
                End If
            End If

            Return ""
        End Function

        Private Shared Async Function WaitForSelectorAsync(selector As String,
                                                           timeoutMs As Integer,
                                                           cancellationToken As CancellationToken) As Task(Of Boolean)
            If String.IsNullOrWhiteSpace(selector) Then
                Return True
            End If

            Dim selectorLiteral As String = JsonConvert.SerializeObject(selector)

            Dim script As String = <![CDATA[
(function() {
    var selector = __SELECTOR__;

    function rootHasSelector(root) {
        if (!root) return false;

        try {
            if (root.querySelector && root.querySelector(selector)) {
                return true;
            }
        } catch (e) {
            return false;
        }

        try {
            var all = root.querySelectorAll ? root.querySelectorAll('*') : [];
            for (var i = 0; i < all.length; i++) {
                var el = all[i];
                if (el && el.shadowRoot && rootHasSelector(el.shadowRoot)) {
                    return true;
                }
            }
        } catch (e) {
        }

        return false;
    }

    return rootHasSelector(document);
})();
]]>.Value.Replace("__SELECTOR__", selectorLiteral)

            Dim started As DateTime = DateTime.UtcNow

            Do
                cancellationToken.ThrowIfCancellationRequested()

                Try
                    Dim raw As String = Await _wv.CoreWebView2.ExecuteScriptAsync(script).ConfigureAwait(True)
                    If String.Equals(If(raw, "").Trim(), "true", StringComparison.OrdinalIgnoreCase) Then
                        Return True
                    End If
                Catch
                End Try

                If (DateTime.UtcNow - started).TotalMilliseconds >= timeoutMs Then
                    Exit Do
                End If

                Await Task.Delay(250, cancellationToken).ConfigureAwait(True)
            Loop

            Return False
        End Function

        Private Shared Function TryNetworkOrigin(url As System.String, ByRef origin As System.Uri) As System.Boolean
            If Not System.Uri.TryCreate(url, System.UriKind.Absolute, origin) OrElse
                origin.Scheme <> System.Uri.UriSchemeHttps OrElse origin.UserInfo.Length > 0 OrElse origin.IsLoopback Then Return False
            Dim host = origin.IdnHost.TrimEnd("."c).ToLowerInvariant()
            Return (host.Contains(".") OrElse origin.HostNameType = System.UriHostNameType.IPv6) AndAlso
                Not (host.EndsWith(".localhost", System.StringComparison.Ordinal) OrElse host.EndsWith(".local", System.StringComparison.Ordinal) OrElse
                     host.EndsWith(".internal", System.StringComparison.Ordinal) OrElse host.EndsWith(".home", System.StringComparison.Ordinal))
        End Function

        Private NotInheritable Class NetworkGrant
            Public ReadOnly Origin As System.Uri
            Public ReadOnly Cancel As System.Threading.CancellationToken
            Private revokedValue As System.Int32
            Public Property Revoked As System.Boolean
                Get
                    Return System.Threading.Volatile.Read(revokedValue) <> 0
                End Get
                Set(value As System.Boolean)
                    If value Then System.Threading.Interlocked.Exchange(revokedValue, 1)
                End Set
            End Property
            Public Ready As System.Boolean
            Public Receiver As Microsoft.Web.WebView2.Core.CoreWebView2DevToolsProtocolEventReceiver
            Public Sub New(destination As System.Uri, cancellation As System.Threading.CancellationToken)
                Origin = destination
                Cancel = cancellation
            End Sub
            Public Function Permits(url As System.String) As System.Boolean
                If Origin Is Nothing OrElse Not Ready OrElse Revoked OrElse Cancel.IsCancellationRequested Then Return False
                Dim target As System.Uri = Nothing
                Return TryNetworkOrigin(url, target) AndAlso Origin.Port = target.Port AndAlso
                    System.String.Equals(target.IdnHost, Origin.IdnHost, System.StringComparison.OrdinalIgnoreCase) AndAlso IsSafeNavigationUrl(url)
            End Function
        End Class

        Private Shared Function IsSafeNavigationUrl(url As System.String) As System.Boolean
            Try
                Dim uriResult As System.Uri = Nothing
                If Not TryNetworkOrigin(url, uriResult) Then Return False
                Dim addresses = System.Net.Dns.GetHostAddresses(uriResult.DnsSafeHost)
                Return addresses.Length > 0 AndAlso addresses.All(Function(item) Not IsPrivateIpAddress(item))
            Catch ex As System.Exception
                Return False
            End Try
        End Function

        Private Shared Function IsPrivateIpAddress(address As IPAddress) As Boolean
            If address Is Nothing Then
                Return True
            End If

            If address.IsIPv4MappedToIPv6 Then Return IsPrivateIpAddress(address.MapToIPv4())
            If IPAddress.IsLoopback(address) OrElse address.Equals(IPAddress.IPv6Any) OrElse address.Equals(IPAddress.IPv6None) Then
                Return True
            End If

            Dim bytes = address.GetAddressBytes()

            If address.AddressFamily = AddressFamily.InterNetwork Then
                If bytes.Length <> 4 Then
                    Return True
                End If

                If bytes(0) >= 224 OrElse (bytes(0) = 198 AndAlso (bytes(1) = 18 OrElse bytes(1) = 19)) Then Return True
                If bytes(0) = 10 Then Return True
                If bytes(0) = 127 Then Return True
                If bytes(0) = 169 AndAlso bytes(1) = 254 Then Return True
                If bytes(0) = 172 AndAlso bytes(1) >= 16 AndAlso bytes(1) <= 31 Then Return True
                If bytes(0) = 192 AndAlso bytes(1) = 168 Then Return True
                If bytes(0) = 100 AndAlso bytes(1) >= 64 AndAlso bytes(1) <= 127 Then Return True
                If bytes(0) = 0 Then Return True

                Return False
            End If

            If address.AddressFamily = AddressFamily.InterNetworkV6 Then
                If address.IsIPv6LinkLocal OrElse address.IsIPv6SiteLocal OrElse address.IsIPv6Multicast OrElse (bytes(0) And &HE0) <> &H20 Then
                    Return True
                End If

                If bytes.Length = 16 AndAlso (bytes(0) And &HFE) = &HFC Then
                    Return True
                End If

                Return False
            End If

            Return True
        End Function


        ' --------------------------------------------------------------- wrapper

        Private Shared Function BuildWrappedScript(userCode As String) As String
            Dim literal = JsonConvert.SerializeObject(userCode)
            Return _
"(async () => {" & vbLf &
"  const __logs = [];" & vbLf &
"  console.log = (...a) => { try { __logs.push(a.map(x => x===undefined?'undefined':(x===null?'null':(typeof x==='object'?JSON.stringify(x):String(x)))).join(' ')); } catch(_) {} };" & vbLf &
"  console.error = console.log; console.warn = console.log;" & vbLf &
"  try {" & vbLf &
"    const __fn = new Function('return (async () => { ' + " & literal & " + ' \n })();');" & vbLf &
"    const __r = await __fn();" & vbLf &
"    return JSON.stringify({ ok: true, result: __r === undefined ? null : __r, logs: __logs });" & vbLf &
"  } catch (e) {" & vbLf &
"    return JSON.stringify({ ok: false, error: (e && e.message) ? String(e.message) : String(e), logs: __logs });" & vbLf &
"  }" & vbLf &
"})()"
        End Function

        ' --------------------------------------------------------------- lifecycle

        Private Shared Async Function ExecuteScriptAwaitPromiseAsync(script As String) As Task(Of String)
            Try
                Dim payload As String = New JObject(
            New JProperty("expression", script),
            New JProperty("awaitPromise", True),
            New JProperty("returnByValue", True)
        ).ToString(Formatting.None)

                Dim raw As String = Await _wv.CoreWebView2.CallDevToolsProtocolMethodAsync(
            "Runtime.evaluate",
            payload).ConfigureAwait(True)

                Dim root As JObject = JObject.Parse(raw)

                Dim exceptionToken As JToken = root("exceptionDetails")
                If exceptionToken IsNot Nothing Then
                    Dim message As String = If(
                exceptionToken.SelectToken("exception.description")?.ToString(),
                exceptionToken.SelectToken("text")?.ToString())

                    If String.IsNullOrWhiteSpace(message) Then
                        message = exceptionToken.ToString(Formatting.None)
                    End If

                    Return JsonConvert.SerializeObject(New With {
                Key .ok = False,
                Key .error = message
            })
                End If

                Dim valueToken As JToken = root.SelectToken("result.value")
                If valueToken IsNot Nothing Then
                    If valueToken.Type = JTokenType.String Then
                        Return valueToken.ToString()
                    End If

                    Return valueToken.ToString(Formatting.None)
                End If

                Dim unserializableToken As JToken = root.SelectToken("result.unserializableValue")
                If unserializableToken IsNot Nothing Then
                    Return JsonConvert.SerializeObject(New With {
                Key .ok = True,
                Key .result = unserializableToken.ToString()
            })
                End If

                Return JsonConvert.SerializeObject(New With {
            Key .ok = True,
            Key .result = CType(Nothing, Object)
        })

            Catch ex As Exception
                Return JsonConvert.SerializeObject(New With {
            Key .ok = False,
            Key .error = "js_run_eval_failed",
            Key .message = ex.Message
        })
            End Try
        End Function

        Private Shared Async Function EnsureInitialized(grant As NetworkGrant) As System.Threading.Tasks.Task
            Await RunOnUiAsync(Async Function() As System.Threading.Tasks.Task
                If _wv IsNot Nothing OrElse _hostForm IsNot Nothing Then Throw New System.InvalidOperationException("Previous script cleanup incomplete.")
                ' Reject invalid profile locations before the browser can display its own setup dialog.
                If System.String.IsNullOrWhiteSpace(_userDataDir) OrElse Not System.IO.Path.IsPathRooted(_userDataDir) OrElse System.IO.File.Exists(_userDataDir) Then
                    Throw New System.IO.IOException("WebView2 requires an absolute profile directory.")
                End If
                Dim sandboxFolder As System.String = System.IO.Path.Combine(_userDataDir, "RedInkScripts")
                System.IO.Directory.CreateDirectory(sandboxFolder)
                _hostForm = New System.Windows.Forms.Form() With {
                    .Text = "Red Ink JS Sandbox", .FormBorderStyle = System.Windows.Forms.FormBorderStyle.None,
                    .ShowInTaskbar = False, .StartPosition = System.Windows.Forms.FormStartPosition.Manual,
                    .Location = New System.Drawing.Point(-32000, -32000), .Size = New System.Drawing.Size(2, 2), .Opacity = 0.0}
                _hostForm.Show()
                _hostForm.Hide()
                _wv = New Microsoft.Web.WebView2.WinForms.WebView2() With {.Dock = System.Windows.Forms.DockStyle.Fill}
                _hostForm.Controls.Add(_wv)
                Dim options As New Microsoft.Web.WebView2.Core.CoreWebView2EnvironmentOptions()
                options.AdditionalBrowserArguments = "--disable-background-networking --disable-quic --dns-prefetch-disable --force-webrtc-ip-handling-policy=disable_non_proxied_udp"
                Dim env = Await CoreWebView2Environment.CreateAsync(Nothing, sandboxFolder, options).ConfigureAwait(True)
                Dim controller = env.CreateCoreWebView2ControllerOptions()
                controller.ProfileName = "script" & System.Guid.NewGuid().ToString("N")
                controller.IsInPrivateModeEnabled = True
                Await _wv.EnsureCoreWebView2Async(env, controller).ConfigureAwait(True)
                Dim core = _wv.CoreWebView2
                If Not core.Profile.IsInPrivateModeEnabled OrElse core.Profile.ProfileName <> controller.ProfileName Then
                    Throw New System.InvalidOperationException("WebView2 could not isolate the script profile.")
                End If
                Dim settings = core.Settings
                settings.AreDevToolsEnabled = False
                settings.AreHostObjectsAllowed = False
                settings.IsWebMessageEnabled = False
                settings.AreDefaultScriptDialogsEnabled = False
                settings.AreDefaultContextMenusEnabled = False
                settings.IsStatusBarEnabled = False
                settings.IsZoomControlEnabled = False
                settings.IsBuiltInErrorPageEnabled = False
                settings.IsPasswordAutosaveEnabled = False
                settings.IsGeneralAutofillEnabled = False
                AddHandler core.ProcessFailed, Sub(sender, e)
                    grant.Revoked = True
                    SharedLibrary.SharedMethods.LogWebView2ProcessFailed("JsSandbox", e.ProcessFailedKind.ToString(), e.ExitCode.ToString())
                End Sub
                AddHandler core.NewWindowRequested, Sub(sender, e) e.Handled = True
                AddHandler core.PermissionRequested, Sub(sender, e) e.State = CoreWebView2PermissionState.Deny
                AddHandler core.DownloadStarting, Sub(sender, e) e.Cancel = True
                AddHandler core.LaunchingExternalUriScheme, Sub(sender, e) e.Cancel = True
                AddHandler core.NavigationStarting, Sub(sender, e)
                    e.Cancel = True
                    If (e.Uri = "about:blank" AndAlso Not e.IsRedirected) OrElse (Not e.IsRedirected AndAlso grant.Permits(e.Uri)) Then e.Cancel = False
                End Sub
                AddHandler core.FrameNavigationStarting, Sub(sender, e)
                    e.Cancel = True
                    If Not e.IsRedirected AndAlso grant.Permits(e.Uri) Then e.Cancel = False
                End Sub
                ' Prebuild a denial response for filter errors.
                Dim denied = env.CreateWebResourceResponse(Nothing, 403, "Forbidden", "Content-Type: text/plain")
                If denied Is Nothing OrElse denied.StatusCode <> 403 Then Throw New System.InvalidOperationException("WebView2 cannot construct a denial response.")
                AddHandler core.WebResourceRequested, Sub(sender, e)
                    Try
                        If Not grant.Permits(e.Request.Uri) Then
                            e.Response = env.CreateWebResourceResponse(Nothing, 403, "Forbidden", "Content-Type: text/plain")
                            If e.Response Is Nothing Then Throw New System.InvalidOperationException()
                        End If
                    Catch ex As System.Exception
                        grant.Revoked = True
                        e.Response = denied
                        core.Stop()
                    End Try
                End Sub
                core.AddWebResourceRequestedFilter("*", CoreWebView2WebResourceContext.All, CoreWebView2WebResourceRequestSourceKinds.All)
                Await core.CallDevToolsProtocolMethodAsync("Network.enable", "{}").ConfigureAwait(True)
                Await core.CallDevToolsProtocolMethodAsync("Network.setBypassServiceWorker", "{""bypass"":true}").ConfigureAwait(True)
                If grant.Origin Is Nothing Then
                    Await core.CallDevToolsProtocolMethodAsync("Network.emulateNetworkConditions",
                        "{""offline"":true,""latency"":0,""downloadThroughput"":0,""uploadThroughput"":0}").ConfigureAwait(True)
                Else
                    ' Pause each browser request, including redirects, before any bytes leave.
                    grant.Receiver = core.GetDevToolsProtocolEventReceiver("Fetch.requestPaused")
                    AddHandler grant.Receiver.DevToolsProtocolEventReceived, Async Sub(sender, e)
                        Try
                            Dim detail = Newtonsoft.Json.Linq.JObject.Parse(e.ParameterObjectAsJson)
                            Dim requestId As System.String = CStr(detail("requestId"))
                            Dim url As System.String = CStr(detail.SelectToken("request.url"))
                            Dim permit = detail("redirectedRequestId") Is Nothing AndAlso grant.Permits(url)
                            Dim action = If(permit, "Fetch.continueRequest", "Fetch.failRequest")
                            Dim parameters As New Newtonsoft.Json.Linq.JObject(New Newtonsoft.Json.Linq.JProperty("requestId", requestId))
                            If Not permit Then parameters("errorReason") = "BlockedByClient"
                            Await core.CallDevToolsProtocolMethodAsync(action, parameters.ToString(Newtonsoft.Json.Formatting.None)).ConfigureAwait(True)
                        Catch ex As System.Exception
                            grant.Revoked = True
                            System.Diagnostics.Trace.TraceWarning("WebView2 denied a request after a policy error.")
                        End Try
                    End Sub
                    Await core.CallDevToolsProtocolMethodAsync("Fetch.enable", "{}").ConfigureAwait(True)
                End If
                grant.Cancel.ThrowIfCancellationRequested()
                If grant.Revoked Then Throw New System.InvalidOperationException("WebView2 failed to initialize its network policy.")
                grant.Ready = True
            End Function).ConfigureAwait(False)
        End Function

        Private Shared Sub DisposeJob(grant As NetworkGrant)
            grant.Revoked = True
            Dim browser = _wv
            Dim host = _hostForm
            Try
                If browser IsNot Nothing AndAlso browser.CoreWebView2 IsNot Nothing Then
                    Dim core = browser.CoreWebView2
                    core.Stop()
                    If core.Profile.IsInPrivateModeEnabled AndAlso core.Profile.ProfileName.StartsWith("script", System.StringComparison.Ordinal) Then core.Profile.Delete()
                End If
            Finally
                Try
                    If browser IsNot Nothing Then browser.Dispose()
                Finally
                    If host IsNot Nothing Then host.Dispose()
                    grant.Receiver = Nothing
                    _wv = Nothing
                    _hostForm = Nothing
                End Try
            End Try
        End Sub
        ' --------------------------------------------------------------- UI marshalling

        Private Shared Function RunOnUiAsync(action As Action) As Task
            Dim tcs As New TaskCompletionSource(Of Boolean)(TaskCreationOptions.RunContinuationsAsynchronously)
            _uiSync.Post(Sub()
                             Try : action() : tcs.SetResult(True)
                             Catch ex As Exception : tcs.SetException(ex)
                             End Try
                         End Sub, Nothing)
            Return tcs.Task
        End Function

        Private Shared Function RunOnUiAsync(Of T)(func As Func(Of Task(Of T))) As Task(Of T)
            Dim tcs As New TaskCompletionSource(Of T)(TaskCreationOptions.RunContinuationsAsynchronously)
            _uiSync.Post(Async Sub()
                             Try : tcs.SetResult(Await func().ConfigureAwait(True))
                             Catch ex As Exception : tcs.SetException(ex)
                             End Try
                         End Sub, Nothing)
            Return tcs.Task
        End Function

        Private Shared Function RunOnUiAsync(func As Func(Of Task)) As Task
            Dim tcs As New TaskCompletionSource(Of Boolean)(TaskCreationOptions.RunContinuationsAsynchronously)
            _uiSync.Post(Async Sub()
                             Try : Await func().ConfigureAwait(True) : tcs.SetResult(True)
                             Catch ex As Exception : tcs.SetException(ex)
                             End Try
                         End Sub, Nothing)
            Return tcs.Task
        End Function

    End Class

End Namespace
