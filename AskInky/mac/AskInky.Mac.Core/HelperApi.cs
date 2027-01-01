// P18 W424 Ask Inky for macOS: the Red Ink Helper contract, ported 1:1 from Ask Inky Windows 2.1.2
// (HelperClient.vb, HelperModern.vb). Compatibility rule (W367): new request fields are sent only when the Helper
// announced them (capabilities desktopClientVersion >= 1); older Helpers keep the /llm/chat path.
using System.Net;
using System.Net.Http.Headers;
using System.Net.Sockets;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace RedInk.AskInky.Mac;

/// <summary>A failure with a user text key (Texts) and the HTTP status, if any.</summary>
public sealed class HelperFailure : Exception
{
    public string Key { get; }
    public int Status { get; }
    public HelperFailure(string key, int status = 0) : base(key) { Key = key; Status = status; }
}

/// <summary>2.2.13 W925 (BUG-14481): result of the server search with the reason when nothing was found.</summary>
public sealed class DiscoveryResult
{
    public string Url { get; set; } = "";
    public string Domain { get; set; } = "";
    public string UnlistedHost { get; set; } = "";
    public bool AnyReached { get; set; }
    public List<string> Checked { get; } = new();

    /// <summary>Text key and values for the message shown when Url is empty.</summary>
    public (string Key, object[] Args) Reason()
    {
        if (Domain.Length == 0) return ("serverNotFound", Array.Empty<object>());
        if (UnlistedHost.Length > 0) return ("serverNotListed", new object[] { UnlistedHost, Domain });
        var hosts = string.Join(", ", Checked);
        return AnyReached ? ("serverNotFoundFor", new object[] { hosts }) : ("serverNotReachable", new object[] { hosts });
    }
}

public sealed class DiscoveryProbe
{
    public JsonElement? Doc { get; set; }
    public bool Reached { get; set; }
}

public sealed class ModelCapability
{
    public string Key { get; set; } = "";
    public string Name { get; set; } = "";
    public List<string> ThinkingLevels { get; } = new();
    public string ThinkingStart { get; set; } = "";
    public bool WebGrounding { get; set; }
}

public sealed class Capabilities
{
    public int DesktopVersion { get; set; }
    public bool WebSearchAvailable { get; set; }
    public string DefaultModelKey { get; set; } = "";
    public List<ModelCapability> Models { get; } = new();
    public ModelCapability? ModelFor(string? key)
    {
        var wanted = string.IsNullOrWhiteSpace(key) ? DefaultModelKey : key.Trim();
        return Models.FirstOrDefault(m => string.Equals(m.Key, wanted, StringComparison.Ordinal));
    }
}

public sealed class AskOptions
{
    public string ThinkingLevel { get; set; } = "";
    public bool Web { get; set; }
    public string ConversationId { get; set; } = "";
    public string ThreadId { get; set; } = "";
    public string? SystemPromptOverride { get; set; }
    public double? TemperatureOverride { get; set; }
    /// <summary>2.2.33 (BUG-19211): set by AskAsync as soon as the Helper has accepted the question.</summary>
    public string RunId { get; set; } = "";
    public string RunThreadId { get; set; } = "";
    /// <summary>How long failures may go on; null = the shared limit.</summary>
    public TimeSpan? FaultLimit { get; set; }
}

public sealed class AskOutcome
{
    public string Text { get; set; } = "";
    public string ThreadId { get; set; } = "";
    public string Status { get; set; } = "";
}

public sealed class PairingStart
{
    public string Handle { get; set; } = "";
    public string Code { get; set; } = "";
    public int PollAfterSeconds { get; set; } = 3;
    public int ExpiresIn { get; set; } = 900;
}

public sealed class SetupPreview
{
    public string Helper { get; set; } = "";
    public string Account { get; set; } = "";
    public string DisplayName { get; set; } = "";
    public string SignIn { get; set; } = "link";
    public string Problem { get; set; } = "";
}

public sealed class SignInOffer
{
    public bool MailPairing { get; set; }
    public bool Microsoft { get; set; }
    /// <summary>2.2.9 (BUG-11901): false when the server did not answer (wrong address or not reachable).</summary>
    public bool Reachable { get; set; }
}

public sealed class HelperApi
{
    public const string ClientVersion = "2.2.35";
    public static readonly string ClientVersionTag = "askinky-mac-" + ClientVersion;

    readonly HttpClient http;
    readonly string session = Guid.NewGuid().ToString("N");
    public TimeSpan PollFirst { get; set; } = TimeSpan.FromMilliseconds(700);
    public TimeSpan PollMax { get; set; } = TimeSpan.FromSeconds(2);
    /// <summary>Replaced in the tests only.</summary>
    public Func<RunWait> NewRunWait { get; set; } = () => new RunWait();

    public HelperApi(HttpMessageHandler? handler = null)
    {
        http = new HttpClient(handler ?? new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false })
        { Timeout = TimeSpan.FromSeconds(120) };
    }

    // ------------------------------------------------------------------ addresses

    public static string NormalizeHelperUrl(string? value)
    {
        var raw = (value ?? "").Trim();
        if (raw.Length == 0) throw new HelperFailure("invalidUrl");
        if (!raw.Contains("://", StringComparison.Ordinal))
        {
            if (!Uri.TryCreate("http://" + raw, UriKind.Absolute, out var candidate)) throw new HelperFailure("invalidUrl");
            raw = (candidate.IsLoopback ? "http://" : "https://") + raw;
        }
        if (!Uri.TryCreate(raw, UriKind.Absolute, out var result)) throw new HelperFailure("invalidUrl");
        if (result.Scheme != Uri.UriSchemeHttps && !(result.Scheme == Uri.UriSchemeHttp && result.IsLoopback)) throw new HelperFailure("httpsRequired");
        if (result.Host.Length == 0 || result.UserInfo.Length != 0 || result.Query.Length != 0 || result.Fragment.Length != 0) throw new HelperFailure("invalidUrl");
        return result.GetLeftPart(UriPartial.Path).TrimEnd('/');
    }

    public static string Origin(string value) => new Uri(NormalizeHelperUrl(value)).GetLeftPart(UriPartial.Authority);

    HttpRequestMessage Request(AskInkyConfig config, HttpMethod method, string path) =>
        RequestTo(config, method, new Uri(new Uri(NormalizeHelperUrl(config.HelperUrl) + "/"), path));

    /// <summary>P18 W628: GET of a JSON document on the signed-in Helper; returns status and body (no throw on 4xx).</summary>
    public async Task<(int Status, string Body)> GetJsonAsync(AskInkyConfig config, string path, CancellationToken ct)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromSeconds(30));
        using var req = Request(config, HttpMethod.Get, path);
        using var res = await http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, timeout.Token).ConfigureAwait(false);
        var body = await ReadBoundedAsync(res.Content, MetadataMaxBytes, timeout.Token).ConfigureAwait(false);
        return ((int)res.StatusCode, body);
    }

    /// <summary>W911 (BUG-13918): POST of a small JSON request on the signed-in Helper (device sign-in); returns status
    /// and body (no throw on 4xx). waitSeconds = how long the Helper may hold the answer (long poll).</summary>
    public async Task<(int Status, string Body)> PostJsonAsync(AskInkyConfig config, string path, string json, int waitSeconds, CancellationToken ct)
    {
        var (status, body, _) = await PostJsonExAsync(config, path, json, waitSeconds, ct).ConfigureAwait(false);
        return (status, body);
    }

    /// <summary>2.2.12: as PostJsonAsync, plus whether the Helper blocks this source address for a while.</summary>
    public async Task<(int Status, string Body, bool SourceBlocked)> PostJsonExAsync(AskInkyConfig config, string path, string json, int waitSeconds, CancellationToken ct)
    {
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromSeconds(waitSeconds + 15));
        using var req = Request(config, HttpMethod.Post, path);
        req.Content = new StringContent(json, System.Text.Encoding.UTF8, "application/json");
        using var res = await http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, timeout.Token).ConfigureAwait(false);
        var body = await ReadBoundedAsync(res.Content, 1024 * 1024, timeout.Token).ConfigureAwait(false);
        return ((int)res.StatusCode, body, IsSourceBlocked(res));
    }

    /// <summary>BUG-10097: discovery, status, options and update metadata are small JSON documents. One bounded
    /// reader for all of them: the announced length is checked first, then at most 64 KiB are read from the
    /// stream (UTF-8 with or without BOM). A larger answer is refused with "answerTooLarge" and never cut.
    /// Chat answers and downloads keep their own limits.</summary>
    public const int MetadataMaxBytes = 65536;

    /// <summary>BUG-10350: metadata calls send with ResponseHeadersRead, so the HttpClient timeout (120 s) no longer
    /// covers the body. The body read keeps the same bound (or the caller's shorter one).</summary>
    public static readonly TimeSpan BodyReadTimeout = TimeSpan.FromSeconds(120);

    public static async Task<string> ReadBoundedAsync(HttpContent content, int maxBytes, CancellationToken ct)
    {
        if (content.Headers.ContentLength is long announced && announced > maxBytes) throw new HelperFailure("answerTooLarge");
        using var bodyTimeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        bodyTimeout.CancelAfter(BodyReadTimeout);
        ct = bodyTimeout.Token;
        await using var stream = await content.ReadAsStreamAsync(ct).ConfigureAwait(false);
        var buffer = new byte[maxBytes + 1];
        var total = 0;
        while (total <= maxBytes)
        {
            var read = await stream.ReadAsync(buffer.AsMemory(total, maxBytes + 1 - total), ct).ConfigureAwait(false);
            if (read == 0) break;
            total += read;
        }
        if (total > maxBytes) throw new HelperFailure("answerTooLarge");
        var start = total >= 3 && buffer[0] == 0xEF && buffer[1] == 0xBB && buffer[2] == 0xBF ? 3 : 0;
        return System.Text.Encoding.UTF8.GetString(buffer, start, total - start);
    }

    /// <summary>P18 W628: a download from the signed-in Helper (same origin only, with the device sign-in).</summary>
    public Task<HttpResponseMessage> GetStreamAsync(AskInkyConfig config, Uri uri, CancellationToken ct)
    {
        if (!string.Equals(uri.GetLeftPart(UriPartial.Authority), Origin(config.HelperUrl), StringComparison.OrdinalIgnoreCase))
            throw new HelperFailure("update.invalidOffer");
        var req = RequestTo(config, HttpMethod.Get, uri);
        return http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, ct);
    }

    HttpRequestMessage RequestTo(AskInkyConfig config, HttpMethod method, Uri target)
    {
        var root = NormalizeHelperUrl(config.HelperUrl);
        var req = new HttpRequestMessage(method, target);
        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
        req.Headers.Add("X-RedInk-Session", session);
        if (!string.IsNullOrWhiteSpace(config.LicenseUser)) req.Headers.Add("X-License-User", config.LicenseUser.Trim());
        var hasSecrets = config.ApiKey.Length > 0 || config.DeviceToken.Length > 0;
        if (hasSecrets && !string.Equals(config.CredentialOrigin, Origin(root), StringComparison.OrdinalIgnoreCase))
        {
            req.Dispose();
            throw new HelperFailure("credentialsDifferentServer");
        }
        if (config.UserId.Length > 0 && config.DeviceToken.Length > 0)
        {
            req.Headers.Add("X-User-Id", config.UserId);
            req.Headers.Add("X-Device-Token", config.DeviceToken);
        }
        if (config.ApiKey.Trim().Length > 0) req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", config.ApiKey.Trim());
        return req;
    }

    /// <summary>2.2.12 (W914 parity with Windows 2.1.16): the Helper briefly blocks this computer's address
    /// (X-RedInk-Refusal SOURCE_TEMPORARILY_BLOCKED): the device sign-in stays valid, only an own neutral text.</summary>
    public static bool IsSourceBlocked(HttpResponseMessage? res)
    {
        if (res == null || !res.Headers.TryGetValues("X-RedInk-Refusal", out var values)) return false;
        foreach (var v in values)
            if (string.Equals((v ?? "").Trim(), "SOURCE_TEMPORARILY_BLOCKED", StringComparison.OrdinalIgnoreCase)) return true;
        return false;
    }

    /// <summary>2.2.12 (W914 parity): 429 with code AUTH_DEVICE_RATE_LIMITED = signing in failed several times from
    /// this computer -> "signInLimited" (sign in again); a blocked source address -> "sourceBlocked"; else as before.</summary>
    public static HelperFailure StatusFailure(HttpResponseMessage res, string? body)
    {
        var status = (int)res.StatusCode;
        if (status is 403 or 429 && IsSourceBlocked(res)) return new HelperFailure("sourceBlocked", status);
        if (status == 429 && (body ?? "").Contains("AUTH_DEVICE_RATE_LIMITED", StringComparison.Ordinal)) return new HelperFailure("signInLimited", 429);
        return StatusFailure(res.StatusCode);
    }

    static async Task<HelperFailure> FailureAsync(HttpResponseMessage res, CancellationToken ct)
    {
        string? body = null;
        if ((int)res.StatusCode == 429)
        {
            try { body = await ReadBoundedAsync(res.Content, 4096, ct).ConfigureAwait(false); }
            catch (Exception e) when (e is HelperFailure or HttpRequestException or IOException or OperationCanceledException) { body = null; }
        }
        return StatusFailure(res, body);
    }

    /// <summary>BUG-19210: a question that was not accepted is still in the window; a text service has no question.</summary>
    static async Task<HelperFailure> AskFailureAsync(HttpResponseMessage res, AskOptions options, CancellationToken ct) =>
        (int)res.StatusCode >= 500 && options.SystemPromptOverride == null
            ? new HelperFailure("serverErrorQuestion", (int)res.StatusCode)
            : await FailureAsync(res, ct).ConfigureAwait(false);

    static HelperFailure StatusFailure(HttpStatusCode status) => (int)status switch
    {
        401 or 403 => new HelperFailure("authRequired", (int)status),
        402 => new HelperFailure("licenseRequired", 402),
        413 => new HelperFailure("historyTooLong", 413),
        429 => new HelperFailure("rateLimited", 429),
        >= 500 => new HelperFailure("serverError", (int)status),
        _ => new HelperFailure("httpError", (int)status),
    };

    internal static string Str(JsonElement e, string name) =>
        e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";

    internal static bool True(JsonElement e, string name) =>
        e.ValueKind == JsonValueKind.Object && e.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.True;

    // ------------------------------------------------------------------ capabilities and models

    /// <summary>null = old or mini Helper (no desktop host kind): use /llm/chat.</summary>
    public async Task<Capabilities?> GetCapabilitiesAsync(AskInkyConfig config, CancellationToken ct)
    {
        try
        {
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(TimeSpan.FromSeconds(20));
            using var req = Request(config, HttpMethod.Get, "runtime/v1/interactive/capabilities?channel=office_web");
            using var res = await http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, timeout.Token).ConfigureAwait(false);
            if ((int)res.StatusCode is 401 or 403 or 402) throw await FailureAsync(res, timeout.Token).ConfigureAwait(false);
            if (!res.IsSuccessStatusCode) return null;
            using var doc = JsonDocument.Parse(await ReadBoundedAsync(res.Content, MetadataMaxBytes, timeout.Token).ConfigureAwait(false));
            return ParseCapabilities(doc.RootElement);
        }
        catch (HelperFailure) { throw; }
        catch (OperationCanceledException) when (!ct.IsCancellationRequested) { return null; }
        catch (HttpRequestException) { throw; }
        catch (JsonException) { return null; }
    }

    public static Capabilities? ParseCapabilities(JsonElement root)
    {
        if (root.ValueKind != JsonValueKind.Object) return null;
        var desktop = 0;
        if (root.TryGetProperty("desktopClientVersion", out var version) && version.ValueKind == JsonValueKind.Number) version.TryGetInt32(out desktop);
        if (desktop < 1) return null;
        var result = new Capabilities { DesktopVersion = desktop, DefaultModelKey = Str(root, "default_model_key"), WebSearchAvailable = True(root, "webSearchAvailable") };
        if (root.TryGetProperty("available_models", out var models) && models.ValueKind == JsonValueKind.Array)
        {
            foreach (var item in models.EnumerateArray())
            {
                var key = Str(item, "key");
                if (key.Length == 0 || key.Length > 256) continue;
                var name = Str(item, "display_name");
                if (name.Length == 0) name = Str(item, "name");
                var model = new ModelCapability { Key = key, Name = name.Length > 0 ? name : key, WebGrounding = True(item, "webGrounding"), ThinkingStart = Str(item, "thinkingStart") };
                if (item.TryGetProperty("thinkingLevels", out var levels) && levels.ValueKind == JsonValueKind.Array)
                    foreach (var level in levels.EnumerateArray())
                        if (level.ValueKind == JsonValueKind.String && (level.GetString() ?? "").Length is > 0 and <= 24) model.ThinkingLevels.Add(level.GetString()!);
                result.Models.Add(model);
            }
        }
        return result;
    }

    /// <summary>Models for older Helpers (no capabilities): GET llm/models.</summary>
    public async Task<List<ModelCapability>> GetModelsAsync(AskInkyConfig config, CancellationToken ct)
    {
        using var req = Request(config, HttpMethod.Get, "llm/models");
        using var res = await http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false);
        if (!res.IsSuccessStatusCode) throw await FailureAsync(res, ct).ConfigureAwait(false);
        using var doc = JsonDocument.Parse(await ReadBoundedAsync(res.Content, MetadataMaxBytes, ct).ConfigureAwait(false));
        if (!doc.RootElement.TryGetProperty("models", out var records) || records.ValueKind != JsonValueKind.Array) throw new HelperFailure("invalidResponse");
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var list = new List<ModelCapability>();
        foreach (var r in records.EnumerateArray())
        {
            var id = Str(r, "id").Trim();
            if (id.Length == 0 || id.Length > 256 || !seen.Add(id)) continue;
            var name = Str(r, "name").Trim();
            list.Add(new ModelCapability { Key = id, Name = name.Length > 0 ? name : id });
        }
        return list;
    }

    // ------------------------------------------------------------------ asking

    public static string NewConversationId() => "askinky-mac-" + Guid.NewGuid().ToString("N");

    static void DesktopHeaders(HttpRequestMessage req, string conversationId)
    {
        req.Headers.Add("X-RedInk-Office-Host", "desktop");
        if (!string.IsNullOrEmpty(conversationId)) req.Headers.Add("X-RedInk-Office-Conversation-Document", conversationId);
    }

    /// <summary>The user content, the same wording as Ask Inky Windows.</summary>
    public static string UserContent(string prompt, string? text, bool edit, bool ownChoicePossible) =>
        edit ? ModelTexts.EditContent(prompt, text ?? "") :
        ModelTexts.UserContent(prompt, text, ownChoicePossible);

    public async Task<AskOutcome> AskAsync(AskInkyConfig config, Capabilities? caps, string prompt, string? text, AskOptions options,
        Action<int, bool>? progress, CancellationToken ct)
    {
        if (caps == null) return new AskOutcome { Text = await AskLegacyAsync(config, prompt, text, options, ct).ConfigureAwait(false), Status = "COMPLETED" };
        var body = new Dictionary<string, object?>
        {
            ["channel"] = "office_web",
            ["interaction_mode"] = "STANDARD",
            ["message"] = UserContent(prompt, text, options.SystemPromptOverride != null, ownChoicePossible: true),
            ["current_user_text"] = prompt,
            ["interface_language"] = Texts.Lang(config.UiLanguage),
            ["client_request_id"] = Guid.NewGuid().ToString(),
            ["host_context"] = new Dictionary<string, object?>
            {
                ["host_kind"] = "desktop",
                ["client_version"] = ClientVersionTag,
                ["conversation_document_id"] = options.ConversationId,
            },
        };
        if (!string.IsNullOrWhiteSpace(config.Model)) body["model_selection"] = config.Model.Trim();
        if (!string.IsNullOrEmpty(options.ThreadId)) body["thread_id"] = options.ThreadId;
        var model = caps.ModelFor(config.Model);
        if (!string.IsNullOrEmpty(options.ThinkingLevel) && options.ThinkingLevel != "default" && model != null && model.ThinkingLevels.Contains(options.ThinkingLevel))
            body["thinking_level"] = options.ThinkingLevel;
        if (options.Web && caps.WebSearchAvailable) body["web_grounding"] = true;
        string runId;
        var outcome = new AskOutcome();
        // 2.2.34 (BUG-19412): stopped before the Helper has told the number of the run: the run is cancelled as soon as it is known.
        using (var res = await RunStart.SendAsync(http, () =>
        {
            var req = Request(config, HttpMethod.Post, "runtime/v1/interactive/runs");
            DesktopHeaders(req, options.ConversationId);
            req.Content = new StringContent(JsonSerializer.Serialize(body), Encoding.UTF8, "application/json");
            return req;
        }, started => CancelQuietly(config, started, options.ConversationId), ct).ConfigureAwait(false))
        {
            var answer = await res.Content.ReadAsStringAsync().ConfigureAwait(false);
            if (!res.IsSuccessStatusCode) throw await AskFailureAsync(res, options, ct).ConfigureAwait(false);
            using var doc = JsonDocument.Parse(answer);
            runId = Str(doc.RootElement, "run_id");
            outcome.ThreadId = Str(doc.RootElement, "thread_id");
        }
        if (!IsRunId(runId)) throw new HelperFailure("invalidResponse");
        options.RunId = runId;
        options.RunThreadId = outcome.ThreadId;
        var finished = await WaitForRunAsync(config, runId, options, progress, ct).ConfigureAwait(false)
            ?? throw new HelperFailure(options.SystemPromptOverride == null ? "runGone" : "httpError", 404);
        finished.ThreadId = outcome.ThreadId;
        return finished;
    }

    public static bool IsRunId(string value) => Regex.IsMatch(value, "^[0-9a-fA-F-]{36}$");

    /// <summary>Waits for a run the Helper has accepted, also for one of an earlier try (BUG-19211). null = the Helper does not
    /// know it (any more). progress: seconds, and whether the connection is interrupted at the moment.</summary>
    public async Task<AskOutcome?> WaitForRunAsync(AskInkyConfig config, string runId, AskOptions options, Action<int, bool>? progress, CancellationToken ct)
    {
        var wait = NewRunWait();
        wait.PollFirst = PollFirst;
        wait.PollMax = PollMax;
        if (options.FaultLimit is { } limit) wait.FaultLimit = limit;
        var question = options.SystemPromptOverride == null;
        RunReply reply;
        try
        {
            reply = await wait.WaitAsync(http, () =>
            {
                var req = Request(config, HttpMethod.Get, "runtime/v1/interactive/runs/" + runId);
                DesktopHeaders(req, options.ConversationId);
                return req;
            }, async res => await FailureAsync(res, ct).ConfigureAwait(false), progress, ct).ConfigureAwait(false);
        }
        catch (OperationCanceledException)          // only when the person stopped the waiting
        {
            CancelQuietly(config, runId, options.ConversationId);
            throw;
        }
        switch (reply.Outcome)
        {
            case RunEnd.Gone: return null;
            case RunEnd.Interrupted: throw new HelperFailure(question ? "interruptedKept" : "networkError");
            case RunEnd.Unfinished: throw new HelperFailure(question ? "stillRunning" : "timeout");
        }
        using var doc = JsonDocument.Parse(reply.Body);
        return new AskOutcome { Status = reply.Status, Text = TerminalText(doc.RootElement, reply.Status, config.UiLanguage) };
    }

    void CancelQuietly(AskInkyConfig config, string runId, string conversationId)
    {
        try
        {
            using var req = Request(config, HttpMethod.Post, "runtime/v1/interactive/runs/" + runId + "/cancel");
            DesktopHeaders(req, conversationId);
            req.Content = new StringContent("{}", Encoding.UTF8, "application/json");
            http.SendAsync(req).Wait(5000);
        }
        catch (Exception) { }
    }

    /// <summary>The Helper's terminal projection: 'result' is the answer; failures carry a user 'presentation'.</summary>
    public static string TerminalText(JsonElement root, string status, string? language)
    {
        var answer = Str(root, "result");
        var presentation = "";
        if (root.TryGetProperty("presentation", out var value))
        {
            if (value.ValueKind == JsonValueKind.String) presentation = value.GetString() ?? "";
            else if (value.ValueKind == JsonValueKind.Object)
                foreach (var name in new[] { "text", "markdown", "content", "message" })
                {
                    var c = Str(value, name);
                    if (c.Length > 0) { presentation = c; break; }
                }
        }
        if (status == "COMPLETED" && answer.Trim().Length > 0) return answer;
        if (answer.Trim().Length > 0 && presentation.Trim().Length > 0 && !presentation.Contains(answer.Trim())) return presentation + "\n\n" + answer;
        if (presentation.Trim().Length > 0) return presentation;
        if (answer.Trim().Length > 0) return answer;
        return status == "CANCELLED" ? Texts.Get("cancelled", language ?? "de") : Texts.Get("noAnswer", language ?? "de", status);
    }

    async Task<string> AskLegacyAsync(AskInkyConfig config, string prompt, string? text, AskOptions options, CancellationToken ct)
    {
        var body = JsonSerializer.Serialize(new
        {
            prompt_system = options.SystemPromptOverride ?? ModelTexts.EffectiveInstruction(config.SystemPrompt),
            prompt_user = UserContent(prompt, text, options.SystemPromptOverride != null, ownChoicePossible: ModelTexts.EffectiveInstruction(config.SystemPrompt) != ModelTexts.DefaultInstruction),
            temperature = options.TemperatureOverride ?? config.Temperature,
            model = string.IsNullOrWhiteSpace(config.Model) ? null : config.Model.Trim(),
        });
        using var req = Request(config, HttpMethod.Post, "llm/chat");
        req.Content = new StringContent(body, Encoding.UTF8, "application/json");
        using var res = await http.SendAsync(req, ct).ConfigureAwait(false);
        if (!res.IsSuccessStatusCode) throw await AskFailureAsync(res, options, ct).ConfigureAwait(false);
        using var doc = JsonDocument.Parse(await res.Content.ReadAsStringAsync(ct).ConfigureAwait(false));
        if (!True(doc.RootElement, "success") || !doc.RootElement.TryGetProperty("content", out var content) || content.ValueKind != JsonValueKind.String)
            throw new HelperFailure("invalidResponse");
        return content.GetString() ?? "";
    }

    // ------------------------------------------------------------------ files and OCR

    public async Task<string> FileTextAsync(AskInkyConfig config, string fileName, byte[] bytes, string contentType, CancellationToken ct)
    {
        if (bytes.Length == 0 || bytes.Length > 25_000_000) throw new HelperFailure("fileTooLarge");
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromMinutes(5));
        using var req = Request(config, HttpMethod.Post, "files/upload");
        using var form = new MultipartFormDataContent();
        var content = new ByteArrayContent(bytes);
        content.Headers.ContentType = new MediaTypeHeaderValue(contentType);
        form.Add(content, "file", Path.GetFileName(fileName));
        form.Add(new StringContent("true"), "allow_ocr");
        req.Content = form;
        using var res = await http.SendAsync(req, timeout.Token).ConfigureAwait(false);
        if (!res.IsSuccessStatusCode) throw await FailureAsync(res, timeout.Token).ConfigureAwait(false);
        using var doc = JsonDocument.Parse(await res.Content.ReadAsStringAsync(timeout.Token).ConfigureAwait(false));
        if (doc.RootElement.TryGetProperty("success", out var ok) && ok.ValueKind == JsonValueKind.False) throw new HelperFailure("fileUnreadable");
        var text = Str(doc.RootElement, "content");
        if (string.IsNullOrWhiteSpace(text) || text.StartsWith("[LLM vision", StringComparison.OrdinalIgnoreCase) || text.StartsWith("[Image files require", StringComparison.OrdinalIgnoreCase))
            throw new HelperFailure("fileUnreadable");
        return text;
    }

    // ------------------------------------------------------------------ finding the Helper and signing in

    /// <summary>Same zero-configuration discovery as Ask Inky Windows / Office add-in: a candidate counts only when its own
    /// discovery document says product redink-helper AND lists the e-mail domain.</summary>
    public async Task<string> DiscoverHelperAsync(string email, CancellationToken ct)
        => (await DiscoverHelperDetailedAsync(email, ct).ConfigureAwait(false)).Url;

    /// <summary>2.2.13 W925 (DARO UID 2258, BUG-14481, parity with Windows 2.1.18): the same search, plus why nothing
    /// was found: a Red Ink server that answers but does not list the e-mail domain is named (never taken over
    /// automatically), and "nothing answered" is told apart from "no Red Ink server there".</summary>
    public async Task<DiscoveryResult> DiscoverHelperDetailedAsync(string email, CancellationToken ct)
    {
        var result = new DiscoveryResult();
        var at = (email ?? "").LastIndexOf('@');
        if (at < 1) return result;
        var domain = email![(at + 1)..].Trim().ToLowerInvariant();
        if (!Regex.IsMatch(domain, @"^[a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?(\.[a-z0-9]([a-z0-9-]{0,61}[a-z0-9])?)+$")) return result;
        result.Domain = domain;
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromSeconds(25));
        var candidates = new List<string>();
        result.Checked.Add(domain);
        var pointer = await LookUpDetailedAsync("https://" + domain + "/.well-known/redink-helper", timeout.Token, ct).ConfigureAwait(false);
        result.AnyReached |= pointer.Reached;
        if (pointer.Doc.HasValue)
        {
            var h = Str(pointer.Doc.Value, "helper");
            if (h.Length == 0) h = Str(pointer.Doc.Value, "origin");
            if (h.Length > 0) candidates.Add(h);
        }
        candidates.Add("https://redink." + domain);
        candidates.Add("https://inky." + domain);
        foreach (var candidate in candidates.Distinct(StringComparer.OrdinalIgnoreCase))
        {
            string root;
            try { root = NormalizeHelperUrl(candidate); } catch (HelperFailure) { continue; }
            if (!root.StartsWith("https://", StringComparison.OrdinalIgnoreCase)) continue;
            var host = new Uri(root).Host;
            if (!result.Checked.Contains(host, StringComparer.OrdinalIgnoreCase)) result.Checked.Add(host);
            var probe = await LookUpDetailedAsync(root + "/.well-known/redink-helper", timeout.Token, ct).ConfigureAwait(false);
            result.AnyReached |= probe.Reached;
            var doc = probe.Doc;
            if (!doc.HasValue || Str(doc.Value, "product") != "redink-helper") continue;
            if (doc.Value.TryGetProperty("domains", out var domains) && domains.ValueKind == JsonValueKind.Array &&
                domains.EnumerateArray().Any(d => d.ValueKind == JsonValueKind.String && string.Equals(d.GetString(), domain, StringComparison.OrdinalIgnoreCase)))
            {
                var origin = Str(doc.Value, "origin");
                result.Url = origin.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ? NormalizeHelperUrl(origin) : root;
                return result;
            }
            if (result.UnlistedHost.Length == 0) result.UnlistedHost = host;
        }
        return result;
    }

    internal async Task<DiscoveryProbe> LookUpDetailedAsync(string url, CancellationToken overall, CancellationToken caller)
    {
        caller.ThrowIfCancellationRequested();
        var probe = new DiscoveryProbe();
        if (overall.IsCancellationRequested) return probe;
        using var one = CancellationTokenSource.CreateLinkedTokenSource(overall);
        one.CancelAfter(TimeSpan.FromSeconds(LookUpSeconds));
        try
        {
            using var res = await http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, one.Token).ConfigureAwait(false);
            probe.Reached = true;
            if (!res.IsSuccessStatusCode) return probe;
            var text = await ReadBoundedAsync(res.Content, MetadataMaxBytes, one.Token).ConfigureAwait(false);
            using var doc = JsonDocument.Parse(text);
            if (doc.RootElement.ValueKind == JsonValueKind.Object) probe.Doc = doc.RootElement.Clone();
        }
        catch (OperationCanceledException) when (!caller.IsCancellationRequested) { }
        catch (Exception e) when (e is not OperationCanceledException) { }
        return probe;
    }

    /// <summary>2.2.10 (BUG-13348, P41-O006): the search has its own time limits (8 s per address, 25 s in total). When one
    /// of them ends, the address counts as not found, so the person can type it; only a real cancel stops the sign-in.</summary>
    internal static double LookUpSeconds = 8;

    internal async Task<JsonElement?> LookUpAsync(string url, CancellationToken overall, CancellationToken caller)
    {
        caller.ThrowIfCancellationRequested();
        if (overall.IsCancellationRequested) return null;
        using var one = CancellationTokenSource.CreateLinkedTokenSource(overall);
        one.CancelAfter(TimeSpan.FromSeconds(LookUpSeconds));
        try { return await GetJsonAsync(url, one.Token).ConfigureAwait(false); }
        catch (OperationCanceledException) when (!caller.IsCancellationRequested) { return null; }
    }

    async Task<JsonElement?> GetJsonAsync(string url, CancellationToken ct)
    {
        try
        {
            using var res = await http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false);
            if (!res.IsSuccessStatusCode) return null;
            var text = await ReadBoundedAsync(res.Content, MetadataMaxBytes, ct).ConfigureAwait(false);
            using var doc = JsonDocument.Parse(text);
            return doc.RootElement.ValueKind == JsonValueKind.Object ? doc.RootElement.Clone() : null;
        }
        catch (Exception e) when (e is not OperationCanceledException || !ct.IsCancellationRequested) { return null; }
    }

    public async Task<SignInOffer> GetSignInOfferAsync(string helperUrl, CancellationToken ct)
    {
        var offer = new SignInOffer();
        var root = NormalizeHelperUrl(helperUrl);
        var doc = await GetJsonAsync(root + "/.well-known/redink-helper", ct).ConfigureAwait(false);
        if (doc.HasValue && doc.Value.TryGetProperty("signIn", out var signIn) && signIn.TryGetProperty("mailPairing", out var pairing))
            offer.MailPairing = True(pairing, "enabled");
        var status = await GetJsonAsync(root + "/auth/entra/status", ct).ConfigureAwait(false);
        if (status.HasValue)
            offer.Microsoft = True(status.Value, "enabled") && status.Value.TryGetProperty("desktopSso", out var d) && d.ValueKind == JsonValueKind.Number;
        offer.Reachable = doc.HasValue || status.HasValue;
        return offer;
    }

    /// <summary>2.2.9 (BUG-11903): a licence refusal of a sign-in says WHY. The Helper sends licenseReason
    /// (Microsoft) or reason (confirmation mail).</summary>
    public static HelperFailure LicenseFailure(string? body)
    {
        var reason = "";
        try
        {
            using var doc = JsonDocument.Parse(body ?? "");
            if (doc.RootElement.ValueKind == JsonValueKind.Object)
            {
                if (doc.RootElement.TryGetProperty("licenseReason", out var a) && a.ValueKind == JsonValueKind.String) reason = a.GetString() ?? "";
                if (reason.Length == 0 && doc.RootElement.TryGetProperty("reason", out var b) && b.ValueKind == JsonValueKind.String) reason = b.GetString() ?? "";
            }
        }
        catch (JsonException) { reason = ""; }
        var key = reason.Trim().ToUpperInvariant() switch
        {
            "SEATS_FULL" => "license.seatsFull",
            "NOT_CONFIGURED" => "license.notConfigured",
            "IDENTITY" => "license.identity",
            "SERVER_UNREACHABLE" => "license.serverUnreachable",
            "ACTIVATION_UNCERTAIN" => "license.uncertain",
            "CHANGED" => "license.changed",
            _ => "license.refused",
        };
        return new HelperFailure(key, 402);
    }

    async Task<(int Status, string Body)> PostJsonAsync(string url, object payload, CancellationToken ct)
    {
        using var req = new HttpRequestMessage(HttpMethod.Post, url);
        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
        req.Content = new StringContent(JsonSerializer.Serialize(payload), Encoding.UTF8, "application/json");
        using var res = await http.SendAsync(req, ct).ConfigureAwait(false);
        return ((int)res.StatusCode, await res.Content.ReadAsStringAsync(ct).ConfigureAwait(false));
    }

    public async Task<PairingStart> StartPairingAsync(string helperUrl, string email, string language, CancellationToken ct)
    {
        var root = NormalizeHelperUrl(helperUrl);
        var (status, body) = await PostJsonAsync(root + "/auth/office-pairing/start", new { email, hostApp = "askinky", language = Texts.Lang(language) }, ct).ConfigureAwait(false);
        if (status == 429) throw new HelperFailure("rateLimited", 429);
        if (status == 404) throw new HelperFailure("pairingUnavailable", 404);
        if (status != 202) throw new HelperFailure("pairingFailed", status);
        using var doc = JsonDocument.Parse(body);
        var r = doc.RootElement;
        var result = new PairingStart { Handle = Str(r, "handle"), Code = Str(r, "code") };
        if (r.TryGetProperty("pollAfterSeconds", out var p) && p.ValueKind == JsonValueKind.Number) result.PollAfterSeconds = Math.Clamp(p.GetInt32(), 2, 30);
        if (r.TryGetProperty("expiresIn", out var e) && e.ValueKind == JsonValueKind.Number) result.ExpiresIn = Math.Clamp(e.GetInt32(), 60, 3600);
        if (result.Handle.Length == 0 || result.Code.Length == 0) throw new HelperFailure("invalidResponse");
        return result;
    }

    public async Task<AskInkyConfig> CompletePairingAsync(string helperUrl, PairingStart pairing, AskInkyConfig current, CancellationToken ct, TimeSpan? pollOverride = null)
    {
        var root = NormalizeHelperUrl(helperUrl);
        var deadline = DateTime.UtcNow.AddSeconds(pairing.ExpiresIn + 30);
        while (DateTime.UtcNow < deadline)
        {
            await Task.Delay(pollOverride ?? TimeSpan.FromSeconds(pairing.PollAfterSeconds), ct).ConfigureAwait(false);
            var (status, body) = await PostJsonAsync(root + "/auth/office-pairing/poll", new { handle = pairing.Handle }, ct).ConfigureAwait(false);
            if (status is 202 or 429) continue;
            if (status == 402) throw LicenseFailure(body);
            if (status == 410) throw new HelperFailure(body.Contains("DECLINED") ? "pairingDeclined" : "pairingExpired", 410);
            if (status != 200) throw new HelperFailure("pairingFailed", status);
            return ApplyIssuedDevice(body, root, current);
        }
        throw new HelperFailure("pairingExpired");
    }

    public static AskInkyConfig ApplyIssuedDevice(string json, string root, AskInkyConfig current)
    {
        using var doc = JsonDocument.Parse(json);
        var p = doc.RootElement;
        var user = Str(p, "userId").Trim();
        var token = Str(p, "deviceToken").Trim();
        if (Str(p, "status") != "ok" || !True(p, "registered") || user.Length == 0 || token.Length == 0) throw new HelperFailure("registrationFailed");
        var result = current.Clone();
        var origin = new Uri(root).GetLeftPart(UriPartial.Authority);
        if (!string.Equals(current.CredentialOrigin, origin, StringComparison.OrdinalIgnoreCase)) result.ApiKey = "";
        result.HelperUrl = root;
        result.CredentialOrigin = origin;
        result.UserId = user;
        result.DeviceToken = token;
        var apiKey = Str(p, "apiKey").Trim();
        if (apiKey.Length > 0) result.ApiKey = apiKey;
        if (result.LicenseUser.Length == 0) result.LicenseUser = user;
        return result;
    }

    static Uri ValidateLink(string link)
    {
        if (string.IsNullOrWhiteSpace(link) || link.Length > 32768 || !Uri.TryCreate(link.Trim(), UriKind.Absolute, out var uri) ||
            uri.UserInfo.Length != 0 || uri.Fragment.Length != 0 ||
            (uri.Scheme != Uri.UriSchemeHttps && !(uri.Scheme == Uri.UriSchemeHttp && uri.IsLoopback)))
            throw new HelperFailure("invalidInvite");
        return uri;
    }

    static List<KeyValuePair<string, string>> LinkParameters(Uri uri)
    {
        var pairs = new List<KeyValuePair<string, string>>();
        foreach (var item in uri.Query.TrimStart('?').Split('&', StringSplitOptions.RemoveEmptyEntries))
        {
            var parts = item.Split('=', 2);
            pairs.Add(new(WebUtility.UrlDecode(parts[0]), WebUtility.UrlDecode(parts.Length == 2 ? parts[1] : "")));
        }
        return pairs;
    }

    public static bool IsDeviceInvite(string link) =>
        LinkParameters(ValidateLink(link)).Any(p => string.Equals(p.Key, "auth", StringComparison.OrdinalIgnoreCase) && p.Value.Trim().Length > 0);

    /// <summary>A configuration link (api_key, uid, lang) is applied locally without any request.</summary>
    public static AskInkyConfig ApplyConnectionLink(string link, AskInkyConfig current)
    {
        var uri = ValidateLink(link);
        var result = current.Clone();
        var origin = uri.GetLeftPart(UriPartial.Authority);
        if (!string.Equals(current.CredentialOrigin, origin, StringComparison.OrdinalIgnoreCase))
        {
            result.UserId = ""; result.DeviceToken = ""; result.ApiKey = "";
        }
        result.HelperUrl = origin;
        result.CredentialOrigin = origin;
        foreach (var (key, value) in LinkParameters(uri))
        {
            switch (key.ToLowerInvariant())
            {
                case "api_key": if (value.Trim().Length > 0) result.ApiKey = value.Trim(); break;
                case "uid": if (value.Trim().Length > 0) result.LicenseUser = value.Trim(); break;
                case "lang": var l = value.Trim().ToLowerInvariant(); if (l is "de" or "en" or "fr" or "it") result.UiLanguage = l; break;
            }
        }
        return result;
    }

    /// <summary>An auth invite link: exactly one GET of the single-use URL, no redirects, no retries.</summary>
    public async Task<AskInkyConfig> RegisterWithLinkAsync(string link, AskInkyConfig current, CancellationToken ct)
    {
        var raw = link.Trim();
        ValidateLink(raw);
        if (!IsDeviceInvite(raw)) return ApplyConnectionLink(raw, current);
        using var req = new HttpRequestMessage(HttpMethod.Get, raw);
        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
        using var res = await http.SendAsync(req, ct).ConfigureAwait(false);
        if (!res.IsSuccessStatusCode) throw new HelperFailure("registrationFailed", (int)res.StatusCode);
        if (res.Content.Headers.ContentType?.MediaType is not { } mt || !string.Equals(mt, "application/json", StringComparison.OrdinalIgnoreCase))
            throw new HelperFailure("registrationFailed");
        using var doc = JsonDocument.Parse(await res.Content.ReadAsStringAsync(ct).ConfigureAwait(false));
        var p = doc.RootElement;
        var user = Str(p, "userId").Trim();
        var token = Str(p, "deviceToken").Trim();
        if (!string.Equals(Str(p, "status").Trim(), "ok", StringComparison.OrdinalIgnoreCase) || !True(p, "registered") || user.Length == 0 || token.Length == 0)
            throw new HelperFailure("registrationFailed");
        var result = ApplyConnectionLink(raw, current);
        result.UserId = user;
        result.DeviceToken = token;
        if (result.LicenseUser.Length == 0) result.LicenseUser = user;
        return result;
    }

    // ------------------------------------------------------------------ personal set-up link (P18 W626c, same routes as Windows W625)

    /// <summary>redink-askinky://setup?helper=https://server&amp;setup_token=T -> (helper root, token), or null.
    /// https only; token 1..200 characters; nothing else is accepted.</summary>
    public static (string Helper, string Token)? ParseSetupLink(string? link)
    {
        var raw = (link ?? "").Trim();
        if (raw.Length == 0 || raw.Length > 2048 || !Uri.TryCreate(raw, UriKind.Absolute, out var uri) ||
            !string.Equals(uri.Scheme, "redink-askinky", StringComparison.OrdinalIgnoreCase) ||
            !string.Equals(uri.Host, "setup", StringComparison.OrdinalIgnoreCase)) return null;
        string helper = "", token = "";
        foreach (var item in uri.Query.TrimStart('?').Split('&', StringSplitOptions.RemoveEmptyEntries))
        {
            var kv = item.Split('=', 2);
            if (kv.Length != 2) continue;
            try
            {
                if (kv[0] == "helper") helper = NormalizeHelperUrl(Uri.UnescapeDataString(kv[1]));
                if (kv[0] == "setup_token") token = Uri.UnescapeDataString(kv[1]).Trim();
            }
            catch (Exception e) when (e is HelperFailure or UriFormatException) { return null; }
        }
        if (!helper.StartsWith("https://", StringComparison.OrdinalIgnoreCase) || token.Length == 0 || token.Length > 200) return null;
        return (helper, token);
    }

    /// <summary>Read-only preview: server and account the token belongs to. Problem "" = usable; else
    /// used | expired | revoked | forbidden | invalid | unreachable | mismatch (server named another address).</summary>
    public async Task<SetupPreview> GetSetupPreviewAsync(string helperUrl, string token, CancellationToken ct)
    {
        var root = NormalizeHelperUrl(helperUrl);
        var result = new SetupPreview { Helper = root };
        try
        {
            using var req = new HttpRequestMessage(HttpMethod.Get, root + "/askinky/setup/preview?setup_token=" + Uri.EscapeDataString(token));
            req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
            using var res = await http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, ct).ConfigureAwait(false);
            var status = (int)res.StatusCode;
            var body = await ReadBoundedAsync(res.Content, MetadataMaxBytes, ct).ConfigureAwait(false);
            if (status == 200)
            {
                using var doc = JsonDocument.Parse(body);
                var p = doc.RootElement;
                result.Account = Str(p, "account").Trim();
                result.DisplayName = Str(p, "displayName").Trim();
                result.SignIn = Str(p, "signIn") == "microsoft" ? "microsoft" : "link";
                var named = Str(p, "helper").Trim();
                if (result.Account.Length == 0) result.Problem = "invalid";
                else if (named.Length > 0 && !string.Equals(Origin(named), Origin(root), StringComparison.OrdinalIgnoreCase)) result.Problem = "mismatch";
                return result;
            }
            result.Problem = status switch
            {
                409 => "used",
                410 => body.Contains("REVOKED", StringComparison.Ordinal) ? "revoked" : "expired",
                403 => "forbidden",
                429 or >= 500 => "unreachable",
                _ => "invalid",
            };
        }
        catch (Exception e) when (e is not OperationCanceledException || !ct.IsCancellationRequested)
        {
            result.Problem = e is JsonException or HelperFailure ? "invalid" : "unreachable";
        }
        return result;
    }

    /// <summary>One POST; the token is single use on the server.</summary>
    public async Task<AskInkyConfig> RedeemSetupAsync(string helperUrl, string token, string deviceName, AskInkyConfig current, CancellationToken ct)
    {
        var root = NormalizeHelperUrl(helperUrl);
        var (status, body) = await PostJsonAsync(root + "/auth/askinky/setup-redeem", new { setupToken = token, deviceName }, ct).ConfigureAwait(false);
        if (status == 402) throw LicenseFailure(body);
        if (status == 409) throw new HelperFailure(body.Contains("MICROSOFT", StringComparison.Ordinal) ? "setup.microsoft" : "setup.used", 409);
        if (status == 410) throw new HelperFailure(body.Contains("REVOKED", StringComparison.Ordinal) ? "setup.revoked" : "setup.expired", 410);
        if (status == 403) throw new HelperFailure("setup.forbidden", 403);
        if (status != 200) throw new HelperFailure("setup.failed", status);
        return ApplyIssuedDevice(body, root, current);
    }

    /// <summary>Microsoft sign-in (RFC 8252): system browser, one-time code on a loopback port, PKCE exchange.</summary>
    public async Task<AskInkyConfig> SignInWithMicrosoftAsync(string helperUrl, AskInkyConfig current, Action<string> openBrowser, CancellationToken ct)
    {
        var root = NormalizeHelperUrl(helperUrl);
        var verifier = B64(RandomNumberGenerator.GetBytes(48));
        var challenge = B64(SHA256.HashData(Encoding.ASCII.GetBytes(verifier)));
        var state = B64(RandomNumberGenerator.GetBytes(24));
        var lang = Texts.Lang(current.UiLanguage);
        var listener = new TcpListener(IPAddress.Loopback, 0);
        listener.Start();
        try
        {
            var port = ((IPEndPoint)listener.LocalEndpoint).Port;
            var redirect = "http://127.0.0.1:" + port + "/askinky/callback";
            openBrowser(root + "/auth/entra/start?purpose=desktop&lang=" + Uri.EscapeDataString(lang) +
                "&desktop_redirect=" + Uri.EscapeDataString(redirect) + "&desktop_challenge=" + challenge + "&desktop_state=" + state);
            using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
            timeout.CancelAfter(TimeSpan.FromMinutes(5));
            while (true)
            {
                using var client = await listener.AcceptTcpClientAsync(timeout.Token).ConfigureAwait(false);
                var stream = client.GetStream();
                var buffer = new byte[16384];
                var read = await stream.ReadAsync(buffer, timeout.Token).ConfigureAwait(false);
                var line = Encoding.ASCII.GetString(buffer, 0, read).Split("\r\n")[0];
                var parts = line.Split(' ');
                if (parts.Length < 2 || parts[0] != "GET" || !parts[1].StartsWith("/askinky/callback?", StringComparison.Ordinal))
                {
                    await WriteHtmlAsync(stream, 404, "<!doctype html><title>404</title>").ConfigureAwait(false);
                    continue;
                }
                var query = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (var pair in parts[1][(parts[1].IndexOf('?') + 1)..].Split('&'))
                {
                    var kv = pair.Split('=', 2);
                    if (kv.Length == 2) query[Uri.UnescapeDataString(kv[0])] = Uri.UnescapeDataString(kv[1].Replace("+", " "));
                }
                if (!query.TryGetValue("state", out var received) ||
                    !CryptographicOperations.FixedTimeEquals(Encoding.ASCII.GetBytes(received), Encoding.ASCII.GetBytes(state)) || !query.ContainsKey("code"))
                {
                    await WriteHtmlAsync(stream, 400, RedInkPage.SignInResult(lang, false)).ConfigureAwait(false);
                    throw new HelperFailure("microsoftFailed");
                }
                await WriteHtmlAsync(stream, 200, RedInkPage.SignInResult(lang, true)).ConfigureAwait(false);
                var (status, body) = await PostJsonAsync(root + "/auth/entra/desktop-exchange", new { code = query["code"], code_verifier = verifier }, ct).ConfigureAwait(false);
                if (status == 402) throw LicenseFailure(body);
                if (status == 403) throw new HelperFailure("microsoftNotLinked", 403);
                if (status != 200) throw new HelperFailure("microsoftFailed", status);
                return ApplyIssuedDevice(body, root, current);
            }
        }
        finally { listener.Stop(); }
    }

    static string B64(byte[] bytes) => Convert.ToBase64String(bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_');

    static async Task WriteHtmlAsync(NetworkStream stream, int status, string html)
    {
        var body = Encoding.UTF8.GetBytes(html);
        var head = "HTTP/1.1 " + status + (status == 200 ? " OK" : " Error") + "\r\n" +
                   "Content-Type: text/html; charset=utf-8\r\nCache-Control: no-store\r\nReferrer-Policy: no-referrer\r\n" +
                   "Content-Security-Policy: default-src 'none'; img-src data:; style-src 'unsafe-inline'; base-uri 'none'; form-action 'none'; frame-ancestors 'none'\r\n" +
                   "X-Content-Type-Options: nosniff\r\nContent-Length: " + body.Length + "\r\nConnection: close\r\n\r\n";
        await stream.WriteAsync(Encoding.ASCII.GetBytes(head)).ConfigureAwait(false);
        await stream.WriteAsync(body).ConfigureAwait(false);
        await stream.FlushAsync().ConfigureAwait(false);
    }

    /// <summary>Signs out on the Helper (revokes this device) when possible. Local data is deleted by the caller.</summary>
    public async Task LogoutAsync(AskInkyConfig config, CancellationToken ct)
    {
        try
        {
            using var req = Request(config, HttpMethod.Post, "auth/logout");
            req.Headers.Add("X-RedInk-Logout", "1");
            req.Content = new StringContent("{}", Encoding.UTF8, "application/json");
            using var res = await http.SendAsync(req, ct).ConfigureAwait(false);
        }
        catch (Exception) { /* offline: the local sign-in is removed anyway */ }
    }
}
