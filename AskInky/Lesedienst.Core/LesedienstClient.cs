// P18 W415 Lesedienst: outbound connection from the device to the helper.
// The device never opens a port. It sends POST /lesedienst/v1/exchange (long poll, max ~25 s on the
// helper side). The body carries the device state (released folders as id + label + writable, never
// the local path) and the results of finished operations; the answer carries new operations.
using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json.Nodes;

namespace RedInk.Lesedienst;

public sealed class LesedienstConnection
{
    public required string HelperUrl { get; init; }       // e.g. https://inky.vischer.com
    public required string UserId { get; init; }
    public required Func<string> DeviceToken { get; init; } // revealed on demand only
    public string? ApiKey { get; init; }
}

public sealed class LesedienstClient : IDisposable
{
    public const int ProtocolVersion = 1;
    public const string ClientVersion = "1.3.0"; // P18 W600: commit/discard (safe write of large files)
    const int MaxResultBatchBytes = 24 * 1024 * 1024;

    // P18 W418: sharing. The host returns {allowOthers, approved[], refused[]} for the next exchange (decisions are
    // drained by the host when read). The helper answers with the current share list of this device.
    public Func<JsonObject?>? SharingState { get; set; }
    public JsonArray Shares { get; private set; } = new JsonArray();
    public event Action? SharesChanged;
    public Func<JsonObject, JsonObject?>? SharedGuard { get; set; }

    /// <summary>P18 W576 (BUG-7681): result of the share check for an operation of another person.
    /// null = allowed. A check that throws refuses the operation (fail closed), it never allows it.</summary>
    public static JsonObject? CheckShared(JsonObject request, Func<JsonObject, JsonObject?>? guard)
    {
        try { return guard?.Invoke(request); }
        catch
        {
            return new JsonObject
            {
                ["ok"] = false, ["code"] = "SHARE_CHECK_FAILED",
                ["message"] = "The share could not be checked on this computer. Please try again; if it keeps failing, restart Ask Inky.",
            };
        }
    }

    readonly LesedienstConnection conn;
    readonly FileService files;
    readonly Func<IReadOnlyList<GrantedRoot>> roots;
    readonly Action<string, JsonObject, JsonObject>? audit;
    readonly HttpClient http;
    readonly string platform;
    CancellationTokenSource? cts;
    Task? loop;

    public string State { get; private set; } = "stopped"; // stopped | connecting | connected | error | refused
    public string? LastError { get; private set; }
    public DateTimeOffset? LastContact { get; private set; }
    public event Action? StateChanged;

    public LesedienstClient(LesedienstConnection conn, Func<IReadOnlyList<GrantedRoot>> roots,
        Action<string, JsonObject, JsonObject>? audit = null, HttpMessageHandler? handler = null)
    {
        this.conn = conn;
        this.roots = roots;
        this.audit = audit;
        files = new FileService(roots);
        http = new HttpClient(handler ?? new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false })
        { Timeout = TimeSpan.FromSeconds(60) };
        platform = OperatingSystem.IsWindows() ? "windows" : OperatingSystem.IsMacOS() ? "macos" : "other";
    }

    public void Start()
    {
        if (loop != null) return;
        cts = new CancellationTokenSource();
        loop = Task.Run(() => RunAsync(cts.Token));
    }

    public void Stop()
    {
        try { cts?.Cancel(); } catch { }
        loop = null;
        SetState("stopped", null);
    }

    void SetState(string s, string? err) { State = s; LastError = err; try { StateChanged?.Invoke(); } catch { } }

    async Task RunAsync(CancellationToken ct)
    {
        var pending = new List<JsonObject>();
        var backoff = TimeSpan.FromSeconds(2);
        SetState("connecting", null);
        while (!ct.IsCancellationRequested)
        {
            try
            {
                var answer = await ExchangeAsync(pending, ct).ConfigureAwait(false);
                backoff = TimeSpan.FromSeconds(2);
                LastContact = DateTimeOffset.Now;
                if (State != "connected") SetState("connected", null);
                if (answer["ops"] is JsonArray ops)
                {
                    if (ops.Count > 0) KeepAwake(); // W417: long transfers must not be cut by the PC going to sleep
                    foreach (var node in ops)
                    {
                        if (node is not JsonObject op) continue;
                        var id = op["id"]?.GetValue<string>() ?? "";
                        if (id.Length == 0) continue;
                        var request = op["request"] as JsonObject ?? new JsonObject();
                        // P18 W418: operations for another person carry "viaShare"; the host may refuse them at once
                        // (share removed on this device or access by others switched off), before the helper knows.
                        JsonObject? refused = null;
                        // P18 W576 (BUG-7681): a share check that fails refuses the operation (fail closed), never allows it.
                        if (request["viaShare"] != null) refused = CheckShared(request, SharedGuard);
                        var result = refused ?? await Task.Run(() => files.Execute(request), ct).ConfigureAwait(false);
                        try { audit?.Invoke(id, request, result); } catch { }
                        pending.Add(new JsonObject { ["id"] = id, ["result"] = result });
                    }
                }
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { break; }
            catch (RefusedException e)
            {
                SetState("refused", e.Message);
                await Task.Delay(TimeSpan.FromMinutes(5), ct).ContinueWith(_ => { }).ConfigureAwait(false);
            }
            catch (Exception e)
            {
                SetState("error", e is HttpRequestException or TaskCanceledException ? "Helper not reachable." : e.Message);
                await Task.Delay(backoff, ct).ContinueWith(_ => { }).ConfigureAwait(false);
                backoff = TimeSpan.FromSeconds(Math.Min(60, backoff.TotalSeconds * 2));
            }
        }
    }

    // P18 W417: resets the Windows sleep timer once while operations arrive (no lasting state; the PC may
    // sleep normally as soon as no more operations come). No effect on other platforms.
    [System.Runtime.InteropServices.DllImport("kernel32.dll")]
    static extern uint SetThreadExecutionState(uint flags);
    static void KeepAwake()
    {
        if (!OperatingSystem.IsWindows()) return;
        try { SetThreadExecutionState(0x00000001); } catch { } // ES_SYSTEM_REQUIRED
    }

    sealed class RefusedException : Exception { public RefusedException(string m) : base(m) { } }

    internal async Task<JsonObject> ExchangeAsync(List<JsonObject> results, CancellationToken ct)
    {
        var rootsArr = new JsonArray();
        foreach (var r in roots()) rootsArr.Add(new JsonObject { ["id"] = r.Id, ["label"] = r.Label, ["writable"] = r.Writable });
        var resArr = new JsonArray();
        long size = 0;
        foreach (var r in results)
        {
            var s = r.ToJsonString();
            if (size + s.Length > MaxResultBatchBytes && resArr.Count > 0) break; // rest goes with the next exchange
            size += s.Length;
            resArr.Add(JsonNode.Parse(s));
        }
        var body = new JsonObject
        {
            ["protocol"] = ProtocolVersion,
            ["clientVersion"] = ClientVersion,
            ["platform"] = platform,
            ["roots"] = rootsArr,
            ["operations"] = new JsonArray(FileService.Operations.Concat(FileService.Features).Select(o => (JsonNode)o).ToArray()),
            ["results"] = resArr,
        };
        JsonObject? sharing = null;
        try { sharing = SharingState?.Invoke(); } catch { sharing = null; }
        if (sharing != null) body["sharing"] = sharing;
        var url = conn.HelperUrl.TrimEnd('/') + "/lesedienst/v1/exchange";
        using var req = new HttpRequestMessage(HttpMethod.Post, url)
        {
            Content = new StringContent(body.ToJsonString(), Encoding.UTF8, "application/json"),
        };
        req.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
        req.Headers.Add("X-User-Id", conn.UserId);
        req.Headers.Add("X-Device-Token", conn.DeviceToken());
        req.Headers.Add("X-RedInk-Lesedienst", ProtocolVersion.ToString());
        if (!string.IsNullOrWhiteSpace(conn.ApiKey)) req.Headers.Authorization = new AuthenticationHeaderValue("Bearer", conn.ApiKey);
        using var resp = await http.SendAsync(req, ct).ConfigureAwait(false);
        if (resp.StatusCode is HttpStatusCode.Unauthorized or HttpStatusCode.Forbidden)
            throw new RefusedException("The helper refused the device (signed out or revoked).");
        if (resp.StatusCode == HttpStatusCode.NotFound)
            throw new RefusedException("This helper does not offer the Lesedienst (update the helper).");
        resp.EnsureSuccessStatusCode();
        var text = await resp.Content.ReadAsStringAsync(ct).ConfigureAwait(false);
        var root = JsonNode.Parse(text) as JsonObject ?? new JsonObject();
        if (root["sharing"] is JsonObject sh && sh["shares"] is JsonArray list)
        {
            var copy = JsonNode.Parse(list.ToJsonString()) as JsonArray ?? new JsonArray();
            if (copy.ToJsonString() != Shares.ToJsonString())
            {
                Shares = copy;
                try { SharesChanged?.Invoke(); } catch { }
            }
        }
        // Results that did not fit are re-queued by the caller only if they were dropped.
        if (resArr.Count < results.Count) results.RemoveRange(0, resArr.Count); else results.Clear();
        return root;
    }

    public void Dispose() { Stop(); http.Dispose(); }
}
