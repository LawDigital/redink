// Ask Inky for macOS 2.2.12 - W911 (DARO UID 2225/2226, BUG-13918): dictation receiver of the core.
// "askinky-core --dictation" runs while the person has "Diktat vom Telefon empfangen" switched on. It registers this
// Mac as a receiver of the person's own dictation on the signed-in Helper (POST /v1/prompter/dictation, the device
// sign-in of this core; the token never leaves this program) and writes ONE JSON line per event to stdout:
//   {"state":"ready|active|helperOff|signIn|offline"}         connection state for the small "Diktat" window
//   {"reset":true}                                            a dictation ended or a new one began
//   {"state":"active","session":"s...","segments":[{"seg":1,"text":"...","final":false}, ...]}
// The shell (AskInky.swift) types the segments with CGEvent keystrokes. The dictated text is never logged or stored
// here. SIGTERM ends the loop; the receiver is then removed on the Helper (the Helper forgets it after 60 s anyway).
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;

namespace RedInk.AskInky.Mac;

public static class Dictation
{
    const string Path = "v1/prompter/dictation";
    static readonly Regex ReceiverId = new("^r[A-Za-z0-9_-]{24}$");
    static readonly Regex Cursor = new("^(s[0-9a-f]{16}:[0-9]{1,9})?$");

    public const int MaxCodePoints = 2000;

    /// Unicode code points (a surrogate pair counts once), the unit of the Helper's 2000 limit (round 2, S3-5).
    public static int CodePoints(string text) => text.EnumerateRunes().Count();

    /// Round 2 (S3-1): the core filters too, whatever the Helper sent. Line breaks stay (the shell decides about
    /// Return), CR/CRLF/U+2028/2029 become a line break, tab a space; C0, DEL, C1, lone surrogates and format characters
    /// (bidi controls, LRM/RLM, ZWSP, BOM, tags) except ZWJ/ZWNJ are dropped.
    public static string Clean(string text)
    {
        if (string.IsNullOrEmpty(text)) return "";
        var sb = new System.Text.StringBuilder(text.Length);
        var span = text.Replace("\r\n", "\n").AsSpan();
        while (!span.IsEmpty)
        {
            var status = System.Text.Rune.DecodeFromUtf16(span, out var rune, out var used);
            span = span[used..];
            if (status != System.Buffers.OperationStatus.Done) continue;            // lone surrogate: dropped
            var v = rune.Value;
            if (v == 10 || v == 13 || v == 0x2028 || v == 0x2029) { sb.Append('\n'); continue; }
            if (v == 9) { sb.Append(' '); continue; }
            if (v < 0x20 || (v >= 0x7F && v <= 0x9F)) continue;
            if (System.Text.Rune.GetUnicodeCategory(rune) == System.Globalization.UnicodeCategory.Format && v != 0x200D && v != 0x200C) continue;
            sb.Append(rune.ToString());
        }
        return sb.ToString();
    }

    public static string MachineLabel()
    {
        var name = Regex.Replace(Environment.MachineName ?? "", @"[^\p{L}\p{N} ._-]", "");
        return name.Length > 60 ? name[..60] : name;
    }

    public static async Task<int> RunAsync(ConfigStore store, HelperApi api, CancellationToken ct, Action<string>? emit = null)
    {
        emit ??= line => { Console.Out.Write(line + "\n"); Console.Out.Flush(); };
        string receiver = "", cursor = "", last = "", state = "";
        var backoff = 2;
        void State(string s)
        {
            if (s == state) return;
            state = s;
            emit(new JsonObject { ["state"] = s }.ToJsonString());
        }
        AskInkyConfig? config = null;
        try
        {
            while (!ct.IsCancellationRequested)
            {
                config = store.Load();
                if (!config.SignedIn || config.HelperUrl.Length == 0)
                {
                    State("signIn");
                    await Task.Delay(60000, ct).ConfigureAwait(false);
                    continue;
                }
                try
                {
                    if (receiver.Length == 0)
                    {
                        var reg = new JsonObject { ["op"] = "register", ["name"] = MachineLabel(), ["kind"] = "desktop" };
                        var (status, body, blocked) = await api.PostJsonExAsync(config, Path, reg.ToJsonString(), 10, ct).ConfigureAwait(false);
                        if (status != 200)
                        {
                            await ProblemAsync(status, blocked, backoff, State, ct).ConfigureAwait(false);
                            backoff = Math.Min(30, backoff * 2);
                            continue;
                        }
                        using (var doc = JsonDocument.Parse(body)) receiver = HelperApi.Str(doc.RootElement, "receiver");
                        if (!ReceiverId.IsMatch(receiver)) throw new HelperFailure("invalidResponse");
                        // 2.2.12 (BUG-13924): the cursor is kept across a new registration. With "" the Helper hands a
                        // new receiver only text newer than its registration, so a short break dropped what came meanwhile.
                        State("ready");
                        backoff = 2;
                    }
                    var poll = new JsonObject { ["op"] = "poll", ["receiver"] = receiver, ["cursor"] = cursor };
                    var (s2, b2, blocked2) = await api.PostJsonExAsync(config, Path, poll.ToJsonString(), 40, ct).ConfigureAwait(false);
                    if (s2 == 410) { receiver = ""; continue; }
                    if (s2 != 200)
                    {
                        receiver = "";
                        await ProblemAsync(s2, blocked2, backoff, State, ct).ConfigureAwait(false);
                        backoff = Math.Min(30, backoff * 2);
                        continue;
                    }
                    backoff = 2;
                    using var answer = JsonDocument.Parse(b2);
                    var root = answer.RootElement;
                    var kind = HelperApi.Str(root, "state");
                    cursor = HelperApi.Str(root, "cursor");
                    if (!Cursor.IsMatch(cursor)) cursor = "";
                    if (kind == "active")
                    {
                        var session = HelperApi.Str(root, "session");
                        if (session != last) emit(new JsonObject { ["reset"] = true }.ToJsonString());
                        last = session;
                        State("active");
                        var segments = new JsonArray();
                        if (root.TryGetProperty("segments", out var list) && list.ValueKind == JsonValueKind.Array)
                        {
                            foreach (var item in list.EnumerateArray())
                            {
                                if (item.ValueKind != JsonValueKind.Object || !item.TryGetProperty("seg", out var segValue)
                                    || !segValue.TryGetInt32(out var seg) || seg < 1) continue;
                                var text = Clean(HelperApi.Str(item, "text"));
                                if (CodePoints(text) > MaxCodePoints) continue;          // S3-5: same unit as the Helper
                                segments.Add(new JsonObject { ["seg"] = seg, ["text"] = text, ["final"] = HelperApi.True(item, "final") });
                            }
                        }
                        if (segments.Count > 0)
                            emit(new JsonObject { ["state"] = "active", ["session"] = session, ["segments"] = segments }.ToJsonString());
                    }
                    else
                    {
                        if (kind == "stopped" || last.Length > 0) emit(new JsonObject { ["reset"] = true }.ToJsonString());
                        last = "";
                        State("ready");
                    }
                }
                catch (OperationCanceledException) when (ct.IsCancellationRequested)
                {
                    break;
                }
                catch (Exception)
                {
                    // never the text, never the token: the shell only learns that the Helper is not reachable
                    receiver = "";
                    State("offline");
                    await Task.Delay(backoff * 1000, ct).ConfigureAwait(false);
                    backoff = Math.Min(30, backoff * 2);
                }
            }
        }
        catch (OperationCanceledException)
        {
        }
        if (receiver.Length > 0 && config != null)
        {
            try
            {
                using var quick = new CancellationTokenSource(TimeSpan.FromSeconds(3));
                await api.PostJsonAsync(config, Path, new JsonObject { ["op"] = "unregister", ["receiver"] = receiver }.ToJsonString(), 0, quick.Token).ConfigureAwait(false);
            }
            catch (Exception)
            {
            }
        }
        return 0;
    }

    /// <summary>2.2.12 (W914 parity, Windows 2.1.16 check S4-1): a source address the Helper blocks for a while is
    /// "offline" (try again later), not "sign in again".</summary>
    public static string ProblemState(int status, bool sourceBlocked) =>
        sourceBlocked ? "offline" : status switch { 404 => "helperOff", 401 or 402 or 403 => "signIn", _ => "offline" };

    static async Task ProblemAsync(int status, bool sourceBlocked, int backoff, Action<string> state, CancellationToken ct)
    {
        if (sourceBlocked)
        {
            state(ProblemState(status, true));
            await Task.Delay(60000, ct).ConfigureAwait(false);
            return;
        }
        switch (status)
        {
            case 404: state("helperOff"); await Task.Delay(60000, ct).ConfigureAwait(false); break;
            case 401 or 402 or 403: state("signIn"); await Task.Delay(60000, ct).ConfigureAwait(false); break;
            case 429: state("offline"); await Task.Delay(10000, ct).ConfigureAwait(false); break;
            default: state("offline"); await Task.Delay(Math.Min(30, backoff) * 1000, ct).ConfigureAwait(false); break;
        }
    }
}
