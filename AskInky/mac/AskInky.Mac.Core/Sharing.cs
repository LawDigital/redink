// P18 W424 (BUG-4790): Lesedienst sharing on the Mac (W418 port of LesedienstHost.vb).
// On the Mac the folder connection runs in a background agent (LaunchAgent) and the dialogs in the app, so the two
// talk through two small files in the Ask Inky folder:
//   shares.json            written by the agent: connection state + the helper's share list for this device
//   sharing-decisions.json written by the app:   share ids the owner approved or removed on this Mac
// "Anderen Personen Zugriff erlauben" is the config value LesedienstAllowOthers.
using System.Text.Json;
using System.Text.Json.Nodes;

namespace RedInk.AskInky.Mac;

public sealed record ShareInfo(string Id, string Name, string Kind, string Mode, string State, string By);

public sealed class SharingFiles
{
    readonly string dir;
    public SharingFiles(string directory) { dir = directory; }
    public string SharesFile => Path.Combine(dir, "shares.json");
    public string DecisionsFile => Path.Combine(dir, "sharing-decisions.json");

    /// <summary>P36-035 (BUG-10094): the device connection (helper + user) the decisions belong to. Pending decisions
    /// of other connections stay in the file untouched and are only removed by that connection's own share list.</summary>
    public string Binding { get; set; } = "";

    public static string BindingOf(string? helperUrl, string? userId)
    {
        if (string.IsNullOrEmpty(userId)) return "";
        var raw = System.Text.Encoding.UTF8.GetBytes((helperUrl ?? "").Trim().TrimEnd('/').ToLowerInvariant() + "|" + userId);
        return Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(raw)).ToLowerInvariant();
    }

    // P36-053 (BUG-10095): unique temp name per write (shared helper of the Lesedienst core).
    static void WriteAtomic(string path, string text) => RedInk.Lesedienst.LocalFileLock.WriteAtomic(path, text);

    // ---- decisions (app -> agent)
    public (HashSet<string> Approved, HashSet<string> Refused) ReadDecisions()
    {
        TryReadDecisions(out var a, out var r);
        return (a, r);
    }

    /// <summary>P18 W576 (BUG-7681): false when the decisions file exists but cannot be read, so the caller can keep
    /// the last known revocations instead of replacing them with an empty list. A missing file is a valid empty state.
    /// P36-035 (BUG-10094): returns only the decisions of the current connection (Binding). A file of version 1 (no
    /// connection map) belongs to the connection that reads it first.</summary>
    public bool TryReadDecisions(out HashSet<string> approved, out HashSet<string> refused)
    {
        var a = new HashSet<string>(StringComparer.Ordinal);
        var r = new HashSet<string>(StringComparer.Ordinal);
        approved = a; refused = r;
        if (!File.Exists(DecisionsFile)) return true;
        try
        {
            if (JsonNode.Parse(File.ReadAllText(DecisionsFile)) is not JsonObject o) return false;
            var entry = EntryOf(o, Binding);
            if (entry == null) return true;
            foreach (var n in entry["approved"] as JsonArray ?? new JsonArray()) if (n?.GetValue<string>() is { Length: > 0 } s) a.Add(s);
            foreach (var n in entry["refused"] as JsonArray ?? new JsonArray()) if (n?.GetValue<string>() is { Length: > 0 } s) r.Add(s);
            return true;
        }
        catch (Exception) { a.Clear(); r.Clear(); return false; }
    }

    static JsonObject? EntryOf(JsonObject file, string binding)
    {
        if (file["connections"] is JsonObject map) return map[binding] as JsonObject;
        return file;   // version 1: one list without connection
    }

    /// <summary>Writes the decisions of the current connection; entries of other connections stay as they are.</summary>
    public void WriteDecisions(IEnumerable<string> approved, IEnumerable<string> refused)
    {
        using var _ = RedInk.Lesedienst.LocalFileLock.Acquire(DecisionsFile);
        WriteDecisionsLocked(approved, refused);
    }

    void WriteDecisionsLocked(IEnumerable<string> approved, IEnumerable<string> refused)
    {
        var map = new JsonObject();
        if (File.Exists(DecisionsFile))
        {
            JsonObject? old;
            try { old = JsonNode.Parse(File.ReadAllText(DecisionsFile)) as JsonObject; }
            catch (Exception) { throw new IOException("sharing decisions unreadable; not overwritten"); }
            if (old?["connections"] is JsonObject oldMap)
                foreach (var kv in oldMap) if (kv.Key != Binding && kv.Value is JsonObject v) map[kv.Key] = v.DeepClone();
        }
        var a = approved.Distinct().ToList();
        var r = refused.Distinct().ToList();
        if (a.Count + r.Count > 0)
            map[Binding] = new JsonObject
            {
                ["approved"] = new JsonArray(a.Select(x => (JsonNode)x).ToArray()),
                ["refused"] = new JsonArray(r.Select(x => (JsonNode)x).ToArray()),
            };
        WriteAtomic(DecisionsFile, new JsonObject { ["version"] = 2, ["connections"] = map }.ToJsonString());
    }

    /// <summary>Records the owner's decision and drops decisions the helper's list already shows as done.</summary>
    public void Decide(string id, bool approve)
    {
        using var _ = RedInk.Lesedienst.LocalFileLock.Acquire(DecisionsFile);
        if (!TryReadDecisions(out var a, out var r)) throw new IOException("sharing decisions unreadable; not overwritten");
        if (approve) { r.Remove(id); a.Add(id); } else { a.Remove(id); r.Add(id); }
        // P35-102: prune only against the helper's own, unchanged share list. The optimistic view in shares.json
        // hides refused shares and must never count as the helper's confirmation.
        // P36-035 (BUG-10094): and only when that list belongs to the same connection.
        var helperShares = ReadHelperShares();
        if (helperShares != null) Prune(a, r, helperShares);
        WriteDecisionsLocked(a, r);
    }

    public static void Prune(HashSet<string> approved, HashSet<string> refused, IReadOnlyList<ShareInfo> shares)
    {
        refused.RemoveWhere(id => !shares.Any(s => s.Id == id));
        approved.RemoveWhere(id => !shares.Any(s => s.Id == id) || shares.Any(s => s.Id == id && s.State == "ACTIVE"));
    }

    // ---- shares (agent -> app)
    static JsonArray ToArray(IEnumerable<ShareInfo> shares) => new(shares.Select(s => (JsonNode)new JsonObject
    {
        ["id"] = s.Id, ["name"] = s.Name, ["kind"] = s.Kind, ["mode"] = s.Mode, ["state"] = s.State, ["by"] = s.By,
    }).ToArray());

    /// <summary>shares = the view for the dialog (local decisions applied); helperShares = the list exactly as the
    /// helper last confirmed it (null when no helper list was received yet).</summary>
    public void WriteShares(string state, string? error, IEnumerable<ShareInfo> shares, IEnumerable<ShareInfo>? helperShares = null)
    {
        var o = new JsonObject { ["updated"] = DateTimeOffset.UtcNow.ToString("O"), ["state"] = state, ["error"] = error, ["shares"] = ToArray(shares) };
        if (helperShares != null) { o["helperShares"] = ToArray(helperShares); o["binding"] = Binding; }
        WriteAtomic(SharesFile, o.ToJsonString());
    }

    /// <summary>The helper's confirmed share list, or null when none is known (then nothing is pruned).</summary>
    public List<ShareInfo>? ReadHelperShares()
    {
        try
        {
            if (!File.Exists(SharesFile)) return null;
            if (JsonNode.Parse(File.ReadAllText(SharesFile)) is not JsonObject o) return null;
            if (o["helperShares"] is not JsonArray arr) return null;
            // P36-035 (BUG-10094): the list of another connection is never a confirmation for this one.
            if ((o["binding"]?.GetValue<string>() ?? "") != Binding) return null;
            return arr.OfType<JsonObject>().Select(FromJson).Where(x => x.Id.Length > 0).ToList();
        }
        catch (Exception) { return null; }
    }

    public (string State, string? Error, List<ShareInfo>? Shares) ReadShares()
    {
        try
        {
            if (!File.Exists(SharesFile)) return ("stopped", null, null);
            var o = JsonNode.Parse(File.ReadAllText(SharesFile)) as JsonObject;
            if (o == null) return ("stopped", null, null);
            var list = new List<ShareInfo>();
            foreach (var n in o["shares"] as JsonArray ?? new JsonArray())
                if (n is JsonObject s) list.Add(FromJson(s));
            return (o["state"]?.GetValue<string>() ?? "stopped", o["error"]?.GetValue<string>(), list);
        }
        catch (Exception) { return ("stopped", null, null); }
    }

    static string S(JsonObject o, string k) { try { return o[k]?.GetValue<string>() ?? ""; } catch { return ""; } }
    public static ShareInfo FromJson(JsonObject s) => new(S(s, "id"), S(s, "name"), S(s, "kind"), S(s, "mode"), S(s, "state"), S(s, "by"));
}

/// <summary>The agent side: the sharing state sent with every exchange and the guard for operations of other people.</summary>
public sealed class SharingHost
{
    readonly SharingFiles files;
    readonly Func<bool> allowOthers;
    readonly object gate = new();
    HashSet<string> approved = new(StringComparer.Ordinal);
    HashSet<string> refused = new(StringComparer.Ordinal);
    DateTime decisionsStamp = DateTime.MinValue;
    string decisionsBinding = "";
    public List<ShareInfo> Shares { get; private set; } = new();
    bool helperListReceived;

    public SharingHost(SharingFiles files, Func<bool> allowOthers) { this.files = files; this.allowOthers = allowOthers; }

    /// <summary>P36-035 (BUG-10094): the agent switched to another device connection (helper + user). The share list of
    /// the former connection is dropped here; its pending decisions stay in the file for that connection.</summary>
    public void SetConnection(string binding)
    {
        lock (gate)
        {
            if (files.Binding == binding) return;
            files.Binding = binding;
            Shares = new();
            helperListReceived = false;
            Reload();
        }
    }

    void Reload()
    {
        var stamp = File.Exists(files.DecisionsFile) ? File.GetLastWriteTimeUtc(files.DecisionsFile) : DateTime.MinValue;
        if (stamp == decisionsStamp && decisionsBinding == files.Binding) return;
        if (decisionsBinding != files.Binding)
        {
            // P36-035 (BUG-10094): another connection: the decisions and the share list of the former one do not apply.
            approved = new(StringComparer.Ordinal); refused = new(StringComparer.Ordinal);
            decisionsBinding = files.Binding; decisionsStamp = DateTime.MinValue;
        }
        // P18 W576 (BUG-7681): an unreadable file keeps the last known decisions (revocations stay in force);
        // the stamp is not taken, so the next call reads the file again.
        if (!files.TryReadDecisions(out var a, out var r)) return;
        decisionsStamp = stamp;
        decisionsBinding = files.Binding;
        approved = a; refused = r;
    }

    public JsonObject State()
    {
        lock (gate)
        {
            Reload();
            return new JsonObject
            {
                ["version"] = 1,
                ["allowOthers"] = allowOthers(),
                ["approved"] = new JsonArray(approved.Select(x => (JsonNode)x).ToArray()),
                ["refused"] = new JsonArray(refused.Select(x => (JsonNode)x).ToArray()),
            };
        }
    }

    /// <summary>null = allowed; otherwise the refusal result for an operation that carries "viaShare".</summary>
    public JsonObject? Guard(JsonObject request)
    {
        var id = "";
        try { id = request["viaShare"]?.GetValue<string>() ?? ""; } catch { }
        string refuse = "";
        lock (gate)
        {
            Reload();
            if (!allowOthers()) refuse = "LOCAL_SHARING_OFF";
            else if (id.Length == 0 || refused.Contains(id)) refuse = "SHARE_REMOVED_ON_DEVICE";
            else if (!Shares.Any(s => s.Id == id && s.State == "ACTIVE")) refuse = "SHARE_REMOVED_ON_DEVICE";
        }
        if (refuse.Length == 0) return null;
        return new JsonObject { ["ok"] = false, ["code"] = refuse, ["message"] = "The owner of this computer does not allow this access (any more)." };
    }

    public void OnShares(JsonArray list, string state, string? error)
    {
        var shares = list.OfType<JsonObject>().Select(SharingFiles.FromJson).Where(s => s.Id.Length > 0).ToList();
        lock (gate)
        {
            Shares = shares;
            helperListReceived = true;
            SharingFiles.Prune(approved, refused, shares);
        }
        Publish(state, error);
    }

    public void Publish(string state, string? error)
    {
        List<ShareInfo> view;
        List<ShareInfo>? confirmed;
        lock (gate)
        {
            Reload();
            view = Shares.Where(s => !refused.Contains(s.Id)).Select(s => approved.Contains(s.Id) ? s with { State = "ACTIVE" } : s).ToList();
            confirmed = helperListReceived ? Shares.ToList() : null;
        }
        try { files.WriteShares(state, error, view, confirmed); } catch (Exception) { }
    }
}
