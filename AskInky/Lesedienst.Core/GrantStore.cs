// P18 W415 Lesedienst: released folders (stored per user on the device) and the local audit log.
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace RedInk.Lesedienst;

public sealed class GrantStore
{
    public const int MaxRoots = 20;
    readonly string file;
    readonly object gate = new();
    List<GrantedRoot> roots = new();

    public string Directory { get; }

    public GrantStore(string? directory = null)
    {
        Directory = directory ?? DefaultDirectory();
        System.IO.Directory.CreateDirectory(Directory);
        file = Path.Combine(Directory, "lesedienst-folders.json");
        Load();
    }

    public static string DefaultDirectory()
    {
        if (OperatingSystem.IsMacOS())
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Library", "Application Support", "Red Ink", "Lesedienst");
        return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Red Ink", "AskInky");
    }

    DateTime loadedStamp;

    public IReadOnlyList<GrantedRoot> Roots { get { lock (gate) { ReloadIfChanged(); return roots.ToList(); } } }

    /// <summary>Another process (e.g. the Mac management dialog) may change the file: reload when it changed.</summary>
    void ReloadIfChanged()
    {
        try
        {
            var stamp = File.Exists(file) ? File.GetLastWriteTimeUtc(file) : DateTime.MinValue;
            if (stamp != loadedStamp) Load();
        }
        catch { }
    }

    void Load()
    {
        try
        {
            loadedStamp = File.Exists(file) ? File.GetLastWriteTimeUtc(file) : DateTime.MinValue;
            if (!File.Exists(file)) { roots = new(); return; }
            var list = JsonSerializer.Deserialize<List<GrantedRoot>>(File.ReadAllText(file));
            if (list != null) roots = list.Where(r => !string.IsNullOrWhiteSpace(r.Id) && Path.IsPathFullyQualified(r.LocalPath)).Take(MaxRoots).ToList();
        }
        catch { roots = new(); }
    }

    void Save()
    {
        var tmp = file + ".tmp";
        File.WriteAllText(tmp, JsonSerializer.Serialize(roots, new JsonSerializerOptions { WriteIndented = true }));
        File.Move(tmp, file, true);
        loadedStamp = File.GetLastWriteTimeUtc(file);
    }

    /// <summary>Releases a folder chosen by the user in the native folder dialog.</summary>
    public GrantedRoot Add(string localPath, bool writable)
    {
        var full = Path.GetFullPath(localPath);
        if (!System.IO.Directory.Exists(full)) throw new JailException("ROOT_MISSING", "The folder does not exist.");
        if (Path.GetPathRoot(full) == full) throw new JailException("ROOT_TOO_BROAD", "A whole drive cannot be released; choose a folder.");
        var home = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
        if (string.Equals(full.TrimEnd('\\', '/'), home.TrimEnd('\\', '/'), StringComparison.OrdinalIgnoreCase))
            throw new JailException("ROOT_TOO_BROAD", "The whole user folder cannot be released; choose a subfolder.");
        lock (gate)
        {
            if (roots.Count >= MaxRoots) throw new JailException("TOO_MANY_ROOTS", $"At most {MaxRoots} folders can be released.");
            var existing = roots.FirstOrDefault(r => string.Equals(r.LocalPath, full, StringComparison.OrdinalIgnoreCase));
            if (existing != null) roots.Remove(existing);
            var label = UniqueLabel(new DirectoryInfo(full).Name);
            var root = new GrantedRoot(existing?.Id ?? "f" + Convert.ToHexString(RandomNumberGenerator.GetBytes(6)).ToLowerInvariant(), label, full, writable);
            _ = new PathJail(root); // validates the folder with the operating system
            roots.Add(root);
            Save();
            return root;
        }
    }

    string UniqueLabel(string name)
    {
        var label = string.IsNullOrWhiteSpace(name) ? "Ordner" : name;
        var n = 2; var candidate = label;
        while (roots.Any(r => string.Equals(r.Label, candidate, StringComparison.OrdinalIgnoreCase))) candidate = $"{label} ({n++})";
        return candidate;
    }

    public bool Remove(string id)
    {
        lock (gate)
        {
            var n = roots.RemoveAll(r => r.Id == id);
            if (n > 0) Save();
            return n > 0;
        }
    }

    public void SetWritable(string id, bool writable)
    {
        lock (gate)
        {
            var i = roots.FindIndex(r => r.Id == id);
            if (i < 0) return;
            roots[i] = roots[i] with { Writable = writable };
            Save();
        }
    }
}

/// <summary>Local audit log on the device: one line per operation, metadata only (no file content).</summary>
public sealed class LocalAudit
{
    readonly string file;
    readonly object gate = new();
    const long MaxBytes = 5 * 1024 * 1024;

    public LocalAudit(string directory) { file = Path.Combine(directory, "lesedienst-audit.log"); }

    public void Write(string opId, JsonObject request, JsonObject result)
    {
        var line = new JsonObject
        {
            ["time"] = DateTimeOffset.Now.ToString("o"),
            ["id"] = opId,
            ["op"] = request["op"]?.DeepClone(),
            ["root"] = request["root"]?.DeepClone(),
            ["path"] = (request["path"] ?? request["from"])?.DeepClone(),
            ["to"] = request["to"]?.DeepClone(),
            ["ok"] = result["ok"]?.DeepClone(),
            ["code"] = result["code"]?.DeepClone(),
            ["bytes"] = (result["length"] ?? result["written"])?.DeepClone(),
        }.ToJsonString();
        lock (gate)
        {
            try
            {
                if (File.Exists(file) && new FileInfo(file).Length > MaxBytes) File.Move(file, file + ".1", true);
                File.AppendAllText(file, line + Environment.NewLine);
            }
            catch { }
        }
    }
}
