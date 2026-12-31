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

    /// <summary>P36-053 (BUG-10095): reads the file as it is now, for a change under the cross-process lock. An
    /// unreadable file is refused (never replaced by an empty list), so a revoke is never saved against an older state.</summary>
    List<GrantedRoot> ReadCurrentStrict()
    {
        if (!File.Exists(file)) return new();
        List<GrantedRoot>? list;
        try { list = JsonSerializer.Deserialize<List<GrantedRoot>>(File.ReadAllText(file)); }
        catch (Exception) { throw new JailException("STORE_UNREADABLE", "The list of released folders cannot be read right now; nothing was changed."); }
        return (list ?? new()).Where(r => !string.IsNullOrWhiteSpace(r.Id) && Path.IsPathFullyQualified(r.LocalPath)).Take(MaxRoots).ToList();
    }

    /// <summary>P36-053 (BUG-10095): one read-modify-write of the folder list: short cross-process lock, the list read
    /// fresh from the file under that lock, the change applied, then the commit. Two Ask Inky processes (or the Mac app
    /// and its agent) can no longer overwrite each other's change. change returns false when nothing has to be saved.</summary>
    T Change<T>(Func<List<GrantedRoot>, (bool Save, T Result)> change)
    {
        lock (gate)
        {
            using var _ = LocalFileLock.Acquire(file);
            var current = ReadCurrentStrict();
            roots = current;
            loadedStamp = File.Exists(file) ? File.GetLastWriteTimeUtc(file) : DateTime.MinValue;
            var next = current.ToList();
            var (save, result) = change(next);
            if (save) Commit(next);
            return result;
        }
    }

    /// <summary>P35-069: the new list is written first; only after the atomic file swap succeeded does it
    /// become the shared in-memory list. A failed save leaves the active folder rights unchanged.
    /// P36-053 (BUG-10095): unique temporary file name per write (no two writers share one tmp file).</summary>
    void Commit(List<GrantedRoot> next)
    {
        LocalFileLock.WriteAtomic(file, JsonSerializer.Serialize(next, new JsonSerializerOptions { WriteIndented = true }));
        roots = next;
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
        return Change(next =>
        {
            var existing = next.FirstOrDefault(r => string.Equals(r.LocalPath, full, StringComparison.OrdinalIgnoreCase));
            if (existing == null && next.Count >= MaxRoots) throw new JailException("TOO_MANY_ROOTS", $"At most {MaxRoots} folders can be released.");
            if (existing != null) next.Remove(existing);
            var label = UniqueLabel(next, new DirectoryInfo(full).Name);
            var root = new GrantedRoot(existing?.Id ?? "f" + Convert.ToHexString(RandomNumberGenerator.GetBytes(6)).ToLowerInvariant(), label, full, writable);
            _ = new PathJail(root); // validates the folder with the operating system
            next.Add(root);
            return (true, root);
        });
    }

    static string UniqueLabel(List<GrantedRoot> roots, string name)
    {
        var label = string.IsNullOrWhiteSpace(name) ? "Ordner" : name;
        var n = 2; var candidate = label;
        while (roots.Any(r => string.Equals(r.Label, candidate, StringComparison.OrdinalIgnoreCase))) candidate = $"{label} ({n++})";
        return candidate;
    }

    public bool Remove(string id) => Change(next =>
    {
        var n = next.RemoveAll(r => r.Id == id);
        return (n > 0, n > 0);
    });

    public void SetWritable(string id, bool writable) => Change(next =>
    {
        var i = next.FindIndex(r => r.Id == id);
        if (i < 0) return (false, 0);
        next[i] = next[i] with { Writable = writable };
        return (true, 0);
    });
}

/// <summary>P36-053 (BUG-10095): short cross-process lock for small settings files of Ask Inky and the Lesedienst
/// (Windows and macOS). The lock is a side file "&lt;file&gt;.lock" opened exclusively (FileShare.None; on macOS .NET
/// maps this to flock); a second process waits a few seconds, then gets a clear STORE_BUSY refusal.</summary>
public static class LocalFileLock
{
    public static IDisposable Acquire(string file, int timeoutMs = 5000)
    {
        var lockPath = file + ".lock";
        var dir = Path.GetDirectoryName(lockPath);
        if (!string.IsNullOrEmpty(dir)) System.IO.Directory.CreateDirectory(dir);
        var deadline = Environment.TickCount64 + timeoutMs;
        var wait = 10;
        while (true)
        {
            try
            {
                return new FileStream(lockPath, FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.None, 1, FileOptions.None);
            }
            catch (IOException) when (Environment.TickCount64 < deadline)
            {
                Thread.Sleep(wait);
                wait = Math.Min(wait * 2, 200);
            }
            catch (IOException e)
            {
                var busy = new JailException("STORE_BUSY", "Another Ask Inky window is just saving this setting. Please try again.");
                busy.Data["cause"] = e.GetType().Name + " 0x" + e.HResult.ToString("X8");     // the real reason for the log and the tests
                throw busy;
            }
        }
    }

    /// <summary>Writes a whole file atomically through a temporary file with a unique name next to it.</summary>
    public static void WriteAtomic(string file, string text)
    {
        var tmp = file + "." + Convert.ToHexString(RandomNumberGenerator.GetBytes(6)).ToLowerInvariant() + ".tmp";
        try
        {
            File.WriteAllText(tmp, text);
            if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(tmp, UnixFileMode.UserRead | UnixFileMode.UserWrite);
            File.Move(tmp, file, true);
        }
        catch
        {
            try { if (File.Exists(tmp)) File.Delete(tmp); } catch { }
            throw;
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
