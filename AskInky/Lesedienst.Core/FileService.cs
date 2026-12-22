// P18 W415 Lesedienst: file operations inside released folders.
// Every operation is a JSON object {op, root, path, ...}; the result is a JSON object.
// All paths go through PathJail. Links/junctions are listed as "link" and never followed.
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace RedInk.Lesedienst;

public sealed class FileService
{
    public const int MaxReadBytes = 16 * 1024 * 1024;
    public const int MaxWriteBytes = 16 * 1024 * 1024;
    public const int MaxListEntries = 5000;
    public const int MaxDeleteEntries = 20000;

    readonly Func<IReadOnlyList<GrantedRoot>> roots;

    public FileService(Func<IReadOnlyList<GrantedRoot>> roots) { this.roots = roots; }

    // P18 W600 (BUG-8083, audit P32-085): "commit" and "discard" are the safe write of large files. The helper writes the
    // parts to a temporary file in the same folder (name ".~redink-<hex>.part"), then "commit" checks length and SHA-256
    // and renames it to the final name; "discard" removes such a temporary file. Announcing both tells the helper that
    // this device supports it (older devices keep the direct write).
    public static readonly string[] Operations = { "roots", "list", "stat", "read", "write", "mkdir", "move", "copy", "delete", "hash", "commit", "discard" };

    // P18 W856 (BUG-13351): announced abilities that are no operation of their own. "expectSha256": "commit" and "write"
    // with mode overwrite replace the target only while it still has the SHA-256 the helper names; the check and the
    // replacement happen on the held file, so a change by a person in between is never overwritten (TARGET_CHANGED).
    public static readonly string[] Features = { "expectSha256" };

    static readonly System.Text.RegularExpressions.Regex TempName =
        new(@"^\.~redink-[0-9a-f]{16,32}\.part$", System.Text.RegularExpressions.RegexOptions.CultureInvariant);

    /// <summary>True for the helper's temporary write files only (".~redink-&lt;hex&gt;.part").</summary>
    public static bool IsTempName(string fileName) => TempName.IsMatch(fileName ?? "");

    PathJail Jail(string? rootId)
    {
        if (string.IsNullOrWhiteSpace(rootId)) throw new JailException("ROOT_REQUIRED", "A released folder must be named.");
        var r = roots().FirstOrDefault(x => string.Equals(x.Id, rootId, StringComparison.Ordinal))
            ?? throw new JailException("ROOT_UNKNOWN", "This folder is not (or no longer) released on the device.");
        return new PathJail(r);
    }

    static string S(JsonObject o, string k) => o[k]?.GetValue<string>() ?? "";
    static bool B(JsonObject o, string k) => o[k] is JsonValue v && v.TryGetValue<bool>(out var b) && b;
    static long L(JsonObject o, string k, long d)
    {
        if (o[k] is not JsonValue v) return d;
        if (v.TryGetValue<long>(out var l)) return l;
        if (v.TryGetValue<int>(out var i)) return i;
        if (v.TryGetValue<double>(out var f)) return (long)f;
        if (v.TryGetValue<System.Text.Json.JsonElement>(out var e) && e.ValueKind == System.Text.Json.JsonValueKind.Number && e.TryGetInt64(out var n)) return n;
        return d;
    }

    /// <summary>Executes one operation. Never throws: errors come back as {ok:false, code, message}.</summary>
    public JsonObject Execute(JsonObject op)
    {
        try
        {
            var name = S(op, "op");
            return name switch
            {
                "roots" => Roots(),
                "list" => List(op),
                "stat" => Stat(op),
                "read" => Read(op),
                "write" => Write(op),
                "mkdir" => Mkdir(op),
                "move" => MoveOrCopy(op, move: true),
                "copy" => MoveOrCopy(op, move: false),
                "delete" => Delete(op),
                "hash" => Hash(op),
                "commit" => Commit(op),
                "discard" => Discard(op),
                _ => Fail("OP_UNKNOWN", "Unknown operation."),
            };
        }
        catch (JailException e) { return Fail(e.Code, e.Message); }
        catch (UnauthorizedAccessException) { return Fail("ACCESS_DENIED", "The operating system denied access."); }
        catch (IOException e) when (e.HResult == unchecked((int)0x80070020)) { return Fail("FILE_IN_USE", "The file is in use by another program."); }
        catch (IOException) { return Fail("IO_ERROR", "Reading or writing failed."); }
        catch (FormatException) { return Fail("DATA_INVALID", "The transferred data is not valid base64."); }
    }

    static JsonObject Ok() => new() { ["ok"] = true };
    public static JsonObject Fail(string code, string message) => new() { ["ok"] = false, ["code"] = code, ["message"] = message };

    JsonObject Roots()
    {
        var arr = new JsonArray();
        foreach (var r in roots()) arr.Add(new JsonObject { ["id"] = r.Id, ["label"] = r.Label, ["writable"] = r.Writable });
        var o = Ok(); o["roots"] = arr; return o;
    }

    static JsonObject Entry(PathJail jail, FileSystemInfo fi)
    {
        var isLink = fi.Attributes.HasFlag(FileAttributes.ReparsePoint) || fi.LinkTarget != null;
        var type = isLink ? "link" : fi is DirectoryInfo ? "folder" : "file";
        var e = new JsonObject { ["path"] = jail.RelativeOf(fi.FullName), ["type"] = type };
        if (type == "file") e["size"] = ((FileInfo)fi).Length;
        e["modified"] = fi.LastWriteTimeUtc.ToString("o");
        return e;
    }

    JsonObject List(JsonObject op)
    {
        var jail = Jail(S(op, "root"));
        var full = jail.Resolve(S(op, "path"));
        if (!Directory.Exists(full)) throw new JailException("NOT_FOUND", "The folder does not exist.");
        jail.VerifyDirectory(full);
        var recursive = B(op, "recursive");
        var pattern = S(op, "pattern");
        var max = (int)Math.Clamp(L(op, "maxEntries", 1000), 1, MaxListEntries);
        var skip = (int)Math.Max(0, L(op, "offset", 0));
        var items = new JsonArray();
        int seen = 0; bool truncated = false;
        var stack = new Stack<DirectoryInfo>();
        stack.Push(new DirectoryInfo(full));
        while (stack.Count > 0)
        {
            var dir = stack.Pop();
            IEnumerable<FileSystemInfo> entries;
            try { entries = dir.EnumerateFileSystemInfos().OrderBy(x => x.Name, StringComparer.OrdinalIgnoreCase).ToList(); }
            catch (UnauthorizedAccessException) { continue; }
            var subdirs = new List<DirectoryInfo>();
            foreach (var fi in entries)
            {
                var isLink = fi.Attributes.HasFlag(FileAttributes.ReparsePoint) || fi.LinkTarget != null;
                if (recursive && fi is DirectoryInfo d && !isLink) subdirs.Add(d);
                if (pattern.Length > 0 && !(fi is DirectoryInfo && recursive) && !Glob.Match(pattern, fi.Name)) continue;
                if (pattern.Length > 0 && fi is DirectoryInfo && recursive && !Glob.Match(pattern, fi.Name)) continue;
                if (seen++ < skip) continue;
                if (items.Count >= max) { truncated = true; break; }
                items.Add(Entry(jail, fi));
            }
            if (truncated) break;
            for (int i = subdirs.Count - 1; i >= 0; i--) stack.Push(subdirs[i]);
        }
        var o = Ok(); o["entries"] = items; o["truncated"] = truncated; o["nextOffset"] = truncated ? skip + items.Count : null;
        return o;
    }

    JsonObject Stat(JsonObject op)
    {
        var jail = Jail(S(op, "root"));
        var full = jail.Resolve(S(op, "path"));
        FileSystemInfo fi = Directory.Exists(full) ? new DirectoryInfo(full) : new FileInfo(full);
        if (!fi.Exists) { var nf = Ok(); nf["exists"] = false; return nf; }
        var o = Entry(jail, fi); o["ok"] = true; o["exists"] = true; return o;
    }

    JsonObject Read(JsonObject op)
    {
        var jail = Jail(S(op, "root"));
        using var fs = jail.OpenRead(S(op, "path"));
        var size = fs.Length;
        var offset = Math.Max(0, L(op, "offset", 0));
        var length = (int)Math.Clamp(L(op, "length", MaxReadBytes), 0, MaxReadBytes);
        if (offset > size) offset = size;
        fs.Seek(offset, SeekOrigin.Begin);
        var want = (int)Math.Min(length, size - offset);
        var buf = new byte[want];
        int got = 0;
        while (got < want) { var n = fs.Read(buf, got, want - got); if (n <= 0) break; got += n; }
        var o = Ok();
        o["size"] = size; o["offset"] = offset; o["length"] = got; o["eof"] = offset + got >= size;
        o["generation"] = Generation(jail.Resolve(S(op, "path")), size);
        o["data"] = Convert.ToBase64String(buf, 0, got);
        if (offset == 0 && got == size) o["sha256"] = Convert.ToHexString(SHA256.HashData(buf.AsSpan(0, got))).ToLowerInvariant();
        return o;
    }

    // The file version a read in several parts is bound to: size plus last write and creation time. A change between
    // two parts (also at the same length) shows up as a different value; the helper then refuses the assembled bytes.
    static string Generation(string full, long size)
    {
        try
        {
            var inv = System.Globalization.CultureInfo.InvariantCulture;
            return size.ToString(inv) + ":" + File.GetLastWriteTimeUtc(full).Ticks.ToString(inv) + ":" + File.GetCreationTimeUtc(full).Ticks.ToString(inv);
        }
        catch (IOException) { return ""; }
        catch (UnauthorizedAccessException) { return ""; }
    }

    // P18 W417: SHA-256 of a whole file computed on the device (streaming), so the helper can verify the
    // copy of a very large file (e.g. a 2 GB PDF for "PDF aufteilen") without reading it twice.
    JsonObject Hash(JsonObject op)
    {
        var jail = Jail(S(op, "root"));
        using var fs = jail.OpenRead(S(op, "path"));
        using var sha = SHA256.Create();
        var buf = new byte[4 * 1024 * 1024];
        long size = 0;
        int n;
        while ((n = fs.Read(buf, 0, buf.Length)) > 0) { sha.TransformBlock(buf, 0, n, null, 0); size += n; }
        sha.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
        var o = Ok();
        o["size"] = size;
        o["sha256"] = Convert.ToHexString(sha.Hash!).ToLowerInvariant();
        return o;
    }
    JsonObject Write(JsonObject op)
    {
        var jail = Jail(S(op, "root"));
        var data = Convert.FromBase64String(S(op, "data"));
        if (data.Length > MaxWriteBytes) throw new JailException("DATA_TOO_LARGE", "Too much data in one write; use append in parts.");
        var mode = S(op, "mode"); if (mode.Length == 0) mode = "create";
        if (mode is not ("create" or "overwrite" or "append")) throw new JailException("MODE_INVALID", "mode must be create, overwrite or append.");
        if (mode == "overwrite" && Expected(op) is { Length: > 0 } expect) return WriteExpected(jail, S(op, "path"), data, expect);
        if (B(op, "createDirs")) EnsureDirs(jail, S(op, "path"), parentOnly: true);
        using (var fs = jail.OpenWrite(S(op, "path"), createNew: mode == "create", overwrite: mode == "overwrite", append: mode == "append"))
        {
            fs.Write(data, 0, data.Length);
            fs.Flush(true);
        }
        var o = Ok(); o["written"] = data.Length; return o;
    }

    // P18 W600 (BUG-8083): finish a safe write. "path" = the temporary file, "to" = the final name in the SAME folder,
    // "mode" = create|overwrite, "size" and "sha256" = what the helper sent. Only when both match is the temporary
    // file renamed; otherwise it is removed and nothing appears under the final name.
    JsonObject Commit(JsonObject op)
    {
        var jail = Jail(S(op, "root"));
        jail.RequireWritable();
        var tempRel = S(op, "path");
        var temp = jail.Resolve(tempRel);
        var target = jail.Resolve(S(op, "to"));
        if (!IsTempName(Path.GetFileName(temp))) throw new JailException("TEMP_NAME_INVALID", "Only a temporary write file can be committed.");
        if (!string.Equals(Path.GetDirectoryName(temp), Path.GetDirectoryName(target), StringComparison.Ordinal))
            throw new JailException("TEMP_FOLDER_MISMATCH", "The temporary file must be in the folder of the target.");
        if (IsTempName(Path.GetFileName(target))) throw new JailException("TARGET_INVALID", "The target name is not allowed.");
        var mode = S(op, "mode"); if (mode.Length == 0) mode = "create";
        if (mode is not ("create" or "overwrite")) throw new JailException("MODE_INVALID", "mode must be create or overwrite.");
        var wantSize = L(op, "size", -1);
        var wantHash = S(op, "sha256").ToLowerInvariant();
        if (wantSize < 0 || wantHash.Length != 64) throw new JailException("COMMIT_INVALID", "Size and SHA-256 are required.");
        var expect = mode == "overwrite" ? Expected(op) : "";
        using var hold = jail.HoldParents(target); // P18 W443 (BUG-5060): the folder cannot change meanwhile
        // The temporary file stays open from the check to the rename: nobody else can write, replace or delete it
        // meanwhile (Windows: no write or delete sharing), and the rename goes through this handle, so exactly the
        // checked bytes get the final name.
        using var temph = jail.OpenForCommit(tempRel);
        var hash = HashOf(temph, out var size);
        if (size != wantSize || !string.Equals(hash, wantHash, StringComparison.Ordinal))
        {
            temph.Dispose();
            TryDelete(temp);
            return Fail("TRANSFER_INCOMPLETE", "The file did not arrive completely; nothing was saved under the final name.");
        }
        if (Directory.Exists(target)) { temph.Dispose(); TryDelete(temp); throw new JailException("IS_DIRECTORY", "The target is a folder."); }
        if (expect.Length > 0)
        {
            try { ReplaceExpected(jail, temph, temp, S(op, "to"), target, expect); }
            catch { temph.Dispose(); TryDelete(temp); throw; }
            var done = Ok(); done["written"] = size; return done;
        }
        if (File.Exists(target))
        {
            if (mode == "create") { temph.Dispose(); TryDelete(temp); throw new JailException("TARGET_EXISTS", "The target already exists."); }
            using (var h = jail.OpenRead(S(op, "to"))) { } // an existing target must not be a link
        }
        jail.RenameTo(temph, temp, target, replace: mode == "overwrite");
        var o = Ok(); o["written"] = size; return o;
    }

    /// <summary>Test hook: runs at the named step of a checked replacement ("access", "held", "aside", "back").</summary>
    internal static Action<string, string>? ReplaceStep;

    static string Expected(JsonObject op)
    {
        var want = S(op, "expectSha256").ToLowerInvariant();
        if (want.Length > 0 && (want.Length != 64 || !want.All(Uri.IsHexDigit)))
            throw new JailException("EXPECT_INVALID", "expectSha256 must be a SHA-256 in hex.");
        return want;
    }

    static string HashOf(Microsoft.Win32.SafeHandles.SafeFileHandle handle, out long size)
    {
        size = 0;
        using var sha = SHA256.Create();
        var buf = new byte[4 * 1024 * 1024];
        int n;
        while ((n = RandomAccess.Read(handle, buf, size)) > 0) { sha.TransformBlock(buf, 0, n, null, 0); size += n; }
        sha.TransformFinalBlock(Array.Empty<byte>(), 0, 0);
        return Convert.ToHexString(sha.Hash!).ToLowerInvariant();
    }

    static JailException Changed() =>
        new("TARGET_CHANGED", "The target was changed, moved or deleted meanwhile; it was not replaced.");

    // P18 W856 (BUG-13351): replaces the target only while it still is the version the helper saw.
    // 1. The target is opened without write and delete sharing (a program that has it open for writing: FILE_IN_USE) and
    //    its SHA-256 is compared. 2. The very file that was checked is renamed aside by its handle. 3. The new file gets
    //    the free name, never with "replace": a file a person saved under this name in between stays (TARGET_CHANGED).
    // 4. Only then the old version is removed. When step 3 fails, the old version gets its name back.
    // macOS has no mandatory sharing modes: there the moved file is compared once more after step 2.
    static void ReplaceExpected(PathJail jail, Microsoft.Win32.SafeHandles.SafeFileHandle temph, string temp, string targetRel, string target, string expect)
    {
        Microsoft.Win32.SafeHandles.SafeFileHandle old;
        try { old = jail.OpenForCommit(targetRel); }
        catch (JailException e) when (e.Code == "NOT_FOUND") { throw Changed(); }
        var aside = Path.Combine(Path.GetDirectoryName(target)!,
            ".~redink-" + Convert.ToHexString(RandomNumberGenerator.GetBytes(12)).ToLowerInvariant() + ".part");
        using (old)
        {
            if (HashOf(old, out _) != expect) throw Changed();
            if (File.GetAttributes(target).HasFlag(FileAttributes.ReadOnly))
                throw new JailException("ACCESS_DENIED", "The target is write-protected.");
            KeepAccess(old, target, temph, temp);
            ReplaceStep?.Invoke("held", target);
            try { jail.RenameTo(old, target, aside, replace: false); }
            catch (JailException e) when (e.Code is "COMMIT_CHANGED" or "NOT_FOUND")
            {
                // macOS only: the name already belonged to another file when it was moved aside; that file gets it back
                if (File.Exists(aside)) GiveBack(name => File.Move(aside, name, overwrite: false), target);
                throw Changed();
            }
            try
            {
                ReplaceStep?.Invoke("aside", target);
                if (!OperatingSystem.IsWindows() && HashOf(old, out _) != expect) throw Changed();
                jail.RenameTo(temph, temp, target, replace: false);
            }
            catch (Exception e)
            {
                ReplaceStep?.Invoke("back", target);
                var same = HashOf(old, out _) == expect;
                if (e is JailException { Code: "TARGET_EXISTS" } && same) { jail.DeleteHeld(old); throw Changed(); } // a person's newer file has the name
                GiveBack(name => jail.RenameTo(old, aside, name, replace: false), target);
                if (e is JailException { Code: "TARGET_EXISTS" }) throw Changed();
                throw;
            }
            jail.DeleteHeld(old);
        }
        TryDelete(aside);
    }

    // The new file takes over who may open the old one (Windows: its own permissions, not the inherited ones; macOS: file
    // mode) and the hidden mark. When own permissions cannot be carried over, nothing is replaced: the result must not
    // become readable for more people than the file it replaces.
    static void KeepAccess(Microsoft.Win32.SafeHandles.SafeFileHandle old, string target, Microsoft.Win32.SafeHandles.SafeFileHandle temph, string temp)
    {
        if (!OperatingSystem.IsWindows()) { File.SetUnixFileMode(temph, File.GetUnixFileMode(old)); return; }
        try
        {
            System.Security.AccessControl.FileSecurity was;
            try { ReplaceStep?.Invoke("access", target); was = new FileInfo(target).GetAccessControl(System.Security.AccessControl.AccessControlSections.Access); }
            catch (Exception e) when (e is NotSupportedException or PlatformNotSupportedException) { was = new(); } // no permissions on this volume
            var own = was.GetAccessRules(true, false, typeof(System.Security.Principal.SecurityIdentifier));
            if (own.Count > 0 || was.AreAccessRulesProtected)
            {
                var now = new System.Security.AccessControl.FileSecurity();
                now.SetSecurityDescriptorSddlForm(was.GetSecurityDescriptorSddlForm(System.Security.AccessControl.AccessControlSections.Access),
                    System.Security.AccessControl.AccessControlSections.Access);
                new FileInfo(temp).SetAccessControl(now);
            }
            var marks = File.GetAttributes(target) & (FileAttributes.Hidden | FileAttributes.System);
            if (marks != 0) File.SetAttributes(temp, File.GetAttributes(temp) | marks);
        }
        catch (Exception e) when (e is UnauthorizedAccessException or InvalidOperationException or System.Security.SecurityException)
        {
            throw new JailException("ACCESS_DENIED", "The permissions of the existing file cannot be kept; it was not replaced.");
        }
    }

    // Gives a file that was moved aside its name back; when the name is taken meanwhile, a visible free name next to it.
    static void GiveBack(Action<string> moveTo, string target)
    {
        var stem = Path.Combine(Path.GetDirectoryName(target)!, Path.GetFileNameWithoutExtension(target));
        for (int i = 0; i <= 50; i++)
        {
            var name = i == 0 ? target : stem + " (" + i.ToString(System.Globalization.CultureInfo.InvariantCulture) + ")" + Path.GetExtension(target);
            try { moveTo(name); return; }
            catch (Exception e) when (e is IOException or UnauthorizedAccessException or JailException)
            {
                if (!File.Exists(name)) return; // not a taken name: trying other names does not help
            }
        }
    }

    // The same check for a direct write: the file is opened exclusively, compared, and only then emptied on this handle.
    static JsonObject WriteExpected(PathJail jail, string rel, byte[] data, string expect)
    {
        FileStream fs;
        try { fs = jail.OpenWriteHeld(rel); }
        catch (JailException e) when (e.Code is "NOT_FOUND" or "PARENT_MISSING") { throw Changed(); }
        using (fs)
        {
            if (HashOf(fs.SafeFileHandle, out _) != expect) throw Changed();
            fs.SetLength(0);
            fs.Seek(0, SeekOrigin.Begin);
            fs.Write(data, 0, data.Length);
            fs.Flush(true);
        }
        var o = Ok(); o["written"] = data.Length; return o;
    }

    // P18 W600 (BUG-8083): removes one temporary write file (after a broken transfer). Never touches other files.
    JsonObject Discard(JsonObject op)
    {
        var jail = Jail(S(op, "root"));
        jail.RequireWritable();
        var full = jail.Resolve(S(op, "path"));
        if (!IsTempName(Path.GetFileName(full))) throw new JailException("TEMP_NAME_INVALID", "Only a temporary write file can be discarded.");
        using var hold = jail.HoldParents(full);
        if (File.Exists(full))
        {
            using (var h = jail.OpenRead(S(op, "path"))) { } // verifies the handle (no link)
            File.Delete(full);
        }
        return Ok();
    }

    static void TryDelete(string full)
    {
        try { if (File.Exists(full)) File.Delete(full); } catch (IOException) { } catch (UnauthorizedAccessException) { }
    }

    static void EnsureDirs(PathJail jail, string relative, bool parentOnly)
    {
        jail.RequireWritable();
        var comps = PathJail.SplitRelative(relative, OperatingSystem.IsWindows());
        var count = parentOnly ? comps.Length - 1 : comps.Length;
        for (int i = 1; i <= count; i++)
        {
            var rel = string.Join('/', comps.Take(i));
            var full = jail.Resolve(rel);
            using var hold = jail.HoldParents(full); // P18 W443 (BUG-5060): the parents cannot change meanwhile
            if (File.Exists(full)) throw new JailException("NOT_A_DIRECTORY", "A file with this name exists.");
            if (!Directory.Exists(full)) Directory.CreateDirectory(full);
            jail.VerifyDirectory(full);
        }
    }

    JsonObject Mkdir(JsonObject op)
    {
        var jail = Jail(S(op, "root"));
        EnsureDirs(jail, S(op, "path"), parentOnly: false);
        return Ok();
    }

    JsonObject MoveOrCopy(JsonObject op, bool move)
    {
        var src = Jail(S(op, "root"));
        var dstRootId = S(op, "toRoot"); if (dstRootId.Length == 0) dstRootId = S(op, "root");
        var dst = Jail(dstRootId);
        if (move) src.RequireWritable();
        dst.RequireWritable();
        var from = src.Resolve(S(op, "from"));
        var to = dst.Resolve(S(op, "to"));
        if (src.Resolve("") == from) throw new JailException("ROOT_PROTECTED", "The released folder itself cannot be moved.");
        var overwrite = B(op, "overwrite");
        var toParent = Path.GetDirectoryName(to)!;
        if (!Directory.Exists(toParent)) throw new JailException("PARENT_MISSING", "The target folder does not exist.");
        // P18 W443 (BUG-5060): source and target folders stay held (no rename or junction swap) during the operation.
        using var holdFrom = src.HoldParents(from);
        using var holdTo = dst.HoldParents(to);
        dst.VerifyDirectory(toParent);
        if (Directory.Exists(from))
        {
            src.VerifyDirectory(from);
            AssertNoLinksBelow(from);
            if (Directory.Exists(to) || File.Exists(to)) throw new JailException("TARGET_EXISTS", "The target already exists.");
            if (move) Directory.Move(from, to);
            else CopyTree(src, dst, from, to);
        }
        else
        {
            using (var h = src.OpenRead(S(op, "from"))) { } // verifies the source handle
            if (Directory.Exists(to)) throw new JailException("IS_DIRECTORY", "The target is a folder.");
            if (File.Exists(to) && !overwrite) throw new JailException("TARGET_EXISTS", "The target already exists.");
            if (move) File.Move(from, to, overwrite);
            else
            {
                using var input = src.OpenRead(S(op, "from"));
                using var output = dst.OpenWrite(dst.RelativeOf(to), createNew: !overwrite, overwrite: overwrite, append: false);
                input.CopyTo(output);
            }
        }
        return Ok();
    }

    static void CopyTree(PathJail src, PathJail dst, string from, string to)
    {
        Directory.CreateDirectory(to);
        dst.VerifyDirectory(to);
        int count = 0;
        foreach (var fi in new DirectoryInfo(from).EnumerateFileSystemInfos("*", SearchOption.AllDirectories))
        {
            if (++count > MaxDeleteEntries) throw new JailException("TOO_MANY_ENTRIES", "The folder is too large to copy in one step.");
            var rel = Path.GetRelativePath(from, fi.FullName);
            var target = Path.Combine(to, rel);
            if (fi is DirectoryInfo) { Directory.CreateDirectory(target); dst.VerifyDirectory(target); continue; }
            using var input = src.OpenRead(src.RelativeOf(fi.FullName));
            using var output = dst.OpenWrite(dst.RelativeOf(target), createNew: true, overwrite: false, append: false);
            input.CopyTo(output);
        }
    }

    static void AssertNoLinksBelow(string dir)
    {
        int count = 0;
        foreach (var fi in new DirectoryInfo(dir).EnumerateFileSystemInfos("*", new EnumerationOptions { RecurseSubdirectories = true, AttributesToSkip = 0, IgnoreInaccessible = false }))
        {
            if (++count > MaxDeleteEntries) throw new JailException("TOO_MANY_ENTRIES", "The folder contains too many entries for one step.");
            if (fi.Attributes.HasFlag(FileAttributes.ReparsePoint) || fi.LinkTarget != null)
                throw new JailException("PATH_LINK", "The folder contains links or junctions; this operation is refused.");
        }
    }

    JsonObject Delete(JsonObject op)
    {
        var jail = Jail(S(op, "root"));
        jail.RequireWritable();
        var full = jail.Resolve(S(op, "path"));
        if (string.Equals(full, jail.RootFinal, StringComparison.Ordinal)) throw new JailException("ROOT_PROTECTED", "The released folder itself cannot be deleted.");
        using var hold = jail.HoldParents(full); // P18 W443 (BUG-5060)
        if (Directory.Exists(full))
        {
            jail.VerifyDirectory(full);
            var recursive = B(op, "recursive");
            if (!recursive && Directory.EnumerateFileSystemEntries(full).Any()) throw new JailException("FOLDER_NOT_EMPTY", "The folder is not empty.");
            AssertNoLinksBelow(full);
            Directory.Delete(full, recursive);
        }
        else
        {
            using (var h = jail.OpenRead(S(op, "path"))) { }
            File.Delete(full);
        }
        return Ok();
    }
}

/// <summary>Simple glob: * and ? on one name; "*.pdf;*.docx" for several patterns.</summary>
public static class Glob
{
    public static bool Match(string patterns, string name)
    {
        foreach (var p in patterns.Split(';', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
            if (MatchOne(p, name)) return true;
        return false;
    }

    static bool MatchOne(string p, string s)
    {
        int pi = 0, si = 0, star = -1, mark = 0;
        while (si < s.Length)
        {
            if (pi < p.Length && (p[pi] == '?' || char.ToLowerInvariant(p[pi]) == char.ToLowerInvariant(s[si]))) { pi++; si++; }
            else if (pi < p.Length && p[pi] == '*') { star = pi++; mark = si; }
            else if (star >= 0) { pi = star + 1; si = ++mark; }
            else return false;
        }
        while (pi < p.Length && p[pi] == '*') pi++;
        return pi == p.Length;
    }
}
