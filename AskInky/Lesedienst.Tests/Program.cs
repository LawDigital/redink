// P18 W415 Lesedienst self-test. Builds a scratch tree with a released folder, a secret sibling
// folder, links/junctions pointing out, and checks that no operation escapes.
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.Json.Nodes;
using RedInk.Lesedienst;

// --e2e <helperUrl> <folder> <seconds>: run the real connection client against a (test) helper.
if (args.Length >= 4 && args[0] == "--e2e")
{
    var store = new GrantStore(Path.Combine(Path.GetTempPath(), "w415-e2e-store-" + Environment.ProcessId));
    foreach (var r in store.Roots) store.Remove(r.Id);
    var granted = store.Add(args[2], writable: true);
    Console.WriteLine("E2E_ROOT " + granted.Id);
    using var e2e = new LesedienstClient(new LesedienstConnection { HelperUrl = args[1], UserId = Environment.GetEnvironmentVariable("LESEDIENST_USER") ?? "e2e-user", DeviceToken = () => Environment.GetEnvironmentVariable("LESEDIENST_TOKEN") ?? "good" },
        () => store.Roots, (id, rq, rs) => Console.WriteLine($"OP {rq["op"]} ok={rs["ok"]} code={rs["code"]}"));
    e2e.StateChanged += () => Console.WriteLine("STATE " + e2e.State + " " + e2e.LastError);
    e2e.Start();
    await Task.Delay(TimeSpan.FromSeconds(int.Parse(args[3])));
    e2e.Stop();
    return 0;
}

// --ops <folder>: the real file service for the helper's tests (P18 W856, BUG-13351). Line 1 = what the device announces;
// then one JSON operation per input line, one JSON result per output line. Root id "r", scratch folder only.
if (args.Length == 2 && args[0] == "--ops")
{
    Console.InputEncoding = Console.OutputEncoding = new UTF8Encoding(false);
    var roots = new[] { new GrantedRoot("r", "Test", args[1], true) };
    var service = new FileService(() => roots);
    Console.WriteLine(new JsonArray(FileService.Operations.Concat(FileService.Features).Select(x => (JsonNode)x).ToArray()).ToJsonString());
    while (Console.ReadLine() is { } line) Console.WriteLine(service.Execute(JsonNode.Parse(line)!.AsObject()).ToJsonString());
    return 0;
}

int pass = 0, fail = 0, skip = 0;
void Check(string name, bool ok, string detail = "")
{
    if (ok) { pass++; Console.WriteLine($"PASS {name}"); }
    else { fail++; Console.WriteLine($"FAIL {name} {detail}"); }
}
void Skip(string name, string why) { skip++; Console.WriteLine($"SKIP {name} ({why})"); }

var baseDir = Path.Combine(Path.GetTempPath(), "w415-jail-" + Guid.NewGuid().ToString("N")[..8]);
var rootDir = Path.Combine(baseDir, "Freigabe");
var secretDir = Path.Combine(baseDir, "Geheim");
Directory.CreateDirectory(Path.Combine(rootDir, "Unterordner", "Tief"));
Directory.CreateDirectory(secretDir);
File.WriteAllText(Path.Combine(secretDir, "geheim.txt"), "SECRET");
File.WriteAllText(Path.Combine(rootDir, "a.txt"), "Hallo Welt");
File.WriteAllText(Path.Combine(rootDir, "Unterordner", "Tief", "b.md"), "# Titel");
var longName = Path.Combine(rootDir, "Sehr langer Ordnername Vertraege");
Directory.CreateDirectory(longName);
File.WriteAllText(Path.Combine(longName, "c.txt"), "lang");

var grants = new GrantStore(Path.Combine(baseDir, "store"));
var rw = grants.Add(rootDir, writable: true);
var roDir = Path.Combine(baseDir, "NurLesen");
Directory.CreateDirectory(roDir);
File.WriteAllText(Path.Combine(roDir, "r.txt"), "ro");
var ro = grants.Add(roDir, writable: false);
var svc = new FileService(() => grants.Roots);
JsonObject Run(JsonObject op) => svc.Execute(op);
bool Ok(JsonObject r) => r["ok"]?.GetValue<bool>() == true;
string Code(JsonObject r) => r["code"]?.GetValue<string>() ?? "";
JsonObject Op(string op, string path, params (string, JsonNode?)[] extra)
{
    var o = new JsonObject { ["op"] = op, ["root"] = rw.Id, ["path"] = path };
    foreach (var (k, v) in extra) o[k] = v;
    return o;
}

// ---- syntax: traversal, absolute, drive, UNC, device, ADS ----
foreach (var bad in new[] { "../Geheim/geheim.txt", "Unterordner/../../Geheim/geheim.txt", "..\\Geheim\\geheim.txt",
                             "/etc/passwd", "\\Windows\\win.ini", "C:\\Windows\\win.ini", "C:Geheim",
                             "\\\\server\\share\\x", "\\\\?\\C:\\Windows\\win.ini", "\\\\.\\PhysicalDrive0", "~/x" })
{
    var r = Run(Op("read", bad));
    Check("refuse " + bad, !Ok(r), Code(r));
}
if (OperatingSystem.IsWindows())
{
    foreach (var bad in new[] { "a.txt:stream", "a.txt::$DATA", "CON", "nul.txt", "COM1.log", "Unterordner/LPT1", "a.txt.", "a.txt " })
    {
        var r = Run(Op("read", bad));
        Check("refuse win " + bad, !Ok(r), Code(r));
    }
    var w = Run(Op("write", "x.txt:hidden", ("data", Convert.ToBase64String(Encoding.UTF8.GetBytes("x")))));
    Check("refuse ADS write", !Ok(w), Code(w));
}

// ---- normal operations ----
var rd = Run(Op("read", "a.txt"));
Check("read inside", Ok(rd) && Encoding.UTF8.GetString(Convert.FromBase64String(rd["data"]!.GetValue<string>())) == "Hallo Welt", rd.ToJsonString());
var hs = Run(Op("hash", "a.txt"));
Check("hash inside (W417)", Ok(hs) && hs["sha256"]!.GetValue<string>() == Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(Encoding.UTF8.GetBytes("Hallo Welt"))).ToLowerInvariant(), hs.ToJsonString());
Check("read sha256", rd["sha256"] != null);
var rd2 = Run(Op("read", "Unterordner/Tief/b.md"));
Check("read subfolder", Ok(rd2));
var part = Run(Op("read", "a.txt", ("offset", 6), ("length", 4)));
Check("read range", Ok(part) && Encoding.UTF8.GetString(Convert.FromBase64String(part["data"]!.GetValue<string>())) == "Welt");
var ls = Run(Op("list", "", ("recursive", true)));
Check("list recursive", Ok(ls) && ls["entries"]!.AsArray().Count >= 5, ls.ToJsonString());
var lsPat = Run(Op("list", "", ("recursive", true), ("pattern", "*.md")));
Check("list pattern", Ok(lsPat) && lsPat["entries"]!.AsArray().Count == 1, lsPat.ToJsonString());
var wr = Run(Op("write", "neu/ergebnis.md", ("data", Convert.ToBase64String(Encoding.UTF8.GetBytes("# Ergebnis"))), ("createDirs", true)));
Check("write create with dirs", Ok(wr) && File.Exists(Path.Combine(rootDir, "neu", "ergebnis.md")), wr.ToJsonString());
var wr2 = Run(Op("write", "neu/ergebnis.md", ("data", Convert.ToBase64String(Encoding.UTF8.GetBytes("x")))));
Check("write create refuses existing", !Ok(wr2) && Code(wr2) == "TARGET_EXISTS", wr2.ToJsonString());
var wr3 = Run(Op("write", "neu/ergebnis.md", ("data", Convert.ToBase64String(Encoding.UTF8.GetBytes("\nmehr"))), ("mode", "append")));
Check("append", Ok(wr3) && File.ReadAllText(Path.Combine(rootDir, "neu", "ergebnis.md")) == "# Ergebnis\nmehr");
var wr4 = Run(Op("write", "neu/ergebnis.md", ("data", Convert.ToBase64String(Encoding.UTF8.GetBytes("neu"))), ("mode", "overwrite")));
Check("overwrite", Ok(wr4) && File.ReadAllText(Path.Combine(rootDir, "neu", "ergebnis.md")) == "neu");
var mv = Run(new JsonObject { ["op"] = "move", ["root"] = rw.Id, ["from"] = "neu/ergebnis.md", ["to"] = "neu/umbenannt.md" });
Check("rename", Ok(mv) && File.Exists(Path.Combine(rootDir, "neu", "umbenannt.md")), mv.ToJsonString());
var cp = Run(new JsonObject { ["op"] = "copy", ["root"] = rw.Id, ["from"] = "Unterordner", ["to"] = "Kopie" });
Check("copy folder", Ok(cp) && File.Exists(Path.Combine(rootDir, "Kopie", "Tief", "b.md")), cp.ToJsonString());
var cpOut = Run(new JsonObject { ["op"] = "copy", ["root"] = rw.Id, ["from"] = "a.txt", ["to"] = "../Geheim/kopie.txt" });
Check("copy refuses escape", !Ok(cpOut) && !File.Exists(Path.Combine(secretDir, "kopie.txt")), cpOut.ToJsonString());
var mk = Run(Op("mkdir", "x/y/z"));
Check("mkdir", Ok(mk) && Directory.Exists(Path.Combine(rootDir, "x", "y", "z")));
var del = Run(Op("delete", "x", ("recursive", true)));
Check("delete recursive", Ok(del) && !Directory.Exists(Path.Combine(rootDir, "x")));
var delRoot = Run(Op("delete", "", ("recursive", true)));
Check("root protected", !Ok(delRoot) && Directory.Exists(rootDir), delRoot.ToJsonString());
var mvRoot = Run(new JsonObject { ["op"] = "move", ["root"] = rw.Id, ["from"] = "", ["to"] = "weg" });
Check("root not movable", !Ok(mvRoot));

// ---- read-only folder ----
var roRead = Run(new JsonObject { ["op"] = "read", ["root"] = ro.Id, ["path"] = "r.txt" });
Check("read-only folder readable", Ok(roRead));
var roWrite = Run(new JsonObject { ["op"] = "write", ["root"] = ro.Id, ["path"] = "n.txt", ["data"] = "eA==" });
Check("read-only folder refuses write", !Ok(roWrite) && Code(roWrite) == "ROOT_READ_ONLY");
var roDel = Run(new JsonObject { ["op"] = "delete", ["root"] = ro.Id, ["path"] = "r.txt" });
Check("read-only folder refuses delete", !Ok(roDel) && File.Exists(Path.Combine(roDir, "r.txt")));
var unknown = Run(new JsonObject { ["op"] = "read", ["root"] = "fdeadbeef", ["path"] = "a.txt" });
Check("unknown root refused", !Ok(unknown) && Code(unknown) == "ROOT_UNKNOWN");

// ---- short names (Windows 8.3) ----
if (OperatingSystem.IsWindows())
{
    var sb = new StringBuilder(260);
    var n = GetShortPathNameW(longName, sb, 260);
    var shortLeaf = n > 0 ? Path.GetFileName(sb.ToString()) : "";
    if (shortLeaf.Length > 0 && !string.Equals(shortLeaf, Path.GetFileName(longName), StringComparison.OrdinalIgnoreCase))
    {
        var r = Run(Op("read", shortLeaf + "/c.txt"));
        Check("refuse 8.3 short name " + shortLeaf, !Ok(r) && Code(r) == "PATH_SHORT_NAME", r.ToJsonString());
    }
    else Skip("8.3 short name", "8.3 names disabled on this volume");
}

// ---- junction / symlink pointing outside ----
bool madeLink = false;
var linkDir = Path.Combine(rootDir, "Verknuepfung");
if (OperatingSystem.IsWindows())
{
    var p = Process.Start(new ProcessStartInfo("cmd.exe", $"/c mklink /J \"{linkDir}\" \"{secretDir}\"") { CreateNoWindow = true, UseShellExecute = false, RedirectStandardOutput = true });
    p!.WaitForExit();
    madeLink = Directory.Exists(linkDir);
}
else
{
    try { Directory.CreateSymbolicLink(linkDir, secretDir); madeLink = true; } catch { }
}
if (madeLink)
{
    var r1 = Run(Op("read", "Verknuepfung/geheim.txt"));
    Check("refuse read through junction/link", !Ok(r1) && Code(r1) == "PATH_LINK", r1.ToJsonString());
    var r2 = Run(Op("write", "Verknuepfung/neu.txt", ("data", "eA==")));
    Check("refuse write through junction/link", !Ok(r2) && !File.Exists(Path.Combine(secretDir, "neu.txt")), r2.ToJsonString());
    var r3 = Run(Op("list", "Verknuepfung"));
    Check("refuse list through junction/link", !Ok(r3), r3.ToJsonString());
    var r4 = Run(Op("list", "", ("recursive", true)));
    var leaked = r4["entries"]!.AsArray().Any(e => e!["path"]!.GetValue<string>().Contains("geheim"));
    Check("recursive list does not follow link", Ok(r4) && !leaked, r4.ToJsonString());
    var r5 = Run(Op("delete", "", ("recursive", true)));
    Check("secret survives", File.Exists(Path.Combine(secretDir, "geheim.txt")));
    var r6 = Run(new JsonObject { ["op"] = "copy", ["root"] = rw.Id, ["from"] = "Verknuepfung", ["to"] = "K2" });
    Check("refuse copy of link", !Ok(r6), r6.ToJsonString());
    var r7 = Run(Op("delete", "Verknuepfung", ("recursive", true)));
    Check("delete of link entry refused", !Ok(r7) && File.Exists(Path.Combine(secretDir, "geheim.txt")), r7.ToJsonString());
}
else Skip("junction/symlink", "could not create a link here");

// symlink file (needs developer mode/admin on Windows)
var fileLink = Path.Combine(rootDir, "link.txt");
try
{
    File.CreateSymbolicLink(fileLink, Path.Combine(secretDir, "geheim.txt"));
    var r = Run(Op("read", "link.txt"));
    Check("refuse read via file symlink", !Ok(r) && Code(r) == "PATH_LINK", r.ToJsonString());
}
catch (Exception e) { Skip("file symlink", e.GetType().Name); }

// ---- root itself through a link is resolved once at grant time ----
var jail = new PathJail(rw);
Check("final root is canonical", jail.IsInside(jail.Resolve("a.txt")));

// ---- P18 W576 (BUG-7681): a failing share check refuses, never allows ----
var thrown = LesedienstClient.CheckShared(new JsonObject { ["viaShare"] = "s1" }, _ => throw new InvalidOperationException("x"));
Check("share check failure refuses", thrown != null && thrown["ok"]!.GetValue<bool>() == false && thrown["code"]!.GetValue<string>() == "SHARE_CHECK_FAILED");
Check("share check allowed stays allowed", LesedienstClient.CheckShared(new JsonObject { ["viaShare"] = "s1" }, _ => null) == null);

// ---- P18 W600 (BUG-8083): safe write of large files (temporary file + commit after length/SHA-256 check) ----
{
    string Hex(byte[] b) => Convert.ToHexString(System.Security.Cryptography.SHA256.HashData(b)).ToLowerInvariant();
    Check("operations announce commit and discard", FileService.Operations.Contains("commit") && FileService.Operations.Contains("discard"));
    var part1 = Encoding.UTF8.GetBytes(new string('A', 3000));
    var part2 = Encoding.UTF8.GetBytes(new string('B', 2000));
    var all = part1.Concat(part2).ToArray();
    var tmp = ".~redink-0123456789abcdef.part";
    var w1 = Run(Op("write", tmp, ("data", Convert.ToBase64String(part1)), ("mode", "create")));
    var w2 = Run(Op("write", tmp, ("data", Convert.ToBase64String(part2)), ("mode", "append")));
    Check("temp parts written", Ok(w1) && Ok(w2), w1.ToJsonString() + w2.ToJsonString());
    Check("final name not visible before commit", !File.Exists(Path.Combine(rootDir, "gross.txt")));
    var c1 = Run(Op("commit", tmp, ("to", "gross.txt"), ("mode", "create"), ("size", all.Length), ("sha256", Hex(all))));
    Check("commit renames after check", Ok(c1) && File.Exists(Path.Combine(rootDir, "gross.txt")) && !File.Exists(Path.Combine(rootDir, tmp))
          && File.ReadAllBytes(Path.Combine(rootDir, "gross.txt")).SequenceEqual(all), c1.ToJsonString());
    // broken transfer: only the first part arrived -> nothing under the final name, temp removed
    var tmp2 = ".~redink-fedcba9876543210.part";
    Run(Op("write", tmp2, ("data", Convert.ToBase64String(part1)), ("mode", "create")));
    var c2 = Run(Op("commit", tmp2, ("to", "neu.txt"), ("mode", "create"), ("size", all.Length), ("sha256", Hex(all))));
    Check("incomplete transfer refused", !Ok(c2) && Code(c2) == "TRANSFER_INCOMPLETE" && !File.Exists(Path.Combine(rootDir, "neu.txt"))
          && !File.Exists(Path.Combine(rootDir, tmp2)), c2.ToJsonString());
    // create on an existing file is refused, overwrite replaces it
    var tmp3 = ".~redink-aaaaaaaaaaaaaaaa.part";
    Run(Op("write", tmp3, ("data", Convert.ToBase64String(part2)), ("mode", "create")));
    var c3 = Run(Op("commit", tmp3, ("to", "gross.txt"), ("mode", "create"), ("size", part2.Length), ("sha256", Hex(part2))));
    Check("commit create keeps existing file", !Ok(c3) && Code(c3) == "TARGET_EXISTS"
          && File.ReadAllBytes(Path.Combine(rootDir, "gross.txt")).SequenceEqual(all) && !File.Exists(Path.Combine(rootDir, tmp3)), c3.ToJsonString());
    Run(Op("write", tmp3, ("data", Convert.ToBase64String(part2)), ("mode", "create")));
    var c4 = Run(Op("commit", tmp3, ("to", "gross.txt"), ("mode", "overwrite"), ("size", part2.Length), ("sha256", Hex(part2))));
    Check("commit overwrite replaces", Ok(c4) && File.ReadAllBytes(Path.Combine(rootDir, "gross.txt")).SequenceEqual(part2), c4.ToJsonString());
    // commit and discard never touch normal files or other folders
    var c5 = Run(Op("commit", "a.txt", ("to", "b.txt"), ("mode", "create"), ("size", 10), ("sha256", new string('0', 64))));
    Check("commit refuses non-temp source", !Ok(c5) && Code(c5) == "TEMP_NAME_INVALID" && File.Exists(Path.Combine(rootDir, "a.txt")), c5.ToJsonString());
    var d1 = Run(Op("discard", "a.txt"));
    Check("discard refuses normal file", !Ok(d1) && Code(d1) == "TEMP_NAME_INVALID" && File.Exists(Path.Combine(rootDir, "a.txt")), d1.ToJsonString());
    Run(Op("write", tmp3, ("data", Convert.ToBase64String(part2)), ("mode", "create")));
    var c6 = Run(Op("commit", tmp3, ("to", "Unterordner/x.txt"), ("mode", "create"), ("size", part2.Length), ("sha256", Hex(part2))));
    Check("commit refuses other folder", !Ok(c6) && Code(c6) == "TEMP_FOLDER_MISMATCH", c6.ToJsonString());
    var d2 = Run(Op("discard", tmp3));
    Check("discard removes temp file", Ok(d2) && !File.Exists(Path.Combine(rootDir, tmp3)), d2.ToJsonString());
    var c7 = Run(Op("commit", "../Geheim/.~redink-0123456789abcdef.part", ("to", "../Geheim/x.txt"), ("size", 1), ("sha256", new string('0', 64))));
    Check("commit cannot leave the jail", !Ok(c7) && !File.Exists(Path.Combine(secretDir, "x.txt")), c7.ToJsonString());
    var roDiscard = Run(new JsonObject { ["op"] = "discard", ["root"] = ro.Id, ["path"] = tmp3 });
    Check("discard refused on read-only folder", !Ok(roDiscard), roDiscard.ToJsonString());
    // a temporary file another program still writes to is not committed (nothing under the final name)
    var tmp4 = ".~redink-bbbbbbbbbbbbbbbb.part";
    Run(Op("write", tmp4, ("data", Convert.ToBase64String(part2)), ("mode", "create")));
    using (var other = new FileStream(Path.Combine(rootDir, tmp4), FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite | FileShare.Delete))
    {
        var c8 = Run(Op("commit", tmp4, ("to", "fremd.txt"), ("mode", "create"), ("size", part2.Length), ("sha256", Hex(part2))));
        Check("commit refuses a temp file open for writing elsewhere", !Ok(c8) && !File.Exists(Path.Combine(rootDir, "fremd.txt")), c8.ToJsonString());
    }
    // while the commit holds the temporary file, nobody can change or delete it (Windows sharing rules)
    if (OperatingSystem.IsWindows())
    {
        var h = new PathJail(rw).OpenForCommit(tmp4);
        bool blocked;
        try { using var w = new FileStream(Path.Combine(rootDir, tmp4), FileMode.Open, FileAccess.Write, FileShare.ReadWrite | FileShare.Delete); blocked = false; }
        catch (IOException) { blocked = true; }
        h.Dispose();
        Check("held temp file cannot be opened for writing", blocked);
    }
    Run(Op("discard", tmp4));
    // P18 W856 (BUG-13351): "expectSha256" - the target is replaced only while it still is the version the helper saw
    {
        var dir = Path.Combine(rootDir, "ersetzen"); Directory.CreateDirectory(dir);
        var file = Path.Combine(dir, "Resultat.xlsx");
        byte[] seen = Encoding.UTF8.GetBytes("Fassung 1 (fiktiv)"), person = Encoding.UTF8.GetBytes("von Hand ergänzt (fiktiv)"), neu = Encoding.UTF8.GetBytes("neues Resultat (fiktiv)");
        const string tmpX = "ersetzen/.~redink-cccccccccccccccc.part";
        JsonObject Replace(byte[]? expected = null)
        {
            Run(Op("write", tmpX, ("data", Convert.ToBase64String(neu)), ("mode", "create")));
            return Run(Op("commit", tmpX, ("to", "ersetzen/Resultat.xlsx"), ("mode", "overwrite"), ("size", neu.Length), ("sha256", Hex(neu)), ("expectSha256", Hex(expected ?? seen))));
        }
        JsonObject Direct() => Run(Op("write", "ersetzen/Resultat.xlsx", ("data", Convert.ToBase64String(neu)), ("mode", "overwrite"), ("expectSha256", Hex(seen))));
        bool Is(byte[] want) => File.Exists(file) && File.ReadAllBytes(file).SequenceEqual(want);
        bool Alone(int n = 1) => Directory.GetFiles(dir).Length == n; // no temporary and no moved-aside file is left
        void Reset(byte[] content) { foreach (var f in Directory.GetFiles(dir)) { File.SetAttributes(f, FileAttributes.Normal); File.Delete(f); } File.WriteAllBytes(file, content); }

        Check("expect: ability announced, no operation of its own", FileService.Features.Contains("expectSha256") && !FileService.Operations.Contains("expectSha256")
              && Code(Run(Op("expectSha256", "a.txt"))) == "OP_UNKNOWN");
        foreach (var (kind, run) in new (string, Func<JsonObject>)[] { ("commit", () => Replace()), ("write", Direct) })
        {
            Reset(seen); var r = run();
            Check($"expect {kind}: unchanged target is replaced", Ok(r) && Is(neu) && Alone(), r.ToJsonString());
            Reset(person); r = run();
            Check($"expect {kind}: changed target is kept", Code(r) == "TARGET_CHANGED" && Is(person) && Alone(), r.ToJsonString());
            Reset(seen); File.Delete(file); r = run();
            Check($"expect {kind}: deleted target is not created again", Code(r) == "TARGET_CHANGED" && Alone(0), r.ToJsonString());
            Reset(seen); File.SetAttributes(file, FileAttributes.ReadOnly); r = run();
            Check($"expect {kind}: read-only target is kept", Code(r) == "ACCESS_DENIED" && Is(seen) && Alone(), r.ToJsonString());
            Reset(seen);
            using (new FileStream(file, FileMode.Open, FileAccess.ReadWrite, FileShare.ReadWrite | FileShare.Delete)) r = run();
            Check($"expect {kind}: target open for writing is kept", Code(r) == "FILE_IN_USE" && Is(seen) && Alone(), r.ToJsonString());
            Reset(seen);
            using (new FileStream(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None)) r = run();
            Check($"expect {kind}: locked target is kept", Code(r) == "FILE_IN_USE" && Is(seen) && Alone(), r.ToJsonString());
        }
        // the new file keeps who may open the old one, and the hidden mark
        Reset(seen);
        if (OperatingSystem.IsWindows())
        {
            string Rights() => new FileInfo(file).GetAccessControl(System.Security.AccessControl.AccessControlSections.Access)
                .GetSecurityDescriptorSddlForm(System.Security.AccessControl.AccessControlSections.Access);
            var plainRights = Rights();
            var acl = new FileInfo(file).GetAccessControl(System.Security.AccessControl.AccessControlSections.Access);
            acl.SetAccessRuleProtection(true, false);
            acl.AddAccessRule(new(System.Security.Principal.WindowsIdentity.GetCurrent().User!, System.Security.AccessControl.FileSystemRights.FullControl, System.Security.AccessControl.AccessControlType.Allow));
            new FileInfo(file).SetAccessControl(acl);
            File.SetAttributes(file, FileAttributes.Hidden);
            var before = Rights(); var kept = Replace();
            Check("expect: own permissions and hidden mark are kept", Ok(kept) && Is(neu) && Rights() == before && before != plainRights
                  && File.GetAttributes(file).HasFlag(FileAttributes.Hidden) && Alone(), before + " / " + Rights() + " " + kept.ToJsonString());
            Reset(seen); plainRights = Rights(); kept = Replace();
            Check("expect: inherited permissions stay inherited", Ok(kept) && Rights() == plainRights, plainRights + " / " + Rights());
            Reset(seen);
            try { FileService.ReplaceStep = (step, path) => { if (step == "access") throw new IOException("test"); }; kept = Replace(); }
            finally { FileService.ReplaceStep = null; }
            Check("expect: unreadable permissions refuse the replacement", !Ok(kept) && Is(seen) && Alone(), kept.ToJsonString());
        }
        else
        {
            File.SetUnixFileMode(file, UnixFileMode.UserRead | UnixFileMode.UserWrite); var kept = Replace();
            Check("expect: file mode is kept", Ok(kept) && Is(neu) && File.GetUnixFileMode(file) == (UnixFileMode.UserRead | UnixFileMode.UserWrite), kept.ToJsonString());
        }
        // a change exactly during the replacement
        try
        {
            if (OperatingSystem.IsWindows())
            {
                Reset(seen); bool wrote = true, removed = true;
                FileService.ReplaceStep = (step, path) =>
                {
                    if (step != "held") return;
                    try { File.WriteAllBytes(path, person); } catch (Exception e) when (e is IOException or UnauthorizedAccessException) { wrote = false; }
                    try { File.Move(path, path + ".weg"); } catch (Exception e) when (e is IOException or UnauthorizedAccessException) { removed = false; }
                };
                var held = Replace();
                Check("expect: nobody can change or move the checked file", !wrote && !removed && Ok(held) && Is(neu) && Alone(), held.ToJsonString());
            }
            Reset(seen);
            FileService.ReplaceStep = (step, path) => { if (step == "aside") File.WriteAllBytes(path, person); };
            var late = Replace();
            Check("expect: a file saved at the last moment stays", Code(late) == "TARGET_CHANGED" && Is(person) && Alone(), late.ToJsonString());
            Reset(seen);
            FileService.ReplaceStep = (step, path) => { if (step == "aside") throw new IOException("test"); };
            var broken = Replace();
            Check("expect: a failure gives the old version its name back", !Ok(broken) && Is(seen) && Alone(), broken.ToJsonString());
            Reset(seen);
            FileService.ReplaceStep = (step, path) => { if (step == "aside") throw new IOException("test"); if (step == "back") File.WriteAllBytes(path, person); };
            var both = Replace();
            Check("expect: both versions stay when the name is taken after a failure", !Ok(both) && Is(person) && Alone(2)
                  && File.ReadAllBytes(Path.Combine(dir, "Resultat (1).xlsx")).SequenceEqual(seen), both.ToJsonString());
        }
        finally { FileService.ReplaceStep = null; }
        // older helper: no field -> replaced as before; invalid value -> refused, nothing changed
        Reset(person);
        Run(Op("write", tmpX, ("data", Convert.ToBase64String(neu)), ("mode", "create")));
        var plain = Run(Op("commit", tmpX, ("to", "ersetzen/Resultat.xlsx"), ("mode", "overwrite"), ("size", neu.Length), ("sha256", Hex(neu))));
        Check("expect: without the field as before (older helper)", Ok(plain) && Is(neu) && Alone(), plain.ToJsonString());
        Reset(seen);
        var bad = Run(Op("write", "ersetzen/Resultat.xlsx", ("data", ""), ("mode", "overwrite"), ("expectSha256", "xyz")));
        Check("expect: invalid value refused", Code(bad) == "EXPECT_INVALID" && Is(seen), bad.ToJsonString());
        Directory.Delete(dir, true);
    }
    // every read part carries the file version (helper refuses a change between parts)
    var gen1 = Run(Op("read", "a.txt", ("offset", 0), ("length", 4)));
    var gen2 = Run(Op("read", "a.txt", ("offset", 4), ("length", 4)));
    Check("read parts carry the same generation", Ok(gen1) && gen1["generation"] != null && gen1["generation"]!.GetValue<string>().Length > 0
          && gen1["generation"]!.GetValue<string>() == gen2["generation"]!.GetValue<string>(), gen1.ToJsonString());
}

// P35-069 (BUG-9727): a failed save must not change the active folder rights of the running service.
{
    // P36-053 (BUG-10095): the temp file now has a unique name, so the save is made to fail by a read-only target file.
    var blockTarget = Path.Combine(baseDir, "store", "lesedienst-folders.json");
    // P18 W744 (Mac 2.2.7): FileAttributes.ReadOnly does not block a rename-replace on macOS/Linux; there the
    // store folder is made read-only instead (always restored in finally).
    var countBefore = grants.Roots.Count;
    var storeDir = Path.GetDirectoryName(blockTarget)!;
    var attrs = File.GetAttributes(blockTarget);
    UnixFileMode dirMode = default;
    if (OperatingSystem.IsWindows()) File.SetAttributes(blockTarget, attrs | FileAttributes.ReadOnly);
    else
    {
        dirMode = File.GetUnixFileMode(storeDir);
        File.SetUnixFileMode(storeDir, dirMode & ~(UnixFileMode.UserWrite | UnixFileMode.GroupWrite | UnixFileMode.OtherWrite));
    }
    try
    {
        var w703Threw = false;
        try { grants.SetWritable(ro.Id, true); } catch (Exception) { w703Threw = true; }
        var stillRo = grants.Roots.FirstOrDefault(r => r.Id == ro.Id)?.Writable == false;
        var w703RoWrite = svc.Execute(new JsonObject { ["op"] = "write", ["root"] = ro.Id, ["path"] = "neu.txt", ["data"] = Convert.ToBase64String(Encoding.UTF8.GetBytes("x")), ["mode"] = "create" });
        Check("failed save keeps read-only right", w703Threw && stillRo && !Ok(w703RoWrite) && !File.Exists(Path.Combine(roDir, "neu.txt")), w703RoWrite.ToJsonString());
        var removeThrew = false;
        try { grants.Remove(rw.Id); } catch (Exception) { removeThrew = true; }
        Check("failed save keeps removed folder listed", removeThrew && grants.Roots.Count == countBefore);
    }
    finally
    {
        if (OperatingSystem.IsWindows()) File.SetAttributes(blockTarget, attrs);
        else File.SetUnixFileMode(storeDir, dirMode);
    }
    grants.SetWritable(ro.Id, false);
    Check("save works again after the cause is gone", grants.Roots.Count == countBefore);
}

// P36-053 / P35-069 (BUG-10095): two writers (two GrantStore objects = two processes) on the same profile.
{
    var shared = Path.Combine(baseDir, "store-shared");
    Directory.CreateDirectory(shared);
    var folders = new List<string>();
    for (var i = 0; i < 16; i++) { var d = Path.Combine(baseDir, "race-" + i); Directory.CreateDirectory(d); folders.Add(d); }
    var a = new GrantStore(shared);
    var b = new GrantStore(shared);
    var errors = 0;
    Parallel.For(0, 16, new ParallelOptions { MaxDegreeOfParallelism = 8 }, i =>
    {
        try { (i % 2 == 0 ? a : b).Add(folders[i], writable: false); } catch (Exception) { Interlocked.Increment(ref errors); }
    });
    var fresh = new GrantStore(shared);
    Check("bug10095: parallel adds from two stores all kept", errors == 0 && fresh.Roots.Count == 16, $"errors={errors} count={fresh.Roots.Count}");
    Check("bug10095: no temp files left", Directory.GetFiles(shared, "*.tmp").Length == 0);

    // a stale second store must not save a revoke against an older state
    var x = a.Roots.First();
    var y = a.Roots.Last();
    b.Remove(x.Id);                                     // b removes x
    a.SetWritable(y.Id, true);                          // a (still holding x in memory) changes y
    var after = new GrantStore(shared).Roots;
    Check("bug10095: change on stale store keeps the other revoke", !after.Any(r => r.Id == x.Id) && after.First(r => r.Id == y.Id).Writable);

    // the other process holds the lock: the change waits and then succeeds
    var held = LocalFileLock.Acquire(Path.Combine(shared, "lesedienst-folders.json"));
    var t = Task.Run(() => b.Remove(y.Id));
    Thread.Sleep(300);
    var waited = !t.IsCompleted;
    held.Dispose();
    var removed = t.Wait(5000) && t.Result;
    Check("bug10095: change waits for the other writer's lock", waited && removed && !new GrantStore(shared).Roots.Any(r => r.Id == y.Id));

    // lock held too long: clear STORE_BUSY refusal, file unchanged
    var before = File.ReadAllText(Path.Combine(shared, "lesedienst-folders.json"));
    using (LocalFileLock.Acquire(Path.Combine(shared, "lesedienst-folders.json")))
    {
        var code = "";
        var t2 = Task.Run(() => { try { a.Remove(a.Roots.First().Id); } catch (JailException e) { code = e.Code; } });
        t2.Wait(15000);
        Check("bug10095: busy lock gives STORE_BUSY", code == "STORE_BUSY" && File.ReadAllText(Path.Combine(shared, "lesedienst-folders.json")) == before, code);
    }

    // unreadable file: the change is refused and the file is not replaced by an empty list
    File.WriteAllText(Path.Combine(shared, "lesedienst-folders.json"), "{ broken");
    var code2 = "";
    try { a.Remove("whatever"); } catch (JailException e) { code2 = e.Code; }
    Check("bug10095: unreadable list refused, not overwritten", code2 == "STORE_UNREADABLE" && File.ReadAllText(Path.Combine(shared, "lesedienst-folders.json")) == "{ broken", code2);
}

// P18 W757: source checks of Ask Inky Windows (the VB project has no own test harness). Skipped when the Windows
// sources are not next to this project (e.g. a Mac-only build kit).
{
    string? askRoot = null;
    for (var d = new DirectoryInfo(AppContext.BaseDirectory); d != null; d = d.Parent)
        if (File.Exists(Path.Combine(d.FullName, "AskInky.vbproj"))) { askRoot = d.FullName; break; }
    if (askRoot == null) Skip("w757: Ask Inky Windows source checks", "Windows sources not found");
    else
    {
        string Src(string rel) => File.ReadAllText(Path.Combine(askRoot, rel));
        // BUG-10348: a share decision that could not be stored is reported and stays open.
        var host = Src("LesedienstHost.vb");
        var form = Src("SettingsForm.vb");
        Check("bug10348: SaveDecisions reports success", host.Contains("Private Shared Function SaveDecisions() As Boolean") && host.Contains("Return False"));
        Check("bug10348: approve and refuse return whether the decision was saved",
            host.Contains("Friend Shared Function ApproveShare(id As String) As Boolean") && host.Contains("Friend Shared Function RefuseShare(id As String) As Boolean"));
        Check("bug10348: unsaved decision stays open in the view and is retried",
            host.Contains(".unsaved = unsavedNow.Contains") && host.Contains("If unsavedIds.Count > 0 AndAlso decisionsBinding.Length > 0 Then"));
        Check("bug10348: refusal applies before the save", host.IndexOf("refusedIds.Add(id)", StringComparison.Ordinal) < host.LastIndexOf("saved = SaveDecisions()", StringComparison.Ordinal));
        Check("bug10348: settings page shows the save failure", form.Contains("LesedienstHost.HasUnsavedDecision(id)") && form.Contains("lesedienst.error.decisionNotSaved"));
        var texts = new[] { "de", "en", "fr", "it" }.All(l =>
        {
            var j = Src(Path.Combine("Web", "I18n", l + ".json"));
            return j.Contains("\"lesedienst.error.decisionNotSaved\"") && j.Contains("\"lesedienst.shareUnsaved\"");
        });
        Check("bug10348: texts in de/en/fr/it", texts && Src(Path.Combine("Web", "settings.js")).Contains("lesedienst.shareUnsaved"));
        // BUG-10350: every response read with the bounded metadata reader is sent with ResponseHeadersRead.
        var uses = 0;
        var allHeadersRead = true;
        foreach (var file in new[] { "HelperModern.vb", "HelperClient.vb" })
        {
            var lines = File.ReadAllLines(Path.Combine(askRoot, file));
            for (var i = 0; i < lines.Length; i++)
            {
                if (!lines[i].Contains("ReadMetadataAsync(res") && !lines[i].Contains("ReadMetadataAsync(response")) continue;
                uses++;
                var k = i;
                while (k > 0 && !lines[k].Contains("HttpResponseMessage = Await")) k--;
                if (!lines[k].Contains("HttpCompletionOption.ResponseHeadersRead")) { allHeadersRead = false; Console.WriteLine($"  not ResponseHeadersRead: {file}:{k + 1}"); }
            }
        }
        Check("bug10350: metadata calls use ResponseHeadersRead before the bounded reader", allHeadersRead && uses >= 7, uses.ToString());
        Check("bug10350: bounded body read keeps the client timeout", Src("HelperModern.vb").Contains("bodyTimeout.CancelAfter(HelperClient.Http.Timeout)"));
    }
}

try { Directory.Delete(linkDir); } catch { }
try { Directory.Delete(baseDir, true); } catch { }
Console.WriteLine($"RESULT pass={pass} fail={fail} skip={skip}");
return fail == 0 ? 0 : 1;

[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
static extern uint GetShortPathNameW(string longPath, StringBuilder shortPath, uint len);
