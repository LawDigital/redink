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

try { Directory.Delete(linkDir); } catch { }
try { Directory.Delete(baseDir, true); } catch { }
Console.WriteLine($"RESULT pass={pass} fail={fail} skip={skip}");
return fail == 0 ? 0 : 1;

[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
static extern uint GetShortPathNameW(string longPath, StringBuilder shortPath, uint len);
