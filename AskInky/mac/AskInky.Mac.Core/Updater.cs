// P18 W628 Ask Inky for macOS 2.2.4: in-app update (DARO UID 1587).
//
// Same rules as Ask Inky for Windows (W430), adapted to a Mac app without Apple Developer ID:
//  - the app asks ITS Helper (GET /askinky/mac-update.json, device sign-in) for the newest published Mac version.
//    The Helper has already checked the certificate signature of the manifest askinky-mac.json on redink.ai; the
//    answer gives version, file name, SHA-256 and size. Nothing is offered when the admin switched self-update off.
//  - the download comes from https://redink.ai/apps/... (no credentials are sent there) or from the Helper itself;
//    every other address is refused. Size and SHA-256 must match exactly, else the file is deleted.
//  - the unpacked app must be "Ask Inky.app" with bundle id ai.redink.askinky, the offered version (newer than the
//    installed one), a valid code signature (codesign --verify --deep --strict, Identifier=ai.redink.askinky) and the
//    processor architecture of this Mac. Only then the swap may start.
//  - the swap runs in a small script after the app has quit: the old app is kept next to it until the new one has
//    started and confirmed (update-confirm); if it does not start within the wait time, the old app is put back.
//  - checks at start and every 20 h; "Später" asks again after 20 h; after 3 failed attempts for one version only the
//    menu item "Nach Updates suchen …" tries again. Nothing happens without the person's "Jetzt aktualisieren".
//  - Gatekeeper: the app downloads the file itself, so macOS sets no quarantine mark and does not ask again
//    ("Dennoch öffnen"). The trust comes from the signed manifest (checked by the Helper) and the SHA-256.
//    Because the build is ad-hoc signed (no Developer ID), macOS may ask once more for Accessibility and Screen
//    Recording after an update (TCC binds them to the signature); the shell then shows the guided set-up again.
using System.Diagnostics;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace RedInk.AskInky.Mac;

public sealed record UpdateOffer(string Version, string Arch, string FileName, string Sha256, long Size, string DownloadUrl);

/// <summary>What the core needs from macOS (replaced by a fake in the Windows tests).</summary>
public interface IUpdateSystem
{
    /// <summary>Unpacks the zip into an empty folder (macOS: ditto -x -k).</summary>
    void Extract(string zip, string folder);
    /// <summary>codesign --verify --deep --strict and the signing identifier; null when the signature is not valid.</summary>
    string? SignatureIdentifier(string app);
    /// <summary>Architectures of a program (lipo -archs), e.g. "arm64" or "x86_64 arm64".</summary>
    string Architectures(string program);
    /// <summary>Starts the swap script detached (the app quits right after).</summary>
    void StartDetached(string script, IReadOnlyList<string> args);
}

public sealed class MacUpdateSystem : IUpdateSystem
{
    public void Extract(string zip, string folder) => MacSystem.Run("/usr/bin/ditto", new[] { "-x", "-k", zip, folder });

    public string? SignatureIdentifier(string app)
    {
        var verify = Exec("/usr/bin/codesign", "--verify", "--deep", "--strict", app);
        if (verify.Code != 0) return null;
        var info = Exec("/usr/bin/codesign", "-d", "--verbose=2", app);
        var m = Regex.Match(info.Out + "\n" + info.Err, @"^Identifier=(.+)$", RegexOptions.Multiline);
        return m.Success ? m.Groups[1].Value.Trim() : null;
    }

    public string Architectures(string program) => Exec("/usr/bin/lipo", "-archs", program).Out.Trim();

    public void StartDetached(string script, IReadOnlyList<string> args)
    {
        // Own pipes for the child (never the shell's pipe); the script redirects to its log as its first step.
        var psi = new ProcessStartInfo("/bin/bash") { UseShellExecute = false, RedirectStandardInput = true, RedirectStandardOutput = true, RedirectStandardError = true };
        psi.ArgumentList.Add(script);
        foreach (var a in args) psi.ArgumentList.Add(a);
        var p = Process.Start(psi) ?? throw new HelperFailure("update.failed");
        p.StandardInput.Close();
    }

    static (int Code, string Out, string Err) Exec(string file, params string[] args)
    {
        var psi = new ProcessStartInfo(file) { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false };
        foreach (var a in args) psi.ArgumentList.Add(a);
        using var p = Process.Start(psi)!;
        var o = p.StandardOutput.ReadToEndAsync();
        var e = p.StandardError.ReadToEndAsync();
        p.WaitForExit();
        return (p.ExitCode, o.Result, e.Result);
    }
}

public sealed class UpdateState
{
    public string LastCheckUtc { get; set; } = "";
    public UpdateOffer? Offer { get; set; }
    public string RemindVersion { get; set; } = "";
    public string RemindAfterUtc { get; set; } = "";
    public Dictionary<string, int> Attempts { get; set; } = new();
}

public sealed class Updater
{
    public const string BundleId = "ai.redink.askinky";
    public const string AppName = "Ask Inky.app";
    public const string UpdatePath = "askinky/mac-update.json";
    public static readonly TimeSpan CheckInterval = TimeSpan.FromHours(20);
    public static readonly TimeSpan RemindInterval = TimeSpan.FromHours(20);
    public const int MaxAttempts = 3;
    public const long MaxBytes = 512L * 1024 * 1024;
    static readonly Regex VersionRe = new(@"^\d{1,4}\.\d{1,4}\.\d{1,6}$");
    static readonly Regex ShaRe = new(@"^[0-9a-f]{64}$");

    readonly ConfigStore store;
    readonly HelperApi api;
    readonly IUpdateSystem sys;
    readonly HttpMessageHandler? downloadHandler;
    readonly Func<DateTimeOffset> now;

    public Updater(ConfigStore store, HelperApi api, IUpdateSystem? sys = null, HttpMessageHandler? downloadHandler = null, Func<DateTimeOffset>? now = null)
    {
        this.store = store;
        this.api = api;
        this.sys = sys ?? new MacUpdateSystem();
        this.downloadHandler = downloadHandler;
        this.now = now ?? (() => DateTimeOffset.UtcNow);
    }

    public string Folder => Path.Combine(store.Directory, "updates");
    string StateFile => Path.Combine(Folder, "state.json");
    public string PendingFile => Path.Combine(Folder, "pending.json");
    public string Work(string version) => Path.Combine(Folder, version);

    // ------------------------------------------------------------------ small helpers (public for the tests)

    public static int Compare(string a, string b)
    {
        var x = a.Split('.').Select(int.Parse).ToArray();
        var y = b.Split('.').Select(int.Parse).ToArray();
        for (var i = 0; i < 3; i++) if (x[i] != y[i]) return x[i].CompareTo(y[i]);
        return 0;
    }

    public static bool ValidVersion(string v) => VersionRe.IsMatch(v);

    public static string HostArch() => RuntimeInformation.OSArchitecture == Architecture.Arm64 ? "arm64" : "x64";

    /// <summary>The bundle that contains this core (…/Ask Inky.app/Contents/MacOS/askinky-core), or "".</summary>
    public static string OwnBundle()
    {
        var p = Environment.ProcessPath ?? "";
        var macos = Path.GetDirectoryName(p);
        var contents = macos == null ? null : Path.GetDirectoryName(macos);
        var bundle = contents == null ? null : Path.GetDirectoryName(contents);
        return bundle != null && bundle.EndsWith(".app", StringComparison.OrdinalIgnoreCase) ? bundle : "";
    }

    /// <summary>Reads string values of an XML Info.plist (our build copies Info.plist as XML).</summary>
    public static Dictionary<string, string> ReadPlist(string file)
    {
        var result = new Dictionary<string, string>(StringComparer.Ordinal);
        var doc = XDocument.Load(file, LoadOptions.None);
        var dict = doc.Root?.Element("dict") ?? throw new HelperFailure("update.invalidApp");
        string? key = null;
        foreach (var el in dict.Elements())
        {
            if (el.Name == "key") { key = el.Value; continue; }
            if (key != null && el.Name == "string") result[key] = el.Value;
            key = null;
        }
        return result;
    }

    /// <summary>Installed version: from the bundle's Info.plist, else the version compiled into the core.</summary>
    public static string InstalledVersion(string appPath)
    {
        try
        {
            var plist = Path.Combine(appPath, "Contents", "Info.plist");
            if (appPath.Length > 0 && File.Exists(plist) && ReadPlist(plist).TryGetValue("CFBundleShortVersionString", out var v) && ValidVersion(v)) return v;
        }
        catch (Exception e) when (e is not OperationCanceledException) { }
        return HelperApi.ClientVersion;
    }

    /// <summary>Allowed download addresses: https://redink.ai/apps/... (no credentials) or a path on the Helper.</summary>
    public static Uri? DownloadUri(string downloadUrl, string helperUrl, out bool onHelper)
    {
        onHelper = false;
        if (string.IsNullOrWhiteSpace(downloadUrl) || downloadUrl.Length > 2048) return null;
        var helperRoot = new Uri(HelperApi.NormalizeHelperUrl(helperUrl) + "/");
        if (downloadUrl.StartsWith("/", StringComparison.Ordinal) && !downloadUrl.StartsWith("//", StringComparison.Ordinal))
        {
            var u = new Uri(new Uri(helperRoot.GetLeftPart(UriPartial.Authority)), downloadUrl);
            onHelper = true;
            return u.Query.Length == 0 && u.Fragment.Length == 0 && !downloadUrl.Contains("..", StringComparison.Ordinal) ? u : null;
        }
        if (!Uri.TryCreate(downloadUrl, UriKind.Absolute, out var abs)) return null;
        if (abs.UserInfo.Length > 0 || abs.Query.Length > 0 || abs.Fragment.Length > 0 || abs.AbsolutePath.Contains("..", StringComparison.Ordinal)) return null;
        if (abs.Scheme == Uri.UriSchemeHttps && abs.Host == "redink.ai" && abs.IsDefaultPort && abs.AbsolutePath.StartsWith("/apps/", StringComparison.Ordinal)) return abs;
        if (string.Equals(abs.GetLeftPart(UriPartial.Authority), helperRoot.GetLeftPart(UriPartial.Authority), StringComparison.OrdinalIgnoreCase))
        {
            onHelper = true;
            return abs;
        }
        return null;
    }

    /// <summary>Checks the Helper's answer; throws update.invalidOffer on anything unexpected.</summary>
    public static UpdateOffer ParseOffer(JsonElement root, string arch, string helperUrl)
    {
        string S(string n) => HelperApi.Str(root, n);
        var version = S("version");
        var fileName = S("fileName");
        var sha = S("sha256").ToLowerInvariant();
        var url = S("downloadUrl");
        long size = root.TryGetProperty("size", out var sz) && sz.ValueKind == JsonValueKind.Number && sz.TryGetInt64(out var n) ? n : 0;
        if (!ValidVersion(version) || S("arch") is var a && a.Length > 0 && a != arch
            || fileName != $"Ask-Inky-{version}-macOS-{arch}.zip" || !ShaRe.IsMatch(sha) || size <= 0 || size > MaxBytes
            || DownloadUri(url, helperUrl, out _) is not { } uri || !uri.AbsolutePath.EndsWith("/" + fileName, StringComparison.Ordinal))
            throw new HelperFailure("update.invalidOffer");
        return new UpdateOffer(version, arch, fileName, sha, size, url);
    }

    UpdateState LoadState()
    {
        try { if (File.Exists(StateFile)) return JsonSerializer.Deserialize<UpdateState>(File.ReadAllText(StateFile)) ?? new UpdateState(); }
        catch (Exception e) when (e is JsonException or IOException or NotSupportedException) { }
        return new UpdateState();
    }

    void SaveState(UpdateState s)
    {
        EnsureFolder(Folder);
        var tmp = StateFile + ".tmp";
        File.WriteAllText(tmp, JsonSerializer.Serialize(s, new JsonSerializerOptions { WriteIndented = true }));
        File.Move(tmp, StateFile, true);
    }

    static void EnsureFolder(string folder)
    {
        Directory.CreateDirectory(folder);
        if (!OperatingSystem.IsWindows())
            try { File.SetUnixFileMode(folder, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute); } catch { }
    }

    static DateTimeOffset? Time(string s) => DateTimeOffset.TryParse(s, System.Globalization.CultureInfo.InvariantCulture, System.Globalization.DateTimeStyles.AssumeUniversal, out var t) ? t : null;

    /// <summary>Last time the Helper was asked for a new version; null = never.</summary>
    public DateTimeOffset? LastCheck => Time(LoadState().LastCheckUtc);

    // ------------------------------------------------------------------ update-check

    /// <summary>Asks the Helper when due (20 h) or forced. Answer: available, version, current, ask (show the dialog now).</summary>
    public async Task<JsonObject> CheckAsync(string appPath, bool force, bool manual, string lang, CancellationToken ct, string? arch = null)
    {
        arch ??= HostArch();
        var current = InstalledVersion(appPath);
        var c = store.Load();
        if (!c.SignedIn || c.HelperUrl.Length == 0)
        {
            if (manual) throw new HelperFailure("notSignedIn");
            return new JsonObject { ["ok"] = true, ["available"] = false, ["current"] = current };
        }
        var state = LoadState();
        var due = force || manual || Time(state.LastCheckUtc) is not { } last || now() - last >= CheckInterval || now() < last;
        var note = "";
        if (due)
        {
            var (status, body) = await api.GetJsonAsync(c, UpdatePath + "?arch=" + arch, ct).ConfigureAwait(false);
            state.LastCheckUtc = now().ToString("O");
            if (status == 200)
            {
                using var doc = JsonDocument.Parse(body);
                state.Offer = ParseOffer(doc.RootElement, arch, c.HelperUrl);
            }
            else if (status is 401 or 403) { SaveState(state); throw new HelperFailure("authRequired", status); }
            else if (status == 404 || status == 400)
            {
                // ASKINKY_SELF_UPDATE_DISABLED (admin switched it off), ASKINKY_MAC_NOT_AVAILABLE, or an older Helper.
                state.Offer = null;
                note = body.Contains("ASKINKY_SELF_UPDATE_DISABLED", StringComparison.Ordinal) ? "update.disabled" : "update.none";
            }
            else { SaveState(state); throw new HelperFailure("httpError", status); }
            SaveState(state);
        }
        var offer = state.Offer;
        if (offer == null || offer.Arch != arch || Compare(offer.Version, current) <= 0)
            return new JsonObject
            {
                ["ok"] = true, ["available"] = false, ["current"] = current,
                ["message"] = Texts.Get(note.Length > 0 ? note : "update.none", lang, current),
            };
        var attempts = state.Attempts.TryGetValue(offer.Version, out var n) ? n : 0;
        var remind = state.RemindVersion == offer.Version && Time(state.RemindAfterUtc) is { } after && now() < after;
        var ask = manual || (!remind && attempts < MaxAttempts);
        return new JsonObject { ["ok"] = true, ["available"] = true, ["version"] = offer.Version, ["current"] = current, ["ask"] = ask, ["attempts"] = attempts };
    }

    public JsonObject Later(string version)
    {
        var s = LoadState();
        s.RemindVersion = version;
        s.RemindAfterUtc = (now() + RemindInterval).ToString("O");
        SaveState(s);
        return new JsonObject { ["ok"] = true };
    }

    // ------------------------------------------------------------------ offer re-check (P35-105)

    /// <summary>Asks the Helper once more, right before download and before the swap, whether exactly this offer
    /// (version, file, SHA-256) is still released for this installation and channel. A withdrawn offer (admin switched
    /// self-update off or the manifest no longer offers it) is removed from the local state and the swap is refused with
    /// update.withdrawn; when the Helper cannot be asked, the swap is postponed (update.recheckFailed). Nothing changes.</summary>
    public async Task ConfirmOfferStillReleasedAsync(UpdateOffer offer, CancellationToken ct)
    {
        var c = store.Load();
        if (!c.SignedIn || c.HelperUrl.Length == 0) throw new HelperFailure("notSignedIn");
        int status; string body;
        try { (status, body) = await api.GetJsonAsync(c, UpdatePath + "?arch=" + offer.Arch, ct).ConfigureAwait(false); }
        catch (HelperFailure) { throw new HelperFailure("update.recheckFailed"); }
        catch (Exception e) when (e is HttpRequestException or IOException or TaskCanceledException) { throw new HelperFailure("update.recheckFailed"); }
        UpdateOffer? current = null;
        if (status == 200)
        {
            try { using var doc = JsonDocument.Parse(body); current = ParseOffer(doc.RootElement, offer.Arch, c.HelperUrl); }
            catch (Exception) { current = null; }
        }
        else if (status is 401 or 403) throw new HelperFailure("authRequired", status);
        else if (status is not (404 or 400)) throw new HelperFailure("update.recheckFailed");
        var same = current != null && current.Version == offer.Version && current.FileName == offer.FileName
                   && string.Equals(current.Sha256, offer.Sha256, StringComparison.OrdinalIgnoreCase) && current.Size == offer.Size;
        if (same) return;
        var s = LoadState();
        s.Offer = current;   // the Helper's current answer replaces the cached decision
        SaveState(s);
        throw new HelperFailure("update.withdrawn");
    }

    // ------------------------------------------------------------------ update-install (download, check, stage)

    public async Task<JsonObject> InstallAsync(string version, string appPath, CancellationToken ct)
    {
        var c = store.Load();
        if (!c.SignedIn || c.HelperUrl.Length == 0) throw new HelperFailure("notSignedIn");
        var state = LoadState();
        var offer = state.Offer;
        if (offer == null || offer.Version != version) throw new HelperFailure("update.invalidOffer");
        var current = InstalledVersion(appPath);
        if (Compare(offer.Version, current) <= 0) throw new HelperFailure("update.notNewer");
        CheckAppLocation(appPath);
        await ConfirmOfferStillReleasedAsync(offer, ct).ConfigureAwait(false);
        var work = Work(version);
        var staged = Path.Combine(work, "staged", AppName);
        var marker = Path.Combine(work, "verified.json");
        if (File.Exists(marker) && Directory.Exists(staged) && File.ReadAllText(marker).Trim() == offer.Sha256)
        {
            VerifyApp(staged, offer.Version, current);   // signature again (cheap); a changed folder is refused
            return new JsonObject { ["ok"] = true, ["staged"] = true, ["version"] = version };
        }
        try
        {
            if (Directory.Exists(work)) Directory.Delete(work, true);
            EnsureFolder(Folder);
            EnsureFolder(work);
            var zip = Path.Combine(work, offer.FileName);
            await DownloadAsync(offer, c, zip, ct).ConfigureAwait(false);
            CheckZipEntries(zip);
            var unpack = Path.Combine(work, "staged");
            EnsureFolder(unpack);
            sys.Extract(zip, unpack);
            File.Delete(zip);
            var entries = Directory.GetFileSystemEntries(unpack).Select(Path.GetFileName).Where(n => n != "__MACOSX").ToList();
            if (entries.Count != 1 || entries[0] != AppName) throw new HelperFailure("update.invalidApp");
            RefuseLinks(staged);
            VerifyApp(staged, offer.Version, current);
            File.WriteAllText(marker, offer.Sha256);
            return new JsonObject { ["ok"] = true, ["staged"] = true, ["version"] = version };
        }
        catch (Exception)
        {
            Count(version);
            try { if (Directory.Exists(work)) Directory.Delete(work, true); } catch { }
            throw;
        }
    }

    void Count(string version)
    {
        var s = LoadState();
        s.Attempts[version] = (s.Attempts.TryGetValue(version, out var n) ? n : 0) + 1;
        SaveState(s);
    }

    async Task DownloadAsync(UpdateOffer offer, AskInkyConfig c, string target, CancellationToken ct)
    {
        var uri = DownloadUri(offer.DownloadUrl, c.HelperUrl, out var onHelper) ?? throw new HelperFailure("update.invalidOffer");
        using var timeout = CancellationTokenSource.CreateLinkedTokenSource(ct);
        timeout.CancelAfter(TimeSpan.FromMinutes(20));
        HttpResponseMessage res;
        if (onHelper) res = await api.GetStreamAsync(c, uri, timeout.Token).ConfigureAwait(false);
        else
        {
            // redink.ai: no credentials, no cookies, no redirects.
            using var http = new HttpClient(downloadHandler ?? new HttpClientHandler { AllowAutoRedirect = false, UseCookies = false }, disposeHandler: downloadHandler == null) { Timeout = Timeout.InfiniteTimeSpan };
            res = await http.GetAsync(uri, HttpCompletionOption.ResponseHeadersRead, timeout.Token).ConfigureAwait(false);
        }
        using (res)
        {
            if (!res.IsSuccessStatusCode) throw new HelperFailure("update.download", (int)res.StatusCode);
            if (res.Content.Headers.ContentLength is long len && len != offer.Size) throw new HelperFailure("update.checksum");
            await using var input = await res.Content.ReadAsStreamAsync(timeout.Token).ConfigureAwait(false);
            await using (var output = new FileStream(target, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            using (var sha = IncrementalHash.CreateHash(HashAlgorithmName.SHA256))
            {
                var buffer = new byte[81920];
                long total = 0;
                int read;
                while ((read = await input.ReadAsync(buffer, timeout.Token).ConfigureAwait(false)) > 0)
                {
                    total += read;
                    if (total > offer.Size) throw new HelperFailure("update.checksum");
                    sha.AppendData(buffer, 0, read);
                    await output.WriteAsync(buffer.AsMemory(0, read), timeout.Token).ConfigureAwait(false);
                }
                if (total != offer.Size || Convert.ToHexString(sha.GetHashAndReset()).ToLowerInvariant() != offer.Sha256)
                    throw new HelperFailure("update.checksum");
            }
        }
    }

    /// <summary>Every entry must lie inside "Ask Inky.app/" (no absolute paths, no "..").</summary>
    public static void CheckZipEntries(string zip)
    {
        using var archive = ZipFile.OpenRead(zip);
        if (archive.Entries.Count == 0 || archive.Entries.Count > 20000) throw new HelperFailure("update.invalidApp");
        foreach (var e in archive.Entries)
        {
            var name = e.FullName.Replace('\\', '/');
            if (name.StartsWith("__MACOSX/", StringComparison.Ordinal)) continue;
            if (name.StartsWith("/", StringComparison.Ordinal) || name.Split('/').Any(p => p == "..") || name.Contains(':')
                || !(name == AppName + "/" || name.StartsWith(AppName + "/", StringComparison.Ordinal)))
                throw new HelperFailure("update.invalidApp");
        }
    }

    static void RefuseLinks(string folder)
    {
        foreach (var path in Directory.EnumerateFileSystemEntries(folder, "*", SearchOption.AllDirectories).Prepend(folder))
            if (new FileInfo(path).LinkTarget != null || (Directory.Exists(path) && new DirectoryInfo(path).LinkTarget != null))
                throw new HelperFailure("update.invalidApp");
    }

    /// <summary>Bundle id, version (offered, newer than installed), both programs, signature and architecture.</summary>
    public void VerifyApp(string app, string version, string current)
    {
        var plistFile = Path.Combine(app, "Contents", "Info.plist");
        if (!File.Exists(plistFile)) throw new HelperFailure("update.invalidApp");
        Dictionary<string, string> plist;
        try { plist = ReadPlist(plistFile); }
        catch (Exception e) when (e is System.Xml.XmlException or IOException) { throw new HelperFailure("update.invalidApp"); }
        if (!plist.TryGetValue("CFBundleIdentifier", out var id) || id != BundleId) throw new HelperFailure("update.invalidApp");
        if (!plist.TryGetValue("CFBundleShortVersionString", out var v) || v != version || !plist.TryGetValue("CFBundleVersion", out var bv) || bv != version)
            throw new HelperFailure("update.invalidApp");
        if (Compare(version, current) <= 0) throw new HelperFailure("update.notNewer");
        var shell = Path.Combine(app, "Contents", "MacOS", "AskInky");
        var core = Path.Combine(app, "Contents", "MacOS", "askinky-core");
        if (!File.Exists(shell) || !File.Exists(core)) throw new HelperFailure("update.invalidApp");
        if (sys.SignatureIdentifier(app) != BundleId) throw new HelperFailure("update.signature");
        var want = HostArch() == "arm64" ? "arm64" : "x86_64";
        foreach (var program in new[] { shell, core })
            if (!sys.Architectures(program).Split(' ', StringSplitOptions.RemoveEmptyEntries).Contains(want)) throw new HelperFailure("update.invalidApp");
    }

    /// <summary>The installed app must be a writable "….app" of Ask Inky outside App Translocation.</summary>
    public static void CheckAppLocation(string appPath)
    {
        if (appPath.Length == 0 || !appPath.EndsWith(".app", StringComparison.OrdinalIgnoreCase) || !Directory.Exists(appPath))
            throw new HelperFailure("update.location");
        if (appPath.Contains("/AppTranslocation/", StringComparison.Ordinal) || appPath.StartsWith("/Volumes/", StringComparison.Ordinal))
            throw new HelperFailure("update.translocated");
        var plist = Path.Combine(appPath, "Contents", "Info.plist");
        try { if (!File.Exists(plist) || !ReadPlist(plist).TryGetValue("CFBundleIdentifier", out var id) || id != BundleId) throw new HelperFailure("update.location"); }
        catch (System.Xml.XmlException) { throw new HelperFailure("update.location"); }
        var parent = Path.GetDirectoryName(appPath) ?? throw new HelperFailure("update.location");
        var probe = Path.Combine(parent, ".askinky-write-test-" + Guid.NewGuid().ToString("N"));
        try { File.WriteAllText(probe, ""); File.Delete(probe); }
        catch (Exception e) when (e is UnauthorizedAccessException or IOException) { throw new HelperFailure("update.readOnly"); }
    }

    // ------------------------------------------------------------------ update-apply (swap after the app quits)

    /// <summary>The swap, after the Helper confirmed once more that the offer is still released (P35-105).</summary>
    public async Task<JsonObject> ApplyCheckedAsync(string version, string appPath, int pid, int confirmSeconds, bool relaunch, CancellationToken ct)
    {
        var offer = LoadState().Offer;
        if (offer == null || offer.Version != version) throw new HelperFailure("update.invalidOffer");
        await ConfirmOfferStillReleasedAsync(offer, ct).ConfigureAwait(false);
        return Apply(version, appPath, pid, confirmSeconds, relaunch);
    }

    public JsonObject Apply(string version, string appPath, int pid, int confirmSeconds, bool relaunch)
    {
        var state = LoadState();
        var offer = state.Offer;
        if (offer == null || offer.Version != version) throw new HelperFailure("update.invalidOffer");
        var work = Work(version);
        var staged = Path.Combine(work, "staged", AppName);
        var marker = Path.Combine(work, "verified.json");
        if (!File.Exists(marker) || File.ReadAllText(marker).Trim() != offer.Sha256 || !Directory.Exists(staged)) throw new HelperFailure("update.notStaged");
        CheckAppLocation(appPath);
        var current = InstalledVersion(appPath);
        VerifyApp(staged, version, current);
        if (pid <= 1) throw new HelperFailure("update.failed");
        confirmSeconds = Math.Clamp(confirmSeconds <= 0 ? 90 : confirmSeconds, 5, 300);
        foreach (var f in new[] { "confirmed", "rolledback", "failed", "done" }) File.Delete(Path.Combine(work, f));
        var script = Path.Combine(work, "swap.sh");
        File.WriteAllText(script, SwapScript.Replace("\r\n", "\n"));
        if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(script, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute);
        var backup = Path.Combine(Path.GetDirectoryName(appPath)!, ".Ask Inky.update-backup.app");
        var pending = new JsonObject
        {
            ["version"] = version, ["from"] = current, ["work"] = work, ["app"] = appPath, ["started"] = now().ToString("O"),
        };
        File.WriteAllText(PendingFile, pending.ToJsonString());
        sys.StartDetached(script, new[] { pid.ToString(System.Globalization.CultureInfo.InvariantCulture), appPath, staged, backup, work, version,
                                          confirmSeconds.ToString(System.Globalization.CultureInfo.InvariantCulture), relaunch ? "1" : "0" });
        return new JsonObject { ["ok"] = true, ["version"] = version };
    }

    // ------------------------------------------------------------------ update-confirm (called by every app start)

    /// <summary>The new app confirms its start (the script then removes the old one); the old app learns about a rollback.</summary>
    public JsonObject Confirm(string appPath)
    {
        if (!File.Exists(PendingFile)) return new JsonObject { ["ok"] = true };
        JsonObject? pending;
        try { pending = JsonNode.Parse(File.ReadAllText(PendingFile)) as JsonObject; }
        catch (JsonException) { pending = null; }
        string P(string k) { try { return pending?[k]?.GetValue<string>() ?? ""; } catch { return ""; } }
        var version = P("version");
        var work = P("work");
        if (pending == null || !ValidVersion(version) || Path.GetFullPath(work) != Path.GetFullPath(Work(version)))
        {
            File.Delete(PendingFile);
            return new JsonObject { ["ok"] = true };
        }
        var current = InstalledVersion(appPath);
        // Only the updated app (the path the swap replaced) confirms; another copy of the same version does not.
        var pendingApp = P("app");
        if (current == version && (pendingApp.Length == 0 || SameApp(pendingApp, appPath)))
        {
            File.WriteAllText(Path.Combine(work, "confirmed"), version);
            File.Delete(PendingFile);
            var s = LoadState();
            s.Attempts.Remove(version);
            if (s.Offer?.Version == version) s.Offer = null;
            SaveState(s);
            return new JsonObject { ["ok"] = true, ["updated"] = version };
        }
        foreach (var name in new[] { "rolledback", "failed" })
        {
            var f = Path.Combine(work, name);
            if (!File.Exists(f)) continue;
            var reason = File.ReadAllText(f).Trim();
            File.Delete(PendingFile);
            Count(version);
            return new JsonObject { ["ok"] = true, ["rolledBack"] = version, ["reason"] = reason, ["current"] = current };
        }
        // The swap is still running (this is the old app started by hand meanwhile): nothing to report.
        if (Time(P("started")) is { } started && now() - started > TimeSpan.FromMinutes(15))
        {
            File.Delete(PendingFile);
            Count(version);
            return new JsonObject { ["ok"] = true, ["rolledBack"] = version, ["reason"] = "no-result", ["current"] = current };
        }
        return new JsonObject { ["ok"] = true };
    }

    static bool SameApp(string a, string b)
    {
        try
        {
            return string.Equals(Path.GetFullPath(a).TrimEnd('/', '\\'), Path.GetFullPath(b).TrimEnd('/', '\\'),
                                 StringComparison.OrdinalIgnoreCase);
        }
        catch (Exception e) when (e is ArgumentException or IOException or NotSupportedException) { return false; }
    }

    /// <summary>Swap script (bash, macOS). All paths come as arguments, never spliced into the text.
    /// Args: pid app staged backup work version waitSeconds relaunch(1/0).</summary>
    public const string SwapScript = """
#!/bin/bash
# Ask Inky for macOS - in-app update (P18 W628). Waits until the app has quit, keeps the old app as backup,
# copies the checked new app in place, starts it and waits for its confirmation; else puts the old app back.
set -u
PID="$1"; APP="$2"; NEW="$3"; OLD="$4"; WORK="$5"; VERSION="$6"; WAIT="$7"; RELAUNCH="$8"
exec </dev/null >>"$WORK/update.log" 2>&1
trap '' HUP PIPE
log() { echo "$(date -u +%Y-%m-%dT%H:%M:%SZ) $*"; }
start_app() { [ "$RELAUNCH" = "1" ] && /usr/bin/open -n "$APP" || true; }
log "update to $VERSION: waiting for the app (pid $PID) to quit"
i=0
while kill -0 "$PID" 2>/dev/null; do
  i=$((i+1))
  if [ $i -gt 120 ]; then log "the app did not quit; nothing changed"; echo "app-still-running" > "$WORK/failed"; exit 1; fi
  sleep 0.5
done
# Stop the Lesedienst agent only when it runs from THIS app (the new app starts it again at its start).
if grep -qF "$APP/Contents/MacOS/askinky-core" "$HOME/Library/LaunchAgents/ai.redink.askinky.lesedienst.plist" 2>/dev/null; then
  /bin/launchctl bootout "gui/$(id -u)/ai.redink.askinky.lesedienst" >/dev/null 2>&1 || true
fi
rm -rf "$OLD"
if ! mv "$APP" "$OLD"; then log "could not move the old app"; echo "move-failed" > "$WORK/failed"; start_app; exit 1; fi
if ! /usr/bin/ditto "$NEW" "$APP" || ! /usr/bin/codesign --verify --deep --strict "$APP"; then
  log "copy or signature check failed; putting the old app back"
  rm -rf "$APP"; mv "$OLD" "$APP"; echo "copy-failed" > "$WORK/rolledback"; start_app; exit 1
fi
/System/Library/CoreServices/pbs -update >/dev/null 2>&1 || true
log "new app in place; starting it and waiting up to $WAIT s for its confirmation"
start_app
waited=0
while [ ! -f "$WORK/confirmed" ]; do
  waited=$((waited+1))
  if [ $waited -gt "$WAIT" ]; then
    log "no confirmation; putting the old app back"
    /usr/bin/pkill -f "$APP/Contents/MacOS/AskInky" >/dev/null 2>&1 || true
    sleep 1
    rm -rf "$APP"; mv "$OLD" "$APP"; echo "no-start" > "$WORK/rolledback"; start_app; exit 1
  fi
  sleep 1
done
log "confirmed; removing the previous version"
rm -rf "$OLD" "$NEW"
echo "ok" > "$WORK/done"
exit 0
""";
}
