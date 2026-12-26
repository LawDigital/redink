// P18 W424 Ask Inky for macOS: settings and credentials.
// Folder: ~/Library/Application Support/Red Ink/AskInky (the W415 Lesedienst folder ".../Red Ink/Lesedienst" is taken
// over once). The file holds the device token and is readable only by the user (0600, like ssh keys). The Keychain
// was considered: the only way without native code ("security add-generic-password -w <secret>") puts the secret on a
// process command line, which other local processes can see, so the private file is the safer choice here.
using System.Text.Json;
using System.Text.Json.Serialization;

namespace RedInk.AskInky.Mac;

public sealed class AskInkyConfig
{
    public string HelperUrl { get; set; } = "";
    public string CredentialOrigin { get; set; } = "";
    public string UserId { get; set; } = "";
    public string DeviceToken { get; set; } = "";
    public string ApiKey { get; set; } = "";
    public string LicenseUser { get; set; } = "";
    public string UiLanguage { get; set; } = "";      // "" = follow macOS
    public string Model { get; set; } = "";           // "" = helper default
    public string ThinkingLevel { get; set; } = "";   // "" = helper default for the model
    public bool WebSearch { get; set; }
    public string TranslateTarget { get; set; } = ""; // "" = automatic German <-> English
    public bool LesedienstEnabled { get; set; } = true;
    public bool LesedienstAllowOthers { get; set; } = true;
    public bool StartAtLogin { get; set; } = true;
    public string SystemPrompt { get; set; } = ModelTexts.DefaultInstruction;   // 2.2.20 W1040: language-neutral, shared with Windows
    public double Temperature { get; set; } = 0.7;

    [JsonIgnore] public bool SignedIn => UserId.Length > 0 && DeviceToken.Length > 0 || ApiKey.Length > 0 && HelperUrl.Length > 0;

    public AskInkyConfig Clone() => JsonSerializer.Deserialize<AskInkyConfig>(JsonSerializer.Serialize(this))!;
}

public sealed class ConfigStore
{
    public string Directory { get; }
    public string FilePath => Path.Combine(Directory, "config.json");

    public ConfigStore(string? directory = null)
    {
        Directory = directory ?? DefaultDirectory();
        System.IO.Directory.CreateDirectory(Directory);
        if (!OperatingSystem.IsWindows())
            try { File.SetUnixFileMode(Directory, UnixFileMode.UserRead | UnixFileMode.UserWrite | UnixFileMode.UserExecute); } catch { }
    }

    public static string DefaultDirectory()
    {
        var env = Environment.GetEnvironmentVariable("ASKINKY_DATA_DIR");
        if (!string.IsNullOrWhiteSpace(env)) return env;
        if (OperatingSystem.IsMacOS())
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Library", "Application Support", "Red Ink", "AskInky");
        return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Red Ink", "AskInkyMac");
    }

    /// <summary>The W415 "Red Ink Lesedienst" 1.0.0 data folder (device.json + lesedienst-folders.json).</summary>
    public static string LegacyLesedienstDirectory() =>
        OperatingSystem.IsMacOS()
            ? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Library", "Application Support", "Red Ink", "Lesedienst")
            : Path.Combine(Path.GetTempPath(), "redink-lesedienst-legacy-none");

    public AskInkyConfig Load()
    {
        try
        {
            if (File.Exists(FilePath))
            {
                var config = JsonSerializer.Deserialize<AskInkyConfig>(File.ReadAllText(FilePath)) ?? new AskInkyConfig();
                // 2.2.20 W1040 (BUG-18401): an unchanged default of an earlier version is not a choice of the person.
                config.SystemPrompt = ModelTexts.EffectiveInstruction(config.SystemPrompt);
                return config;
            }
        }
        catch (JsonException) { }
        return new AskInkyConfig();
    }

    public void Save(AskInkyConfig config)
    {
        var tmp = FilePath + ".tmp";
        File.WriteAllText(tmp, JsonSerializer.Serialize(config, new JsonSerializerOptions { WriteIndented = true }));
        if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(tmp, UnixFileMode.UserRead | UnixFileMode.UserWrite);
        File.Move(tmp, FilePath, true);
    }

    /// <summary>
    /// One-time take-over from "Red Ink Lesedienst" 1.0.0: the device sign-in (device.json) and the released folders
    /// (lesedienst-folders.json). The old files stay where they are (the old app may still be installed). Returns true
    /// when something was taken over.
    /// </summary>
    public bool MigrateFromLesedienst(string? legacyDirectory = null)
    {
        var legacy = legacyDirectory ?? LegacyLesedienstDirectory();
        var marker = Path.Combine(Directory, "migrated-from-lesedienst");
        if (File.Exists(marker) || !System.IO.Directory.Exists(legacy)) return false;
        var changed = false;
        var current = Load();
        var device = Path.Combine(legacy, "device.json");
        if (!current.SignedIn && File.Exists(device))
        {
            try
            {
                using var doc = JsonDocument.Parse(File.ReadAllText(device));
                var root = doc.RootElement;
                string S(string n) => root.TryGetProperty(n, out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";
                var url = S("HelperUrl").TrimEnd('/');
                if (url.Length > 0 && S("UserId").Length > 0 && S("DeviceToken").Length > 0)
                {
                    current.HelperUrl = url;
                    current.CredentialOrigin = new Uri(url).GetLeftPart(UriPartial.Authority);
                    current.UserId = S("UserId");
                    current.DeviceToken = S("DeviceToken");
                    current.ApiKey = S("ApiKey");
                    if (current.LicenseUser.Length == 0) current.LicenseUser = current.UserId;
                    Save(current);
                    changed = true;
                }
            }
            catch (Exception) { /* unreadable old file: the person signs in again */ }
        }
        var folders = Path.Combine(legacy, "lesedienst-folders.json");
        var target = Path.Combine(Directory, "lesedienst-folders.json");
        if (File.Exists(folders) && !File.Exists(target))
        {
            File.Copy(folders, target);
            if (!OperatingSystem.IsWindows()) File.SetUnixFileMode(target, UnixFileMode.UserRead | UnixFileMode.UserWrite);
            changed = true;
        }
        File.WriteAllText(marker, DateTimeOffset.UtcNow.ToString("O"));
        return changed;
    }
}
