// P18 W424 Ask Inky for macOS: system helpers (dialogs through osascript, LaunchAgents, browser, screen capture).
// Every text is passed to osascript as an argument, never spliced into the script.
using System.Diagnostics;

namespace RedInk.AskInky.Mac;

public static class Dialog
{
    static string Osa(string script, params string[] argv)
    {
        var psi = new ProcessStartInfo("/usr/bin/osascript") { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false };
        psi.ArgumentList.Add("-e"); psi.ArgumentList.Add("on run argv");
        foreach (var line in script.Split('\n')) { psi.ArgumentList.Add("-e"); psi.ArgumentList.Add(line); }
        psi.ArgumentList.Add("-e"); psi.ArgumentList.Add("end run");
        foreach (var a in argv) psi.ArgumentList.Add(a);
        using var p = Process.Start(psi)!;
        var output = p.StandardOutput.ReadToEnd().TrimEnd('\n');
        p.WaitForExit();
        return p.ExitCode == 0 ? output : "";
    }

    const string Icon = "with icon note";

    /// <summary>Text input; "" when cancelled.</summary>
    public static string Ask(string title, string prompt, string preset, bool hidden = false) =>
        Osa($"text returned of (display dialog (item 2 of argv) default answer (item 3 of argv) with title (item 1 of argv) {Icon}{(hidden ? " with hidden answer" : "")})", title, prompt, preset);

    /// <summary>Buttons (max 3, the last one is the default); returns the chosen label or "" when cancelled.</summary>
    public static string Buttons(string title, string text, string[] buttons)
    {
        var args = new List<string> { title, text };
        args.AddRange(buttons);
        var list = string.Join(", ", Enumerable.Range(3, buttons.Length).Select(i => $"(item {i} of argv)"));
        return Osa($"button returned of (display dialog (item 2 of argv) with title (item 1 of argv) buttons {{{list}}} default button {buttons.Length} {Icon})", args.ToArray());
    }

    public static string Choose(string title, string prompt, string[] items)
    {
        var args = new List<string> { title, prompt };
        args.AddRange(items);
        return Osa("set l to items 3 thru -1 of argv\nset r to choose from list l with title (item 1 of argv) with prompt (item 2 of argv)\nif r is false then return \"\"\nreturn item 1 of r", args.ToArray());
    }

    public static string ChooseFolder(string prompt) =>
        Osa("POSIX path of (choose folder with prompt (item 1 of argv))", prompt).TrimEnd('/');

    public static void Alert(string title, string text) =>
        Osa("display alert (item 1 of argv) message (item 2 of argv)", title, text);

    public static void Notify(string title, string text) =>
        Osa("display notification (item 2 of argv) with title (item 1 of argv)", title, text);
}

public static class MacSystem
{
    public const string AppAgentLabel = "ai.redink.askinky";
    public const string FolderAgentLabel = "ai.redink.askinky.lesedienst";
    public const string LegacyAgentLabel = "ai.redink.lesedienst"; // "Red Ink Lesedienst" 1.0.0 (W415)

    public static string Run(string file, IEnumerable<string> args, bool ignoreErrors = false)
    {
        var psi = new ProcessStartInfo(file) { RedirectStandardOutput = true, RedirectStandardError = true, UseShellExecute = false };
        foreach (var a in args) psi.ArgumentList.Add(a);
        using var p = Process.Start(psi)!;
        var output = p.StandardOutput.ReadToEnd();
        var error = p.StandardError.ReadToEnd();
        p.WaitForExit();
        if (p.ExitCode != 0 && !ignoreErrors) throw new InvalidOperationException(Path.GetFileName(file) + " failed (" + p.ExitCode + "): " + error.Trim());
        return output;
    }

    public static void OpenUrl(string url) => Run("/usr/bin/open", new[] { url }, ignoreErrors: true);

    static string AgentsDir() => Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), "Library", "LaunchAgents");
    static string Esc(string s) => s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;").Replace("\"", "&quot;");
    static string Uid() => Run("/usr/bin/id", new[] { "-u" }).Trim();

    public static string AgentPlist(string label, IEnumerable<string> program, bool keepAlive)
    {
        var args = string.Join("", program.Select(a => "<string>" + Esc(a) + "</string>"));
        return "<?xml version=\"1.0\" encoding=\"UTF-8\"?>\n" +
               "<!DOCTYPE plist PUBLIC \"-//Apple//DTD PLIST 1.0//EN\" \"http://www.apple.com/DTDs/PropertyList-1.0.dtd\">\n" +
               "<plist version=\"1.0\"><dict>\n" +
               $"  <key>Label</key><string>{Esc(label)}</string>\n" +
               $"  <key>ProgramArguments</key><array>{args}</array>\n" +
               "  <key>RunAtLoad</key><true/>\n" +
               $"  <key>KeepAlive</key>{(keepAlive ? "<true/>" : "<false/>")}\n" +
               "  <key>LimitLoadToSessionType</key><string>Aqua</string>\n" +
               (keepAlive ? "  <key>ProcessType</key><string>Background</string>\n" : "  <key>ProcessType</key><string>Interactive</string>\n") +
               "</dict></plist>\n";
    }

    /// <summary>Writes (or rewrites) a LaunchAgent and loads it. Unchanged agents are left alone.</summary>
    public static void InstallAgent(string label, IEnumerable<string> program, bool keepAlive, bool loadNow)
    {
        var dir = AgentsDir();
        Directory.CreateDirectory(dir);
        var plist = Path.Combine(dir, label + ".plist");
        var text = AgentPlist(label, program, keepAlive);
        var same = File.Exists(plist) && File.ReadAllText(plist) == text;
        if (!same) File.WriteAllText(plist, text);
        if (!loadNow) return;
        var uid = Uid();
        var loaded = Run("/bin/launchctl", new[] { "print", $"gui/{uid}/{label}" }, ignoreErrors: true).Length > 0;
        if (loaded && same) return;
        if (loaded) Run("/bin/launchctl", new[] { "bootout", $"gui/{uid}/{label}" }, ignoreErrors: true);
        Run("/bin/launchctl", new[] { "bootstrap", $"gui/{uid}", plist }, ignoreErrors: true);
    }

    public static void RemoveAgent(string label)
    {
        var plist = Path.Combine(AgentsDir(), label + ".plist");
        Run("/bin/launchctl", new[] { "bootout", $"gui/{Uid()}/{label}" }, ignoreErrors: true);
        if (File.Exists(plist)) File.Delete(plist);
    }

    public static bool AgentInstalled(string label) => File.Exists(Path.Combine(AgentsDir(), label + ".plist"));

    /// <summary>Interactive screen capture (crosshair). Returns the PNG bytes or null when cancelled.</summary>
    public static byte[]? CaptureScreenArea()
    {
        var file = Path.Combine(Path.GetTempPath(), "askinky-ocr-" + Guid.NewGuid().ToString("N") + ".png");
        try
        {
            Run("/usr/sbin/screencapture", new[] { "-i", "-x", file }, ignoreErrors: true);
            return File.Exists(file) && new FileInfo(file).Length > 0 ? File.ReadAllBytes(file) : null;
        }
        finally { try { File.Delete(file); } catch { } }
    }
}
