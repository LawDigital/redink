// P18 W424 Ask Inky for macOS 2.2.0: "askinky-core" command interface for the native shell (AskInky.swift).
// Usage: askinky-core <command>   (request as JSON on stdin where needed, answer as one JSON object on stdout)
//   status | caps | ask | transform | file-text | ocr | save-choice | setup | autostart
//   signin | signout | folders | sharing | settings            (interactive, with the system's own dialogs)
//   update-check | update-later | update-install | update-apply | update-confirm   (P18 W628: in-app update, Updater.cs)
//   --agent                                                     (Lesedienst background agent, LaunchAgent)
// Answers: {"ok":true,...} or {"ok":false,"code":"<key>","message":"<text in the person's language>"}.
// The device token never leaves this program: the shell only gets texts and choices.
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.Json.Nodes;
using RedInk.Lesedienst;

namespace RedInk.AskInky.Mac;

public static class Program
{
    public static async Task<int> Main(string[] args)
    {
        Console.OutputEncoding = new System.Text.UTF8Encoding(false);
        Console.InputEncoding = new System.Text.UTF8Encoding(false);
        using var cts = new CancellationTokenSource();
        // The shell ends a request with SIGTERM ("Abbrechen"); a running question is then cancelled on the Helper too.
        using var term = PosixSignalRegistration.Create(PosixSignal.SIGTERM, ctx => { ctx.Cancel = true; cts.Cancel(); });
        var store = new ConfigStore();
        var command = args.Length > 0 ? args[0] : "status";
        if (command == "--agent") return await Agent.RunAsync(store, cts.Token);
        // W911 (BUG-13918): long-running dictation receiver, one JSON line per event (see Dictation.cs).
        if (command == "--dictation") return await Dictation.RunAsync(store, new HelperApi(), cts.Token);
        var app = new CoreCommands(store, new HelperApi(), MacSystem.OpenUrl);
        // stdout carries the one answer at the end; what the window shows meanwhile goes to stderr, one line per change.
        app.Notify = state => { Console.Error.Write("askinky:" + state + "\n"); Console.Error.Flush(); };
        JsonObject answer;
        try
        {
            var input = CoreCommands.TakesInput(command) ? ReadInput() : new JsonObject();
            answer = await app.ExecuteAsync(command, input, cts.Token);
        }
        catch (Exception e)
        {
            answer = CoreCommands.Failure(e, app.Language);
        }
        await app.FinishStoppedAsync();
        Console.Out.Write(answer.ToJsonString());
        Console.Out.Flush();
        return 0;
    }

    static JsonObject ReadInput()
    {
        var text = Console.In.ReadToEnd();
        return string.IsNullOrWhiteSpace(text) ? new JsonObject() : JsonNode.Parse(text) as JsonObject ?? new JsonObject();
    }
}

/// <summary>All commands; separated from Main so that the tests on Windows can drive them with a fake Helper.</summary>
public sealed class CoreCommands
{
    readonly ConfigStore store;
    readonly HelperApi api;
    readonly Action<string> openBrowser;
    readonly Updater updater;
    public string Language { get; private set; }
    /// <summary>2.2.33: "interrupted" and "connected" while a question waits for its answer. 2.2.34: "stopped", see below.</summary>
    public Action<string>? Notify { get; set; }

    /// <summary>2.2.34 (BUG-19412): a question was stopped before the Helper told the number of its run. The window is told that it is
    /// free; this program lives on until the run is cancelled, or until the number does not come any more.</summary>
    public async Task FinishStoppedAsync()
    {
        if (!RunStart.Stopping) return;
        Notify?.Invoke("stopped");
        await RunStart.FinishAsync(RunStart.Grace + TimeSpan.FromSeconds(10)).ConfigureAwait(false);
    }

    public CoreCommands(ConfigStore store, HelperApi api, Action<string> openBrowser, Updater? updater = null)
    {
        this.store = store;
        this.api = api;
        this.openBrowser = openBrowser;
        this.updater = updater ?? new Updater(store, api);
        var c = store.Load();
        Language = Texts.Lang(c.UiLanguage.Length > 0 ? c.UiLanguage : Environment.GetEnvironmentVariable("ASKINKY_LANG") ?? Environment.GetEnvironmentVariable("LANG"));
    }

    /// <summary>Commands that read a JSON request from stdin. P18 W628 (BUG-8480): "setup-link" was missing here in
    /// 2.2.3, so the set-up link from the shell never reached the core (always "setup.invalid").</summary>
    public static bool TakesInput(string command) => command is "ask" or "transform" or "file-text" or "save-choice" or "setup"
        or "autostart" or "setup-link" or "update-check" or "update-later" or "update-install" or "update-apply" or "update-confirm";

    public static JsonObject Failure(Exception e, string lang)
    {
        var key = e switch
        {
            HelperFailure f => f.Key,
            JailException => "",
            OperationCanceledException => "cancelled",
            HttpRequestException => "networkError",
            JsonException => "invalidResponse",
            _ => "error.generic",
        };
        var message = e is JailException j ? j.Message : Texts.Get(key, lang);
        if (e is HelperFailure hf && hf.Status > 0 && hf.Key is "httpError" or "serverError" or "serverErrorQuestion" or "update.download" or "pairingFailed" or "registrationFailed" or "microsoftFailed")
            message += " (HTTP " + hf.Status + ")";
        return new JsonObject { ["ok"] = false, ["code"] = key.Length > 0 ? key : "folder", ["message"] = message };
    }

    static string S(JsonObject o, string k) { try { return o[k]?.GetValue<string>() ?? ""; } catch { return o[k]?.ToString() ?? ""; } }
    static bool B(JsonObject o, string k) { try { return o[k]?.GetValue<bool>() ?? false; } catch { return false; } }
    static int I(JsonObject o, string k) { try { return o[k]?.GetValue<int>() ?? 0; } catch { return 0; } }
    /// <summary>The app bundle: given by the shell, else the bundle this core lives in.</summary>
    static string AppPath(JsonObject o) => S(o, "appPath") is { Length: > 0 } p ? p : Updater.OwnBundle();

    AskInkyConfig SignedInConfig()
    {
        var c = store.Load();
        if (!c.SignedIn || c.HelperUrl.Length == 0) throw new HelperFailure("notSignedIn");
        return c;
    }

    public async Task<JsonObject> ExecuteAsync(string command, JsonObject input, CancellationToken ct)
    {
        switch (command)
        {
            case "status": return Status();
            case "caps": return await CapsAsync(ct);
            case "ask": return await AskAsync(input, ct);
            case "transform": return await TransformAsync(input, ct);
            case "file-text": return await FileTextAsync(input, ct);
            case "ocr": return await OcrAsync(ct);
            case "save-choice": return SaveChoice(input);
            case "setup": return Setup(input);
            case "autostart": return Autostart(input);
            case "signin": return await SignInAsync(ct);
            case "setup-link": return await SetupLinkAsync(input, ct);
            case "signout": return await SignOutAsync(ct);
            case "folders": return Folders();
            case "sharing": return SharingDialog();
            case "settings": return SettingsDialog();
            // P18 W628: in-app update (the shell shows the dialog; checks and the swap are done here).
            case "update-check": return await updater.CheckAsync(AppPath(input), B(input, "force"), B(input, "manual"), Language, ct);
            case "update-later": return updater.Later(S(input, "version"));
            case "update-install": return await updater.InstallAsync(S(input, "version"), AppPath(input), ct);
            case "update-apply":
                return await updater.ApplyCheckedAsync(S(input, "version"), AppPath(input), I(input, "pid"), I(input, "confirmSeconds"), !input.ContainsKey("relaunch") || B(input, "relaunch"), ct);
            case "update-confirm": return updater.Confirm(AppPath(input));
            default: return new JsonObject { ["ok"] = false, ["code"] = "unknownCommand", ["message"] = "unknown command" };
        }
    }

    // ------------------------------------------------------------------ status, capabilities, questions

    /// <summary>Tells the shell whether the account is still the same one. With a user id the server and the id decide (a new
    /// sign-in of the same person keeps the conversation); without one (key only) the licence user and the key do. The key itself
    /// never leaves this program: only a shortened SHA-256 of it.</summary>
    public static string AccountMark(AskInkyConfig c)
    {
        if (!c.SignedIn) return "";
        if (c.UserId.Length > 0) return c.HelperUrl + "|" + c.UserId;
        var key = System.Security.Cryptography.SHA256.HashData(System.Text.Encoding.UTF8.GetBytes(c.LicenseUser + "\n" + c.ApiKey));
        return c.HelperUrl + "|key:" + Convert.ToHexString(key, 0, 16);
    }

    public JsonObject Status()
    {
        var c = store.Load();
        var grants = new GrantStore(store.Directory);
        var (state, error, shares) = new SharingFiles(store.Directory).ReadShares();
        return new JsonObject
        {
            ["ok"] = true,
            ["version"] = HelperApi.ClientVersion,
            ["signedIn"] = c.SignedIn,
            ["helperUrl"] = c.HelperUrl,
            ["account"] = AccountMark(c),   // W1040 round 6: another account = another conversation
            ["language"] = Language,
            ["translateTarget"] = c.TranslateTarget,
            ["startAtLogin"] = c.StartAtLogin,
            ["lesedienst"] = new JsonObject
            {
                ["enabled"] = c.LesedienstEnabled,
                ["folders"] = grants.Roots.Count,
                ["state"] = state,
                ["error"] = error,
                ["allowOthers"] = c.LesedienstAllowOthers,
                ["shares"] = shares?.Count ?? 0,
                ["pending"] = shares?.Count(s => s.State == "PENDING") ?? 0,
            },
        };
    }

    public async Task<JsonObject> CapsAsync(CancellationToken ct)
    {
        var c = SignedInConfig();
        var caps = await api.GetCapabilitiesAsync(c, ct);
        var models = new JsonArray();
        IEnumerable<ModelCapability> list = caps?.Models ?? await api.GetModelsAsync(c, ct);
        foreach (var m in list)
            models.Add(new JsonObject
            {
                ["key"] = m.Key, ["name"] = m.Name, ["thinkingStart"] = m.ThinkingStart, ["webGrounding"] = m.WebGrounding,
                ["thinkingLevels"] = new JsonArray(m.ThinkingLevels.Select(l => (JsonNode)l).ToArray()),
            });
        return new JsonObject
        {
            ["ok"] = true,
            ["modern"] = caps != null,
            ["web"] = caps?.WebSearchAvailable ?? false,
            ["defaultModel"] = caps?.DefaultModelKey ?? "",
            ["model"] = c.Model,
            ["thinkingLevel"] = c.ThinkingLevel,
            ["webSearch"] = c.WebSearch,
            ["models"] = models,
        };
    }

    public async Task<JsonObject> AskAsync(JsonObject input, CancellationToken ct)
    {
        var c = SignedInConfig();
        var question = S(input, "question").Trim();
        if (question.Length == 0) throw new HelperFailure("emptyText");
        var model = S(input, "model");
        if (input.ContainsKey("model")) c.Model = model;
        var options = new AskOptions
        {
            ThinkingLevel = input.ContainsKey("thinking") ? S(input, "thinking") : c.ThinkingLevel,
            Web = input.ContainsKey("web") ? B(input, "web") : c.WebSearch,
            ConversationId = S(input, "conversationId") is { Length: > 0 } conv ? conv : HelperApi.NewConversationId(),
            ThreadId = S(input, "threadId"),
        };
        var interrupted = false;
        void Progress(int seconds, bool now)
        {
            if (now == interrupted) return;
            interrupted = now;
            Notify?.Invoke(now ? "interrupted" : "connected");
        }
        // BUG-19211: the same question was accepted before and its answer did not arrive: fetch it, do not ask (and pay) twice.
        var earlier = new AskOptions { RunId = S(input, "runId"), RunThreadId = S(input, "runThreadId"), ConversationId = S(input, "runConversationId") };
        var current = earlier;
        try
        {
            AskOutcome? outcome = null;
            if (HelperApi.IsRunId(earlier.RunId))
            {
                outcome = await api.WaitForRunAsync(c, earlier.RunId, earlier, Progress, ct);
                if (outcome?.Status == "CANCELLED") outcome = null;          // there is no answer to fetch
                if (outcome != null) outcome.ThreadId = earlier.RunThreadId;
            }
            if (outcome == null)
            {
                current = options;
                outcome = await api.AskAsync(c, await api.GetCapabilitiesAsync(c, ct), question, S(input, "text"), options, Progress, ct);
            }
            return new JsonObject
            {
                ["ok"] = true, ["text"] = outcome.Text, ["plain"] = PlainText.FromMarkdown(outcome.Text), ["threadId"] = outcome.ThreadId, ["status"] = outcome.Status,
                ["conversationId"] = current.ConversationId,
            };
        }
        catch (Exception e) when (!ct.IsCancellationRequested)
        {
            var failure = e is OperationCanceledException ? new HelperFailure("timeout") : e;          // nobody stopped it
            var answer = Failure(failure, Language);
            if (HelperApi.IsRunId(current.RunId) && failure is not HelperFailure { Key: "runGone" })
            {
                answer["runId"] = current.RunId;                 // the window keeps it with the question
                answer["runThreadId"] = current.RunThreadId;
                answer["runConversationId"] = current.ConversationId;
            }
            return answer;
        }
    }

    public async Task<JsonObject> TransformAsync(JsonObject input, CancellationToken ct)
    {
        var c = SignedInConfig();
        var action = S(input, "action");
        if (!Transforms.Actions.Contains(action)) throw new HelperFailure("invalidResponse");
        var text = S(input, "text");
        Transforms.Validate(text);
        var caps = await api.GetCapabilitiesAsync(c, ct);
        var instruction = Transforms.Instruction(action, c.TranslateTarget);
        // Text transforms never use web search and take the model's start thinking level (fast); the person's model.
        var options = new AskOptions
        {
            ConversationId = HelperApi.NewConversationId(), Web = false, ThinkingLevel = "",
            SystemPromptOverride = Transforms.EditorInstruction,
            TemperatureOverride = 0.2,
            // The other app waits for a text service (170 seconds at most), so the person gets the reason before that.
            FaultLimit = TimeSpan.FromSeconds(120),
        };
        var outcome = await api.AskAsync(c, caps, instruction, text, options, null, ct);
        if (outcome.Status is not ("" or "COMPLETED") || outcome.Text.Trim().Length == 0)
            return new JsonObject { ["ok"] = false, ["code"] = "noAnswer", ["message"] = outcome.Text.Trim().Length > 0 ? outcome.Text : Texts.Get("noAnswer", Language, outcome.Status) };
        return new JsonObject { ["ok"] = true, ["text"] = Transforms.Clean(outcome.Text, text) };
    }

    public async Task<JsonObject> FileTextAsync(JsonObject input, CancellationToken ct)
    {
        var c = SignedInConfig();
        var path = S(input, "path");
        if (path.Length == 0 || !File.Exists(path)) throw new HelperFailure("fileUnreadable");
        var info = new FileInfo(path);
        if (info.Length > 25_000_000) throw new HelperFailure("fileTooLarge");
        var text = await api.FileTextAsync(c, info.Name, await File.ReadAllBytesAsync(path, ct), "application/octet-stream", ct);
        return new JsonObject { ["ok"] = true, ["text"] = text, ["name"] = info.Name };
    }

    async Task<JsonObject> OcrAsync(CancellationToken ct)
    {
        var c = SignedInConfig();
        var png = MacSystem.CaptureScreenArea();
        if (png == null) throw new HelperFailure("ocrCancelled");
        try
        {
            var text = await api.FileTextAsync(c, "selection.png", png, "image/png", ct);
            return new JsonObject { ["ok"] = true, ["text"] = text };
        }
        catch (HelperFailure f) when (f.Key == "fileUnreadable") { throw new HelperFailure("ocrFailed"); }
    }

    public JsonObject SaveChoice(JsonObject input)
    {
        var c = store.Load();
        if (input.ContainsKey("model")) c.Model = S(input, "model");
        if (input.ContainsKey("thinking")) c.ThinkingLevel = S(input, "thinking");
        if (input.ContainsKey("web")) c.WebSearch = B(input, "web");
        store.Save(c);
        return new JsonObject { ["ok"] = true };
    }

    // ------------------------------------------------------------------ installation (LaunchAgents) and migration

    /// <summary>Called by the app at every start (idempotent): take over "Red Ink Lesedienst" 1.0.0, remove its agent,
    /// keep the folder agent and the login item as set.</summary>
    JsonObject Setup(JsonObject input)
    {
        var migrated = store.MigrateFromLesedienst();
        if (MacSystem.AgentInstalled(MacSystem.LegacyAgentLabel)) MacSystem.RemoveAgent(MacSystem.LegacyAgentLabel);
        var core = Environment.ProcessPath ?? throw new InvalidOperationException("program path unknown");
        MacSystem.InstallAgent(MacSystem.FolderAgentLabel, new[] { core, "--agent" }, keepAlive: true, loadNow: true);
        var c = store.Load();
        ApplyLoginItem(c.StartAtLogin, S(input, "appPath"));
        return new JsonObject { ["ok"] = true, ["migrated"] = migrated, ["signedIn"] = c.SignedIn };
    }

    JsonObject Autostart(JsonObject input)
    {
        var c = store.Load();
        c.StartAtLogin = B(input, "enabled");
        store.Save(c);
        ApplyLoginItem(c.StartAtLogin, S(input, "appPath"));
        return new JsonObject { ["ok"] = true, ["startAtLogin"] = c.StartAtLogin };
    }

    static void ApplyLoginItem(bool enabled, string appPath)
    {
        if (enabled && appPath.EndsWith(".app", StringComparison.OrdinalIgnoreCase))
            MacSystem.InstallAgent(MacSystem.AppAgentLabel, new[] { "/usr/bin/open", "-a", appPath, "--args", "--login" }, keepAlive: false, loadNow: false);
        else if (!enabled)
            MacSystem.RemoveAgent(MacSystem.AppAgentLabel);
    }

    // ------------------------------------------------------------------ sign-in (system dialogs)

    async Task<JsonObject> SignInAsync(CancellationToken ct)
    {
        var title = Texts.Get("app", Language);
        var current = store.Load();
        var url = Dialog.Ask(title, Texts.Get("serverAsk", Language), current.HelperUrl).Trim();
        var email = "";
        if (url.Length == 0 || url == "https://")
        {
            email = Dialog.Ask(title, Texts.Get("emailAsk", Language), "").Trim();
            if (email.Length == 0) return Cancelled();
            var search = await api.DiscoverHelperDetailedAsync(email, ct);
            url = search.Url;
            if (url.Length == 0)
            {
                // 2.2.9 (BUG-11901): internal servers are often not found from the e-mail domain -> type the address.
                // 2.2.13 W925 (BUG-14481): the message says why (server not set up for the domain, nothing answered).
                var reason = search.Reason();
                Dialog.Alert(title, Texts.Get(reason.Key, Language, reason.Args));
                url = Dialog.Ask(title, Texts.Get("serverAsk", Language), "https://").Trim();
                if (url.Length == 0 || url == "https://") return Cancelled();
            }
            else Dialog.Notify(title, Texts.Get("serverFound", Language, url));
        }
        if (!url.Contains("://", StringComparison.Ordinal)) url = "https://" + url;
        url = HelperApi.NormalizeHelperUrl(url);
        var offer = await api.GetSignInOfferAsync(url, ct);
        for (var attempt = 0; !offer.Reachable && attempt < 2; attempt++)
        {
            // 2.2.9 (BUG-11901): a server that does not answer is named, and the address can be corrected.
            Dialog.Alert(title, Texts.Get("serverUnreachable", Language, url));
            var again = Dialog.Ask(title, Texts.Get("serverAsk", Language), url).Trim();
            if (again.Length == 0 || again == "https://") return Cancelled();
            if (!again.Contains("://", StringComparison.Ordinal)) again = "https://" + again;
            url = HelperApi.NormalizeHelperUrl(again);
            offer = await api.GetSignInOfferAsync(url, ct);
        }
        var choices = new List<string>();
        if (offer.Microsoft) choices.Add(Texts.Get("signInMicrosoft", Language));
        choices.Add(Texts.Get("signInLink", Language));
        if (offer.MailPairing || !offer.Microsoft) choices.Add(Texts.Get("signInMail", Language));
        var choice = Dialog.Buttons(title, Texts.Get("signInHow", Language), choices.TakeLast(3).ToArray());
        if (choice.Length == 0) return Cancelled();
        AskInkyConfig issued;
        if (choice == Texts.Get("signInMicrosoft", Language))
        {
            Dialog.Notify(title, Texts.Get("msBrowser", Language));
            issued = await api.SignInWithMicrosoftAsync(url, current, openBrowser, ct);
        }
        else if (choice == Texts.Get("signInLink", Language))
        {
            var link = Dialog.Ask(title, Texts.Get("linkAsk", Language), "").Trim();
            if (link.Length == 0) return Cancelled();
            issued = await api.RegisterWithLinkAsync(link, current, ct);
        }
        else
        {
            if (email.Length == 0) email = Dialog.Ask(title, Texts.Get("emailAsk", Language), "").Trim();
            if (email.Length == 0) return Cancelled();
            var pairing = await api.StartPairingAsync(url, email, Language, ct);
            Dialog.Notify(title, Texts.Get("mailSent", Language, pairing.Code));
            // The dialog stays open while Ask Inky waits; "Abbrechen" in the shell ends this program (SIGTERM).
            issued = await api.CompletePairingAsync(url, pairing, current, ct);
        }
        store.Save(issued);
        Dialog.Alert(title, Texts.Get("signedIn", Language));
        return new JsonObject { ["ok"] = true, ["signedIn"] = true };
    }

    /// <summary>P18 W626c: redink-askinky://setup?helper=..&amp;setup_token=.. (same routes as Windows W625). Read-only
    /// preview first; the person confirms server and account; then exactly one redeem of the one-time token.</summary>
    public async Task<JsonObject> SetupLinkAsync(JsonObject input, CancellationToken ct)
    {
        var title = Texts.Get("app", Language);
        var parsed = HelperApi.ParseSetupLink(S(input, "url"));
        if (parsed is null) return Problem("setup.invalid");
        var (helper, token) = parsed.Value;
        var preview = await api.GetSetupPreviewAsync(helper, token, ct);
        if (preview.Problem.Length > 0)
            return Problem(preview.Problem == "mismatch" ? "setup.invalid" : "setup." + preview.Problem);
        if (preview.SignIn == "microsoft")
        {
            // 2.2.10 (BUG-13322, P41-O005): the link passes on the server address, so "Sign in" already shows it. An
            // existing sign-in or address is never changed.
            var known = store.Load();
            if (!known.SignedIn && known.HelperUrl.Length == 0) { known.HelperUrl = HelperApi.NormalizeHelperUrl(helper); store.Save(known); }
            return Problem("setup.microsoft");
        }
        var host = new Uri(helper).Host;
        var account = preview.DisplayName.Length > 0 ? $"{preview.DisplayName} ({preview.Account})" : preview.Account;
        var question = Texts.Get("setup.confirm", Language, host, account);
        var current = store.Load();
        if (current.SignedIn && current.HelperUrl.Length > 0 &&
            !string.Equals(HelperApi.Origin(current.HelperUrl), HelperApi.Origin(helper), StringComparison.OrdinalIgnoreCase))
            question += "\n\n" + Texts.Get("setup.replace", Language, new Uri(HelperApi.NormalizeHelperUrl(current.HelperUrl)).Host);
        var connect = Texts.Get("setup.connect", Language);
        var choice = Dialog.Buttons(title, question, new[] { Texts.Get("cancel", Language), connect });
        if (choice != connect) return Cancelled();
        var issued = await api.RedeemSetupAsync(helper, token, "Ask Inky (Mac " + Environment.MachineName + ")", current, ct);
        store.Save(issued);
        Dialog.Alert(title, Texts.Get("signedIn", Language));
        return new JsonObject { ["ok"] = true, ["signedIn"] = true };
    }

    JsonObject Problem(string key) => new() { ["ok"] = false, ["code"] = key, ["message"] = Texts.Get(key, Language) };
    JsonObject Cancelled() => new() { ["ok"] = false, ["code"] = "cancelled", ["message"] = Texts.Get("cancelled", Language) };

    public async Task<JsonObject> SignOutAsync(CancellationToken ct)
    {
        var c = store.Load();
        if (c.SignedIn && c.HelperUrl.Length > 0) await api.LogoutAsync(c, ct);
        var fresh = new AskInkyConfig
        {
            UiLanguage = c.UiLanguage, TranslateTarget = c.TranslateTarget, StartAtLogin = c.StartAtLogin,
            LesedienstEnabled = c.LesedienstEnabled, LesedienstAllowOthers = c.LesedienstAllowOthers, SystemPrompt = c.SystemPrompt,
        };
        store.Save(fresh);
        return new JsonObject { ["ok"] = true, ["message"] = Texts.Get("signedOut", Language) };
    }

    // ------------------------------------------------------------------ Lesedienst folders and sharing (system dialogs)

    JsonObject Folders()
    {
        var grants = new GrantStore(store.Directory);
        var title = Texts.Get("folders.title", Language);
        while (true)
        {
            var roots = grants.Roots;
            var list = roots.Count == 0 ? Texts.Get("folders.none", Language)
                : string.Join("\n", roots.Select(r => $"• {r.Label} ({Texts.Get(r.Writable ? "folders.readWrite" : "folders.readOnly", Language)})\n   {r.LocalPath}"));
            var add = Texts.Get("folders.add", Language);
            var remove = Texts.Get("folders.remove", Language);
            var done = Texts.Get("folders.done", Language);
            var choice = Dialog.Buttons(title, Texts.Get("folders.intro", Language) + "\n\n" + list, roots.Count > 0 ? new[] { remove, add, done } : new[] { add, done });
            if (choice == add)
            {
                var path = Dialog.ChooseFolder(Texts.Get("folders.pick", Language));
                if (path.Length == 0) continue;
                var ro = Texts.Get("folders.readOnly", Language);
                var rw = Texts.Get("folders.readWrite", Language);
                var mode = Dialog.Buttons(title, Texts.Get("folders.writeAsk", Language), new[] { rw, ro });
                if (mode.Length == 0) continue;
                try { grants.Add(path, writable: mode == rw); }
                catch (JailException e) { Dialog.Alert(title, e.Message); }
            }
            else if (choice == remove)
            {
                var pick = Dialog.Choose(title, Texts.Get("folders.removeAsk", Language), roots.Select(r => r.Label).ToArray());
                var root = roots.FirstOrDefault(r => r.Label == pick);
                // P36-053 (BUG-10095): a busy or unreadable list is refused with a message instead of ending the program.
                if (root != null) { try { grants.Remove(root.Id); } catch (JailException e) { Dialog.Alert(title, e.Message); } }
            }
            else return new JsonObject { ["ok"] = true, ["folders"] = grants.Roots.Count };
        }
    }

    public static string ShareLine(ShareInfo s, string lang) =>
        $"• {s.Name} ({Texts.Get(s.Mode.Equals("READ_WRITE", StringComparison.OrdinalIgnoreCase) ?"sharing.write" : "sharing.read", lang)})" +
        (s.State == "PENDING" ? " – " + Texts.Get("sharing.pending", lang) : "");

    JsonObject SharingDialog()
    {
        var files = new SharingFiles(store.Directory);
        var title = Texts.Get("sharing.title", Language);
        while (true)
        {
            var c = store.Load();
            files.Binding = SharingFiles.BindingOf(c.HelperUrl, c.UserId);   // P36-035 (BUG-10094)
            var (_, _, shares) = files.ReadShares();
            var (approved, refused) = files.ReadDecisions();
            var visible = (shares ?? new List<ShareInfo>()).Where(s => !refused.Contains(s.Id))
                .Select(s => approved.Contains(s.Id) ? s with { State = "ACTIVE" } : s).ToList();
            string text;
            if (shares == null) text = Texts.Get("sharing.agentOff", Language);
            else text = Texts.Get("sharing.intro", Language) + "\n\n" + (visible.Count == 0 ? Texts.Get("sharing.none", Language) : string.Join("\n", visible.Select(s => ShareLine(s, Language))));
            if (!c.LesedienstAllowOthers) text += "\n\n" + Texts.Get("sharing.off", Language);
            var buttons = new List<string>();
            var pending = visible.Where(s => s.State == "PENDING").ToList();
            if (pending.Count > 0) buttons.Add(Texts.Get("sharing.approve", Language));
            else if (visible.Count > 0) buttons.Add(Texts.Get("sharing.removeOne", Language));
            buttons.Add(Texts.Get(c.LesedienstAllowOthers ? "sharing.switchOff" : "sharing.switchOn", Language));
            buttons.Add(Texts.Get("folders.done", Language));
            var choice = Dialog.Buttons(title, text, buttons.ToArray());
            if (choice == Texts.Get("sharing.approve", Language))
            {
                var pick = Dialog.Choose(title, Texts.Get("sharing.pick", Language), pending.Select(s => ShareLine(s, Language)).ToArray());
                var share = pending.FirstOrDefault(s => ShareLine(s, Language) == pick);
                if (share != null) { try { files.Decide(share.Id, approve: true); } catch (Exception e) when (e is IOException or JailException) { Dialog.Alert(title, Texts.Get("sharing.saveFailed", Language)); } }
            }
            else if (choice == Texts.Get("sharing.removeOne", Language))
            {
                var pick = Dialog.Choose(title, Texts.Get("sharing.pick", Language), visible.Select(s => ShareLine(s, Language)).ToArray());
                var share = visible.FirstOrDefault(s => ShareLine(s, Language) == pick);
                if (share != null) { try { files.Decide(share.Id, approve: false); } catch (Exception e) when (e is IOException or JailException) { Dialog.Alert(title, Texts.Get("sharing.saveFailed", Language)); } }
            }
            else if (choice == Texts.Get("sharing.switchOff", Language) || choice == Texts.Get("sharing.switchOn", Language))
            {
                c.LesedienstAllowOthers = !c.LesedienstAllowOthers;
                store.Save(c);
            }
            else return new JsonObject { ["ok"] = true };
        }
    }

    // ------------------------------------------------------------------ settings (system dialogs)

    /// <summary>2.2.22 (DARO UID 2546, BUG-18933): two lines for the settings: installed version, last search for updates.</summary>
    public static string VersionText(Updater updater, string lang)
    {
        var last = updater.LastCheck;
        return Texts.Get("settings.version", lang, HelperApi.ClientVersion) + "\n" + (last is { } at
            ? Texts.Get("settings.lastCheck", lang, at.ToLocalTime().ToString("dd.MM.yyyy HH:mm", System.Globalization.CultureInfo.InvariantCulture))
            : Texts.Get("settings.neverChecked", lang));
    }

    JsonObject SettingsDialog()
    {
        var c = store.Load();
        var title = Texts.Get("settings.title", Language);
        // 1. Target language for "Ask Inky: Übersetzen"
        var auto = Texts.Get("settings.translateAuto", Language);
        var options = new List<string> { auto };
        options.AddRange(Transforms.Languages.Select(code => Texts.Get("lang." + code, Language) + " (" + code + ")"));
        var pick = Dialog.Choose(title, VersionText(updater, Language) + "\n\n" + Texts.Get("settings.translate", Language), options.ToArray());
        if (pick.Length > 0) c.TranslateTarget = pick == auto ? "" : pick[(pick.LastIndexOf('(') + 1)..^1];
        // 2. Language of Ask Inky
        var system = Texts.Get("settings.languageSystem", Language);
        var langs = new[] { system, "Deutsch (de)", "English (en)", "Français (fr)", "Italiano (it)" };
        var lp = Dialog.Choose(title, Texts.Get("settings.language", Language), langs);
        if (lp.Length > 0) c.UiLanguage = lp == system ? "" : lp[(lp.LastIndexOf('(') + 1)..^1];
        store.Save(c);
        return new JsonObject { ["ok"] = true, ["translateTarget"] = c.TranslateTarget, ["language"] = c.UiLanguage };
    }
}
