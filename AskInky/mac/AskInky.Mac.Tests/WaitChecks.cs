// Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
// 2.2.33 W1040 (BUG-19210, BUG-19211): faults while a question is sent and while its answer is awaited, through the same commands
// the window uses. The time rule itself (limit, pauses, sleep) is shared with Windows and tested there with a clock of its own.
using System.Net;
using System.Text.Json.Nodes;
using RedInk.AskInky;
using RedInk.AskInky.Mac;

/// <summary>All folders of one test run lie in one folder, which is removed when the test program ends.</summary>
static class TestFolders
{
    static readonly string Root = Path.Combine(Path.GetTempPath(), "askinky-mac-test-" + Guid.NewGuid().ToString("N"));

    static TestFolders() => AppDomain.CurrentDomain.ProcessExit += (_, _) =>
    {
        try { Directory.Delete(Root, true); }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException) { Console.WriteLine("test folder left: " + Root); }
    };

    public static string New() => Directory.CreateDirectory(Path.Combine(Root, Guid.NewGuid().ToString("N"))).FullName;
}

static class WaitChecks
{
    const string Run1 = "11111111-2222-3333-4444-555555555555";
    const string Runs = "/runtime/v1/interactive/runs";
    const string Running = "{\"status\":\"RUNNING\"}";
    const string Done = "{\"status\":\"COMPLETED\",\"result\":\"Antwort\"}";
    const string Unknown = "{\"errorCode\":\"ORCHESTRATOR_RUN_NOT_FOUND\"}";

    static string Text(JsonObject o, string name) => o[name]?.ToString() ?? "";

    static string TempFolder() => TestFolders.New();

    static HelperApi Quick(FakeHelper fake, double faultLimitSeconds = 20) => new(fake)
    {
        PollFirst = TimeSpan.FromMilliseconds(5),
        PollMax = TimeSpan.FromMilliseconds(10),
        NewRunWait = () => new RunWait
        {
            FaultFirst = TimeSpan.FromMilliseconds(5), FaultMax = TimeSpan.FromMilliseconds(20),
            ReplyLimit = TimeSpan.FromMilliseconds(1500), FaultLimit = TimeSpan.FromSeconds(faultLimitSeconds),
        },
    };

    /// <summary>A Helper that accepts every question; the status queries take the replies in order, the last one stays.</summary>
    static FakeHelper Helper(string caps, params Func<HttpResponseMessage>[] replies)
    {
        var fake = new FakeHelper();
        var n = 0;
        fake.On("GET", "/runtime/v1/interactive/capabilities", _ => FakeHelper.Json(caps));
        fake.On("POST", Runs, _ => FakeHelper.Json("{\"run_id\":\"" + Run1 + "\",\"thread_id\":\"t-9\"}"));
        fake.On("POST", Runs + "/" + Run1 + "/cancel", _ => FakeHelper.Json("{}"));
        fake.On("GET", Runs + "/", _ => replies[Math.Min(n++, replies.Length - 1)]());
        return fake;
    }

    static int Asked(FakeHelper fake) => fake.Requests.Count(r => r.Method == "POST" && r.Path == Runs);
    static bool Cancelled(FakeHelper fake) => fake.Requests.Any(r => r.Path.EndsWith("/cancel", StringComparison.Ordinal));

    public static async Task RunAsync(Func<string, Func<Task<bool>>, Task> check, Func<AskInkyConfig> signed, string caps)
    {
        (CoreCommands Command, List<string> States) Commands(FakeHelper fake, double limit = 20)
        {
            var store = new ConfigStore(TempFolder());
            store.Save(signed());
            var states = new List<string>();
            return (new CoreCommands(store, Quick(fake, limit), _ => { }) { Notify = states.Add }, states);
        }

        foreach (var status in new[] { 500, 502, 503 })
            await check($"w1040 ask: HTTP {status} on the question -> own sentence, sent only once", async () =>
            {
                var fake = new FakeHelper();
                fake.On("GET", "/runtime/v1/interactive/capabilities", _ => FakeHelper.Json(caps));
                fake.On("POST", Runs, _ => FakeHelper.Json("{}", (HttpStatusCode)status));
                var a = await Commands(fake).Command.ExecuteAsync("ask", new JsonObject { ["question"] = "Frage" }, default);
                return Text(a, "code") == "serverErrorQuestion" && Text(a, "message").Contains("HTTP " + status) && !a.ContainsKey("runId") && Asked(fake) == 1;
            });

        await check("w1040 ask: a text service names the fault without a question", async () =>
        {
            var fake = new FakeHelper();
            fake.On("GET", "/runtime/v1/interactive/capabilities", _ => FakeHelper.Json(caps));
            fake.On("POST", Runs, _ => FakeHelper.Json("{}", HttpStatusCode.InternalServerError));
            try { await Commands(fake).Command.ExecuteAsync("transform", new JsonObject { ["action"] = "improve", ["text"] = "Ein Text" }, default); return false; }
            catch (HelperFailure f) { return f.Key == "serverError" && Asked(fake) == 1; }
        });

        var faults = new Dictionary<string, Func<HttpResponseMessage>>
        {
            ["HTTP 500"] = () => FakeHelper.Json("{}", HttpStatusCode.InternalServerError),
            ["HTTP 429"] = () => FakeHelper.Json("{}", HttpStatusCode.TooManyRequests),
            ["HTTP 404 of an older Helper with its own fault"] = () => FakeHelper.Json("{\"errorCode\":\"CHANNEL_COMPATIBILITY_ERROR\"}", HttpStatusCode.NotFound),
            ["network loss"] = () => throw new HttpRequestException("lost"),
            ["no reply in time"] = () => throw new TaskCanceledException("time limit"),
        };
        foreach (var (name, fault) in faults)
            await check($"w1040 wait: {name} -> the answer still arrives, asked once, the window is told", async () =>
            {
                var fake = Helper(caps, () => FakeHelper.Json(Running), fault, fault, () => FakeHelper.Json(Running), () => FakeHelper.Json(Done));
                var (command, states) = Commands(fake);
                var a = await command.ExecuteAsync("ask", new JsonObject { ["question"] = "Frage" }, default);
                return Text(a, "text") == "Antwort" && Text(a, "threadId") == "t-9" && Asked(fake) == 1 && !Cancelled(fake) && states.SequenceEqual(new[] { "interrupted", "connected" });
            });

        foreach (var status in new[] { 401, 402, 403 })
            await check($"w1040 wait: HTTP {status} ends at once, the run is kept", async () =>
            {
                var fake = Helper(caps, () => FakeHelper.Json("{}", (HttpStatusCode)status));
                var a = await Commands(fake).Command.ExecuteAsync("ask", new JsonObject { ["question"] = "Frage" }, default);
                return !a["ok"]!.GetValue<bool>() && Text(a, "runId") == Run1 && Text(a, "runThreadId") == "t-9" && Text(a, "runConversationId").Length > 0
                    && fake.Requests.Count(r => r.Method == "GET" && r.Path.StartsWith(Runs + "/", StringComparison.Ordinal)) == 1;
            });

        await check("w1040 wait: the Helper does not know the run -> ends, nothing kept", async () =>
        {
            var a = await Commands(Helper(caps, () => FakeHelper.Json(Unknown, HttpStatusCode.NotFound))).Command.ExecuteAsync("ask", new JsonObject { ["question"] = "Frage" }, default);
            return Text(a, "code") == "runGone" && !a.ContainsKey("runId");
        });

        await check("w1040 wait: after the limit the run is kept, the same question fetches the answer", async () =>
        {
            var up = false;
            var fake = Helper(caps, () => up ? FakeHelper.Json(Done) : FakeHelper.Json("{}", HttpStatusCode.ServiceUnavailable));
            var command = Commands(fake, 0.3).Command;
            var first = await command.ExecuteAsync("ask", new JsonObject { ["question"] = "Frage" }, default);
            up = true;
            var again = await command.ExecuteAsync("ask", new JsonObject
            {
                ["question"] = "Frage", ["runId"] = Text(first, "runId"), ["runThreadId"] = Text(first, "runThreadId"), ["runConversationId"] = Text(first, "runConversationId"),
            }, default);
            return Text(first, "code") == "interruptedKept" && Text(first, "runId") == Run1 && !Cancelled(fake)
                && Text(again, "text") == "Antwort" && Text(again, "threadId") == "t-9" && Text(again, "conversationId") == Text(first, "runConversationId") && Asked(fake) == 1;
        });

        foreach (var (name, reply) in new Dictionary<string, Func<HttpResponseMessage>>
        {
            ["unknown"] = () => FakeHelper.Json(Unknown, HttpStatusCode.NotFound),
            ["cancelled"] = () => FakeHelper.Json("{\"status\":\"CANCELLED\"}"),
        })
            await check($"w1040 fetch: a kept run that is {name} -> asked anew, once", async () =>
            {
                var fake = Helper(caps, reply, () => FakeHelper.Json(Done));
                var a = await Commands(fake).Command.ExecuteAsync("ask", new JsonObject { ["question"] = "Frage", ["runId"] = Run1, ["runThreadId"] = "alt", ["runConversationId"] = "alt" }, default);
                return Text(a, "text") == "Antwort" && Text(a, "threadId") == "t-9" && Text(a, "conversationId") != "alt" && Asked(fake) == 1;
            });

        await check("w1040 stop: also while the connection is interrupted, the run is cancelled", async () =>
        {
            using var person = new CancellationTokenSource();          // stops at the second fault, however slow the computer is
            var faults = 0;
            var fake = Helper(caps, () => { if (++faults == 2) person.Cancel(); return FakeHelper.Json("{}", HttpStatusCode.InternalServerError); });
            try { await Commands(fake).Command.ExecuteAsync("ask", new JsonObject { ["question"] = "Frage" }, person.Token); return false; }
            catch (OperationCanceledException) { return Cancelled(fake); }
        });

        // BUG-19412: stopped before the Helper has told the number of the run
        foreach (var command in new[] { "ask", "transform" })
            await check($"w1081 stop before the number ({command}): free at once, the run is cancelled when the number arrives", async () =>
            {
                using var go = new ManualResetEventSlim(false);
                using var person = new CancellationTokenSource();          // stops as soon as the question has arrived
                var fake = new FakeHelper();
                fake.On("GET", "/runtime/v1/interactive/capabilities", _ => FakeHelper.Json(caps));
                fake.On("POST", Runs, _ => { person.Cancel(); go.Wait(20000); return FakeHelper.Json("{\"run_id\":\"" + Run1 + "\",\"thread_id\":\"t-9\"}"); });
                fake.On("POST", Runs + "/" + Run1 + "/cancel", _ => FakeHelper.Json("{}"));
                var (core, states) = Commands(fake);
                var input = command == "ask" ? new JsonObject { ["question"] = "Frage" } : new JsonObject { ["action"] = "improve", ["text"] = "Ein Text" };
                try { await core.ExecuteAsync(command, input, person.Token); return false; }
                catch (OperationCanceledException) { }                  // comes back although the Helper has not replied
                var free = RunStart.Stopping && !Cancelled(fake);
                var finishing = core.FinishStoppedAsync();
                free = free && states.SequenceEqual(new[] { "stopped" }) && !finishing.IsCompleted;
                go.Set();
                await finishing;
                return free && Cancelled(fake) && Asked(fake) == 1 && !RunStart.Stopping;
            });

        await check("w1081 stop: nothing is told when no stopped question is open", async () =>
        {
            var (core, states) = Commands(Helper(caps, () => FakeHelper.Json(Done)));
            await core.ExecuteAsync("ask", new JsonObject { ["question"] = "Frage" }, default);
            await core.FinishStoppedAsync();
            return states.Count == 0;
        });

        await check("w1081 stop: quitting Ask Inky stops a running question and a running text service", () =>
        {
            var s = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "AskInkyMac", "AskInky.swift"));
            var quit = s.IndexOf("func applicationWillTerminate", StringComparison.Ordinal);
            return Task.FromResult(quit > 0 && s.IndexOf("Core.stopWaiting()", quit, StringComparison.Ordinal) > quit
                && s.Contains("if command == \"ask\" || command == \"transform\" { waiting.append(process) }") && s.Contains("waiting.removeAll { $0 === process }"));
        });

        await check("w1081 stop: the shell goes on at the word of the core and takes the late end only once", () =>
        {
            var s = File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "..", "..", "..", "..", "AskInkyMac", "AskInky.swift"));
            return Task.FromResult(s.Contains("lines.contains(\"askinky:stopped\")") && s.Contains("if once.done { return }") && s.Contains("DispatchQueue.main.async { deliver(answer) }")
                && !s.Contains("{ completion(answer) }"));
        });

        await check("w1040 text: four languages for every new sentence", () => Task.FromResult(
            new[] { "serverError", "serverErrorQuestion", "interruptedKept", "stillRunning", "runGone" }.All(key =>
            {
                var values = new[] { "de", "en", "fr", "it" }.Select(lang => Texts.Get(key, lang)).ToArray();
                return values.Distinct().Count() == 4 && values.All(v => v.Length > 0 && v != key && !v.Contains('ß'));
            })));
    }
}
