// Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
// W1040 (BUG-19211): waiting for the answer to a question, at ONE place for Windows and macOS. Before, one failed status query
// (a server fault, a short network loss, a restart of the Helper) lost an answer that the server went on to finish.
//   Repeated with growing pauses: 5xx, 429 (Retry-After is respected), network loss, a query without an answer in time, and 404
//   unless the Helper itself says that it does not know the run (older Helpers answer their own faults with 404 too).
//   Everything else ends the waiting at once.
// Only the query for an existing run is repeated. The question itself is never sent twice: the Helper makes a new run each time.
using System.Net;
using System.Text.Json;

namespace RedInk.AskInky;

public enum RunEnd
{
    /// <summary>The run has ended on the Helper; the body holds the answer.</summary>
    Finished,
    /// <summary>The Helper does not know this run.</summary>
    Gone,
    /// <summary>No usable reply for the whole time limit. The run may still finish.</summary>
    Interrupted,
    /// <summary>The Helper replies, but the run is still not finished.</summary>
    Unfinished,
}

public sealed record RunReply(RunEnd Outcome, string Status, string Body);

public sealed class RunWait
{
    public const string UnknownRunCode = "ORCHESTRATOR_RUN_NOT_FOUND";
    static readonly HashSet<string> Terminal = new(StringComparer.Ordinal) { "COMPLETED", "FAILED", "BLOCKED", "CANCELLED" };

    public TimeSpan PollFirst { get; set; } = TimeSpan.FromMilliseconds(700);
    public TimeSpan PollMax { get; set; } = TimeSpan.FromSeconds(2);
    public TimeSpan FaultFirst { get; set; } = TimeSpan.FromSeconds(1);
    public TimeSpan FaultMax { get; set; } = TimeSpan.FromSeconds(15);
    /// <summary>How long one query may wait for the first reply, and then for the text of it.</summary>
    public TimeSpan ReplyLimit { get; set; } = TimeSpan.FromSeconds(30);
    public TimeSpan BodyLimit { get; set; } = TimeSpan.FromSeconds(120);
    /// <summary>Failures without a success in between. Much longer than a restart of the Helper (about 90 seconds).</summary>
    public TimeSpan FaultLimit { get; set; } = TimeSpan.FromMinutes(10);
    public TimeSpan TotalLimit { get; set; } = TimeSpan.FromMinutes(30);

    /// <summary>Replaced in the tests only.</summary>
    public Func<TimeSpan> Clock { get; set; } = () => TimeSpan.FromMilliseconds(Environment.TickCount64);
    public Func<TimeSpan, CancellationToken, Task> Pause { get; set; } = Task.Delay;

    /// <param name="request">A new request for each query.</param>
    /// <param name="refused">The exception for a reply that ends the waiting (text of the platform).</param>
    /// <param name="progress">Seconds so far, and whether the connection is interrupted at the moment.</param>
    /// <exception cref="OperationCanceledException">Only when <paramref name="ct"/> was cancelled.</exception>
    public async Task<RunReply> WaitAsync(HttpClient http, Func<HttpRequestMessage> request, Func<HttpResponseMessage, Task<Exception>> refused,
        Action<int, bool>? progress, CancellationToken ct)
    {
        TimeSpan total = TimeSpan.Zero, faulty = TimeSpan.Zero;
        TimeSpan poll = PollFirst, next = PollFirst, faultPause = FaultFirst;
        try
        {
            while (true)
            {
                var before = Clock();
                await Pause(next, ct).ConfigureAwait(false);
                TimeSpan? retryAfter = null;
                var failed = false;
                using (var limit = CancellationTokenSource.CreateLinkedTokenSource(ct))
                {
                    limit.CancelAfter(ReplyLimit);
                    try
                    {
                        using var req = request();
                        using var res = await http.SendAsync(req, HttpCompletionOption.ResponseHeadersRead, limit.Token).ConfigureAwait(false);
                        limit.CancelAfter(BodyLimit);
                        if (res.IsSuccessStatusCode)
                        {
                            var body = await res.Content.ReadAsStringAsync(limit.Token).ConfigureAwait(false);
                            var status = Field(body, "status");
                            if (Terminal.Contains(status)) return new RunReply(RunEnd.Finished, status, body);
                        }
                        else if (res.StatusCode == HttpStatusCode.NotFound)
                        {
                            if (IsUnknownRun(await res.Content.ReadAsStringAsync(limit.Token).ConfigureAwait(false))) return new RunReply(RunEnd.Gone, "", "");
                            failed = true;
                        }
                        else if ((int)res.StatusCode >= 500 || res.StatusCode == HttpStatusCode.TooManyRequests)
                        {
                            failed = true;
                            retryAfter = RetryAfter(res);
                        }
                        else throw await refused(res).ConfigureAwait(false);
                    }
                    catch (Exception e) when (!ct.IsCancellationRequested && e is HttpRequestException or IOException or OperationCanceledException)
                    {
                        failed = true;
                    }
                }
                // A step that took longer than it can take: the computer was asleep. The time asleep does not count, and the
                // network gets the whole limit again after waking up.
                var spent = Clock() - before;
                if (spent > next + ReplyLimit + BodyLimit)
                {
                    spent = TimeSpan.Zero;
                    faulty = TimeSpan.Zero;
                    faultPause = FaultFirst;
                }
                total += spent;
                if (failed)
                {
                    faulty += spent;
                    next = faultPause;
                    faultPause = Shorter(FaultMax, faultPause * 2);
                    if (retryAfter > next) next = retryAfter.Value;
                    if (faulty + next > FaultLimit) return new RunReply(RunEnd.Interrupted, "", "");
                }
                else
                {
                    faulty = TimeSpan.Zero;
                    faultPause = FaultFirst;
                    poll = Shorter(PollMax, poll + TimeSpan.FromMilliseconds(200));
                    next = poll;
                    if (total >= TotalLimit) return new RunReply(RunEnd.Unfinished, "", "");
                }
                progress?.Invoke((int)total.TotalSeconds, failed);
            }
        }
        catch (Exception) when (ct.IsCancellationRequested)
        {
            throw new OperationCanceledException(ct);          // the person stopped, whatever the network said at that moment
        }
    }

    static TimeSpan Shorter(TimeSpan a, TimeSpan b) => a < b ? a : b;

    static TimeSpan? RetryAfter(HttpResponseMessage res)
    {
        var value = res.Headers.RetryAfter;
        if (value == null) return null;
        return value.Delta ?? (value.Date is { } date ? date - DateTimeOffset.UtcNow : null);
    }

    static bool IsUnknownRun(string body)
    {
        try { return Field(body, "errorCode") == UnknownRunCode; }
        catch (JsonException) { return false; }               // e.g. the page of a proxy
    }

    static string Field(string body, string name)
    {
        using var doc = JsonDocument.Parse(body);
        return doc.RootElement.ValueKind == JsonValueKind.Object && doc.RootElement.TryGetProperty(name, out var v) && v.ValueKind == JsonValueKind.String
            ? v.GetString() ?? "" : "";
    }
}
