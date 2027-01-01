// Part of "Red Ink" (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
// W1081 (BUG-19412): sending a question, at ONE place for Windows and macOS. The Helper tells the number of the run only in the
// reply to the question. Before, a stop within that first moment also dropped the request, so nobody knew the number any more: the
// run went on to its end on the server and was paid for.
// A stop leaves the caller free at once, and the end of the question itself decides what happens to the request:
//   not completely sent yet: the request is dropped at once. Nothing more of the text leaves the computer, and because its end is
//     missing, the Helper cannot start a run with it.
//   completely sent: the request goes on for a short time; when the number of the run arrives, the run is cancelled with it.
// The question is still sent only once.
using System.Net;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace RedInk.AskInky;

public static class RunStart
{
    static readonly HashSet<Task> late = new();

    /// <summary>How long a stopped request may still wait for the number of its run.</summary>
    public static TimeSpan Grace { get; set; } = TimeSpan.FromSeconds(30);

    /// <summary>A stopped question still waits for its number, or its run is being cancelled.</summary>
    public static bool Stopping { get { lock (late) return late.Count > 0; } }

    /// <summary>Before the program ends: waits until all stopped questions are dealt with, at most for the given time.</summary>
    public static Task FinishAsync(TimeSpan limit)
    {
        Task[] open;
        lock (late) open = late.ToArray();
        return open.Length == 0 ? Task.CompletedTask : Task.WhenAny(Task.WhenAll(open), Task.Delay(limit));
    }

    /// <summary>Work for a stopped question that the end of the program waits for. It is noted before this returns, and it is out of
    /// the list before its task ends.</summary>
    public static Task InBackground(Func<Task> work)
    {
        var ended = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        lock (late) late.Add(ended.Task);
        _ = Task.Run(async () =>
        {
            try { await work().ConfigureAwait(false); }
            catch (Exception) { }           // no reply in time or a refusal: there is nothing that could be cancelled from here
            finally
            {
                lock (late) late.Remove(ended.Task);
                ended.SetResult();
            }
        });
        return ended.Task;
    }

    /// <param name="request">Makes the request with the question. It is released here, after the reply.</param>
    /// <param name="cancelRun">Cancels the run with this number. Called on another thread, only after a stop before the reply.</param>
    /// <returns>The reply with its whole text.</returns>
    /// <exception cref="OperationCanceledException">At once when <paramref name="ct"/> was cancelled, or the time limit of the client.</exception>
    public static async Task<HttpResponseMessage> SendAsync(HttpClient http, Func<HttpRequestMessage> request, Action<string> cancelRun, CancellationToken ct)
    {
        ct.ThrowIfCancellationRequested();
        var limit = new CancellationTokenSource();
        var state = new State();
        var sending = Task.Run(async () =>
        {
            using var req = request();
            if (req.Content != null) req.Content = new Question(req.Content, await req.Content.ReadAsByteArrayAsync().ConfigureAwait(false), state);
            return await http.SendAsync(req, limit.Token).ConfigureAwait(false);
        });
        var stopped = new TaskCompletionSource(TaskCreationOptions.RunContinuationsAsynchronously);
        using (ct.Register(() =>
        {
            if (!state.Stop(out var sent)) return;
            if (sent) limit.CancelAfter(Grace);
            else limit.Cancel();
            // noted before the stop returns: the program may end right after it
            _ = InBackground(async () =>
            {
                try
                {
                    using var res = await sending.ConfigureAwait(false);
                    var run = res.IsSuccessStatusCode ? RunIdOf(await res.Content.ReadAsStringAsync().ConfigureAwait(false)) : "";
                    if (run.Length > 0) cancelRun(run);
                }
                finally { limit.Dispose(); }
            });
            stopped.SetResult();
        }))
        {
            await Task.WhenAny(sending, stopped.Task).ConfigureAwait(false);
            if (!state.Deliver()) throw new OperationCanceledException(ct);
        }
        try { return await sending.ConfigureAwait(false); }
        finally { limit.Dispose(); }
    }

    static string RunIdOf(string body)
    {
        using var doc = JsonDocument.Parse(body);
        var id = doc.RootElement.ValueKind == JsonValueKind.Object && doc.RootElement.TryGetProperty("run_id", out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() ?? "" : "";
        return Regex.IsMatch(id, "^[0-9a-fA-F-]{36}$") ? id : "";
    }

    /// <summary>The one place that decides between the stop, the end of the question and the reply.</summary>
    sealed class State
    {
        readonly object gate = new();
        bool stopped, sent, delivered;

        /// <summary>The person stops. false: the reply was there first. sent: the question had left completely.</summary>
        public bool Stop(out bool sent)
        {
            lock (gate)
            {
                sent = this.sent;
                if (delivered) return false;
                stopped = true;
                return true;
            }
        }

        /// <summary>The caller gets the reply. false: it was stopped before.</summary>
        public bool Deliver() { lock (gate) return !stopped && (delivered = true); }

        public void ThrowIfStopped() { lock (gate) if (stopped) throw new OperationCanceledException(); }

        /// <summary>The last byte may leave now.</summary>
        public void Complete()
        {
            lock (gate)
            {
                if (stopped) throw new OperationCanceledException();
                sent = true;
            }
        }
    }

    /// <summary>The text of the question. Its last byte leaves only when nobody has stopped until then.</summary>
    sealed class Question : HttpContent
    {
        const int Part = 16 * 1024;
        readonly byte[] bytes;
        readonly State state;

        public Question(HttpContent source, byte[] bytes, State state)
        {
            this.bytes = bytes;
            this.state = state;
            foreach (var header in source.Headers) Headers.TryAddWithoutValidation(header.Key, header.Value);
        }

        protected override bool TryComputeLength(out long length)
        {
            length = bytes.Length;
            return true;
        }

        protected override Task SerializeToStreamAsync(Stream stream, TransportContext? context) => SerializeToStreamAsync(stream, context, CancellationToken.None);

        protected override async Task SerializeToStreamAsync(Stream stream, TransportContext? context, CancellationToken ct)
        {
            var last = Math.Max(0, bytes.Length - 1);
            for (var at = 0; at < last; at += Part)
            {
                state.ThrowIfStopped();
                await stream.WriteAsync(bytes.AsMemory(at, Math.Min(Part, last - at)), ct).ConfigureAwait(false);
            }
            state.ThrowIfStopped();
            await stream.FlushAsync(ct).ConfigureAwait(false);          // so that only the last byte is left when the end is decided
            state.Complete();
            await stream.WriteAsync(bytes.AsMemory(last), ct).ConfigureAwait(false);
        }
    }
}
