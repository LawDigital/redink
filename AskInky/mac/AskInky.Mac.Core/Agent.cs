// P18 W424 Ask Inky for macOS: the Lesedienst background agent ("askinky-core --agent", started by the LaunchAgent
// ai.redink.askinky.lesedienst at login). Keeps the outbound connection to the Helper while the person is signed in,
// the Lesedienst is switched on and at least one folder is released (the same rule as Ask Inky Windows).
// Restarts the connection when the sign-in or the folder list changes. Never opens a port.
using RedInk.Lesedienst;

namespace RedInk.AskInky.Mac;

public static class Agent
{
    public static async Task<int> RunAsync(ConfigStore store, CancellationToken ct)
    {
        var grants = new GrantStore(store.Directory);
        var audit = new LocalAudit(store.Directory);
        var files = new SharingFiles(store.Directory);
        var config = store.Load();
        var sharing = new SharingHost(files, () => config.LesedienstAllowOthers);
        while (!ct.IsCancellationRequested)
        {
            config = store.Load();
            var configStamp = File.Exists(store.FilePath) ? File.GetLastWriteTimeUtc(store.FilePath) : DateTime.MinValue;
            var hasRoots = grants.Roots.Count > 0;
            var wanted = config.UserId.Length > 0 && config.DeviceToken.Length > 0 && config.LesedienstEnabled && hasRoots;
            if (!wanted)
            {
                sharing.Publish(!config.SignedIn ? "notSignedIn" : !config.LesedienstEnabled ? "off" : "noFolders", null);
                await WaitForChange(store, grants, configStamp, hasRoots, ct).ConfigureAwait(false);
                continue;
            }
            sharing.SetConnection(SharingFiles.BindingOf(config.HelperUrl, config.UserId));   // P36-035 (BUG-10094)
            var token = config.DeviceToken;
            using var client = new LesedienstClient(new LesedienstConnection
            {
                HelperUrl = config.HelperUrl, UserId = config.UserId, DeviceToken = () => token,
                ApiKey = config.ApiKey.Length > 0 ? config.ApiKey : null,
            }, () => grants.Roots, audit.Write);
            client.SharingState = sharing.State;
            client.SharedGuard = sharing.Guard;
            client.SharesChanged += () => sharing.OnShares(client.Shares, client.State, client.LastError);
            client.StateChanged += () => sharing.Publish(client.State, client.LastError);
            client.Start();
            await WaitForChange(store, grants, configStamp, hasRoots, ct).ConfigureAwait(false);
            client.Stop();
        }
        return 0;
    }

    static async Task WaitForChange(ConfigStore store, GrantStore grants, DateTime configStamp, bool hadRoots, CancellationToken ct)
    {
        while (!ct.IsCancellationRequested)
        {
            try { await Task.Delay(TimeSpan.FromSeconds(5), ct).ConfigureAwait(false); }
            catch (OperationCanceledException) { return; }
            var stamp = File.Exists(store.FilePath) ? File.GetLastWriteTimeUtc(store.FilePath) : DateTime.MinValue;
            if (stamp != configStamp) return;
            if ((grants.Roots.Count > 0) != hadRoots) return;
        }
    }
}
