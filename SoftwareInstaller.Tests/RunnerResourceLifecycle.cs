using System.Diagnostics;
using SoftwareInstaller.Packaging;

namespace SoftwareInstaller.Tests;

internal static partial class Program
{
    private static async Task TestRunnerResourceLifecycleAsync()
    {
        var work = Path.Combine(root, "resources");
        var prepared = new List<string>();
        BundleSoftware Item(string name, int delay = 30) => new()
        {
            Id = Guid.NewGuid().ToString("N"), Name = name, Installer = "setup.exe", AllowInteractiveFallback = false,
            Arguments = $"--process-fixture sleep {delay} \"{Path.Combine(root, name + ".pid")}\""
        };
        string DirectoryFor(BundleSoftware item) => PackagePaths.Resolve(work, item.Id);
        Task Prepare(BundleSoftware item, CancellationToken token)
        {
            prepared.Add(item.Id);
            Directory.CreateDirectory(DirectoryFor(item));
            File.WriteAllText(Path.Combine(DirectoryFor(item), "setup.exe"), "safe resource, never executed");
            return Task.CompletedTask;
        }
        Task Release(BundleSoftware item)
        {
            if (Directory.Exists(DirectoryFor(item))) Directory.Delete(DirectoryFor(item), true);
            return Task.CompletedTask;
        }
        Task<List<InstallResult>> Run(BundleSoftware[] items, string name, CancellationToken token = default,
            Func<BundleSoftware, CancellationToken, Task>? prepare = null, Func<BundleSoftware, Task>? release = null,
            InstallationControl? control = null) => InstallationEngine.RunAsync(items, work, Path.Combine(root, name), token: token,
                resolveInstaller: _ => Environment.ProcessPath!, prepareInstaller: prepare ?? Prepare,
                cancelCurrent: true, releaseInstaller: release ?? Release, control: control);

        var first = Item("release-first"); var second = Item("release-second");
        var skipped = Item("release-skipped"); skipped.DetectionFile = Path.Combine(root, "already-installed");
        File.WriteAllText(skipped.DetectionFile, "installed");
        var results = await Run([first, second, skipped], "logs-release-order", prepare: (item, token) =>
        {
            if (item == second)
                Assert(!Directory.Exists(DirectoryFor(first)) && File.Exists(Path.Combine(root, first.Name + ".pid")),
                    "the completed installer exits and its directory is released before preparing the next item");
            return Prepare(item, token);
        });
        Assert(results.Count == 3 && results.Take(2).All(r => r.State == InstallState.Succeeded)
            && results[2].State == InstallState.Skipped && !prepared.Contains(skipped.Id)
            && !Directory.EnumerateDirectories(work).Any(), "sequential installation releases completed items and never extracts installed software");

        var broken = Item("broken-preparation");
        results = await Run([broken], "logs-release-failed-preparation", prepare: async (item, token) =>
        { await Prepare(item, token); throw new IOException("synthetic partial extraction"); });
        Assert(results.Single().State == InstallState.Failed && !Directory.Exists(DirectoryFor(broken))
            && !File.Exists(Path.Combine(root, broken.Name + ".pid")), "a partial extraction failure releases its files without launching an installer");

        using (var stop = new CancellationTokenSource())
        {
            var cancelled = Item("cancel-preparation"); var next = Item("after-cancel-preparation");
            results = await Run([cancelled, next], "logs-release-cancel-preparation", stop.Token, prepare: async (item, token) =>
            { await Prepare(item, token); stop.Cancel(); token.ThrowIfCancellationRequested(); });
            Assert(results.Single().State == InstallState.Cancelled && !Directory.Exists(DirectoryFor(cancelled)) && !prepared.Contains(next.Id),
                "cancellation releases partially prepared files and leaves the next item untouched");
        }

        var locked = Item("locked-cleanup"); var afterLocked = Item("after-locked-cleanup");
        FileStream? lockedFile = null;
        try
        {
            results = await Run([locked, afterLocked], "logs-release-locked", prepare: async (item, token) =>
            {
                await Prepare(item, token);
                if (item == locked) lockedFile = new FileStream(Path.Combine(DirectoryFor(item), "setup.exe"),
                    FileMode.Open, FileAccess.Read, FileShare.None);
            });
        }
        finally { lockedFile?.Dispose(); }
        Assert(results.All(r => r.State == InstallState.Succeeded) && Directory.Exists(DirectoryFor(locked))
            && !Directory.Exists(DirectoryFor(afterLocked)), "a resource deletion failure preserves the result and permits the next installer");
        await Release(locked); // The runner's final cleanup retries resources that were temporarily locked.

        var reboot = Item("reboot-resource"); var afterReboot = Item("after-reboot-resource");
        reboot.Arguments = $"--fake 1641 \"{Path.Combine(root, "reboot.ledger")}\" reboot - - 0";
        results = await Run([reboot, afterReboot], "logs-release-reboot");
        Assert(results.Single().ExitCode == 1641 && Directory.Exists(DirectoryFor(reboot)) && !prepared.Contains(afterReboot.Id),
            "an installer-initiated reboot retains current resources and stops the queue");
        await Release(reboot);

        var restart = Item("restart-later"); var afterRestart = Item("after-restart");
        restart.Arguments = $"--fake 3010 \"{Path.Combine(root, "restart.ledger")}\" restart - - 0";
        results = await Run([restart, afterRestart], "logs-release-3010");
        Assert(results.Count == 2 && results[0].State == InstallState.RebootRequired && results[0].ExitCode == 3010 &&
            results[1].State == InstallState.Succeeded && !Directory.Exists(DirectoryFor(restart)),
            "3010 requests reboot review but releases the finished item and permits the next one");

        foreach (int code in new[] { 1602, 1223, 17 })
        {
            var failed = Item("exit-" + code); var blocked = Item("blocked-" + code);
            failed.Arguments = $"--fake {code} \"{Path.Combine(root, "exit.ledger")}\" exit - - 0";
            failed.AllowInteractiveFallback = code != 17;
            blocked.DependencyIds.Add(failed.Id);
            results = await Run([failed, blocked], "logs-exit-" + code);
            Assert(results.Count == 2 && results[0].ExitCode == code && results.All(r => r.State == InstallState.Failed)
                && !Directory.Exists(DirectoryFor(failed)) && !prepared.Contains(blocked.Id),
                $"exit {code} is reported without fallback and blocks dependent extraction");
        }

        {
            var slow = Item("cancelled-current", 30000); var next = Item(slow.Name + "-next");
            var marker = Path.Combine(root, slow.Name + ".pid");
            using var stop = new CancellationTokenSource();
            var task = Run([slow, next], "logs-" + slow.Name, stop.Token);
            Process? process = null;
            try
            {
                var watch = Stopwatch.StartNew();
                int pid = 0;
                while (watch.Elapsed < TimeSpan.FromSeconds(8))
                {
                    if (File.Exists(marker) && int.TryParse(File.ReadAllText(marker), out pid)) break;
                    await Task.Delay(20);
                }
                process = Process.GetProcessById(pid); _ = process.SafeHandle;
                watch.Restart();
                stop.Cancel();
                results = await task.WaitAsync(TimeSpan.FromSeconds(8));
                Console.WriteLine($"Cancel to queue return: {watch.ElapsedMilliseconds} ms");
                Assert(results.Single().State == InstallState.Cancelled && process.HasExited
                    && !Directory.Exists(DirectoryFor(slow)) && !prepared.Contains(next.Id),
                    "controlled cancellation confirms process exit before releasing resources and stopping the queue");
            }
            finally
            {
                stop.Cancel();
                if (process != null)
                {
                    if (!process.HasExited) { process.Kill(); await process.WaitForExitAsync(); }
                    process.Dispose();
                }
                await task.WaitAsync(TimeSpan.FromSeconds(8));
            }
        }

        var uncertain = Item("uncertain-detection"); var afterUncertain = Item("after-uncertain");
        uncertain.DetectionFile = Path.Combine(root, "missing-detection.marker");
        results = await Run([uncertain, afterUncertain], "logs-release-uncertain");
        Assert(results.Single().State == InstallState.Uncertain && Directory.Exists(DirectoryFor(uncertain)) && !prepared.Contains(afterUncertain.Id),
            "an unconfirmed installation result retains current files and stops all subsequent preparation");
        await Release(uncertain);

        var verifying = Item("verify-cancel"); var afterVerify = Item("after-verify-cancel");
        verifying.DetectionFile = Path.Combine(root, "missing-after-install.marker");
        using var closing = new CancellationTokenSource();
        var verificationStarted = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        var verification = InstallationEngine.RunAsync([verifying, afterVerify], work, Path.Combine(root, "logs-verify-cancel"),
            new InlineProgress(p => { if (p.Phase == InstallPhase.Verifying) verificationStarted.TrySetResult(true); }),
            closing.Token, resolveInstaller: _ => Environment.ProcessPath!, prepareInstaller: Prepare,
            cancelCurrent: true, releaseInstaller: Release);
        await verificationStarted.Task.WaitAsync(TimeSpan.FromSeconds(8));
        await Task.Delay(100);
        var elapsed = Stopwatch.StartNew();
        closing.Cancel();
        results = await verification.WaitAsync(TimeSpan.FromSeconds(3));
        Console.WriteLine($"Cancel during verification to queue return: {elapsed.ElapsedMilliseconds} ms");
        Assert(results.Single().State == InstallState.Uncertain && Directory.Exists(DirectoryFor(verifying))
            && !prepared.Contains(afterVerify.Id), "closing during verification preserves the uncertain item and stops the queue");
        await Release(verifying);
    }
}
