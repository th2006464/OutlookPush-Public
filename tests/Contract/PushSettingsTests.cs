using System;
using System.IO;
using System.Runtime.Serialization.Json;
using System.Text;
using System.Threading;
using OutlookPush.Configuration;

internal static class PushSettingsTests
{
    private static void Check(bool value, string name)
    {
        if (!value) throw new Exception("Push setting: " + name);
    }

    private static AppConfig Read(string json)
    {
        var serializer = new DataContractJsonSerializer(typeof(AppConfig));
        using (var bytes = new MemoryStream(Encoding.UTF8.GetBytes(json)))
            return (AppConfig)serializer.ReadObject(bytes);
    }

    private static AppConfig RoundTrip(AppConfig config)
    {
        var serializer = new DataContractJsonSerializer(typeof(AppConfig));
        using (var bytes = new MemoryStream())
        {
            serializer.WriteObject(bytes, config);
            return Read(Encoding.UTF8.GetString(bytes.ToArray()));
        }
    }

    public static void Run()
    {
        var config = Read("{\"ShowSender\":true}");
        Check(config.PushEnabled, "legacy configuration defaults on");
        config.PushEnabled = false;
        Check(!RoundTrip(config).PushEnabled, "explicit off survives serialization");
        Check(!config.Clone().PushEnabled, "clone carries off");
        var copy = AppConfig.CreateDefault();
        copy.CopyFrom(config);
        Check(!copy.PushEnabled, "CopyFrom carries off");
        var prior = AppConfig.CreateDefault();
        var resumesAt = new DateTime(2026, 12, 31, 0, 50, 0, DateTimeKind.Utc);
        using (var gate = new PushDeliveryGate(prior))
        {
            AppConfig active;
            CancellationToken queued;
            Check(gate.TryAcquire(resumesAt.AddMinutes(-5), out active, out queued), "old behavior before first pause");
            var paused = prior.Clone();
            paused.PushEnabled = false;
            gate.Apply(paused, resumesAt.AddMinutes(-2));
            Check(queued.IsCancellationRequested, "pause cancels queued/in-flight retries");
            Check(!gate.TryAcquire(resumesAt.AddMinutes(-1), out active, out queued), "mail while off is not sent");
            Check(!gate.TryAcquire(null, out active, out queued), "manual test respects switch");
            var resumed = paused.Clone();
            resumed.PushEnabled = true;
            var live = gate.Apply(resumed, resumesAt);
            Check(!gate.TryAcquire(resumesAt.AddMinutes(-1), out active, out queued), "paused history not sent on resume");
            Check(!gate.TryAcquire(resumesAt, out active, out queued), "pause cutoff is inclusive");
            Check(gate.TryAcquire(resumesAt.AddSeconds(1), out active, out queued), "fresh messages resume");
            Check(!queued.IsCancellationRequested, "new session has live token");
            Check(gate.TryAcquire(null, out active, out queued), "manual test available when enabled");
            using (var restarted = new PushDeliveryGate(RoundTrip(live)))
            {
                Check(!restarted.TryAcquire(resumesAt.AddSeconds(-1), out active, out queued), "persisted cutoff survives restart");
                Check(restarted.TryAcquire(resumesAt.AddSeconds(1), out active, out queued), "restart accepts fresh mail");
                var updated = live.Clone();
                updated.ShowCc = !updated.ShowCc;
                restarted.Apply(updated, resumesAt.AddMinutes(10));
                Check(restarted.TryAcquire(resumesAt.AddSeconds(1), out active, out queued), "unrelated edits do not change cutoff");
            }
        }
        using(var remote=new PushDeliveryGate(prior))
        {
            AppConfig active,saved=null;
            CancellationToken token;
            Check(remote.TryAcquire(null,out active,out token),"remote test initial enabled");
            Check(!remote.TryApplyPushState(false,resumesAt,_=>false,out active)&&active.PushEnabled&&!token.IsCancellationRequested,"failed persistence leaves live settings intact");
            Check(remote.TryApplyPushState(false,resumesAt,c=>{saved=RoundTrip(c);return true;},out active)&&!saved.PushEnabled&&!active.PushEnabled&&token.IsCancellationRequested,"remote pause committed and persisted");
            Check(remote.TryApplyPushState(true,resumesAt.AddMinutes(1),c=>{saved=RoundTrip(c);return true;},out active)&&saved.PushEnabled,"remote resume persisted");
            Check(remote.TryApplyPushState(true,resumesAt.AddMinutes(5),c=>{saved=RoundTrip(c);return true;},out active),"remote resume idempotent");
            using(var restarted=new PushDeliveryGate(saved))
            {
                Check(!restarted.TryAcquire(resumesAt.AddSeconds(5),out active,out token),"no paused backfill after restart");
                Check(restarted.TryAcquire(resumesAt.AddMinutes(2),out active,out token),"repeat enable did not shift boundary");
            }
        }
        Console.WriteLine("Push settings compatibility, cancellation, resume cutoff and persistence checks passed");
    }
}

// DPAPI is Windows-only. These tests deliberately use empty tokens, so a tiny
// test stand-in permits testing the actual AppConfig serializer on macOS/Linux.
namespace OutlookPush.Configuration
{
    internal static class TokenProtector
    {
        private static string Empty(string token)
        {
            if (!string.IsNullOrEmpty(token)) throw new InvalidOperationException("Only empty tokens allowed in tests");
            return string.Empty;
        }
        public static string Protect(string token) { return Empty(token); }
        public static string Unprotect(string token) { return Empty(token); }
    }
}
