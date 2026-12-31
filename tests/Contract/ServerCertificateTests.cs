using System;
using System.Reflection;
using System.Runtime.InteropServices;
using OutlookPush.MailApi;

class ServerCertificateTests
{
    static void Assert(bool condition, string message)
    { if (!condition) throw new Exception(message); }

    public static void Run()
    {
        // Reject the persistent-store implementation before invoking anything
        // that could write to the user's Windows Personal store.
        Assert(typeof(MailApiServer).GetMethod("LoadOrCreateServerCertificate",
            BindingFlags.Static | BindingFlags.NonPublic) == null,
            "The temporary certificate path must not open or persist in a user certificate store.");
        if (!RuntimeInformation.IsOSPlatform(OSPlatform.Windows))
        {
            Console.WriteLine("Temporary certificate path restored; Windows PFX import exact legacy path requires Windows runtime (macOS PFX import incompatible).");
            return;
        }
        using (var first = MailApiServer.CreateServerCertificate())
        using (var second = MailApiServer.CreateServerCertificate())
        {
            Assert(first.HasPrivateKey && second.HasPrivateKey, "TLS server private keys required");
            Assert(first.Subject == "CN=OutlookPush Dot Read Only", "Legacy temporary server identity");
            Assert(MailApiServer.Fingerprint(first) != MailApiServer.Fingerprint(second),
                "Separate interface sessions generate separate certificates");
            Assert(first.NotAfter.ToUniversalTime() > DateTime.UtcNow &&
                first.NotAfter.ToUniversalTime() <= DateTime.UtcNow.AddDays(31),
                "Temporary certificate expiry");
        }
        Console.WriteLine("Temporary server certificate creation, fresh fingerprint and expiry passed");
    }
}
