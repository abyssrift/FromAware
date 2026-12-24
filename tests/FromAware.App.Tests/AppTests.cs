using FromAware.Helper;
using System;
using System.Threading;
using FromAware.App;
using FromAware.Core;

internal static class AppTests
{
    static void Must(bool value, string name) { if (!value) throw new Exception(name); }
    public static int Main()
    {
        string smtp;
        Must(AccountIdentity.TryNormalizeSmtp("sender-one@example.invalid", out smtp) && smtp == "sender-one@example.invalid", "smtp");
        Must(!AccountIdentity.TryNormalizeSmtp("sender-one@example.invalid;evil@example.invalid", out smtp), "separator");
        Must(PrototypeContext.Normalize("Person <person@example.invalid>") == "person@example.invalid", "compose sender");
        Must(PrototypeContext.Normalize("person@example.invalid;evil@example.invalid") == "", "compose delimiter");
        Mutex first; string message;
        Must(SessionGuard.TryAcquire(out first, out message), "mutex acquire");
        Mutex second; string secondMessage;
        Must(!SessionGuard.TryAcquire(out second, out secondMessage), "mutex conflict");
        first.ReleaseMutex(); first.Dispose();
        Console.WriteLine("APP_OFFLINE_TESTS_OK");
        return 0;
    }
}
