using System;
using System.Threading;

namespace FromAware.App
{
    public static class SessionGuard
    {
        public const string MutexName = "Local\\FromAware.Session";
        public const string LegacyMutexName = "Local\\OutlookRealHistoryOnDemand.Session";
        public static bool TryAcquire(out Mutex mutex, out string instruction)
        {
            mutex = null; instruction = String.Empty;
            if (Exists(LegacyMutexName)) { instruction = "A previous FromAware session is already running. Close it before using FromAware."; return false; }
            if (Exists(MutexName)) { instruction = "FromAware is already running. Use the existing window or tray icon."; return false; }
            bool created; mutex = new Mutex(true, MutexName, out created);
            if (!created) { mutex.Dispose(); mutex = null; instruction = "FromAware is already running. Use the existing window or tray icon."; return false; }
            return true;
        }
        private static bool Exists(string name) { try { using (Mutex m = Mutex.OpenExisting(name)) return true; } catch (WaitHandleCannotBeOpenedException) { return false; } catch (UnauthorizedAccessException) { return true; } }
    }
}
