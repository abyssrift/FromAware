using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Windows.Automation;
using FromAware.Contracts;
using FromAware.Core;
using FromAware.Helper;

namespace FromAware.App
{
    // Only the compose window in front may receive a helper. Never take focus.
    internal sealed class SessionBridge : IDisposable
    {
        [DllImport("user32.dll")] static extern IntPtr GetForegroundWindow();
        [DllImport("user32.dll")] static extern uint GetWindowThreadProcessId(IntPtr hwnd, out uint pid);
        [DllImport("user32.dll")] static extern bool IsWindowVisible(IntPtr hwnd);
        private readonly Thread thread;
        private readonly ManualResetEvent stop = new ManualResetEvent(false);
        private readonly Dictionary<string, AccountRefreshResult> history;
        private readonly int outlookPid;
        private Process child;
        private IntPtr bound;
        private string key;
        private AutomationElement from;
        private IntPtr lastHwnd;
        private int lastRead;
        private int failureAt;
        private int launched;

        internal SessionBridge(int pid, IEnumerable<AccountRefreshResult> rows)
        {
            outlookPid = pid;
            history = rows.Where(r => r != null && r.Account != null && String.IsNullOrEmpty(r.Error)
                && (r.Account.SentSupported || r.Account.InboxSupported) && r.Candidates.Count != 0)
                .GroupBy(r => r.Account.Smtp, StringComparer.OrdinalIgnoreCase)
                .Where(g => g.Count() == 1)
                .ToDictionary(g => g.Key, g => g.Single(), StringComparer.OrdinalIgnoreCase);
            thread = new Thread(Monitor) { IsBackground = true, Name = "FromAware compose monitor" };
            thread.SetApartmentState(ApartmentState.MTA);
            thread.Start();
        }
        private static string ReadFrom(AutomationElement element)
        {
            object pattern;
            if (element.TryGetCurrentPattern(ValuePattern.Pattern, out pattern))
                return ((ValuePattern)pattern).Current.Value;
            if (element.TryGetCurrentPattern(TextPattern.Pattern, out pattern))
                return ((TextPattern)pattern).DocumentRange.GetText(512);
            return "";
        }
        private static AutomationElement Find(AutomationElement root, string id)
        {
            return root.FindFirst(TreeScope.Descendants, new PropertyCondition(AutomationElement.AutomationIdProperty, id));
        }
        private void Monitor()
        {
            try
            {
                while (!stop.WaitOne(115))
                {
                    try { Poll(); }
                    catch { from = null; CloseHelper(); }
                }
            }
            finally { CloseHelper(); }
        }
        private void Poll()
        {
            IntPtr hwnd = GetForegroundWindow();
            uint pid;
            if (hwnd == IntPtr.Zero || !IsWindowVisible(hwnd) || GetWindowThreadProcessId(hwnd, out pid) == 0 || pid != outlookPid)
            {
                if (child != null && (child.HasExited || !IsWindowVisible(bound))) CloseHelper();
                return;
            }
            if (bound != hwnd && child != null) CloseHelper();
            if (hwnd != lastHwnd) { from = null; lastHwnd = hwnd; failureAt = 0; }
            if (failureAt != 0 && unchecked((uint)(Environment.TickCount - failureAt)) < 550u) return;
            if (from == null || unchecked((uint)(Environment.TickCount - lastRead)) > 1500u)
            {
                var root = AutomationElement.FromHandle(hwnd);
                from = Find(root, "4263");
                if (from == null || Find(root, "4117") == null)
                {
                    from = null; failureAt = Environment.TickCount; CloseHelper(); return;
                }
                lastRead = Environment.TickCount;
            }
            AccountRefreshResult row;
            string sender = PrototypeContext.Normalize(ReadFrom(from));
            if (!history.TryGetValue(sender, out row)) { from = null; CloseHelper(); return; }
            if (child != null && !child.HasExited && key == row.Account.Key && bound == hwnd) return;
            if (child != null && child.HasExited && unchecked((uint)(Environment.TickCount - launched)) < 1500u) return;
            CloseHelper();
            if (stop.WaitOne(0) || hwnd != GetForegroundWindow()) return;
            var info = new ProcessStartInfo(System.Windows.Forms.Application.ExecutablePath,
                "--helper --hwnd " + hwnd.ToInt64() + " --account-key " + row.Account.Key)
                { UseShellExecute = false, RedirectStandardInput = true, CreateNoWindow = true };
            var p = Process.Start(info);
            if (p == null) return;
            child = p; key = row.Account.Key; bound = hwnd; launched = Environment.TickCount;
            using (var input = p.StandardInput)
            {
                foreach (var line in Fa1Codec.Encode(row.Account, row.Candidates))
                {
                    if (stop.WaitOne(0)) break;
                    input.WriteLine(line);
                }
            }
        }
        private void CloseHelper()
        {
            Process p = child;
            child = null; bound = IntPtr.Zero; key = null;
            if (p == null) return;
            try { if (!p.HasExited) p.Kill(); } catch { }
            p.Dispose();
        }
        public void Dispose()
        {
            stop.Set();
            if (thread.Join(1400)) stop.Dispose();
            else { Process p=child; try { if(p!=null && !p.HasExited) p.Kill(); } catch { } }
        }
    }
}
