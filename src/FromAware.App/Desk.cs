using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Windows.Forms;
using FromAware.Contracts;
using FromAware.Outlook;
using Microsoft.Win32;

[assembly: System.Reflection.AssemblyTitle("FromAware")]
[assembly: System.Reflection.AssemblyProduct("FromAware")]
[assembly: System.Reflection.AssemblyDescription("Mailbox-specific recipient suggestions for classic Outlook")]
[assembly: System.Reflection.AssemblyCompany("abyssrift")]
[assembly: System.Reflection.AssemblyCopyright("Copyright (c) 2026 abyssrift")]
[assembly: System.Reflection.AssemblyVersion("0.1.0.1")]
[assembly: System.Reflection.AssemblyFileVersion("0.1.0.1")]
[assembly: System.Reflection.AssemblyInformationalVersion("0.1.0-beta.1")]

namespace FromAware.App
{
    internal static class EntryPoint
    {
        [STAThread]
        internal static void Main(string[] args)
        {
            if (args.Length > 0 && args[0] == "--helper") { FromAware.Helper.HistoryHelperProgram.Run(args); return; }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Mutex guard;
            string error;
            bool quiet = args.Length == 1 && args[0] == "--background";
            if (!SessionGuard.TryAcquire(out guard, out error))
            {
                if (!quiet) MessageBox.Show(error, "FromAware", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            try { using (var window = new Desk(quiet)) Application.Run(window); }
            finally { guard.ReleaseMutex(); guard.Dispose(); }
        }
    }

    internal sealed class Desk : Form
    {
        const string Settings = @"Software\FromAware";
        readonly NotifyIcon tray = new NotifyIcon();
        readonly ListView list = new ListView();
        readonly Button scan = new Button();
        readonly Label status = new Label();
        readonly Label detail = new Label();
        readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
        readonly bool quiet;
        SessionBridge session;
        bool approved, busy;
        volatile bool closed;
        int lastPid;
        volatile int attempt;
        DateTime lastPoll;
        static Color Ink = Color.FromArgb(19,40,68);
        public Desk(bool background)
        {
            quiet = background;
            Text = "FromAware";
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(804, 484);
            MinimumSize = new Size(720, 500);
            BackColor = Color.FromArgb(246,249,253);
            ForeColor = Ink;
            Font = new Font("Segoe UI",10);
            AutoScaleMode = AutoScaleMode.Dpi;
            Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath) ?? SystemIcons.Application;
            var grid = new TableLayoutPanel { Dock=DockStyle.Fill, ColumnCount=1, RowCount=6, Padding=new Padding(28,20,28,20) };
            foreach(int height in new[]{50,33,72,0,48,31})
                grid.RowStyles.Add(new RowStyle(height==0?SizeType.Percent:SizeType.Absolute,height==0?100:height));
            grid.Controls.Add(new Label{Text="FromAware",Font=new Font("Segoe UI",23,FontStyle.Bold),Dock=DockStyle.Fill},0,0);
            status.Dock=DockStyle.Fill;
            status.Font=new Font("Segoe UI Semibold",11);
            status.ForeColor=Color.FromArgb(22,86,189);
            grid.Controls.Add(status,0,1);
            detail.Dock=DockStyle.Fill;
            detail.ForeColor=Color.FromArgb(64,83,110);
            grid.Controls.Add(detail,0,2);
            list.Dock=DockStyle.Fill;
            list.View=View.Details;
            list.FullRowSelect=true;
            list.HeaderStyle=ColumnHeaderStyle.Nonclickable;
            list.BorderStyle=BorderStyle.FixedSingle;
            list.Columns.Add("Sending account",280);
            list.Columns.Add("Sent",75);
            list.Columns.Add("Inbox only",100);
            list.Columns.Add("Status",260);
            list.Resize+=delegate{ list.Columns[0].Width=Math.Max(205,list.ClientSize.Width-463); };
            grid.Controls.Add(list,0,3);
            var bar = new FlowLayoutPanel{Dock=DockStyle.Fill,Padding=new Padding(0,6,0,0),WrapContents=false};
            scan.AutoSize=true; scan.MinimumSize=new Size(176,34);
            scan.BackColor=Color.FromArgb(22,86,189); scan.ForeColor=Color.White;
            scan.FlatStyle=FlatStyle.Flat; scan.FlatAppearance.BorderSize=0;
            scan.Click+=delegate { StartScan(true); };
            bar.Controls.Add(scan);
            var hide=new Button{Text="Hide to tray",AutoSize=true,MinimumSize=new Size(116,34),FlatStyle=FlatStyle.Flat};
            hide.FlatAppearance.BorderColor=Color.FromArgb(196,208,225);
            hide.Click+=delegate { Hide(); }; bar.Controls.Add(hide);
            grid.Controls.Add(bar,0,4);
            grid.Controls.Add(new Label{Text="Open a new pop-out message in classic Outlook. Choose Options > From if the sender is hidden.",Dock=DockStyle.Fill,TextAlign=ContentAlignment.MiddleLeft,Font=new Font("Segoe UI",9),ForeColor=Color.FromArgb(67,83,103)},0,5);
            Controls.Add(grid);
            var menu=new ContextMenuStrip();
            menu.Items.Add("Open FromAware",null,delegate{RestoreWindow();});
            menu.Items.Add("Refresh history",null,delegate{if(approved)StartScan(false);else RestoreWindow();});
            menu.Items.Add("Pause and forget permission",null,delegate{Pause();});
            menu.Items.Add("Exit",null,delegate{closed=true; Close();});
            tray.Text="FromAware"; tray.Icon=Icon; tray.ContextMenuStrip=menu;
            tray.DoubleClick+=delegate{RestoreWindow();};
            timer.Interval=2000; timer.Tick+=delegate{Poll();};
            ResetView();
        }
        void ResetView()
        {
            if(list.Items.Count==0)list.Items.Add(new ListViewItem(new[]{approved ? "Waiting for Outlook" : "No mailboxes scanned", "", "", ""}));
            scan.Enabled=true; scan.Text=approved?"Refresh history":"Scan my mailboxes";
            status.Text=approved?"Waiting for classic Outlook":"Choose when to start";
            detail.Text="Scanning reads recent Sent recipients and Inbox senders in the active Outlook profile. Suggestions stay in memory. FromAware remembers your permission for future sessions. You can revoke it from the tray.";
        }
        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e); tray.Visible=true;
            try { using(var key=Registry.CurrentUser.OpenSubKey(Settings)) approved=key!=null && Object.Equals(key.GetValue("MailboxScanConsent"),1); } catch { approved=false; }
            if(quiet && approved)Hide();
            ResetView(); timer.Start(); Poll();
        }
        void RestoreWindow() { Show(); WindowState=FormWindowState.Normal; Activate(); }
        static int OutlookPid()
        {
            int id=0;
            using(var self=Process.GetCurrentProcess())
            foreach(var process in Process.GetProcessesByName("OUTLOOK"))
            using(process)
            {
                try { if(process.SessionId!=self.SessionId || process.HasExited)continue; if(id!=0)return 0; id=process.Id; } catch{return 0;}
            }
            return id;
        }
        void Poll()
        {
            if(closed||!approved||busy)return;
            int pid=OutlookPid();
            if(lastPid!=pid) { StopSession(); lastPid=pid; list.Items.Clear(); ResetView(); lastPoll=DateTime.MinValue; }
            if(pid!=0 && DateTime.UtcNow-lastPoll > (session==null?TimeSpan.FromSeconds(20):TimeSpan.FromMinutes(20))) StartScan(false);
        }
        void StopSession() { if(session!=null){session.Dispose(); session=null;} }
        void Pause()
        {
            attempt++; approved=false; busy=false;
            StopSession(); list.Items.Clear(); ResetView();
            try { using(var key=Registry.CurrentUser.CreateSubKey(Settings))key.SetValue("MailboxScanConsent",0,RegistryValueKind.DWord); }
            catch{status.Text="Paused. Could not save this setting for next time.";}
            RestoreWindow();
        }
        void StartScan(bool userAction)
        {
            if(busy || closed || (!approved && !userAction))return;
            if(userAction && !approved)
            {
                approved=true;
                try{using(var key=Registry.CurrentUser.CreateSubKey(Settings))key.SetValue("MailboxScanConsent",1,RegistryValueKind.DWord);}
                catch{MessageBox.Show("Windows could not save permission. It applies only until you exit.","FromAware");}
            }
            StopSession(); list.Items.Clear(); ResetView();
            int pid=OutlookPid(); lastPid=pid;
            if(pid==0){status.Text="Waiting for one running instance of classic Outlook";return;}
            int thisAttempt=++attempt; lastPoll=DateTime.UtcNow;
            list.Items.Clear();
            list.Items.Add(new ListViewItem(new[]{"Reading mailboxes...", "", "", ""}));
            busy=true; scan.Enabled=false; status.Text="Reading recent mailbox history...";
            detail.Text="This may take a few minutes on large profiles. You can hide this window while the scan runs.";
            var worker=new Thread(delegate()
            {
                var rows=new List<AccountRefreshResult>();
                bool failed=false;
                try
                {
                    using(var source=new RunningOutlookComDataSource())
                    {
                    if(!source.IsAvailable)throw new InvalidOperationException();
                    var accounts=new OutlookAccountCatalog(source).Discover();
                    var own=new HashSet<string>(accounts.Select(a=>a.Smtp).Where(s=>!String.IsNullOrEmpty(s)),StringComparer.OrdinalIgnoreCase);
                    var reader=new OutlookHistoryReader(source,source.GetStores(),null);
                    foreach(var a in accounts)
                    {
                        if(closed || thisAttempt!=attempt)return;
                        if(!a.InboxSupported && !a.SentSupported){rows.Add(new AccountRefreshResult{ Account=a, Error=a.Status });continue;}
                        try{rows.Add(reader.Refresh(a, own));}
                        catch{rows.Add(new AccountRefreshResult{Account=a,Error="Mailbox unavailable"});}
                    }
                    }
                }
                catch { failed=true; rows.Clear(); }
                try { BeginInvoke((MethodInvoker)delegate {
                    if(closed||thisAttempt!=attempt)return;
                    busy=false; scan.Enabled=true; list.Items.Clear();
                    if(pid!=OutlookPid()){ResetView();return;}
                    int usable=rows.Count(r=>String.IsNullOrEmpty(r.Error) && r.Candidates.Count>0);
                    if(usable>0)session=new SessionBridge(pid,rows);
                    if(rows.Count==0)list.Items.Add(new ListViewItem(new[]{"No accounts available", "", "", ""}));
                    foreach(var result in rows)
                    {
                        string state=result.Error ?? (result.Candidates.Count==0 ? "No usable history" :
                            !result.Account.SentSupported ? "Sent unavailable" :
                            !result.Account.InboxSupported ? "Inbox unavailable" : "Ready");
                        var item=new ListViewItem(new[]{result.Account.Smtp ?? "", result.SentCount.ToString(), result.InboxOnlyCount.ToString(),state});
                        list.Items.Add(item);
                    }
                    status.Text=failed?"Could not read classic Outlook":String.Format("{0} of {1} mailboxes ready    /    {2:t}",usable,rows.Count,DateTime.Now);
                    detail.Text=usable>0?"Type part of a name or address in the first To field. Check the sender above the suggestions and the full address before clicking. History refreshes every 20 minutes.":"Open classic Outlook and check that each account has its own address, mailbox store and synced mail. Then click Refresh history.";
                }); } catch(InvalidOperationException){}
            });
            worker.IsBackground=true; worker.SetApartmentState(ApartmentState.STA); worker.Start();
        }
        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if(!closed && e.CloseReason==CloseReason.UserClosing){e.Cancel=true; Hide(); return;}
            closed=true; timer.Stop(); StopSession(); tray.Visible=false; base.OnFormClosing(e);
        }
        protected override void Dispose(bool disposing)
        {
            if(disposing){closed=true;timer.Dispose();StopSession();tray.Dispose();}
            base.Dispose(disposing);
        }
    }
}
