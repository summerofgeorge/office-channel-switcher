using System;
using System.ComponentModel;
using System.Drawing;
using System.Reflection;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

[assembly: AssemblyTitle("Office Channel Switcher")]
[assembly: AssemblyDescription("Choose the update channel for Microsoft 365 Apps on this PC")]
[assembly: AssemblyVersion("1.1.0.0")]

namespace OfficeChannels
{
    internal class SwitcherWindow : Form
    {
        static readonly Color Ink = Color.FromArgb(31, 33, 32);
        static readonly Color Red = Color.FromArgb(207, 51, 56);
        static readonly Color Gray = Color.FromArgb(81, 85, 84);
        internal readonly Label Reported, Build, Requested, Message;
        internal readonly Button Current, Beta, Check, Details;
        readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
        bool busy;
        string notice = "", lastAudience = "", lastTarget = "";

        static Label Line(string text, float size, Color color, bool bold = false)
        {
            return new Label { Text = text, AutoSize = true, Dock = DockStyle.Fill,
                Font = new Font("Segoe UI", size, bold ? FontStyle.Bold : FontStyle.Regular),
                ForeColor = color, Margin = Padding.Empty, UseMnemonic = false, TextAlign = ContentAlignment.MiddleLeft };
        }
        static TableLayoutPanel Stack(int padding)
        {
            var panel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1,
                Margin = Padding.Empty, Padding = new Padding(padding), AutoSize = true };
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            return panel;
        }
        static void AddRow(TableLayoutPanel panel, Control item, int gap)
        {
            int row = panel.RowStyles.Count;
            panel.RowCount = row + 1;
            panel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            item.Margin = new Padding(item.Margin.Left, gap, item.Margin.Right, item.Margin.Bottom);
            panel.Controls.Add(item, 0, row);
        }
        static Button ActionButton(string text)
        {
            var button = new Button { Text = text, AutoSize = true, MinimumSize = new Size(160, 46),
                FlatStyle = FlatStyle.Flat, BackColor = Color.White, ForeColor = Ink,
                TextAlign = ContentAlignment.MiddleCenter, Cursor = Cursors.Hand,
                Padding = new Padding(12, 3, 12, 3), Font = new Font("Segoe UI", 12, FontStyle.Bold) };
            button.FlatAppearance.BorderColor = Color.FromArgb(174, 178, 176);
            return button;
        }
        static TableLayoutPanel Choice(string title, string details, Button button)
        {
            var card = Stack(16);
            card.CellBorderStyle = TableLayoutPanelCellBorderStyle.None;
            card.Paint += delegate(object sender, PaintEventArgs e) {
                using (var pen = new Pen(Color.FromArgb(208, 211, 209)))
                    e.Graphics.DrawRectangle(pen, 0, 0, card.Width - 1, card.Height - 1);
            };
            AddRow(card, Line(title, 18, Ink, true), 0);
            AddRow(card, Line(details, 12, Gray), 5);
            AddRow(card, button, 14);
            return card;
        }
        internal SwitcherWindow()
        {
            SuspendLayout();
            Text = "Office Channel Switcher";
            Icon = System.Drawing.Icon.ExtractAssociatedIcon(Application.ExecutablePath);
            Font = new Font("Segoe UI", 10); BackColor = Color.White;
            AutoScaleDimensions = new SizeF(96, 96); AutoScaleMode = AutoScaleMode.Dpi;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(780, 605); MinimumSize = new Size(520, 400);
            AutoScroll = true;
            var content = Stack(24);
            content.Dock = DockStyle.Top;
            Controls.Add(content);
            AddRow(content, Line("Office channel switcher", 28, Ink, true), 0);
            var report = Stack(16);
            report.BackColor = Ink;
            AddRow(report, Line("INSTALLED ON THIS PC", 11, Color.FromArgb(222, 225, 223), true), 0);
            Reported = Line("", 26, Color.White, true);
            Build = Line("", 12, Color.White);
            Requested = Line("", 12, Color.White, true);
            AddRow(report, Reported, 1); AddRow(report, Build, 2); AddRow(report, Requested, 3);
            AddRow(content, report, 14);

            var choices = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1,
                AutoSize = true, Margin = Padding.Empty };
            choices.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            choices.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            Current = ActionButton("Switch to Current"); Beta = ActionButton("Switch to Beta");
            var first = Choice("Current Channel", "The regular Microsoft 365 release.", Current);
            var second = Choice("Beta Channel", "Early builds for testing new features.", Beta);
            first.Margin = new Padding(0, 0, 5, 0); second.Margin = new Padding(5, 0, 0, 0);
            choices.Controls.Add(first, 0, 0); choices.Controls.Add(second, 1, 0);
            AddRow(content, choices, 12);

            Message = Line("", 12, Ink);
            AddRow(content, Message, 15);
            Check = ActionButton("Check for updates");
            Details = ActionButton("Setup details");
            var actions = new FlowLayoutPanel { AutoSize = true, Dock = DockStyle.Fill, Margin = Padding.Empty, WrapContents = true };
            Check.Margin = new Padding(0, 0, 10, 2); Details.Margin = new Padding(0, 0, 0, 2);
            actions.Controls.Add(Check); actions.Controls.Add(Details);
            AddRow(content, actions, 12);
            Details.Click += delegate { ShowDetails(Office.Read()); };
            Current.Click += async delegate { await Switch(Channel.Current); };
            Beta.Click += async delegate { await Switch(Channel.Beta); };
            Check.Click += async delegate {
                await RunAction(delegate {
                    OfficeState state = Office.Read();
                    if (state.Block != "") return state.Block;
                    return Office.CheckForUpdates() ? "Follow Microsoft's update window. After it finishes, reopen Excel and confirm the channel under File > Account." :
                        "Start the update in Excel under File > Account > Update Options > Update Now.";
                });
            };
            timer.Interval = 5000; timer.Tick += delegate { if (!busy) Display(Office.Read()); };
            FormClosing += delegate(object sender, FormClosingEventArgs e) { if (busy && e.CloseReason == CloseReason.UserClosing) e.Cancel = true; };
            FormClosed += delegate { timer.Dispose(); };
            Shown += delegate {
                var area = Screen.FromControl(this).WorkingArea;
                Size = new Size(Math.Min(Width, area.Width), Math.Min(content.PreferredSize.Height + Height - ClientSize.Height + 4, area.Height));
                Location = new Point(area.Left + Math.Max(0, (area.Width - Width) / 2), area.Top + Math.Max(0, (area.Height - Height) / 2));
                ActiveControl = null; AutoScrollPosition = Point.Empty;
            };
            Display(Office.Read());
            ResumeLayout(true);
            timer.Start();
        }
        void ShowDetails(OfficeState s)
        {
            string setting = s.Branch == "" ? "No local preference" : Channel.Label(s.Branch);
            string cloud = s.Cloud == null ? "Inactive" :
                "Channel: " + Channel.Label(s.Cloud.Branch) + "\r\nFeed: " + Channel.Label(s.Cloud.Feed);
            string info = "Installed Office products\r\n" + (s.Products == "" ? "Unrecognized installation" : s.Products.Replace(",", ", ")) +
                "\r\n\r\nInstalled channel and build\r\n" + Channel.Label(s.Audience) + "   " + s.Build + "   " + s.Platform +
                "\r\n\r\nCloud Update\r\n" + cloud + "\r\n\r\nLocal channel setting\r\n" + setting +
                "\r\n\r\nOffice update feed\r\n" + Channel.Label(s.Feed) +
                "\r\n\r\n" + s.Guidance + "\r\n\r\nA channel change applies to all Office apps and users on this PC. Office may ask you to close apps to finish.";
            using (var dialog = new Form { Text = "Office setup details", Font = new Font("Segoe UI", 12), BackColor = Color.White,
                StartPosition = FormStartPosition.CenterParent, Size = new Size(610, 565), MinimizeBox = false, ShowInTaskbar = false, Icon = Icon }) {
                using (var g = CreateGraphics()) {
                    float scale = g.DpiX / 96f;
                    var area = Screen.FromControl(this).WorkingArea;
                    dialog.Size = new Size(Math.Min(area.Width, (int)(610 * scale)), Math.Min(area.Height, (int)(620 * scale)));
                }
                var done = ActionButton("Close"); done.DialogResult = DialogResult.OK; done.Dock = DockStyle.Bottom;
                var body = new TextBox { Text = info, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical,
                    BorderStyle = BorderStyle.None, Dock = DockStyle.Fill, BackColor = Color.White, ForeColor = Ink, TabStop = true };
                dialog.Padding = new Padding(22); dialog.Controls.Add(body); dialog.Controls.Add(done);
                dialog.CancelButton = done; dialog.AcceptButton = done;
                dialog.Shown += delegate { body.Select(0,0); };
                dialog.ShowDialog(this);
            }
        }
        static void StyleChoice(Button button, OfficeState state, string target, string caption, bool busy)
        {
            bool available = state.CanSwitch(target);
            button.Text = state.Pending && state.Target == target ? "Requested" :
                state.Audience == target ? "In use" : caption;
            button.Enabled = available && !busy;
            button.BackColor = available ? Red : Color.FromArgb(242, 244, 243);
            button.ForeColor = available ? Color.White : Gray;
            button.FlatAppearance.BorderColor = available ? Red : Color.FromArgb(220, 223, 221);
        }
        internal void Display(OfficeState state)
        {
            if (lastAudience != state.Audience || (lastTarget != state.Target && !busy && !state.Pending)) notice = "";
            lastAudience = state.Audience;
            lastTarget = state.Target;
            Reported.Text = Channel.Label(state.Audience);
            Build.Text = state.Build == "" ? "Office build unavailable" : "Build " + state.Build + "   |   " + state.Platform;
            Requested.Text = state.Target == "" ? "Update target unavailable" :
                (state.Cloud == null ? "Update target: " : "Cloud Update target: ") + Channel.Label(state.Target);
            StyleChoice(Current, state, Channel.Current, "Switch to Current", busy);
            StyleChoice(Beta, state, Channel.Beta, "Switch to Beta", busy);
            Check.Enabled = !busy && state.Block == "";
            Message.Text = state.Block != "" ? state.Block : (notice == "" ? state.Guidance : notice);
        }
        internal static string Confirmation(string target, bool cloudRequest)
        {
            string warning = target == Channel.Beta ? "Beta includes experimental features and is unsupported." :
                "Returning to Current may remove Beta features and require a larger download.";
            string method = cloudRequest ?
                "Only continue if you administer Office updates for this PC. This experimental change updates the local Cloud Update channel and feed. " +
                "It leaves automatic updates on. The next sync may undo the change.\n\nWindows may ask you to approve Office Channel Switcher." :
                "Continue if you manage Office updates on this PC. Windows may ask you to approve Registry Console Tool to set the channel.";
            return "Request " + Channel.Label(target) + " for all Office apps and users on this PC?\n\n" +
                warning + " Save open work first.\n\n" + method;
        }
        async Task Switch(string target)
        {
            var state = Office.Read();
            Display(state);
            if (!state.CanSwitch(target)) return;
            bool cloudRequest = state.Cloud != null;
            if (MessageBox.Show(this, Confirmation(target, cloudRequest), "Switch Office channel", MessageBoxButtons.OKCancel,
                MessageBoxIcon.Information, MessageBoxDefaultButton.Button2) != DialogResult.OK) return;
            await RunAction(delegate {
                using (var mutex = new Mutex(false, @"Global\OfficeChannelSwitcher.Apply")) {
                    bool entered;
                    try { entered = mutex.WaitOne(0); } catch (AbandonedMutexException) { entered = true; }
                    if (!entered) return "Another channel request is in progress. Check again after it finishes.";
                    try {
                        Func<string, int> write = Office.WriteBranch;
                        if (cloudRequest) write = CloudChannel.Request;
                        return Office.Apply(target, cloudRequest, Office.Read, write, Office.CheckForUpdates);
                    }
                    finally { mutex.ReleaseMutex(); }
                }
            });
        }
        async Task RunAction(Func<string> action)
        {
            if (busy) return;
            busy = true; notice = "Checking Office settings..."; Display(Office.Read());
            try { notice = await Task.Run(action); }
            catch (Win32Exception ex) { notice = ex.NativeErrorCode == 1223 ? "Windows approval was canceled." : ex.Message; }
            catch (Exception ex) { notice = "Windows reported a problem. " + ex.Message; }
            finally { busy = false; Display(Office.Read()); }
        }
    }

    internal static class Program
    {
        [STAThread] static int Main(string[] args)
        {
            if (args.Length == 2 && args[0] == "--cloud-channel") return CloudChannel.ApplyElevated(args[1]);
            if (args.Length != 0) return 1;
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SwitcherWindow());
            return 0;
        }
    }
}
