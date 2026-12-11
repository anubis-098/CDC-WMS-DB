// CJ WMS Excel Agent - tray app, settings window and command line.
using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace CjWmsAgent
{
    public static class Program
    {
        // --once      run one sync and exit (for Windows Task Scheduler; exit code 1 on error)
        // --force     with --once: upload even if the file did not change
        // --settings  open the Settings window when the tray app starts
        [STAThread]
        public static int Main(string[] args)
        {
            if (args.Contains("--once", StringComparer.OrdinalIgnoreCase))
            {
                var config = ConfigStore.Load();
                if (!config.IsComplete)
                {
                    AgentLog.Write("ERROR: not configured. Start CJWmsAgent.exe and fill in Settings first.");
                    return 2;
                }
                var result = SyncEngine.RunOnce(config, args.Contains("--force", StringComparer.OrdinalIgnoreCase));
                return result.IsError ? 1 : 0;
            }

            bool createdNew;
            using (var single = new Mutex(true, @"Local\CJWmsAgentTray", out createdNew))
            {
                if (!createdNew)
                {
                    MessageBox.Show("CJ WMS Excel Agent is already running. Look for its icon next to the clock.",
                        "CJ WMS Excel Agent", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    return 0;
                }
                Application.EnableVisualStyles();
                Application.SetCompatibleTextRenderingDefault(false);
                Application.Run(new TrayApp(args.Contains("--settings", StringComparer.OrdinalIgnoreCase)));
            }
            return 0;
        }
    }

    public class TrayApp : ApplicationContext
    {
        readonly NotifyIcon tray = new NotifyIcon();
        readonly ToolStripMenuItem statusItem = new ToolStripMenuItem("Starting...") { Enabled = false };
        readonly System.Windows.Forms.Timer timer = new System.Windows.Forms.Timer();
        readonly Control ui = new Control();
        SettingsForm settings;
        AgentConfig config;
        bool running;
        DateTime nextRun = DateTime.Now.AddSeconds(15);
        string lastStatus = "";

        public string StatusText { get; private set; }
        public DateTime NextRun { get { return nextRun; } }

        public TrayApp(bool openSettings)
        {
            ui.CreateControl();
            config = ConfigStore.Load();
            StatusText = "Waiting for the first run";

            var menu = new ContextMenuStrip();
            menu.Items.Add(statusItem);
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Send now", null, delegate { RunNow(true); });
            menu.Items.Add("Settings...", null, delegate { ShowSettings(); });
            menu.Items.Add("Open log", null, delegate { OpenLog(); });
            menu.Items.Add(new ToolStripSeparator());
            menu.Items.Add("Exit", null, delegate { ExitThread(); });
            tray.ContextMenuStrip = menu;
            tray.DoubleClick += delegate { ShowSettings(); };
            tray.Visible = true;

            timer.Interval = 15000;
            timer.Tick += delegate { if (DateTime.Now >= nextRun) RunNow(false); };
            timer.Start();

            if (!config.IsComplete)
            {
                SetStatus("setup", "Not set up yet: open Settings");
                ShowSettings();
            }
            else
            {
                SetStatus("idle", "First run at " + nextRun.ToString("HH:mm"));
                if (openSettings) ShowSettings();
            }
        }

        public AgentConfig Config { get { return config; } }

        public void ApplyConfig(AgentConfig updated)
        {
            config = updated;
            ConfigStore.Save(config);
            nextRun = DateTime.Now.AddSeconds(5);
            SetStatus("idle", "Settings saved; sending shortly");
        }

        public void RunNow(bool force)
        {
            if (running) return;
            if (!config.IsComplete)
            {
                SetStatus("setup", "Not set up yet: open Settings");
                nextRun = DateTime.Now.AddMinutes(1);
                return;
            }
            running = true;
            SetStatus("running", "Sending...");
            var snapshot = config;
            Task.Run(() => SyncEngine.RunOnce(snapshot, force)).ContinueWith(task =>
            {
                ui.BeginInvoke(new Action(() =>
                {
                    running = false;
                    var result = task.IsFaulted
                        ? new SyncResult { Status = "error", Message = task.Exception.GetBaseException().Message }
                        : task.Result;
                    nextRun = DateTime.Now.AddMinutes(Math.Max(1, config.IntervalMinutes));
                    if (result.Status == "busy") nextRun = DateTime.Now.AddMinutes(1);
                    string text = result.Message + (result.FileName != null ? " (" + result.FileName + ")" : "");
                    SetStatus(result.Status, text);
                    if (result.IsError && lastStatus != "error-shown")
                    {
                        tray.ShowBalloonTip(10000, "CJ WMS Excel Agent", result.Message, ToolTipIcon.Error);
                        lastStatus = "error-shown";
                    }
                    else if (!result.IsError)
                    {
                        lastStatus = "";
                    }
                }));
            });
        }

        void SetStatus(string state, string text)
        {
            StatusText = DateTime.Now.ToString("HH:mm") + "  " + text;
            statusItem.Text = StatusText.Length > 120 ? StatusText.Substring(0, 120) + "..." : StatusText;
            string tip = "CJ WMS Excel Agent\n" + text;
            tray.Text = tip.Length > 63 ? tip.Substring(0, 60) + "..." : tip;
            var oldIcon = tray.Icon;
            tray.Icon = TrayIcons.For(state);
            if (oldIcon != null) oldIcon.Dispose();
            if (settings != null && !settings.IsDisposed) settings.RefreshStatus();
        }

        void ShowSettings()
        {
            if (settings == null || settings.IsDisposed) settings = new SettingsForm(this);
            settings.Show();
            settings.WindowState = FormWindowState.Normal;
            settings.Activate();
        }

        public static void OpenLog()
        {
            Directory.CreateDirectory(AppPaths.Folder);
            if (!File.Exists(AppPaths.Log)) File.WriteAllText(AppPaths.Log, "");
            Process.Start("notepad.exe", "\"" + AppPaths.Log + "\"");
        }

        protected override void ExitThreadCore()
        {
            timer.Stop();
            tray.Visible = false;
            tray.Dispose();
            if (settings != null && !settings.IsDisposed) settings.Dispose();
            base.ExitThreadCore();
        }
    }

    public static class TrayIcons
    {
        // A coloured dot: green = OK, blue = sending, amber = waiting or not set up, red = error.
        public static Icon For(string state)
        {
            Color color;
            switch (state)
            {
                case "uploaded":
                case "unchanged": color = Color.FromArgb(22, 163, 74); break;
                case "running": color = Color.FromArgb(18, 112, 219); break;
                case "error": color = Color.FromArgb(220, 38, 38); break;
                case "idle": color = Color.FromArgb(100, 116, 139); break;
                default: color = Color.FromArgb(217, 119, 6); break;
            }
            using (var bitmap = new Bitmap(32, 32))
            {
                using (var g = Graphics.FromImage(bitmap))
                using (var fill = new SolidBrush(color))
                using (var sheet = new SolidBrush(Color.White))
                {
                    g.SmoothingMode = System.Drawing.Drawing2D.SmoothingMode.AntiAlias;
                    g.FillEllipse(fill, 1, 1, 30, 30);
                    g.FillRectangle(sheet, 10, 8, 12, 16);
                    using (var line = new Pen(color, 2))
                    {
                        g.DrawLine(line, 12, 13, 20, 13);
                        g.DrawLine(line, 12, 17, 20, 17);
                        g.DrawLine(line, 12, 21, 20, 21);
                    }
                }
                IntPtr handle = bitmap.GetHicon();
                using (var temporary = Icon.FromHandle(handle))
                {
                    var icon = (Icon)temporary.Clone();
                    NativeMethods.DestroyIcon(handle);
                    return icon;
                }
            }
        }
    }

    static class NativeMethods
    {
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        public static extern bool DestroyIcon(IntPtr handle);
    }

    public class SettingsForm : Form
    {
        readonly TrayApp app;
        readonly TextBox serverBox = new TextBox();
        readonly TextBox folderBox = new TextBox();
        readonly TextBox keyBox = new TextBox();
        readonly NumericUpDown intervalBox = new NumericUpDown();
        readonly Label warningLabel = new Label();
        readonly Label statusLabel = new Label();

        public SettingsForm(TrayApp app)
        {
            this.app = app;
            var config = app.Config;

            Text = "CJ WMS Excel Agent - Settings";
            Font = new Font("Segoe UI", 9.5f);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(620, 285);
            Icon = TrayIcons.For("uploaded");

            var grid = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(14), ColumnCount = 3, RowCount = 7 };
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 140));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            grid.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 150));
            Controls.Add(grid);

            serverBox.Text = config.ServerUrl;
            serverBox.Dock = DockStyle.Fill;
            serverBox.TextChanged += delegate { UpdateWarning(); };
            AddRow(grid, 0, "Server address", serverBox, MakeButton("Test connection", TestConnection));
            warningLabel.ForeColor = Color.FromArgb(180, 83, 9);
            warningLabel.AutoSize = true;
            grid.Controls.Add(warningLabel, 1, 1);
            grid.SetColumnSpan(warningLabel, 2);

            folderBox.Text = config.SourceFolder;
            folderBox.Dock = DockStyle.Fill;
            AddRow(grid, 2, "Excel folder", folderBox, MakeButton("Browse...", BrowseFolder));

            keyBox.UseSystemPasswordChar = true;
            keyBox.Dock = DockStyle.Fill;
            keyBox.Text = "";
            var keyHint = new Label { AutoSize = true, ForeColor = Color.DimGray, Text = config.ProtectedApiKey.Length > 0 ? "Saved (leave empty to keep)" : "Not saved yet", Anchor = AnchorStyles.Left };
            AddRow(grid, 3, "Agent key", keyBox, keyHint);

            intervalBox.Minimum = 5;
            intervalBox.Maximum = 240;
            intervalBox.Value = Math.Min(240, Math.Max(5, config.IntervalMinutes));
            intervalBox.Width = 80;
            AddRow(grid, 4, "Send every (minutes)", intervalBox, null);

            statusLabel.Dock = DockStyle.Fill;
            statusLabel.BorderStyle = BorderStyle.FixedSingle;
            statusLabel.BackColor = Color.FromArgb(248, 250, 252);
            statusLabel.Padding = new Padding(6);
            statusLabel.Height = 70;
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            grid.Controls.Add(new Label { Text = "Status", AutoSize = true, Anchor = AnchorStyles.Left | AnchorStyles.Top }, 0, 5);
            grid.Controls.Add(statusLabel, 1, 5);
            grid.SetColumnSpan(statusLabel, 2);

            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, AutoSize = true };
            var save = MakeButton("Save", SaveSettings);
            buttons.Controls.Add(save);
            buttons.Controls.Add(MakeButton("Send now", delegate { app.RunNow(true); }));
            buttons.Controls.Add(MakeButton("Open log", delegate { TrayApp.OpenLog(); }));
            grid.Controls.Add(buttons, 0, 6);
            grid.SetColumnSpan(buttons, 3);
            AcceptButton = save;

            UpdateWarning();
            RefreshStatus();
        }

        static Button MakeButton(string text, Action onClick)
        {
            var button = new Button { Text = text, AutoSize = true, Anchor = AnchorStyles.Left | AnchorStyles.Right };
            button.Click += delegate { onClick(); };
            return button;
        }

        static void AddRow(TableLayoutPanel grid, int row, string caption, Control input, Control action)
        {
            grid.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            grid.Controls.Add(new Label { Text = caption, AutoSize = true, Anchor = AnchorStyles.Left }, 0, row);
            grid.Controls.Add(input, 1, row);
            if (action != null) grid.Controls.Add(action, 2, row);
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            // Closing the window keeps the agent running in the tray.
            if (e.CloseReason == CloseReason.UserClosing)
            {
                e.Cancel = true;
                Hide();
            }
            base.OnFormClosing(e);
        }

        public void RefreshStatus()
        {
            statusLabel.Text = app.StatusText + "\r\nNext run: " + app.NextRun.ToString("HH:mm") +
                "\r\nSettings and log: " + AppPaths.Folder;
        }

        void UpdateWarning()
        {
            warningLabel.Text = serverBox.Text.Trim().StartsWith("http://", StringComparison.OrdinalIgnoreCase)
                ? "Warning: http:// is not encrypted. The key and Excel data can be read on the network."
                : "Example: https://10.84.185.1:8085";
        }

        void BrowseFolder()
        {
            using (var dialog = new FolderBrowserDialog())
            {
                dialog.Description = "Choose the folder where the Excel (.xlsx) files are saved";
                dialog.ShowNewFolderButton = false;
                if (Directory.Exists(folderBox.Text)) dialog.SelectedPath = folderBox.Text;
                if (dialog.ShowDialog(this) == DialogResult.OK) folderBox.Text = dialog.SelectedPath;
            }
        }

        // Builds the config from the form; null (after a message) when something is missing.
        AgentConfig ReadForm(bool requireKey)
        {
            var config = new AgentConfig
            {
                IntervalMinutes = (int)intervalBox.Value,
                StableSeconds = app.Config.StableSeconds,
                ProtectedApiKey = app.Config.ProtectedApiKey,
                SourceFolder = folderBox.Text.Trim()
            };
            try
            {
                config.ServerUrl = AgentConfig.NormalizeServerUrl(serverBox.Text);
            }
            catch (AgentException error)
            {
                MessageBox.Show(this, error.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return null;
            }
            if (keyBox.Text.Trim().Length > 0) config.SetApiKey(keyBox.Text);
            if (config.ServerUrl.Length == 0 || (requireKey && config.ProtectedApiKey.Length == 0))
            {
                MessageBox.Show(this, "Enter the server address and the agent key.", Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return null;
            }
            return config;
        }

        void SaveSettings()
        {
            var config = ReadForm(true);
            if (config == null) return;
            if (!Directory.Exists(config.SourceFolder))
            {
                MessageBox.Show(this, "The Excel folder does not exist: " + config.SourceFolder, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            serverBox.Text = config.ServerUrl;
            keyBox.Text = "";
            app.ApplyConfig(config);
            Hide();
        }

        void TestConnection()
        {
            var config = ReadForm(true);
            if (config == null) return;
            RunInBackground("Testing connection...", () => SyncEngine.TestConnection(config));
        }

        void RunInBackground(string waitText, Func<string> work)
        {
            UseWaitCursor = true;
            statusLabel.Text = waitText;
            Task.Run(work).ContinueWith(task => BeginInvoke(new Action(() =>
            {
                UseWaitCursor = false;
                RefreshStatus();
                string message = task.IsFaulted ? task.Exception.GetBaseException().Message : task.Result;
                MessageBox.Show(this, message, Text, MessageBoxButtons.OK,
                    message.StartsWith("OK") ? MessageBoxIcon.Information : MessageBoxIcon.Warning);
            })));
        }
    }
}
