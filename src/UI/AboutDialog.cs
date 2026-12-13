using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using LiveWebPresenter.Browser;

namespace LiveWebPresenter.UI
{
    internal sealed class AboutDialog : Form
    {
        public AboutDialog(string powerPointVersion)
        {
            Theme.Apply(this);
            Text = "About LiveWeb Presenter";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false; MinimizeBox = false; ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            string runtime = BrowserEnvironment.RuntimeVersion;
            var root = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Padding = new Padding(24, 18, 24, 16) };
            root.Controls.Add(new Label { Text = "LiveWeb Presenter", Font = Theme.Title, AutoSize = true });
            root.Controls.Add(new Label { Text = "Live, interactive web pages in PowerPoint slides.", AutoSize = true, ForeColor = Theme.SubtleText, Margin = new Padding(3, 0, 3, 12) });
            string dir = Path.GetDirectoryName(typeof(AboutDialog).Assembly.Location);
            var info = new Label
            {
                AutoSize = true, Margin = new Padding(3, 0, 3, 10),
                Text = "Version " + typeof(AboutDialog).Assembly.GetName().Version + Environment.NewLine +
                       "PowerPoint " + powerPointVersion + " (" + (Environment.Is64BitProcess ? "64-bit" : "32-bit") + ")" + Environment.NewLine +
                       "Browser engine: Microsoft Edge WebView2 Runtime " + (runtime ?? "— not installed") + Environment.NewLine +
                       "Installed in: " + dir,
            };
            root.Controls.Add(info);
            root.Controls.Add(new Label { Text = "Copyright © 2026 LiveWeb Presenter contributors. Licensed under the MIT License.", AutoSize = true, MaximumSize = new Size(460, 0) });
            var notices = new LinkLabel { Text = "Third-party notices and licences", AutoSize = true, LinkColor = Theme.Accent, Margin = new Padding(3, 8, 3, 0) };
            notices.LinkClicked += (s, e) =>
            {
                string f = Path.Combine(dir, "THIRD_PARTY_NOTICES.txt");
                if (File.Exists(f)) Process.Start(new ProcessStartInfo(f) { UseShellExecute = true });
            };
            root.Controls.Add(notices);
            var ok = new Button { Text = "Close", DialogResult = DialogResult.OK, MinimumSize = new Size(90, 30), AutoSize = true, Anchor = AnchorStyles.Right, Margin = new Padding(3, 14, 3, 0) };
            Theme.StylePrimary(ok);
            root.Controls.Add(ok);
            Controls.Add(root);
            AcceptButton = ok;
            CancelButton = ok;
        }
    }
}
