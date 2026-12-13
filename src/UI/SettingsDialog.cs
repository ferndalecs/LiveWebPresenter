using System;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using LiveWebPresenter.Browser;
using LiveWebPresenter.Models;
using LiveWebPresenter.Security;
using LiveWebPresenter.Services;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace LiveWebPresenter.UI
{
    /// <summary>Per-user settings that apply to every presentation.</summary>
    internal sealed class SettingsDialog : Form
    {
        private readonly GlobalSettings _s = SettingsStore.Load();
        private readonly CheckBox _autoplay, _preload, _escape, _downloads, _soundHint, _ask, _logging, _slideBar, _clicker;
        private readonly ComboBox _popups = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Width = 300, AccessibleName = "Pop-up windows" };
        private readonly NumericUpDown _maxLive = new NumericUpDown { Minimum = 2, Maximum = 32, Width = 60, AccessibleName = "Maximum live pages" };
        private readonly ListBox _trusted = new ListBox { Height = 96, Width = 420, AccessibleName = "Trusted sources", IntegralHeight = false };
        private readonly Label _status = new Label { AutoSize = true, ForeColor = Theme.SubtleText, MaximumSize = new Size(540, 0) };
        private readonly ToolTip _tips = new ToolTip();

        public SettingsDialog()
        {
            Theme.Apply(this);
            Text = "LiveWeb Presenter Settings";
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false; MinimizeBox = false; ShowInTaskbar = false;
            StartPosition = FormStartPosition.CenterParent;
            AutoSize = true;
            AutoSizeMode = AutoSizeMode.GrowAndShrink;

            var root = new TableLayoutPanel { AutoSize = true, ColumnCount = 1, Padding = new Padding(20, 14, 20, 14) };
            Controls.Add(root);

            root.Controls.Add(Heading("Sound and playback"));
            _autoplay = Check("Let pages play sound and video without a click first", "Applies after PowerPoint restarts. When off, browsers' normal autoplay rules apply.", _s.AllowAutoplayWithSound);
            _soundHint = Check("Show a hint when a page needs a click before it can play sound", null, _s.ShowSoundHint);
            _preload = Check("Load the next slide's web pages in advance", "Pages appear instantly, at the cost of some memory.", _s.PreloadNextSlide);
            _escape = Check("Esc inside a page returns the keyboard to PowerPoint (press it twice to end the show)", "The page still receives that Esc.", _s.EscapeReturnsFocus);
            _slideBar = Check("Show slide controls (Previous / Next / End) over live pages when the mouse moves", "A small bar that hides itself after a few seconds.", _s.ShowSlideShowControls);
            _clicker = Check("Page Down / Page Up change slides even while a page is being used", "Presentation clickers send these keys. Arrow keys always go to the page.", _s.ClickerKeysControlSlideShow);
            root.Controls.AddRange(new Control[] { _autoplay, _soundHint, _preload, _escape, _slideBar, _clicker });
            _maxLive.Value = _s.MaxLiveBrowsers;
            root.Controls.Add(Row("Keep at most", _maxLive, "live pages in memory during a slide show"));

            root.Controls.Add(Heading("Web pages"));
            _popups.Items.AddRange(new object[] { "Automatic (sign-in pop-ups in a small window)", "Open in the same frame", "Open in my web browser", "Block pop-ups" });
            _popups.SelectedIndex = (int)_s.Popups;
            root.Controls.Add(Row("Pop-up windows:", _popups, null));
            _downloads = Check("Allow downloads (saved to your Downloads folder)", null, _s.AllowDownloads);
            root.Controls.Add(_downloads);

            root.Controls.Add(Heading("Security and privacy"));
            _ask = Check("Ask before loading live content from unfamiliar sources", "Recommended. Protects you when opening presentations from other people.", _s.AskBeforeLoadingUnfamiliarContent);
            root.Controls.Add(_ask);
            root.Controls.Add(new Label { Text = "Trusted sources:", AutoSize = true, Margin = new Padding(3, 6, 3, 2) });
            foreach (var k in _s.TrustedSources) _trusted.Items.Add(k);
            var remove = SmallButton("Remove", (s, e) => { while (_trusted.SelectedItems.Count > 0) _trusted.Items.Remove(_trusted.SelectedItems[0]); });
            var clearTrust = SmallButton("Remove all", (s, e) => _trusted.Items.Clear());
            _trusted.SelectionMode = SelectionMode.MultiExtended;
            var trustRow = new FlowLayoutPanel { AutoSize = true, WrapContents = false };
            var trustButtons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.TopDown };
            trustButtons.Controls.Add(remove);
            trustButtons.Controls.Add(clearTrust);
            trustRow.Controls.Add(_trusted);
            trustRow.Controls.Add(trustButtons);
            root.Controls.Add(trustRow);

            var clearData = SmallButton("Clear browsing data…", async (s, e) => await ClearBrowsingDataAsync());
            _tips.SetToolTip(clearData, "Signs you out of websites and removes cookies, site storage and cache used by LiveWeb Presenter.");
            root.Controls.Add(clearData);

            root.Controls.Add(Heading("Troubleshooting"));
            _logging = Check("Write a diagnostic log (no passwords, cookies or page contents)", null, _s.DiagnosticLogging);
            root.Controls.Add(_logging);
            var openLogs = new LinkLabel { Text = "Open log folder", AutoSize = true, Margin = new Padding(22, 0, 3, 6), LinkColor = Theme.Accent };
            openLogs.LinkClicked += (s, e) => Process.Start(new ProcessStartInfo(AppPaths.Logs) { UseShellExecute = true });
            root.Controls.Add(openLogs);
            root.Controls.Add(_status);

            var buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill, Margin = new Padding(0, 12, 0, 0) };
            var cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel, MinimumSize = new Size(90, 30), AutoSize = true };
            var ok = new Button { Text = "OK", MinimumSize = new Size(90, 30), AutoSize = true };
            Theme.StyleSecondary(cancel);
            Theme.StylePrimary(ok);
            ok.Click += (s, e) => Save();
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(ok);
            root.Controls.Add(buttons);
            AcceptButton = ok;
            CancelButton = cancel;
        }

        private static Label Heading(string text) =>
            new Label { Text = text, Font = Theme.Heading, AutoSize = true, Margin = new Padding(0, 10, 0, 4) };

        private CheckBox Check(string text, string tip, bool value)
        {
            var c = new CheckBox { Text = text, AutoSize = true, Checked = value, Margin = new Padding(3, 2, 3, 2) };
            if (tip != null) _tips.SetToolTip(c, tip);
            return c;
        }

        private static Control Row(string before, Control input, string after)
        {
            var p = new FlowLayoutPanel { AutoSize = true, WrapContents = false, Margin = new Padding(0, 2, 0, 2) };
            p.Controls.Add(new Label { Text = before, AutoSize = true, Margin = new Padding(3, 6, 4, 0) });
            p.Controls.Add(input);
            if (after != null) p.Controls.Add(new Label { Text = after, AutoSize = true, Margin = new Padding(4, 6, 0, 0) });
            return p;
        }

        private static Button SmallButton(string text, EventHandler click)
        {
            var b = new Button { Text = text, AutoSize = true, MinimumSize = new Size(100, 28), Margin = new Padding(6, 0, 0, 4) };
            Theme.StyleSecondary(b);
            b.Click += click;
            return b;
        }

        private void Save()
        {
            bool restart = _autoplay.Checked != _s.AllowAutoplayWithSound;
            _s.AllowAutoplayWithSound = _autoplay.Checked;
            _s.ShowSoundHint = _soundHint.Checked;
            _s.PreloadNextSlide = _preload.Checked;
            _s.EscapeReturnsFocus = _escape.Checked;
            _s.ShowSlideShowControls = _slideBar.Checked;
            _s.ClickerKeysControlSlideShow = _clicker.Checked;
            _s.MaxLiveBrowsers = (int)_maxLive.Value;
            _s.Popups = (PopupBehavior)Math.Max(0, _popups.SelectedIndex);
            _s.AllowDownloads = _downloads.Checked;
            _s.AskBeforeLoadingUnfamiliarContent = _ask.Checked;
            _s.TrustedSources = _trusted.Items.Cast<string>().ToList();
            _s.DiagnosticLogging = _logging.Checked;
            SettingsStore.Save(_s);
            if (restart && BrowserEnvironment.RestartNeededForSettings)
                MessageBox.Show(this, "The sound setting takes effect the next time you start PowerPoint.", Text, MessageBoxButtons.OK, MessageBoxIcon.Information);
            DialogResult = DialogResult.OK;
            Close();
        }

        private async Task ClearBrowsingDataAsync()
        {
            if (MessageBox.Show(this, "Remove cookies, saved site data and cache used by LiveWeb Presenter?\n\nYou will be signed out of websites shown in your presentations.",
                    Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question) != DialogResult.Yes) return;
            _status.Text = "Clearing browsing data…";
            try
            {
                var env = await BrowserEnvironment.GetAsync();
                using (var view = new WebView2 { Size = new Size(1, 1), Visible = false })
                {
                    Controls.Add(view);
                    await view.EnsureCoreWebView2Async(env);
                    await view.CoreWebView2.Profile.ClearBrowsingDataAsync();
                    Controls.Remove(view);
                }
                _status.Text = "Browsing data cleared.";
                Log.Info("Browsing data cleared by the user.");
            }
            catch (WebView2RuntimeNotFoundException) { _status.Text = "The WebView2 Runtime is not installed, so there is no browsing data."; }
            catch (Exception ex) { Log.Error("Clearing browsing data failed", ex); _status.Text = "Couldn't clear browsing data: " + ex.Message; }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) _tips.Dispose();
            base.Dispose(disposing);
        }
    }
}
