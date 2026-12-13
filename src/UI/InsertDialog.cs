using System;
using System.Drawing;
using System.IO;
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
    internal enum InsertMode { Url, Local, Edit, EditLocal, Replace }

    /// <summary>
    /// Insert / Edit / Replace dialog: type or paste an address (or pick a local website), see a
    /// live preview, optionally adjust advanced settings, and insert. The preview is laid out at
    /// the same scale the page will have on the slide, and becomes the shape's preview picture.
    /// </summary>
    internal sealed class InsertDialog : Form
    {
        private readonly InsertMode _mode;
        private readonly double _shapeWidthPts;
        private readonly WebPageConfig _base;

        private readonly RadioButton _useWeb = new RadioButton { Text = "&Web address", AutoSize = true, Checked = true };
        private readonly RadioButton _useLocal = new RadioButton { Text = "&Local website on this computer", AutoSize = true };
        private readonly TextBox _address = new TextBox();
        private readonly Button _paste = new Button { Text = "&Paste" };
        private readonly Button _preview = new Button { Text = "Pre&view" };
        private readonly TextBox _localPath = new TextBox { ReadOnly = true };
        private readonly Button _chooseFolder = new Button { Text = "Choose &folder…" };
        private readonly Button _chooseFile = new Button { Text = "Choose HTML &file…" };
        private readonly CheckBox _embed = new CheckBox { Text = "&Embed the website in the presentation (recommended: it then works on any computer)", AutoSize = true, Checked = true };
        private readonly Panel _messageStrip = new Panel();
        private readonly Label _messageIcon = new Label();
        private readonly Label _message = new Label();
        private readonly Panel _previewArea = new Panel();
        private readonly WebView2 _view = new WebView2();
        private readonly StatusOverlay _overlay = new StatusOverlay();
        private readonly Button _advancedToggle = new Button();
        private readonly TableLayoutPanel _advanced = new TableLayoutPanel();
        private readonly Button _ok = new Button();
        private readonly Button _cancel = new Button { Text = "Cancel", DialogResult = DialogResult.Cancel };
        private readonly TableLayoutPanel _webRow = new TableLayoutPanel();
        private readonly TableLayoutPanel _localRow = new TableLayoutPanel();
        private readonly ToolTip _tips = new ToolTip();

        private CheckBox _autoStart, _startMuted, _allowAudio, _stopAudio, _refreshOnEnter, _rememberState,
                         _showNav, _allowScroll, _interactive, _fitToSlide, _usePreview, _scaleWithSlide;
        private NumericUpDown _zoom, _timeout;

        private string _localSourcePath;
        private SourceKind _localKind = SourceKind.LocalFolder;
        private LocalSite _site;
        private string _mappedHost;
        private string _previewedKey;       // what the preview currently shows
        private bool _previewSucceeded;
        private TaskCompletionSource<bool> _navigationDone;
        private bool _busy;

        public WebPageConfig Result { get; private set; }
        public string PreviewPath { get; private set; }
        public bool EmbedLocalSite => _embed.Checked;

        public InsertDialog(InsertMode mode, WebPageConfig existing, double shapeWidthPts)
        {
            _mode = mode;
            _shapeWidthPts = shapeWidthPts > 0 ? shapeWidthPts : 768;
            _base = existing?.Clone() ?? new WebPageConfig();
            if (mode == InsertMode.Replace) { _base.Url = null; _base.LocalPath = null; _base.PackageId = null; _base.LocalEntry = null; _base.DisplayName = null; }

            Theme.Apply(this);
            Text = mode == InsertMode.Url ? "Insert Web Page" : mode == InsertMode.Local ? "Insert Local Website"
                 : mode == InsertMode.Replace ? "Replace Web Page" : "Edit Web Page";
            StartPosition = FormStartPosition.CenterParent;
            MinimizeBox = false;
            ShowInTaskbar = false;
            KeyPreview = true;
            ClientSize = new Size(860, 680);
            MinimumSize = new Size(640, 560);

            BuildLayout();
            LoadValues();
            UpdateSourceRows();

            AcceptButton = _ok;
            CancelButton = _cancel;
            Shown += async (s, e) =>
            {
                if (_mode == InsertMode.Edit || _mode == InsertMode.EditLocal) await RunPreviewAsync();
                else (IsLocalSelected ? (Control)_chooseFolder : _address).Focus();
            };
        }

        private bool IsLocalSelected => _useLocal.Checked;

        // ---- layout -------------------------------------------------------------------------

        private void BuildLayout()
        {
            var root = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, Padding = new Padding(18, 14, 18, 14) };
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            Controls.Add(root);

            var title = new Label { Text = Text, Font = Theme.Title, AutoSize = true, Margin = new Padding(0, 0, 0, 2) };
            var subtitle = new Label
            {
                AutoSize = true, ForeColor = Theme.SubtleText, Margin = new Padding(0, 0, 0, 10),
                Text = _mode == InsertMode.Local || _mode == InsertMode.EditLocal
                    ? "Choose a folder that contains your website (with an index.html file), or a single HTML file."
                    : "Type or paste the address of the page you want to show, then select Preview.",
            };
            root.Controls.Add(title);
            root.Controls.Add(subtitle);

            if (_mode == InsertMode.Replace)
            {
                var radios = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0, 0, 0, 6) };
                radios.Controls.Add(_useWeb);
                radios.Controls.Add(_useLocal);
                _useWeb.CheckedChanged += (s, e) => UpdateSourceRows();
                root.Controls.Add(radios);
            }

            // Web address row.
            _webRow.ColumnCount = 3;
            _webRow.AutoSize = true;
            _webRow.Dock = DockStyle.Top;
            _webRow.Margin = new Padding(0);
            _webRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            _webRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _webRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _address.Dock = DockStyle.Fill;
            _address.Font = Theme.BodyLarge;
            _address.AccessibleName = "Website address";
            _address.Margin = new Padding(0, 2, 6, 2);
            _address.KeyDown += (s, e) => { if (e.KeyCode == Keys.Enter) { e.SuppressKeyPress = true; var _ = RunPreviewAsync(); } };
            _address.TextChanged += (s, e) => { HideMessage(); UpdateOkState(); };
            SizeButton(_paste); SizeButton(_preview);
            Theme.StyleSecondary(_paste);
            Theme.StyleSecondary(_preview);
            _paste.Click += (s, e) => PasteAddress();
            _preview.Click += async (s, e) => await RunPreviewAsync();
            _tips.SetToolTip(_paste, "Paste an address from the clipboard");
            _tips.SetToolTip(_preview, "Load the page below to check it (Enter)");
            _webRow.Controls.Add(_address, 0, 0);
            _webRow.Controls.Add(_paste, 1, 0);
            _webRow.Controls.Add(_preview, 2, 0);
            root.Controls.Add(_webRow);

            // Local website row.
            _localRow.ColumnCount = 3;
            _localRow.RowCount = 2;
            _localRow.AutoSize = true;
            _localRow.Dock = DockStyle.Top;
            _localRow.Margin = new Padding(0);
            _localRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            _localRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _localRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _localPath.Dock = DockStyle.Fill;
            _localPath.Font = Theme.BodyLarge;
            _localPath.AccessibleName = "Local website location";
            _localPath.Margin = new Padding(0, 2, 6, 2);
            SizeButton(_chooseFolder); SizeButton(_chooseFile);
            Theme.StyleSecondary(_chooseFolder);
            Theme.StyleSecondary(_chooseFile);
            _chooseFolder.Click += async (s, e) => await ChooseFolderAsync();
            _chooseFile.Click += async (s, e) => await ChooseFileAsync();
            _embed.Margin = new Padding(0, 6, 0, 0);
            _tips.SetToolTip(_embed, "Copies the website's files into the presentation (up to 25 MB compressed) so it works when you present from another computer.");
            _localRow.Controls.Add(_localPath, 0, 0);
            _localRow.Controls.Add(_chooseFolder, 1, 0);
            _localRow.Controls.Add(_chooseFile, 2, 0);
            _localRow.Controls.Add(_embed, 0, 1);
            _localRow.SetColumnSpan(_embed, 3);
            root.Controls.Add(_localRow);

            // Message strip (validation errors, credential warnings).
            _messageStrip.AutoSize = true;
            _messageStrip.Dock = DockStyle.Top;
            _messageStrip.Padding = new Padding(8, 6, 8, 6);
            _messageStrip.Margin = new Padding(0, 8, 0, 0);
            _messageStrip.Visible = false;
            _messageIcon.Font = Theme.IconFont(11f);
            _messageIcon.AutoSize = true;
            _messageIcon.Dock = DockStyle.Left;
            _message.AutoSize = true;
            _message.Dock = DockStyle.Fill;
            _message.Padding = new Padding(6, 1, 0, 0);
            _message.MaximumSize = new Size(780, 0);
            _messageStrip.Controls.Add(_message);
            _messageStrip.Controls.Add(_messageIcon);
            root.Controls.Add(_messageStrip);

            // Live preview, kept at 16:9 like the object on the slide.
            _previewArea.Dock = DockStyle.Fill;
            _previewArea.Margin = new Padding(0, 10, 0, 6);
            _previewArea.BackColor = Theme.Surface;
            _previewArea.MinimumSize = new Size(320, 180);
            _view.DefaultBackgroundColor = Color.White;
            _view.AccessibleName = "Website preview";
            _overlay.Dock = DockStyle.None;
            _overlay.Visible = true;
            _overlay.ShowNeutral(IsLocalSelected ? "Choose a website to see a live preview here." : "Your live preview will appear here.");
            _overlay.RetryClicked += async (s, e) => await RunPreviewAsync(force: true);
            _overlay.KeepWaitingClicked += (s, e) => _overlay.Visible = false;
            _overlay.ShowPreviewClicked += (s, e) => _overlay.Visible = false;
            _overlay.OpenExternalClicked += (s, e) =>
            {
                var n = UrlNormalizer.Normalize(_address.Text);
                if (n.Success && UrlSafety.IsSafeForExternalBrowser(n.Url)) System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(n.Url) { UseShellExecute = true });
            };
            _overlay.EditClicked += (s, e) => _address.Focus();
            _previewArea.Controls.Add(_overlay);
            _previewArea.Controls.Add(_view);
            _previewArea.Resize += (s, e) => LayoutPreview();
            root.Controls.Add(_previewArea);
            root.RowStyles.Clear();

            // Advanced settings.
            _advancedToggle.Text = "Advanced settings  ▾";
            _advancedToggle.AutoSize = true;
            _advancedToggle.FlatStyle = FlatStyle.Flat;
            _advancedToggle.FlatAppearance.BorderSize = 0;
            _advancedToggle.ForeColor = Theme.Accent;
            _advancedToggle.Cursor = Cursors.Hand;
            _advancedToggle.AccessibleName = "Show advanced settings";
            _advancedToggle.Margin = new Padding(0, 2, 0, 2);
            _advancedToggle.Click += (s, e) => ToggleAdvanced();
            root.Controls.Add(_advancedToggle);
            BuildAdvanced();
            root.Controls.Add(_advanced);

            // Buttons.
            var buttons = new FlowLayoutPanel { FlowDirection = FlowDirection.RightToLeft, AutoSize = true, Dock = DockStyle.Fill, Margin = new Padding(0, 8, 0, 0) };
            _ok.Text = _mode == InsertMode.Edit || _mode == InsertMode.EditLocal ? "&Save" : _mode == InsertMode.Replace ? "&Replace" : "&Insert";
            _ok.MinimumSize = new Size(96, 32);
            _ok.AutoSize = true;
            Theme.StylePrimary(_ok);
            _ok.Click += async (s, e) => await AcceptAsync();
            _cancel.MinimumSize = new Size(96, 32);
            _cancel.AutoSize = true;
            Theme.StyleSecondary(_cancel);
            buttons.Controls.Add(_cancel);
            buttons.Controls.Add(_ok);
            root.Controls.Add(buttons);

            for (int i = 0; i < root.Controls.Count; i++)
                root.RowStyles.Add(root.Controls[i] == _previewArea ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.AutoSize));
        }

        private static void SizeButton(Button b)
        {
            b.AutoSize = true;
            b.MinimumSize = new Size(88, 30);
            b.Margin = new Padding(0, 1, 6, 1);
            b.Padding = new Padding(6, 0, 6, 0);
        }

        private void BuildAdvanced()
        {
            _advanced.Visible = false;
            _advanced.AutoSize = true;
            _advanced.Dock = DockStyle.Top;
            _advanced.ColumnCount = 2;
            _advanced.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            _advanced.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            _advanced.Padding = new Padding(4, 2, 4, 4);

            _autoStart = Check("Start automatically during the slide show", "When off, the slide shows a 'Load live page' button.");
            _startMuted = Check("Start muted", "The page starts without sound; use Unmute on the ribbon to change.");
            _allowAudio = Check("Allow audio", "When off, the page never makes a sound.");
            _stopAudio = Check("Stop audio when leaving the slide", "Pauses video and sound on other slides (recommended).");
            _refreshOnEnter = Check("Refresh each time the slide appears", "Reloads the page whenever you return to this slide.");
            _rememberState = Check("Remember website state between slides", "Keeps scroll position, inputs and game state while on other slides.");
            _showNav = Check("Show navigation controls", "Back, Forward, Reload and Open in browser above the page.");
            _allowScroll = Check("Allow scrolling", "When off, the page is fixed (scroll bars hidden).");
            _interactive = Check("Enable interaction", "When off, the page is display-only and ignores clicks.");
            _fitToSlide = Check("Fit to slide during the slide show", "The live page covers the whole slide, whatever the object's size.");
            _usePreview = Check("Use a preview image when inactive", "Shows the captured picture while the page loads and when it isn't live.");
            _scaleWithSlide = Check("Scale page with the slide", "The page looks the same on every screen size (recommended).");

            CheckBox[] left = { _autoStart, _startMuted, _allowAudio, _stopAudio, _refreshOnEnter, _rememberState };
            CheckBox[] right = { _showNav, _allowScroll, _interactive, _fitToSlide, _usePreview, _scaleWithSlide };
            for (int i = 0; i < left.Length; i++)
            {
                _advanced.Controls.Add(left[i], 0, i);
                _advanced.Controls.Add(right[i], 1, i);
            }
            _zoom = new NumericUpDown { Minimum = WebPageConfig.MinZoom, Maximum = WebPageConfig.MaxZoom, Increment = 10, Width = 70, AccessibleName = "Browser zoom percentage" };
            _timeout = new NumericUpDown { Minimum = WebPageConfig.MinTimeoutSeconds, Maximum = WebPageConfig.MaxTimeoutSeconds, Increment = 5, Width = 70, AccessibleName = "Loading timeout in seconds" };
            _zoom.ValueChanged += (s, e) => LayoutPreview();
            _scaleWithSlide.CheckedChanged += (s, e) => LayoutPreview();
            _advanced.Controls.Add(Labeled("Browser &zoom (%)", _zoom), 0, left.Length);
            _advanced.Controls.Add(Labeled("Loading &timeout (seconds)", _timeout), 1, left.Length);
        }

        private CheckBox Check(string text, string tip)
        {
            var c = new CheckBox { Text = text, AutoSize = true, Margin = new Padding(2, 3, 8, 3) };
            _tips.SetToolTip(c, tip);
            return c;
        }

        private static Control Labeled(string label, Control input)
        {
            var p = new FlowLayoutPanel { AutoSize = true, Margin = new Padding(0, 6, 0, 0), WrapContents = false };
            var l = new Label { Text = label, AutoSize = true, Margin = new Padding(2, 6, 6, 0) };
            p.Controls.Add(l);
            p.Controls.Add(input);
            return p;
        }

        private void ToggleAdvanced()
        {
            _advanced.Visible = !_advanced.Visible;
            _advancedToggle.Text = _advanced.Visible ? "Advanced settings  ▴" : "Advanced settings  ▾";
            _advancedToggle.AccessibleName = _advanced.Visible ? "Hide advanced settings" : "Show advanced settings";
        }

        private void LoadValues()
        {
            bool local = _mode == InsertMode.Local || _mode == InsertMode.EditLocal;
            _useLocal.Checked = local;
            _useWeb.Checked = !local;
            _address.Text = _base.Url ?? "";
            if (_base.IsLocal && _mode == InsertMode.EditLocal)
            {
                _localSourcePath = _base.LocalPath;
                _localKind = _base.Kind;
                _localPath.Text = _base.LocalPath ?? "";
                _embed.Checked = !string.IsNullOrEmpty(_base.PackageId);
            }
            _autoStart.Checked = _base.AutoStart;
            _startMuted.Checked = _base.StartMuted;
            _allowAudio.Checked = _base.AllowAudio;
            _stopAudio.Checked = _base.StopAudioOnLeave;
            _refreshOnEnter.Checked = _base.RefreshOnSlideEnter;
            _rememberState.Checked = _base.RememberState;
            _showNav.Checked = _base.ShowNavigationControls;
            _allowScroll.Checked = _base.AllowScrolling;
            _interactive.Checked = _base.EnableInteraction;
            _fitToSlide.Checked = _base.FitToSlide;
            _usePreview.Checked = _base.UsePreviewWhenInactive;
            _scaleWithSlide.Checked = _base.ScaleWithSlide;
            _zoom.Value = Math.Max(_zoom.Minimum, Math.Min(_zoom.Maximum, _base.ZoomPercent));
            _timeout.Value = Math.Max(_timeout.Minimum, Math.Min(_timeout.Maximum, _base.LoadTimeoutSeconds));
        }

        private void UpdateSourceRows()
        {
            _webRow.Visible = !IsLocalSelected;
            _localRow.Visible = IsLocalSelected;
            HideMessage();
            UpdateOkState();
        }

        private void UpdateOkState()
        {
            _ok.Enabled = !_busy && (IsLocalSelected ? !string.IsNullOrEmpty(_localSourcePath) : _address.Text.Trim().Length > 0);
        }

        private void LayoutPreview()
        {
            var area = _previewArea.ClientSize;
            int w = area.Width, h = (int)Math.Round(w * 9.0 / 16.0);
            if (h > area.Height) { h = area.Height; w = (int)Math.Round(h * 16.0 / 9.0); }
            var box = new Rectangle((area.Width - w) / 2, (area.Height - h) / 2, w, h);
            _view.Bounds = box;
            _overlay.Bounds = box;
            ApplyPreviewZoom();
        }

        private void ApplyPreviewZoom()
        {
            if (_view.CoreWebView2 == null) return;
            try
            {
                double raster = DeviceDpi / 96.0;
                _view.ZoomFactor = LayoutMath.EffectiveZoom(_view.Width, _shapeWidthPts, raster, (int)_zoom.Value, _scaleWithSlide.Checked);
            }
            catch (Exception ex) { Log.Warn("Preview zoom: " + ex.Message); }
        }

        // ---- messages -----------------------------------------------------------------------

        private void ShowMessage(string text, bool isError)
        {
            _messageIcon.Text = isError ? Theme.GlyphError : Theme.GlyphWarning;
            _messageIcon.ForeColor = isError ? Theme.ErrorText : Theme.Warning;
            _message.ForeColor = Theme.Text;
            _messageStrip.BackColor = isError ? (Theme.IsDark ? Color.FromArgb(0x44, 0x27, 0x26) : Color.FromArgb(0xFD, 0xE7, 0xE9)) : Theme.WarningBack;
            _message.Text = text;
            _message.MaximumSize = new Size(Math.Max(200, ClientSize.Width - 90), 0);
            _messageStrip.Visible = true;
            _messageStrip.AccessibleName = text;
            _messageStrip.AccessibleRole = AccessibleRole.Alert;
        }

        private void HideMessage() { _messageStrip.Visible = false; }

        // ---- source selection ---------------------------------------------------------------

        private void PasteAddress()
        {
            try
            {
                if (Clipboard.ContainsText())
                {
                    _address.Text = Clipboard.GetText().Trim();
                    _address.SelectionStart = _address.Text.Length;
                    var _ = RunPreviewAsync();
                }
                else ShowMessage("The clipboard doesn't contain an address.", true);
            }
            catch (Exception ex) { ShowMessage("Couldn't read the clipboard: " + ex.Message, true); }
        }

        private async Task ChooseFolderAsync()
        {
            using (var dlg = new FolderBrowserDialog { Description = "Choose the folder that contains your website (index.html)", ShowNewFolderButton = false })
            {
                if (!string.IsNullOrEmpty(_localSourcePath) && Directory.Exists(_localSourcePath)) dlg.SelectedPath = _localSourcePath;
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                string entry = LocalSiteService.FindEntry(dlg.SelectedPath);
                if (entry == null) { ShowMessage("That folder has no index.html (or any .html page). Choose the folder that contains your website's start page.", true); return; }
                _localSourcePath = dlg.SelectedPath;
                _localKind = SourceKind.LocalFolder;
                _localPath.Text = dlg.SelectedPath + "  (start page: " + entry + ")";
            }
            UpdateOkState();
            await RunPreviewAsync(force: true);
        }

        private async Task ChooseFileAsync()
        {
            using (var dlg = new OpenFileDialog { Title = "Choose an HTML file", Filter = "Web pages (*.html;*.htm)|*.html;*.htm", CheckFileExists = true })
            {
                if (dlg.ShowDialog(this) != DialogResult.OK) return;
                string folder = Path.GetDirectoryName(dlg.FileName);
                if (LocalSiteService.IsTooBroad(folder))
                {
                    ShowMessage("For your privacy, the page's whole folder becomes readable by the page. Move the HTML file (and its images, scripts and styles) into a folder of its own, then choose it again.", true);
                    return;
                }
                _localSourcePath = dlg.FileName;
                _localKind = SourceKind.LocalFile;
                _localPath.Text = dlg.FileName;
            }
            UpdateOkState();
            await RunPreviewAsync(force: true);
        }

        // ---- preview ------------------------------------------------------------------------

        /// <summary>Builds the configuration from the form. Returns null (and explains) when invalid.</summary>
        private WebPageConfig BuildConfig(bool showErrors)
        {
            var cfg = _base.Clone();
            if (IsLocalSelected)
            {
                if (string.IsNullOrEmpty(_localSourcePath)) { if (showErrors) ShowMessage("Choose a website folder or HTML file first.", true); return null; }
                cfg.Kind = _localKind;
                cfg.Url = null;
                cfg.LocalPath = _localSourcePath;
                cfg.LocalEntry = _localKind == SourceKind.LocalFolder ? LocalSiteService.FindEntry(_localSourcePath) : null;
                if (_mode != InsertMode.EditLocal || _localSourcePath != _base.LocalPath) cfg.PackageId = null;
            }
            else
            {
                var n = UrlNormalizer.Normalize(_address.Text);
                if (!n.Success)
                {
                    if (showErrors) ShowMessage(n.Error, true);
                    return null;
                }
                cfg.Kind = SourceKind.Url;
                cfg.Url = n.Url;
                cfg.LocalPath = null; cfg.LocalEntry = null; cfg.PackageId = null;
            }
            cfg.AutoStart = _autoStart.Checked;
            cfg.StartMuted = _startMuted.Checked;
            cfg.AllowAudio = _allowAudio.Checked;
            cfg.StopAudioOnLeave = _stopAudio.Checked;
            cfg.RefreshOnSlideEnter = _refreshOnEnter.Checked;
            cfg.RememberState = _rememberState.Checked;
            cfg.ShowNavigationControls = _showNav.Checked;
            cfg.AllowScrolling = _allowScroll.Checked;
            cfg.EnableInteraction = _interactive.Checked;
            cfg.FitToSlide = _fitToSlide.Checked;
            cfg.UsePreviewWhenInactive = _usePreview.Checked;
            cfg.ScaleWithSlide = _scaleWithSlide.Checked;
            cfg.ZoomPercent = (int)_zoom.Value;
            cfg.LoadTimeoutSeconds = (int)_timeout.Value;
            return cfg.Normalize();
        }

        private static string SourceKey(WebPageConfig c) => c.Kind + "|" + (c.IsLocal ? c.LocalPath : c.Url);

        private async Task RunPreviewAsync(bool force = false)
        {
            var cfg = BuildConfig(true);
            if (cfg == null) return;
            if (!IsLocalSelected)
            {
                _address.Text = cfg.Url; // show the completed address (https:// added)
                var reasons = SensitiveUrlDetector.Inspect(cfg.Url);
                if (reasons.Count > 0)
                    ShowMessage("Careful: " + string.Join(" ", reasons) + " This address will be saved inside the presentation, where anyone who receives the file can see it.", false);
                else HideMessage();
            }
            else HideMessage();

            string key = SourceKey(cfg);
            if (!force && key == _previewedKey && _previewSucceeded) return;

            try
            {
                var env = await BrowserEnvironment.GetAsync();
                if (_view.CoreWebView2 == null)
                {
                    await _view.EnsureCoreWebView2Async(env);
                    ConfigurePreviewCore(_view.CoreWebView2);
                }
                string url;
                if (cfg.IsLocal)
                {
                    _site = LocalSiteService.Resolve(cfg);
                    if (!_site.Ok) { ShowMessage(_site.Error, true); return; }
                    if (_mappedHost != null && _mappedHost != _site.VirtualHost) _view.CoreWebView2.ClearVirtualHostNameToFolderMapping(_mappedHost);
                    _view.CoreWebView2.SetVirtualHostNameToFolderMapping(_site.VirtualHost, _site.Folder, CoreWebView2HostResourceAccessKind.DenyCors);
                    _mappedHost = _site.VirtualHost;
                    url = _site.Url;
                }
                else url = cfg.Url;

                _previewedKey = key;
                _previewSucceeded = false;
                _navigationDone = new TaskCompletionSource<bool>();
                _overlay.ShowLoading(cfg.Describe());
                _overlay.Visible = true;
                _overlay.BringToFront();
                ApplyPreviewZoom();
                _view.CoreWebView2.Navigate(url);
                var finished = await Task.WhenAny(_navigationDone.Task, Task.Delay(TimeSpan.FromSeconds(cfg.LoadTimeoutSeconds)));
                if (finished != _navigationDone.Task && !_previewSucceeded)
                {
                    _overlay.ShowError(ErrorCatalog.For(ErrorKind.Timeout, cfg.Describe()), false, true);
                    _overlay.Visible = true;
                }
            }
            catch (WebView2RuntimeNotFoundException)
            {
                _overlay.ShowError(ErrorCatalog.For(ErrorKind.MissingRuntime), false, false);
                ShowMessage("Microsoft Edge WebView2 Runtime is not installed. Run the LiveWeb Presenter installer again to add it.", true);
            }
            catch (Exception ex)
            {
                Log.Error("Preview failed", ex);
                _overlay.ShowError(ErrorCatalog.For(ErrorKind.BrowserFailure), false, false);
            }
        }

        private void ConfigurePreviewCore(CoreWebView2 core)
        {
            core.Settings.AreDevToolsEnabled = false;
            core.Settings.AreHostObjectsAllowed = false;
            core.Settings.IsWebMessageEnabled = false;
            core.Settings.IsStatusBarEnabled = false;
            core.Settings.IsZoomControlEnabled = false;
            core.NavigationStarting += (s, e) => { if (!UrlSafety.IsNavigationAllowed(e.Uri)) e.Cancel = true; };
            core.NewWindowRequested += (s, e) => { e.Handled = true; if (UrlSafety.IsNavigationAllowed(e.Uri)) core.Navigate(e.Uri); };
            core.DownloadStarting += (s, e) => { if (!SettingsStore.Current.AllowDownloads) e.Cancel = true; };
            try { core.LaunchingExternalUriScheme += (s, e) => e.Cancel = true; } catch { }
            core.DOMContentLoaded += (s, e) => { _previewSucceeded = true; _overlay.Visible = false; };
            core.NavigationCompleted += (s, e) =>
            {
                if (e.IsSuccess)
                {
                    _previewSucceeded = true;
                    _overlay.Visible = false;
                    _navigationDone?.TrySetResult(true);
                    return;
                }
                if (ErrorCatalog.IsIgnorable(e.WebErrorStatus.ToString())) return;
                _previewSucceeded = false;
                var kind = ErrorCatalog.FromWebErrorStatus(e.WebErrorStatus.ToString(), System.Net.NetworkInformation.NetworkInterface.GetIsNetworkAvailable());
                var info = ErrorCatalog.For(kind, BuildConfig(false)?.Describe());
                info.Actions &= ~RecoveryAction.ShowPreview;
                _overlay.ShowError(info, true, false);
                _overlay.Visible = true;
                _overlay.BringToFront();
                _navigationDone?.TrySetResult(false);
            };
            core.ProcessFailed += (s, e) =>
            {
                if (e.ProcessFailedKind == CoreWebView2ProcessFailedKind.BrowserProcessExited) BrowserEnvironment.Reset();
                _overlay.ShowError(ErrorCatalog.For(ErrorKind.BrowserFailure), false, false);
                _overlay.Visible = true;
            };
        }

        // ---- accept -------------------------------------------------------------------------

        private async Task AcceptAsync()
        {
            var cfg = BuildConfig(true);
            if (cfg == null) { DialogResult = DialogResult.None; return; }
            _busy = true;
            UpdateOkState();
            UseWaitCursor = true;
            try
            {
                string key = SourceKey(cfg);
                if (key != _previewedKey || !_previewSucceeded) await RunPreviewAsync(force: key != _previewedKey);

                if (_previewSucceeded && _view.CoreWebView2 != null)
                {
                    await Task.Delay(700); // let late images and fonts arrive
                    string path = Path.Combine(AppPaths.Temp, "insert-" + Guid.NewGuid().ToString("N") + ".png");
                    // High resolution: the small preview pane would otherwise give a blurry picture on the slide.
                    await PreviewCapture.CaptureAsync(_view.CoreWebView2, path, DeviceDpi / 96.0);
                    PreviewPath = path;
                }
                else
                {
                    var answer = MessageBox.Show(this,
                        "The page couldn't be loaded for a preview right now.\n\nInsert it anyway? A placeholder picture will be used until you select Capture Preview.",
                        Text, MessageBoxButtons.YesNo, MessageBoxIcon.Question);
                    if (answer != DialogResult.Yes) return;
                    PreviewPath = null;
                }
                Result = cfg;
                DialogResult = DialogResult.OK;
                Close();
            }
            catch (Exception ex)
            {
                Log.Error("Insert failed", ex);
                ShowMessage("Something went wrong: " + ex.Message, true);
            }
            finally
            {
                _busy = false;
                UseWaitCursor = false;
                if (!IsDisposed) UpdateOkState();
            }
        }

        protected override void OnFormClosed(FormClosedEventArgs e)
        {
            try { if (_mappedHost != null) _view.CoreWebView2?.ClearVirtualHostNameToFolderMapping(_mappedHost); } catch { }
            base.OnFormClosed(e);
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing) { _tips.Dispose(); try { _view.Dispose(); } catch { } }
            base.Dispose(disposing);
        }
    }
}
