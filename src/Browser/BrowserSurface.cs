using System;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Net.NetworkInformation;
using System.Threading.Tasks;
using System.Windows.Forms;
using LiveWebPresenter.Interop;
using LiveWebPresenter.Models;
using LiveWebPresenter.Security;
using LiveWebPresenter.Services;
using LiveWebPresenter.UI;
using Microsoft.Web.WebView2.Core;

namespace LiveWebPresenter.Browser
{
    internal enum SurfaceMode { Editing, SlideShow }

    /// <summary>
    /// A live web page shown inside a PowerPoint window. It is a borderless child window of the
    /// slide editing pane or of the slide show window, so it moves, clips and minimises with
    /// PowerPoint and can never float over other applications or other monitors. It hosts a
    /// WebView2 controller (Chromium, top-level navigation, not an iframe) plus overlays for
    /// loading, errors and optional navigation controls.
    /// </summary>
    internal sealed class BrowserSurface : UserControl
    {
        private readonly Panel _webHost = new Panel();
        private readonly StatusOverlay _overlay = new StatusOverlay();
        private readonly Label _toast = new Label();
        private readonly Label _soundHint = new Label();
        private NavigationBar _nav;
        private readonly Timer _timeoutTimer = new Timer();
        private readonly Timer _spinnerDelay = new Timer { Interval = 700 };
        private readonly Timer _toastTimer = new Timer { Interval = 4000 };
        private readonly Timer _hintTimer = new Timer { Interval = 1500 };

        private CoreWebView2Controller _controller;
        private CoreWebView2 _core;
        private Task _creating;
        private IntPtr _pendingParent;
        private string _mappedHost;
        private string _startUrl;
        private bool _hiddenMute, _suspended, _needsLoad = true, _expectingBlank, _hasBeenShown, _loadComplete, _timedOut;
        private bool _disposed, _controllerDead;
        private int _autoRecoveries;
        private PixelRect _bounds, _boundsBeforeFullScreen;
        private bool _inFullScreen;
        private Image _previewImage;
        private SlideControlBar _slideBar;
        private readonly Timer _barTimer = new Timer { Interval = 120 };
        private NativeMethods.POINT _lastCursor;
        private DateTime _lastMovementUtc = DateTime.MinValue;
        private DateTime _lastEscapeUtc = DateTime.MinValue;
        private DateTime _barPinnedUntilUtc = DateTime.MinValue;

        public BrowserSurface(WebPageConfig config, SurfaceMode mode)
        {
            Config = config.Clone();
            Mode = mode;
            UserMuted = Config.StartMuted;
            BackColor = Theme.Surface;
            SetStyle(ControlStyles.ContainerControl, true);

            // Children are laid out natively (LayoutNative), not by WinForms docking: see LayoutNative.
            _webHost.Dock = DockStyle.None;
            _webHost.BackColor = Color.White;
            _webHost.Resize += (s, e) => SyncControllerBounds();

            _overlay.Visible = false;
            _overlay.Dock = DockStyle.None;
            _overlay.VisibleChanged += (s, e) => { if (_overlay.Visible) LayoutNative(); };
            _overlay.RetryClicked += (s, e) => { _autoRecoveries = 0; var _ = RecoverAsync(); };
            _overlay.EditClicked += (s, e) => EditRequested?.Invoke(this, EventArgs.Empty);
            _overlay.OpenExternalClicked += (s, e) => OpenExternal();
            _overlay.ShowPreviewClicked += (s, e) => ShowPreviewRequested?.Invoke(this, EventArgs.Empty);
            _overlay.KeepWaitingClicked += (s, e) => { _overlay.Visible = false; };
            _overlay.StartClicked += (s, e) => { _overlay.Visible = false; StartLoad(); };

            _toast.AutoSize = true;
            _toast.Visible = false;
            _toast.BackColor = Color.FromArgb(0x24, 0x24, 0x24);
            _toast.ForeColor = Color.White;
            _toast.Padding = new Padding(10, 6, 10, 6);
            _toast.Font = Theme.Body;
            _toastTimer.Tick += (s, e) => { _toastTimer.Stop(); _toast.Visible = false; };

            _soundHint.AutoSize = true;
            _soundHint.Visible = false;
            _soundHint.BackColor = Color.FromArgb(0x24, 0x24, 0x24);
            _soundHint.ForeColor = Color.White;
            _soundHint.Padding = new Padding(8, 5, 8, 5);
            _soundHint.Font = Theme.Small;
            _soundHint.Text = "Click inside the page once to allow sound";
            _soundHint.AccessibleName = _soundHint.Text;
            _hintTimer.Tick += (s, e) => { _hintTimer.Stop(); var _ = CheckSoundHintAsync(); };

            _timeoutTimer.Tick += (s, e) => OnLoadTimeout();
            _spinnerDelay.Tick += (s, e) =>
            {
                _spinnerDelay.Stop();
                if (!_loadComplete && _overlay.Visible && _overlay.Tag as string == "preview")
                {
                    _overlay.Tag = "loading";
                    _overlay.ShowLoading(Config.Describe());
                }
            };

            Controls.Add(_webHost);
            if (Config.ShowNavigationControls) AddNavigationBar();
            if (mode == SurfaceMode.SlideShow && SettingsStore.Current.ShowSlideShowControls)
            {
                _slideBar = new SlideControlBar { Visible = false };
                _slideBar.ActionRequested += (s, a) => RequestSlideAction(a);
                Controls.Add(_slideBar);
                _barTimer.Tick += (s, e) => UpdateSlideBar();
            }
            Controls.Add(_overlay);
            Controls.Add(_toast);
            Controls.Add(_soundHint);
            _overlay.BringToFront();
            _toast.BringToFront();
            _soundHint.BringToFront();
            _slideBar?.BringToFront();
            Resize += (s, e) => { LayoutNative(); LayoutFloating(); };
        }

        // ---- slide show control bar -----------------------------------------------------------

        /// <summary>Raised (on the UI thread) when the presenter asks for the previous/next slide or to end the show.</summary>
        public event EventHandler<SlideAction> SlideActionRequested;

        public string SlideLabel { set { if (_slideBar != null) { _slideBar.SlideLabel = value; LayoutNative(); } } }

        public bool IsSlideBarVisible => _slideBar != null && _slideBar.Visible;

        private void RequestSlideAction(SlideAction action)
        {
            Log.Info("Slide control: " + action);
            UiThread.Post(() => SlideActionRequested?.Invoke(this, action));
        }

        /// <summary>
        /// Shows the bar while the mouse moves over the page and hides it after 2.5 s of stillness
        /// (kept while the pointer is on the bar). Mouse moves over WebView2 never reach WinForms, so the
        /// cursor position is sampled, only while this page is on screen in a slide show.
        /// </summary>
        private void UpdateSlideBar()
        {
            if (_slideBar == null || _disposed || !IsShown || !IsHandleCreated) return;
            bool inside;
            NativeMethods.POINT p;
            using (DpiScope.MatchWindow(Handle))
            {
                NativeMethods.GetCursorPos(out p);
                NativeMethods.RECT r;
                NativeMethods.GetWindowRect(Handle, out r);
                inside = p.X >= r.Left && p.X < r.Right && p.Y >= r.Top && p.Y < r.Bottom;
            }
            bool moved = p.X != _lastCursor.X || p.Y != _lastCursor.Y;
            _lastCursor = p;
            if (inside && moved) _lastMovementUtc = DateTime.UtcNow;
            bool show = _slideBar.IsHovered || DateTime.UtcNow < _barPinnedUntilUtc
                     || (inside && (DateTime.UtcNow - _lastMovementUtc).TotalMilliseconds < 2500);
            if (show != _slideBar.Visible) ShowSlideBar(show);
        }

        /// <summary>Shows the bar now and keeps it for <paramref name="pinMilliseconds"/> even without mouse movement.</summary>
        public void ShowSlideBar(bool show, int pinMilliseconds = 0)
        {
            if (_slideBar == null) return;
            _barPinnedUntilUtc = show && pinMilliseconds > 0 ? DateTime.UtcNow.AddMilliseconds(pinMilliseconds) : _barPinnedUntilUtc;
            _slideBar.Visible = show;
            if (show)
            {
                LayoutNative();
                NativeMethods.SetWindowPos(_slideBar.Handle, NativeMethods.HWND_TOP, 0, 0, 0, 0,
                    NativeMethods.SWP_NOMOVE | NativeMethods.SWP_NOSIZE | NativeMethods.SWP_NOACTIVATE);
            }
        }

        private const int WM_SIZE = 0x0005;

        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == WM_SIZE) LayoutNative();
        }

        /// <summary>
        /// Positions the navigation bar, web host and overlay in real device pixels, measured in the
        /// surface's own DPI context. WinForms docking caches sizes in one DPI space and applies them in
        /// another when the window's DPI awareness differs from PowerPoint's thread (full-screen show on
        /// a monitor with different scaling), which clipped the page to 80% (verified, now fixed).
        /// </summary>
        private void LayoutNative()
        {
            if (_disposed || !IsHandleCreated) return;
            using (DpiScope.MatchWindow(Handle))
            {
                NativeMethods.RECT r;
                if (!NativeMethods.GetClientRect(Handle, out r)) return;
                int w = Math.Max(1, r.Width), h = Math.Max(1, r.Height), navH = 0;
                const uint flags = NativeMethods.SWP_NOZORDER | NativeMethods.SWP_NOACTIVATE;
                if (_nav != null && _nav.IsHandleCreated)
                {
                    uint dpi = 96;
                    try { dpi = NativeMethods.GetDpiForWindow(Handle); } catch { }
                    navH = (int)Math.Round(32 * (dpi == 0 ? 96 : dpi) / 96.0);
                    NativeMethods.SetWindowPos(_nav.Handle, IntPtr.Zero, 0, 0, w, navH, flags);
                }
                if (_webHost.IsHandleCreated) NativeMethods.SetWindowPos(_webHost.Handle, IntPtr.Zero, 0, navH, w, Math.Max(1, h - navH), flags);
                if (_overlay.IsHandleCreated) NativeMethods.SetWindowPos(_overlay.Handle, IntPtr.Zero, 0, 0, w, h, flags);
                if (_slideBar != null && _slideBar.IsHandleCreated)
                {
                    uint dpi = 96;
                    try { dpi = NativeMethods.GetDpiForWindow(Handle); } catch { }
                    float scale = (dpi == 0 ? 96 : dpi) / 96f;
                    var size = _slideBar.Measure(scale);
                    int margin = (int)Math.Round(16 * scale);
                    NativeMethods.SetWindowPos(_slideBar.Handle, IntPtr.Zero, Math.Max(0, (w - size.Width) / 2), Math.Max(0, h - size.Height - margin),
                        size.Width, size.Height, flags);
                }
            }
            SyncControllerBounds();
        }

        // ---- public state -------------------------------------------------------------------

        public WebPageConfig Config { get; private set; }
        public SurfaceMode Mode { get; }
        public string Key => Config.Id;
        public IntPtr ParentHwnd { get; private set; }
        public bool IsShown { get; private set; }
        public bool IsLoaded => _loadComplete && LastError == null;
        public ErrorKind? LastError { get; private set; }
        public string CurrentUrl => _core?.Source;
        public bool UserMuted { get; private set; }
        public bool IsEffectivelyMuted => _hiddenMute || UserMuted || !Config.AllowAudio;
        public bool IsPlayingAudio { get { try { return _core != null && _core.IsDocumentPlayingAudio; } catch { return false; } } }
        public int SuccessfulNavigations { get; private set; }
        public PixelRect CurrentBounds => _bounds;
        public double LastZoomFactor { get; private set; }
        /// <summary>Local site (folder/virtual host) resolved by the owner for local sources.</summary>
        public LocalSite LocalSiteInfo { get; set; }
        /// <summary>Width of the shape in points, for "scale with slide".</summary>
        public double ShapeWidthPoints { get; set; }
        public DateTime LastUsedUtc { get; private set; } = DateTime.UtcNow;

        public event EventHandler EscapePressed;
        public event EventHandler EditRequested;
        public event EventHandler ShowPreviewRequested;
        public event EventHandler LoadFinished;

        /// <summary>The saved preview image (exported from the shape), shown while loading.</summary>
        public Image PreviewImage
        {
            get => _previewImage;
            set { _previewImage = value; _overlay.BackgroundPreview = value; }
        }

        // ---- window plumbing ----------------------------------------------------------------

        protected override CreateParams CreateParams
        {
            get
            {
                var cp = base.CreateParams;
                cp.Style = NativeMethods.WS_CHILD | NativeMethods.WS_CLIPCHILDREN | NativeMethods.WS_CLIPSIBLINGS;
                cp.ExStyle |= NativeMethods.WS_EX_CONTROLPARENT;
                if (_pendingParent != IntPtr.Zero) cp.Parent = _pendingParent;
                return cp;
            }
        }

        /// <summary>Makes this surface a child window of a PowerPoint window (pane or slide show).</summary>
        public void AttachTo(IntPtr parent)
        {
            if (_disposed || parent == IntPtr.Zero) return;
            if (!IsHandleCreated)
            {
                _pendingParent = parent;
                using (DpiScope.MatchWindow(parent))
                {
                    CreateControl();
                    var h = Handle;
                    var w = _webHost.Handle;
                }
            }
            else if (ParentHwnd != parent)
            {
                using (DpiScope.MatchWindow(parent))
                {
                    if (NativeMethods.SetParent(Handle, parent) == IntPtr.Zero)
                        Log.Warn("SetParent failed (" + System.Runtime.InteropServices.Marshal.GetLastWin32Error() + ")");
                }
                try { _controller?.NotifyParentWindowPositionChanged(); } catch { }
            }
            ParentHwnd = parent;
        }

        /// <summary>Positions the surface in its parent's client coordinates (device pixels).</summary>
        public void Place(PixelRect rect)
        {
            if (_disposed || !IsHandleCreated) return;
            if (_inFullScreen) { _boundsBeforeFullScreen = rect; return; }
            bool moved = !_bounds.Equals(rect);
            _bounds = rect;
            using (DpiScope.MatchWindow(Handle))
                NativeMethods.SetWindowPos(Handle, NativeMethods.HWND_TOP, rect.X, rect.Y, Math.Max(1, rect.Width), Math.Max(1, rect.Height),
                    NativeMethods.SWP_NOACTIVATE | NativeMethods.SWP_NOOWNERZORDER);
            if (moved) { try { using (DpiScope.MatchWindow(Handle)) _controller?.NotifyParentWindowPositionChanged(); } catch { } }
            LayoutNative();
        }

        /// <summary>
        /// The web host panel's client size in real device pixels. WinForms' ClientRectangle is read on
        /// PowerPoint's (system-DPI-aware) thread and is scaled when the window is per-monitor aware, as a
        /// full-screen slide show on a monitor with different scaling is; measuring in the window's own
        /// DPI context gives the true size (verified on a 100% monitor next to a 125% primary).
        /// </summary>
        private Rectangle HostPixels()
        {
            if (!_webHost.IsHandleCreated) return _webHost.ClientRectangle;
            using (DpiScope.MatchWindow(_webHost.Handle))
            {
                NativeMethods.RECT r;
                if (NativeMethods.GetClientRect(_webHost.Handle, out r)) return new Rectangle(0, 0, r.Width, r.Height);
            }
            return _webHost.ClientRectangle;
        }

        private void SyncControllerBounds()
        {
            if (_controller == null || _controllerDead) return;
            // WebView2 resizes its own top window in the caller's DPI context, so set the bounds from the
            // host window's context (otherwise its window was scaled to 80% and clipped the page; verified).
            try { using (DpiScope.MatchWindow(_webHost.Handle)) _controller.Bounds = HostPixels(); }
            catch (Exception ex) { Log.Warn("Bounds update failed: " + ex.Message); }
            ApplyZoom();
        }

        private void LayoutFloating()
        {
            _toast.Location = new Point(Math.Max(4, (Width - _toast.Width) / 2), (_nav?.Height ?? 0) + 10);
            _soundHint.Location = new Point(Math.Max(4, Width - _soundHint.Width - 10), Math.Max(4, Height - _soundHint.Height - 10));
        }

        // ---- lifecycle ----------------------------------------------------------------------

        /// <summary>Shows the surface and starts or resumes the page.</summary>
        public void ShowSurface(bool takeFocus = false)
        {
            if (_disposed || !IsHandleCreated) return;
            LastUsedUtc = DateTime.UtcNow;
            bool firstShow = !_hasBeenShown;
            IsShown = true;
            _hasBeenShown = true;
            Visible = true;
            if (_slideBar != null)
            {
                // Briefly show the controls when the page appears, so presenters know they are there.
                _lastMovementUtc = DateTime.MinValue;
                ShowSlideBar(true, 3000);
                _barTimer.Start();
            }
            NativeMethods.SetWindowPos(Handle, NativeMethods.HWND_TOP, 0, 0, 0, 0,
                NativeMethods.SWP_NOMOVE | NativeMethods.SWP_NOSIZE | NativeMethods.SWP_NOACTIVATE | NativeMethods.SWP_SHOWWINDOW);

            if (!Config.AutoStart && Mode == SurfaceMode.SlideShow && _needsLoad && _core == null)
            {
                _overlay.Tag = "start";
                _overlay.ShowStart(Config.Describe());
                _overlay.Visible = true;
                return;
            }

            if (_controller != null && !_controllerDead)
            {
                try
                {
                    if (_suspended) { _core.Resume(); _suspended = false; }
                    _controller.IsVisible = true;
                }
                catch (Exception ex) { Log.Warn("Resume failed: " + ex.Message); }
                _hiddenMute = false;
                ApplyMute();
                if (_needsLoad) StartLoad();
                else if (Config.RefreshOnSlideEnter && !firstShow && LastError == null) Reload(false);
                else if (LastError != null) { var _ = RecoverAsync(); }
                if (takeFocus) FocusPage();
            }
            else
            {
                _hiddenMute = false;
                if (_creating == null || _needsLoad) StartLoad();
            }
        }

        /// <summary>Starts loading without showing (pre-loading the next slide). Stays muted.</summary>
        public void Preload()
        {
            if (_disposed || IsShown || !_needsLoad || !Config.AutoStart) return;
            _hiddenMute = true;
            StartLoad();
        }

        /// <summary>Hides the surface. Audio stops by default; state is kept or reset per the object's settings.</summary>
        public void HideSurface()
        {
            if (_disposed) return;
            IsShown = false;
            if (IsHandleCreated) Visible = false;
            _soundHint.Visible = false;
            _barTimer.Stop();
            if (_slideBar != null) _slideBar.Visible = false;
            if (_controller == null || _controllerDead) return;
            try
            {
                _controller.IsVisible = false;
                if (Config.StopAudioOnLeave)
                {
                    _hiddenMute = true;
                    ApplyMute();
                    var _ = _core.ExecuteScriptAsync("document.querySelectorAll('video,audio').forEach(function(m){try{m.pause()}catch(e){}})");
                }
                if (!Config.RememberState)
                {
                    _expectingBlank = true;
                    _needsLoad = true;
                    _loadComplete = false;
                    _core.Navigate("about:blank");
                }
                else if (Config.StopAudioOnLeave)
                {
                    var __ = SuspendAsync();
                }
            }
            catch (InvalidOperationException) { _controllerDead = true; } // window already destroyed (show ended)
            catch (Exception ex) { Log.Warn("Hide failed: " + ex.Message); }
        }

        private async Task SuspendAsync()
        {
            try
            {
                if (_core != null && !IsShown && !_suspended)
                {
                    bool ok = await _core.TrySuspendAsync();
                    if (!IsShown) _suspended = ok; else if (ok) _core.Resume();
                }
            }
            catch (Exception ex) { Log.Info("Suspend not possible: " + ex.Message); }
        }

        /// <summary>Navigates to the object's start address (creating the browser first if needed).</summary>
        public void StartLoad()
        {
            if (_disposed) return;
            _needsLoad = false;
            _loadComplete = false;
            _timedOut = false;
            LastError = null;
            _creating = LoadAsync();
        }

        private async Task LoadAsync()
        {
            try
            {
                if (IsShown) ShowPreviewWhileLoading();
                if (!await EnsureControllerAsync()) return;

                string url;
                if (Config.IsLocal)
                {
                    if (LocalSiteInfo == null || !LocalSiteInfo.Ok)
                    {
                        Fail(ErrorKind.MissingLocalFiles, LocalSiteInfo?.Error);
                        return;
                    }
                    if (_mappedHost != null && _mappedHost != LocalSiteInfo.VirtualHost)
                    {
                        try { _core.ClearVirtualHostNameToFolderMapping(_mappedHost); } catch { }
                    }
                    _core.SetVirtualHostNameToFolderMapping(LocalSiteInfo.VirtualHost, LocalSiteInfo.Folder, CoreWebView2HostResourceAccessKind.DenyCors);
                    _mappedHost = LocalSiteInfo.VirtualHost;
                    url = LocalSiteInfo.Url;
                }
                else
                {
                    var n = UrlNormalizer.Normalize(Config.Url);
                    if (!n.Success) { Fail(ErrorKind.InvalidAddress, null); return; }
                    url = n.Url;
                }

                _startUrl = url;
                ApplyMute();
                _controller.IsVisible = IsShown;
                _timeoutTimer.Interval = Math.Max(5, Config.LoadTimeoutSeconds) * 1000;
                _timeoutTimer.Start();
                Log.Info("Navigate " + Key + " â†’ " + UrlRedactor.Redact(url));
                _core.Navigate(url);
            }
            catch (Exception ex)
            {
                Log.Error("Load failed for " + Key, ex);
                Fail(ex is WebView2RuntimeNotFoundException ? ErrorKind.MissingRuntime : ErrorKind.BrowserFailure, null);
            }
        }

        private void ShowPreviewWhileLoading()
        {
            if (_overlay.Visible && (_overlay.Tag as string) == "error") return;
            if (_previewImage != null && Config.UsePreviewWhenInactive)
            {
                // Looks exactly like the slide until the live page is ready; a spinner appears only if loading is slow.
                _overlay.Tag = "preview";
                _overlay.ShowPreviewOnly();
                _spinnerDelay.Start();
            }
            else
            {
                _overlay.Tag = "loading";
                _overlay.ShowLoading(Config.Describe());
            }
            _overlay.Visible = true;
            _overlay.BringToFront();
        }

        private async Task<bool> EnsureControllerAsync()
        {
            if (_controller != null && !_controllerDead) return true;
            if (_controller != null) { try { _controller.Close(); } catch { } _controller = null; _core = null; _mappedHost = null; }
            CoreWebView2Environment env;
            try { env = await BrowserEnvironment.GetAsync(); }
            catch (WebView2RuntimeNotFoundException) { Fail(ErrorKind.MissingRuntime, null); return false; }
            catch (Exception ex) { Log.Error("Creating WebView2 environment failed", ex); Fail(ErrorKind.BrowserFailure, null); return false; }
            if (_disposed) return false;

            var host = _webHost.Handle;
            CoreWebView2Controller controller;
            try { controller = await env.CreateCoreWebView2ControllerAsync(host); }
            catch (Exception ex)
            {
                Log.Error("Creating WebView2 controller failed", ex);
                BrowserEnvironment.Reset();
                Fail(ErrorKind.BrowserFailure, null);
                return false;
            }
            if (_disposed) { try { controller.Close(); } catch { } return false; }

            _controller = controller;
            _controllerDead = false;
            LayoutNative();
            _core = controller.CoreWebView2;
            _suspended = false;
            ConfigureCore();
            ApplyDpiMode();
            using (DpiScope.MatchWindow(_webHost.Handle)) _controller.Bounds = HostPixels();
            _controller.IsVisible = IsShown;
            try { _controller.DefaultBackgroundColor = Color.White; } catch { }
            ApplyZoom();
            return true;
        }

        /// <summary>
        /// PowerPoint's windows are system-DPI aware, so on a monitor whose scaling differs from the
        /// primary one Windows scales the whole window bitmap. WebView2 must then render at the
        /// window's (system) DPI rather than detect the monitor's, or its content is drawn at the wrong
        /// size inside its frame (verified: 80% size on a 100% monitor next to a 125% primary).
        /// Per-monitor aware hosts keep WebView2's own monitor detection.
        /// </summary>
        private void ApplyDpiMode()
        {
            try
            {
                int awareness = NativeMethods.GetAwarenessFromDpiAwarenessContext(NativeMethods.GetWindowDpiAwarenessContext(Handle));
                uint dpi = NativeMethods.GetDpiForWindow(Handle);
                int mode = DpiTestOverride;
                Log.Info($"DPI: window awareness={awareness} dpi={dpi} webview raster={_controller.RasterizationScale} detect={_controller.ShouldDetectMonitorScaleChanges} override={mode}");
                if (mode == 1 || (mode == 0 && awareness == 2)) return; // keep WebView2's own monitor detection
                _controller.ShouldDetectMonitorScaleChanges = false;
                _controller.RasterizationScale = (dpi == 0 ? 96 : dpi) / 96.0;
                Log.Info("DPI: raster set to " + _controller.RasterizationScale);
            }
            catch (Exception ex) { Log.Info("DPI mode not applied: " + ex.Message); }
        }

        /// <summary>Test-only switch (HKCU\Software\LiveWebPresenter\DpiMode): 0 auto, 1 WebView2 default, 2 window DPI.</summary>
        private static int DpiTestOverride
        {
            get
            {
                try
                {
                    using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\LiveWebPresenter"))
                        return k?.GetValue("DpiMode") is int v ? v : 0;
                }
                catch { return 0; }
            }
        }

        /// <summary>Diagnostics: real window rectangles (device pixels) of this surface and the WebView2 windows inside it.</summary>
        public string DescribeWindows()
        {
            if (!IsHandleCreated) return "";
            var sb = new System.Text.StringBuilder();
            using (DpiScope.MatchWindow(Handle))
            {
                Action<string, IntPtr> add = (name, h) =>
                {
                    NativeMethods.RECT r; NativeMethods.GetWindowRect(h, out r);
                    int aw = -1; try { aw = NativeMethods.GetAwarenessFromDpiAwarenessContext(NativeMethods.GetWindowDpiAwarenessContext(h)); } catch { }
                    sb.Append(name).Append('=').Append(r.Left).Append(',').Append(r.Top).Append(' ').Append(r.Width).Append('x').Append(r.Height)
                      .Append(" aw").Append(aw).Append("; ");
                };
                add("surface", Handle);
                if (_webHost.IsHandleCreated)
                {
                    add("host", _webHost.Handle);
                    NativeMethods.EnumChildWindows(_webHost.Handle, (h, l) => { add(NativeMethods.ClassNameOf(h), h); return true; }, IntPtr.Zero);
                }
            }
            try { if (_controller != null) sb.Append("bounds=").Append(_controller.Bounds.ToString()); } catch { }
            return sb.ToString();
        }

        /// <summary>Test hook: sends a key press to the page's own window, as a keyboard or clicker would.</summary>
        public bool SendKeyToPageForTests(int virtualKey)
        {
            if (!_webHost.IsHandleCreated) return false;
            IntPtr target = IntPtr.Zero;
            NativeMethods.EnumChildWindows(_webHost.Handle, (h, l) =>
            {
                if (NativeMethods.ClassNameOf(h) == "Chrome_RenderWidgetHostHWND") { target = h; return false; }
                return true;
            }, IntPtr.Zero);
            if (target == IntPtr.Zero) return false;
            FocusPage();
            NativeMethods.PostMessage(target, NativeMethods.WM_KEYDOWN, new IntPtr(virtualKey), new IntPtr(1));
            NativeMethods.PostMessage(target, NativeMethods.WM_KEYUP, new IntPtr(virtualKey), new IntPtr(unchecked((int)0xC0000001)));
            return true;
        }

        /// <summary>Test hook: behaves exactly like clicking a button on the control bar.</summary>
        public void ClickSlideBarForTests(SlideAction action) => RequestSlideAction(action);

        public double CurrentRasterizationScale { get { try { return _controller?.RasterizationScale ?? 0; } catch { return 0; } } }

        private void ConfigureCore()
        {
            var s = _core.Settings;
            s.AreDevToolsEnabled = false;
            s.AreHostObjectsAllowed = false;            // pages get no access to PowerPoint or the file system
            s.IsWebMessageEnabled = false;
            s.IsStatusBarEnabled = false;               // no browser chrome during presentations
            s.IsZoomControlEnabled = false;             // zoom is controlled by the object's settings
            s.AreDefaultScriptDialogsEnabled = true;
            s.IsBuiltInErrorPageEnabled = true;
            s.AreBrowserAcceleratorKeysEnabled = false; // no Ctrl+P / F5 / F12 surprises mid-presentation
            Try(() => s.IsPinchZoomEnabled = false);
            Try(() => s.IsSwipeNavigationEnabled = false);
            Try(() => s.IsPasswordAutosaveEnabled = false);

            _core.NavigationStarting += OnNavigationStarting;
            _core.FrameNavigationStarting += OnFrameNavigationStarting;
            _core.NavigationCompleted += OnNavigationCompleted;
            _core.DOMContentLoaded += (s2, e) => { if (!_expectingBlank) RevealPage(); };
            _core.SourceChanged += (s2, e) => UpdateNav();
            _core.HistoryChanged += (s2, e) => UpdateNav();
            _core.NewWindowRequested += OnNewWindowRequested;
            _core.WindowCloseRequested += (s2, e) => Log.Info("Page asked to close its window; ignored.");
            _core.DownloadStarting += OnDownloadStarting;
            _core.ProcessFailed += OnProcessFailed;
            _core.ContainsFullScreenElementChanged += (s2, e) => OnFullScreenChanged();
            Try(() => _core.LaunchingExternalUriScheme += OnLaunchingExternalUriScheme);
            Try(() => _core.ServerCertificateErrorDetected += (s2, e) =>
            {
                // Never bypass certificate validation: reject, and explain on the overlay.
                e.Action = CoreWebView2ServerCertificateErrorAction.Cancel;
                Log.Warn("Certificate error " + e.ErrorStatus + " for " + UrlRedactor.Redact(e.RequestUri));
            });
            if (!Config.AllowScrolling)
            {
                var _ = _core.AddScriptToExecuteOnDocumentCreatedAsync(
                    "(function(){function a(){var s=document.createElement('style');s.textContent='html,body{overflow:hidden!important}';(document.head||document.documentElement).appendChild(s);}" +
                    "if(document.readyState==='loading'){document.addEventListener('DOMContentLoaded',a);}else{a();}})();");
            }

            _controller.AcceleratorKeyPressed += OnAcceleratorKeyPressed;
            _controller.MoveFocusRequested += (s2, e) => { e.Handled = true; ReturnFocusToPowerPoint(); };
            _controller.GotFocus += (s2, e) => { _soundHint.Visible = false; };
            _controller.RasterizationScaleChanged += (s2, e) => ApplyZoom();
            _webHost.Enabled = Config.EnableInteraction;
        }

        private static void Try(Action a)
        {
            try { a(); } catch (Exception ex) { Log.Info("Optional WebView2 feature unavailable: " + ex.GetType().Name); }
        }

        // ---- navigation events --------------------------------------------------------------

        private void OnNavigationStarting(object sender, CoreWebView2NavigationStartingEventArgs e)
        {
            if (!UrlSafety.IsNavigationAllowed(e.Uri))
            {
                e.Cancel = true;
                Log.Warn("Blocked navigation to " + UrlRedactor.Redact(e.Uri));
                ShowToast("This link was blocked for security reasons.");
                return;
            }
            if (e.Uri == "about:blank" && _expectingBlank) return;
            _expectingBlank = false;
        }

        private void OnFrameNavigationStarting(object sender, CoreWebView2NavigationStartingEventArgs e)
        {
            if (!UrlSafety.IsNavigationAllowed(e.Uri)) { e.Cancel = true; Log.Warn("Blocked frame navigation to " + UrlRedactor.Redact(e.Uri)); }
        }

        private void OnNavigationCompleted(object sender, CoreWebView2NavigationCompletedEventArgs e)
        {
            if (_expectingBlank) { _expectingBlank = false; return; }
            _timeoutTimer.Stop();
            if (e.IsSuccess)
            {
                SuccessfulNavigations++;
                _autoRecoveries = 0;
                RevealPage();
                if (IsShown && Config.AllowAudio && !IsEffectivelyMuted) _hintTimer.Start();
                LoadFinished?.Invoke(this, EventArgs.Empty);
                return;
            }
            string status = e.WebErrorStatus.ToString();
            Log.Warn("Navigation failed (" + status + ") for " + Key);
            if (ErrorCatalog.IsIgnorable(status)) return;
            var kind = ErrorCatalog.FromWebErrorStatus(status, NetworkInterface.GetIsNetworkAvailable());
            Fail(kind, null);
            LoadFinished?.Invoke(this, EventArgs.Empty);
        }

        private void RevealPage()
        {
            _loadComplete = true;
            _spinnerDelay.Stop();
            if (LastError == null && _overlay.Visible && (_overlay.Tag as string) != "error") _overlay.Visible = false;
            if (_timedOut && LastError == ErrorKind.Timeout) { LastError = null; _overlay.Visible = false; }
        }

        private void OnLoadTimeout()
        {
            _timeoutTimer.Stop();
            if (_loadComplete) return;
            _timedOut = true;
            Log.Warn("Load timeout for " + Key);
            LastError = ErrorKind.Timeout;
            ShowErrorOverlay(ErrorCatalog.For(ErrorKind.Timeout, Config.Describe()), offerKeepWaiting: true);
        }

        private void Fail(ErrorKind kind, string detail)
        {
            _timeoutTimer.Stop();
            _spinnerDelay.Stop();
            LastError = kind;
            var info = ErrorCatalog.For(kind, Config.Describe());
            if (!string.IsNullOrEmpty(detail) && kind == ErrorKind.MissingLocalFiles) info.Message = detail + "\n" + info.Message;
            ShowErrorOverlay(info, false);
            LoadFinished?.Invoke(this, EventArgs.Empty);
        }

        private void ShowErrorOverlay(ErrorInfo info, bool offerKeepWaiting)
        {
            if (_disposed) return;
            _overlay.Tag = "error";
            _overlay.ShowError(info, Mode == SurfaceMode.Editing, offerKeepWaiting);
            _overlay.Visible = true;
            _overlay.BringToFront();
        }

        private void OnNewWindowRequested(object sender, CoreWebView2NewWindowRequestedEventArgs e)
        {
            string uri = e.Uri;
            if (!UrlSafety.IsNavigationAllowed(uri)) { e.Handled = true; ShowToast("A pop-up was blocked."); return; }
            var mode = SettingsStore.Current.Popups;
            bool looksLikeSignIn = false;
            try { looksLikeSignIn = e.WindowFeatures.HasSize; } catch { }

            if (mode == PopupBehavior.Block) { e.Handled = true; ShowToast("A pop-up was blocked."); return; }
            if (mode == PopupBehavior.ExternalBrowser)
            {
                e.Handled = true;
                if (UrlSafety.IsSafeForExternalBrowser(uri)) Process.Start(new ProcessStartInfo(uri) { UseShellExecute = true });
                return;
            }
            if (mode == PopupBehavior.Automatic && looksLikeSignIn && e.IsUserInitiated)
            {
                // Sign-in pop-ups keep their link to the page (window.opener) so the login completes.
                var deferral = e.GetDeferral();
                PopupWindow.OpenAsync(this, e, deferral);
                return;
            }
            e.Handled = true;
            try { _core.Navigate(uri); } catch (Exception ex) { Log.Warn("Pop-up navigation failed: " + ex.Message); }
        }

        private void OnDownloadStarting(object sender, CoreWebView2DownloadStartingEventArgs e)
        {
            if (SettingsStore.Current.AllowDownloads) return;
            e.Cancel = true;
            ShowToast("Downloads are turned off. You can allow them in LiveWeb â†’ Settings.");
        }

        private void OnLaunchingExternalUriScheme(object sender, CoreWebView2LaunchingExternalUriSchemeEventArgs e)
        {
            e.Cancel = true;
            ShowToast("Links that open other apps are blocked during presentations.");
            Log.Info("Blocked external app link (" + SafeScheme(e.Uri) + ")");
        }

        private static string SafeScheme(string uri)
        {
            int i = (uri ?? "").IndexOf(':');
            return i > 0 ? uri.Substring(0, i) : "?";
        }

        private void OnProcessFailed(object sender, CoreWebView2ProcessFailedEventArgs e)
        {
            Log.Warn("WebView2 process failed: " + e.ProcessFailedKind + " (" + e.Reason + ") for " + Key);
            switch (e.ProcessFailedKind)
            {
                case CoreWebView2ProcessFailedKind.BrowserProcessExited:
                    _controllerDead = true;
                    BrowserEnvironment.Reset();
                    break;
                case CoreWebView2ProcessFailedKind.RenderProcessExited:
                case CoreWebView2ProcessFailedKind.RenderProcessUnresponsive:
                    if (e.ProcessFailedKind == CoreWebView2ProcessFailedKind.RenderProcessUnresponsive) _controllerDead = true;
                    break;
                default:
                    return; // sub-frame, GPU or utility processes: the browser recovers by itself
            }
            LastError = ErrorKind.BrowserFailure;
            if (IsShown && _autoRecoveries < 1)
            {
                // One silent automatic recovery keeps a presentation going.
                _autoRecoveries++;
                UiThread.Post(() => { var _ = RecoverAsync(); });
                return;
            }
            ShowErrorOverlay(ErrorCatalog.For(ErrorKind.BrowserFailure), false);
        }

        /// <summary>Retry: recreates the browser if it died, then reloads the start page.</summary>
        public async Task RecoverAsync()
        {
            if (_disposed) return;
            _overlay.Visible = false;
            LastError = null;
            if (_controllerDead) { await Task.Delay(300); }
            _needsLoad = false;
            StartLoad();
        }

        // ---- keyboard / focus ---------------------------------------------------------------

        private void OnAcceleratorKeyPressed(object sender, CoreWebView2AcceleratorKeyPressedEventArgs e)
        {
            if (e.KeyEventKind != CoreWebView2KeyEventKind.KeyDown) return;
            if (Mode == SurfaceMode.SlideShow && SettingsStore.Current.ClickerKeysControlSlideShow
                && (e.VirtualKey == (uint)Keys.PageDown || e.VirtualKey == (uint)Keys.PageUp))
            {
                // Presentation clickers send Page Down / Page Up: keep them working while a page has focus.
                e.Handled = true;
                if (e.PhysicalKeyStatus.WasKeyDown == 0) // ignore auto-repeat
                    RequestSlideAction(e.VirtualKey == (uint)Keys.PageDown ? SlideAction.Next : SlideAction.Previous);
                return;
            }
            if (e.VirtualKey != (uint)Keys.Escape) return;
            bool fullScreen = false;
            try { fullScreen = _core.ContainsFullScreenElement; } catch { }
            if (fullScreen) return; // let the page leave full screen video first
            if (Mode == SurfaceMode.Editing)
            {
                e.Handled = true;
                UiThread.Post(() => EscapePressed?.Invoke(this, EventArgs.Empty));
            }
            else if (SettingsStore.Current.EscapeReturnsFocus)
            {
                // The page still sees this Escape. Esc twice in quick succession ends the show, whether or
                // not the second press reaches PowerPoint; a single Esc hands the keyboard to PowerPoint.
                if ((DateTime.UtcNow - _lastEscapeUtc).TotalMilliseconds < 1500)
                {
                    _lastEscapeUtc = DateTime.MinValue;
                    RequestSlideAction(SlideAction.End);
                    return;
                }
                _lastEscapeUtc = DateTime.UtcNow;
                UiThread.Post(() =>
                {
                    ReturnFocusToPowerPoint();
                    ShowToast("Press Esc again to end the slide show");
                    EscapePressed?.Invoke(this, EventArgs.Empty);
                });
            }
        }

        public void FocusPage()
        {
            try { _controller?.MoveFocus(CoreWebView2MoveFocusReason.Programmatic); } catch { }
        }

        public void ReturnFocusToPowerPoint()
        {
            if (ParentHwnd != IntPtr.Zero && NativeMethods.IsWindow(ParentHwnd)) NativeMethods.SetFocus(ParentHwnd);
        }

        private void OnFullScreenChanged()
        {
            bool fs;
            try { fs = _core.ContainsFullScreenElement; } catch { return; }
            if (fs && !_inFullScreen && ParentHwnd != IntPtr.Zero)
            {
                // A page element (usually a video) asked for full screen: fill the whole PowerPoint window.
                _boundsBeforeFullScreen = _bounds;
                PixelRect client;
                using (DpiScope.MatchWindow(ParentHwnd)) client = WindowFinder.ClientRect(ParentHwnd);
                _inFullScreen = false;
                Place(client);
                _inFullScreen = true;
            }
            else if (!fs && _inFullScreen)
            {
                _inFullScreen = false;
                Place(_boundsBeforeFullScreen);
            }
        }

        // ---- commands -----------------------------------------------------------------------

        /// <summary>Reload: <paramref name="restart"/> goes back to the start address and clears page state.</summary>
        public void Reload(bool restart)
        {
            if (_disposed) return;
            if (_core == null || _controllerDead || restart || LastError != null) { _overlay.Visible = false; StartLoad(); return; }
            _loadComplete = false;
            _timeoutTimer.Start();
            try { _core.Reload(); } catch (Exception ex) { Log.Warn("Reload failed: " + ex.Message); StartLoad(); }
        }

        public void SetUserMuted(bool muted)
        {
            UserMuted = muted;
            ApplyMute();
        }

        private void ApplyMute()
        {
            if (_core == null || _controllerDead) return;
            try { _core.IsMuted = IsEffectivelyMuted; } catch (Exception ex) { Log.Info("Mute not supported: " + ex.Message); }
        }

        /// <summary>Updates settings that can change while live (zoom, audio, controls, interaction).</summary>
        public void UpdateConfig(WebPageConfig cfg)
        {
            bool sourceChanged = cfg.Url != Config.Url || cfg.LocalPath != Config.LocalPath || cfg.Kind != Config.Kind || cfg.PackageId != Config.PackageId || cfg.LocalEntry != Config.LocalEntry;
            Config = cfg.Clone();
            UserMuted = Config.StartMuted;
            ApplyMute();
            ApplyZoom();
            _webHost.Enabled = Config.EnableInteraction;
            if (Config.ShowNavigationControls && _nav == null) AddNavigationBar();
            else if (!Config.ShowNavigationControls && _nav != null) { Controls.Remove(_nav); _nav.Dispose(); _nav = null; }
            if (sourceChanged) StartLoad();
        }

        private void ApplyZoom()
        {
            if (_controller == null || _controllerDead) return;
            try
            {
                double raster = 1.0;
                try { raster = _controller.RasterizationScale; } catch { }
                double z = LayoutMath.EffectiveZoom(HostPixels().Width, ShapeWidthPoints, raster, Config.ZoomPercent, Config.ScaleWithSlide);
                if (Math.Abs(_controller.ZoomFactor - z) > 0.001) _controller.ZoomFactor = z;
                LastZoomFactor = z;
            }
            catch (Exception ex) { Log.Warn("Zoom update failed: " + ex.Message); }
        }

        public async Task<bool> CapturePreviewAsync(string pngPath)
        {
            if (_core == null || _controllerDead || !_loadComplete || LastError != null) return false;
            try
            {
                return await PreviewCapture.CaptureAsync(_core, pngPath, CurrentRasterizationScale);
            }
            catch (Exception ex) { Log.Error("Capture failed", ex); return false; }
        }

        /// <summary>Test hook: an ordinary capture and the high-resolution preview of the same view.</summary>
        public async Task<bool> CaptureBothForTestsAsync(string nativePath, string hiresPath)
        {
            if (_core == null || _controllerDead) return false;
            return await PreviewCapture.CaptureNativeAsync(_core, nativePath)
                && await PreviewCapture.CaptureAsync(_core, hiresPath, CurrentRasterizationScale);
        }

        /// <summary>Test hook: evaluates a script in the page (enabled only by the integration test switch).</summary>
        public async Task<string> EvaluateForTestsAsync(string script)
        {
            if (_core == null || _controllerDead) return null;
            return await _core.ExecuteScriptAsync(script);
        }

        private void OpenExternal()
        {
            string url = Config.IsLocal ? null : (_core?.Source ?? Config.Url);
            if (UrlSafety.IsSafeForExternalBrowser(url)) Process.Start(new ProcessStartInfo(url) { UseShellExecute = true });
        }

        private void AddNavigationBar()
        {
            _nav = new NavigationBar { Dock = DockStyle.None };
            _nav.BackClicked += (s, e) => { try { if (_core?.CanGoBack == true) _core.GoBack(); } catch { } };
            _nav.ForwardClicked += (s, e) => { try { if (_core?.CanGoForward == true) _core.GoForward(); } catch { } };
            _nav.ReloadClicked += (s, e) => Reload(false);
            _nav.HomeClicked += (s, e) => Reload(true);
            _nav.ExternalClicked += (s, e) => OpenExternal();
            Controls.Add(_nav);
            _nav.SendToBack();
            _webHost.BringToFront();
            _overlay.BringToFront();
            _toast.BringToFront();
            _soundHint.BringToFront();
            UpdateNav();
            LayoutNative();
        }

        private void UpdateNav()
        {
            if (_nav == null || _core == null) return;
            try
            {
                string src = _core.Source;
                Uri u;
                string label = Uri.TryCreate(src, UriKind.Absolute, out u)
                    ? (LocalSiteService.IsVirtualHost(u.Host) ? Config.Describe() + u.AbsolutePath : u.Host + u.AbsolutePath)
                    : "";
                _nav.Update(_core.CanGoBack, _core.CanGoForward, label);
            }
            catch { }
        }

        public void ShowToast(string text)
        {
            if (_disposed) return;
            _toast.Text = text;
            _toast.Visible = true;
            _toast.BringToFront();
            LayoutFloating();
            _toastTimer.Stop();
            _toastTimer.Start();
        }

        private async Task CheckSoundHintAsync()
        {
            var settings = SettingsStore.Current;
            if (settings.AllowAutoplayWithSound || !settings.ShowSoundHint || !IsShown || _core == null) return;
            try
            {
                string r = await _core.ExecuteScriptAsync(
                    "(function(){var m=document.querySelector('audio,video');var act=navigator.userActivation?navigator.userActivation.hasBeenActive:true;return !!m && !act;})()");
                if (r == "true" && IsShown)
                {
                    _soundHint.Visible = true;
                    _soundHint.BringToFront();
                    LayoutFloating();
                }
            }
            catch { }
        }

        // ---- disposal -----------------------------------------------------------------------

        protected override void Dispose(bool disposing)
        {
            if (disposing && !_disposed)
            {
                _disposed = true;
                _timeoutTimer.Dispose();
                _spinnerDelay.Dispose();
                _toastTimer.Dispose();
                _hintTimer.Dispose();
                _barTimer.Dispose();
                try
                {
                    if (_core != null && _mappedHost != null && !_controllerDead) _core.ClearVirtualHostNameToFolderMapping(_mappedHost);
                }
                catch { }
                try { _controller?.Close(); } catch (Exception ex) { Log.Info("Controller close: " + ex.Message); }
                _controller = null;
                _core = null;
                _previewImage?.Dispose();
                _previewImage = null;
            }
            try { base.Dispose(disposing); } catch (Exception ex) { Log.Info("Surface dispose: " + ex.Message); }
        }

        public bool IsDisposedSurface => _disposed;
    }
}
