using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Runtime.Serialization;
using LiveWebPresenter.Browser;
using LiveWebPresenter.Interop;
using LiveWebPresenter.Models;
using LiveWebPresenter.Security;
using LiveWebPresenter.Services;
using Microsoft.Win32;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace LiveWebPresenter.AddIn
{
    /// <summary>
    /// Automation surface exposed as COMAddIns("LiveWebPresenter.Connect").Object. Lets scripts
    /// insert web pages and read the add-in's live state; used by tests\Integration. Every member runs
    /// on PowerPoint's UI thread (calls from other processes arrive on COM worker threads). It grants
    /// nothing beyond what automating PowerPoint already allows. Running script inside pages is
    /// only possible when the per-user test switch HKCU\Software\LiveWebPresenter\EnableTestHooks=1 is set.
    /// </summary>
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class AutomationApi
    {
        private readonly AddInController _c;
        private readonly Dictionary<string, string> _results = new Dictionary<string, string>();

        internal AutomationApi(AddInController controller) { _c = controller; }

        public string GetVersion() => typeof(AutomationApi).Assembly.GetName().Version.ToString();

        public string GetWebView2RuntimeVersion() => UiThread.Invoke(() => BrowserEnvironment.RuntimeVersion ?? "");

        /// <summary>Inserts a web page on the given slide (1-based) without showing the dialog. Returns the object id.</summary>
        public string InsertWebPage(object presentation, int slideIndex, string url, string optionsJson)
        {
            string name = PresentationName(presentation);
            return UiThread.Invoke(() => InsertWebPageCore(name, slideIndex, url, optionsJson));
        }

        private string InsertWebPageCore(string presentationName, int slideIndex, string url, string optionsJson)
        {
            var n = UrlNormalizer.Normalize(url);
            if (!n.Success) throw new ArgumentException(n.Error);
            var cfg = ParseOptions(optionsJson);
            cfg.Kind = SourceKind.Url;
            cfg.Url = n.Url;
            return InsertCore(FindPresentation(presentationName), slideIndex, cfg);
        }

        /// <summary>Inserts a local website folder; <paramref name="embed"/> packs it into the presentation.</summary>
        public string InsertLocalWebsite(object presentationObject, int slideIndex, string folder, bool embed, string optionsJson)
        {
            string name = PresentationName(presentationObject);
            return UiThread.Invoke(() => InsertLocalCore(name, slideIndex, folder, embed, optionsJson));
        }

        private string InsertLocalCore(string presentationName, int slideIndex, string folder, bool embed, string optionsJson)
        {
            var presentation = FindPresentation(presentationName);
            var cfg = ParseOptions(optionsJson);
            cfg.Kind = SourceKind.LocalFolder;
            cfg.LocalPath = folder;
            cfg.LocalEntry = LocalSiteService.FindEntry(folder);
            if (cfg.LocalEntry == null) throw new ArgumentException("No index.html in " + folder);
            if (embed) cfg.PackageId = PackageStore.Embed(presentation, folder, cfg.LocalEntry, cfg.Describe());
            return InsertCore(presentation, slideIndex, cfg);
        }

        private string InsertCore(PowerPoint.Presentation pres, int slideIndex, WebPageConfig cfg)
        {
            cfg.Id = IdGenerator.NewId();
            var slide = pres.Slides[slideIndex];
            var rect = LayoutMath.DefaultSize(pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight);
            _c.CreateShape(slide, cfg, null, rect);
            var s = SettingsStore.Current;
            if (TrustStore.Trust(s, TrustStore.KeyFor(cfg))) SettingsStore.Save(s);
            return cfg.Id;
        }

        private static WebPageConfig ParseOptions(string json)
        {
            WebPageConfig cfg;
            return !string.IsNullOrWhiteSpace(json) && JsonUtil.TryDeserialize(json, out cfg) ? cfg.Normalize() : new WebPageConfig();
        }

        /// <summary>Runs a ribbon command by id (commands that open dialogs will wait for the user).</summary>
        public void RunCommand(string commandId) => UiThread.Invoke(() => new Ribbon(_c).Execute(commandId));

        /// <summary>Re-checks ids (as on save) and returns how many copies received new ids.</summary>
        public int FixDuplicateIds(object presentation)
        {
            string name = PresentationName(presentation);
            return UiThread.Invoke(() => _c.FixDuplicateIds(FindPresentation(name)));
        }

        // Parameters are 'object' because embedded interop types must not appear in IDispatch-exposed
        // signatures. The caller's object is a proxy on this COM worker thread, so only its name is read
        // here; the presentation is then looked up again on the UI thread.
        private static string PresentationName(object o)
        {
            var p = o as PowerPoint.Presentation ?? throw new ArgumentException("Pass a PowerPoint Presentation object.");
            return p.FullName;
        }

        private PowerPoint.Presentation FindPresentation(string fullName)
        {
            foreach (PowerPoint.Presentation p in _c.Application.Presentations)
                if (string.Equals(p.FullName, fullName, StringComparison.OrdinalIgnoreCase)) return p;
            throw new ArgumentException("Presentation not found: " + fullName);
        }

        /// <summary>JSON snapshot of every live surface: editing and slide show.</summary>
        public string GetState() => UiThread.Invoke(GetStateCore);

        private string GetStateCore()
        {
            var state = new StateDto { Surfaces = new List<SurfaceDto>() };
            if (_c.Editing != null) state.Surfaces.Add(Describe(_c.Editing.Surface, "editing", null));
            foreach (var show in _c.Shows)
            {
                state.SlideShows++;
                foreach (var s in show.Surfaces) state.Surfaces.Add(Describe(s, "slideshow", show));
            }
            return JsonUtil.Serialize(state);
        }

        private static SurfaceDto Describe(BrowserSurface s, string mode, SlideShowSession show)
        {
            var r = s.CurrentBounds;
            NativeMethods.RECT screen = default(NativeMethods.RECT);
            if (s.IsHandleCreated) NativeMethods.GetWindowRect(s.Handle, out screen);
            return new SurfaceDto
            {
                Id = s.Config.Id, Mode = mode, Shown = s.IsShown, Visible = s.IsHandleCreated && NativeMethods.IsWindowVisible(s.Handle),
                Loaded = s.IsLoaded, Error = s.LastError?.ToString(), Url = UrlRedactor.Redact(s.CurrentUrl),
                Muted = s.IsEffectivelyMuted, PlayingAudio = s.IsPlayingAudio, Navigations = s.SuccessfulNavigations,
                X = r.X, Y = r.Y, Width = r.Width, Height = r.Height, ScreenX = screen.Left, ScreenY = screen.Top,
                ScreenWidth = screen.Width, ScreenHeight = screen.Height, Zoom = Math.Round(s.LastZoomFactor, 3),
                Raster = Math.Round(s.CurrentRasterizationScale, 3), Windows = s.DescribeWindows(), SlideBar = s.IsSlideBarVisible, WindowDpi = s.IsHandleCreated ? (int)NativeMethods.GetDpiForWindow(s.Handle) : 0,
                Parent = s.ParentHwnd.ToInt64(), SlideId = show?.CurrentSlideId ?? 0,
            };
        }

        /// <summary>Test hook: starts evaluating a script in a live page. Poll <see cref="GetResult"/> with the returned token.</summary>
        public string StartEvaluate(string objectId, string script) => UiThread.Invoke(() => StartEvaluateCore(objectId, script));

        private string StartEvaluateCore(string objectId, string script)
        {
            if (!TestHooksEnabled) throw new UnauthorizedAccessException("Test hooks are disabled.");
            var surface = _c.Shows.Select(s => s.FindSurface(objectId)).FirstOrDefault(x => x != null)
                       ?? (_c.Editing?.Config.Id == objectId ? _c.Editing.Surface : null);
            if (surface == null) throw new ArgumentException("No live surface " + objectId);
            string token = Guid.NewGuid().ToString("N");
            _results[token] = null;
            surface.EvaluateForTestsAsync(script).ContinueWith(t =>
            {
                _results[token] = t.IsFaulted ? "ERROR: " + t.Exception?.GetBaseException().Message : (t.Result ?? "null");
            }, System.Threading.Tasks.TaskScheduler.FromCurrentSynchronizationContext());
            return token;
        }

        /// <summary>Test hook: "next", "previous", "end" as if clicked on the page's control bar, or "key:NN" to send a virtual key to the page.</summary>
        public bool SlideShowControl(string objectId, string action) => UiThread.Invoke(() =>
        {
            if (!TestHooksEnabled) throw new UnauthorizedAccessException("Test hooks are disabled.");
            var surface = _c.Shows.Select(s => s.FindSurface(objectId)).FirstOrDefault(x => x != null);
            if (surface == null) return false;
            if (action.StartsWith("key:")) return surface.SendKeyToPageForTests(int.Parse(action.Substring(4)));
            if (action == "showbar") { surface.ShowSlideBar(true, 4000); return surface.IsSlideBarVisible; }
            if (action == "focus") { surface.FocusPage(); return true; }
            var a = action == "next" ? UI.SlideAction.Next : action == "previous" ? UI.SlideAction.Previous : UI.SlideAction.End;
            surface.ClickSlideBarForTests(a);
            return true;
        });

        /// <summary>Test hook: writes native.png and hires.png of a live page into <paramref name="folder"/>. Poll GetResult.</summary>
        public string StartCaptureCompare(string objectId, string folder) => UiThread.Invoke(() =>
        {
            if (!TestHooksEnabled) throw new UnauthorizedAccessException("Test hooks are disabled.");
            var surface = _c.Shows.Select(s => s.FindSurface(objectId)).FirstOrDefault(x => x != null)
                       ?? (_c.Editing?.Config.Id == objectId ? _c.Editing.Surface : null);
            if (surface == null) throw new ArgumentException("No live surface " + objectId);
            string token = Guid.NewGuid().ToString("N");
            _results[token] = null;
            surface.CaptureBothForTestsAsync(System.IO.Path.Combine(folder, "native.png"), System.IO.Path.Combine(folder, "hires.png"))
                .ContinueWith(t => _results[token] = t.IsFaulted ? "ERROR: " + t.Exception?.GetBaseException().Message : t.Result.ToString().ToLowerInvariant(),
                    System.Threading.Tasks.TaskScheduler.FromCurrentSynchronizationContext());
            return token;
        });

        public string GetResult(string token) => UiThread.Invoke(() =>
        {
            string r;
            return _results.TryGetValue(token, out r) ? r : "ERROR: unknown token";
        });

        public void ActivateSelected() => UiThread.Invoke(() => _c.Activate());
        public void Deactivate() => UiThread.Invoke(() => _c.Deactivate());

        public string CaptureSelectedPreview() => UiThread.Invoke(CaptureSelectedPreviewCore);

        private string CaptureSelectedPreviewCore()
        {
            string token = Guid.NewGuid().ToString("N");
            _results[token] = null;
            _c.CapturePreviewAsync().ContinueWith(t => _results[token] = t.IsFaulted ? "false" : t.Result.ToString().ToLowerInvariant(),
                System.Threading.Tasks.TaskScheduler.FromCurrentSynchronizationContext());
            return token;
        }

        public bool SetMuted(string objectId, bool muted) => UiThread.Invoke(() => SetMutedCore(objectId, muted));

        private bool SetMutedCore(string objectId, bool muted)
        {
            var surface = _c.Shows.Select(s => s.FindSurface(objectId)).FirstOrDefault(x => x != null)
                       ?? (_c.Editing?.Config.Id == objectId ? _c.Editing.Surface : null);
            if (surface == null) return false;
            surface.SetUserMuted(muted);
            return true;
        }

        private static bool TestHooksEnabled
        {
            get
            {
                using (var k = Registry.CurrentUser.OpenSubKey(@"Software\LiveWebPresenter"))
                    return k?.GetValue("EnableTestHooks") is int v && v == 1;
            }
        }

        [DataContract] private sealed class StateDto
        {
            [DataMember(Order = 0)] public int SlideShows;
            [DataMember(Order = 1)] public List<SurfaceDto> Surfaces;
        }

        [DataContract] private sealed class SurfaceDto
        {
            [DataMember] public string Id, Mode, Error, Url, Windows;
            [DataMember] public bool Shown, Visible, Loaded, Muted, PlayingAudio, SlideBar;
            [DataMember] public int Navigations, X, Y, Width, Height, ScreenX, ScreenY, ScreenWidth, ScreenHeight, SlideId;
            [DataMember] public double Zoom, Raster;
            [DataMember] public int WindowDpi;
            [DataMember] public long Parent;
        }
    }
}
