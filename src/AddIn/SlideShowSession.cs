using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using LiveWebPresenter.Browser;
using LiveWebPresenter.Interop;
using LiveWebPresenter.Models;
using LiveWebPresenter.Security;
using LiveWebPresenter.Services;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace LiveWebPresenter.AddIn
{
    /// <summary>
    /// Live web pages for one running slide show window. Surfaces are child windows of the slide
    /// show window, placed over their shapes using the same letterboxing PowerPoint uses. Shown on
    /// their slide only; hidden (and silenced) as soon as another slide appears.
    /// </summary>
    internal sealed class SlideShowSession : IDisposable
    {
        private sealed class LiveItem
        {
            public BrowserSurface Surface;
            public WebShapeInfo Info;
            public string RuntimeKey;
        }

        private readonly AddInController _owner;
        private PowerPoint.Presentation _presentation;
        private readonly Dictionary<string, LiveItem> _items = new Dictionary<string, LiveItem>();
        private readonly HashSet<string> _deniedTrustKeys;
        private readonly WindowEventWatcher _watcher;
        private readonly Timer _safety = new Timer { Interval = 300 };
        private PowerPoint.SlideShowWindow _window;
        private int _currentSlideId = -1;
        private int _generation;
        private bool _pausedByState;
        private bool _disposed;
        private bool _repositionQueued;
        private PixelRect _lastClient;

        public IntPtr Hwnd { get; }
        public int CurrentSlideId => _currentSlideId;
        public bool IsEnded => _disposed;

        public SlideShowSession(AddInController owner, PowerPoint.SlideShowWindow window, HashSet<string> deniedTrustKeys)
        {
            _owner = owner;
            _window = window;
            _presentation = window.Presentation;
            _deniedTrustKeys = deniedTrustKeys ?? new HashSet<string>();
            Hwnd = new IntPtr(window.HWND);
            Log.Info("Slide show started: " + WindowFinder.Describe(Hwnd) + " " + DpiScope.DescribeThread());
            _watcher = new WindowEventWatcher(h => h == Hwnd, OnWindowEvent);
            _safety.Tick += (s, e) => SafetyCheck();
            _safety.Start();
        }

        /// <summary>Called for SlideShowNextSlide (and when a show starts on a slide).</summary>
        public void ShowSlide(PowerPoint.SlideShowWindow window)
        {
            if (_disposed) return;
            _window = window;
            int gen = ++_generation;
            PowerPoint.Slide slide = null;
            try { slide = window.View.Slide; } catch (Exception) { }
            if (slide == null) { HideAll(); return; }

            int slideId;
            try { slideId = slide.SlideID; } catch { HideAll(); return; }
            _currentSlideId = slideId;

            var onSlide = WebShapes.OnSlide(slide).Where(i => i.Visible).ToList();
            var wantedKeys = new HashSet<string>(onSlide.Select(KeyOf));

            // 1. Hide anything that belongs to another slide first, so nothing from the previous slide lingers.
            foreach (var item in _items.Values.Where(i => i.Surface.IsShown && !wantedKeys.Contains(i.RuntimeKey)).ToList())
                item.Surface.HideSurface();

            // 2. Show this slide's pages.
            foreach (var info in onSlide)
            {
                if (gen != _generation || _disposed) return; // a newer slide change superseded this one
                if (_deniedTrustKeys.Contains(TrustStore.KeyFor(info.Config) ?? "")) continue;
                var item = GetOrCreate(info);
                if (item == null) continue;
                item.Info = info;
                item.Surface.SlideLabel = SlideLabel(slide);
                item.Surface.Place(RectFor(info));
                item.Surface.ShowSurface();
            }

            // 3. Warm up the next slide's pages, and trim memory.
            if (SettingsStore.Current.PreloadNextSlide) PreloadNext(slide);
            Evict(wantedKeys);
            _pausedByState = false;
        }

        private string SlideLabel(PowerPoint.Slide slide)
        {
            try { return slide.SlideIndex + " / " + _presentation.Slides.Count; } catch { return ""; }
        }

        /// <summary>Previous / Next / End from a page's control bar, clicker keys or double Esc.</summary>
        private void OnSlideAction(UI.SlideAction action)
        {
            if (_disposed || _window == null) return;
            try
            {
                var view = _window.View;
                switch (action)
                {
                    case UI.SlideAction.Next: view.Next(); break;
                    case UI.SlideAction.Previous: view.Previous(); break;
                    case UI.SlideAction.End: view.Exit(); return;
                }
                // Give the keyboard back to PowerPoint so arrows / clicker keep working on the next slide.
                if (NativeMethods.IsWindow(Hwnd)) NativeMethods.SetFocus(Hwnd);
            }
            catch (Exception ex) { Log.Warn("Slide action " + action + " failed: " + ex.Message); }
        }

        private static string KeyOf(WebShapeInfo i) => i.SlideId + ":" + i.ShapeId + ":" + i.Config.Id;

        private LiveItem GetOrCreate(WebShapeInfo info)
        {
            string key = KeyOf(info);
            LiveItem item;
            if (_items.TryGetValue(key, out item) && !item.Surface.IsDisposedSurface)
            {
                item.Surface.ShapeWidthPoints = info.Config.FitToSlide ? SlideWidth : info.Bounds.Width;
                return item;
            }
            try
            {
                var surface = new BrowserSurface(info.Config, SurfaceMode.SlideShow)
                {
                    ShapeWidthPoints = info.Config.FitToSlide ? SlideWidth : info.Bounds.Width,
                };
                if (info.Config.IsLocal) surface.LocalSiteInfo = _owner.ResolveSite(_presentation, info.Config);
                if (info.Config.UsePreviewWhenInactive) surface.PreviewImage = PreviewImages.Load(info.Shape, info.Config.Id);
                surface.ShowPreviewRequested += (s, e) => surface.HideSurface();
                surface.SlideActionRequested += (s, a) => OnSlideAction(a);
                surface.AttachTo(Hwnd);
                item = new LiveItem { Surface = surface, Info = info, RuntimeKey = key };
                _items[key] = item;
                Log.Info("Slide show surface created for " + info.Config.Id);
                return item;
            }
            catch (Exception ex)
            {
                Log.Error("Creating slide show surface failed", ex);
                return null;
            }
        }

        private void PreloadNext(PowerPoint.Slide slide)
        {
            try
            {
                int index = slide.SlideIndex;
                int count = _presentation.Slides.Count;
                for (int i = index + 1; i <= count; i++)
                {
                    var next = _presentation.Slides[i];
                    if (next.SlideShowTransition.Hidden == Office.MsoTriState.msoTrue) continue;
                    foreach (var info in WebShapes.OnSlide(next).Where(x => x.Visible && x.Config.AutoStart))
                    {
                        if (_deniedTrustKeys.Contains(TrustStore.KeyFor(info.Config) ?? "")) continue;
                        var item = GetOrCreate(info);
                        if (item == null || item.Surface.IsShown) continue;
                        item.Surface.Place(RectFor(info));
                        item.Surface.Preload();
                    }
                    break;
                }
            }
            catch (Exception ex) { Log.Warn("Preloading next slide failed: " + ex.Message); }
        }

        /// <summary>Keeps at most MaxLiveBrowsers pages alive; the least recently used hidden ones go first.</summary>
        private void Evict(HashSet<string> keep)
        {
            int max = SettingsStore.Current.MaxLiveBrowsers;
            var candidates = _items.Values.Where(i => !i.Surface.IsShown && !keep.Contains(i.RuntimeKey))
                                   .OrderBy(i => i.Surface.LastUsedUtc).ToList();
            int excess = _items.Count - max;
            foreach (var victim in candidates.Take(Math.Max(0, excess)))
            {
                _items.Remove(victim.RuntimeKey);
                victim.Surface.Dispose();
                Log.Info("Released hidden browser " + victim.Info.Config.Id);
            }
        }

        private double SlideWidth { get { try { return _presentation.PageSetup.SlideWidth; } catch { return 960; } } }
        private double SlideHeight { get { try { return _presentation.PageSetup.SlideHeight; } catch { return 540; } } }

        private PixelRect RectFor(WebShapeInfo info)
        {
            // Measure in the slide show window's own DPI context: a full-screen show window can be
            // per-monitor aware while PowerPoint's thread is system aware, and Windows would otherwise
            // return scaled coordinates (verified on a 100% monitor next to a 125% primary).
            PixelRect client;
            using (DpiScope.MatchWindow(Hwnd))
            {
                client = WindowFinder.SlideShowArea(Hwnd);
                _lastClient = WindowFinder.ClientRect(Hwnd);
            }
            var bounds = info.Config.FitToSlide ? LayoutMath.FitToSlide(SlideWidth, SlideHeight) : info.Bounds;
            return LayoutMath.MapToLetterboxedSlide(client.Width, client.Height, SlideWidth, SlideHeight, bounds);
        }

        private void Reposition()
        {
            _repositionQueued = false;
            if (_disposed) return;
            foreach (var item in _items.Values.Where(i => i.Surface.IsShown || !i.Surface.IsDisposedSurface))
                item.Surface.Place(RectFor(item.Info));
        }

        private void OnWindowEvent(uint evt, IntPtr hwnd)
        {
            if (evt == NativeMethods.EVENT_OBJECT_DESTROY) { UiThread.Post(() => _owner.EndSlideShow(this)); return; }
            if (_repositionQueued) return;
            _repositionQueued = true;
            UiThread.Post(Reposition);
        }

        /// <summary>
        /// Low-frequency safety net for states PowerPoint raises no event for: black/white screen,
        /// the "end of slide show" screen, and the window vanishing without SlideShowEnd.
        /// </summary>
        private void SafetyCheck()
        {
            if (_disposed) return;
            if (!NativeMethods.IsWindow(Hwnd)) { _owner.EndSlideShow(this); return; }
            PowerPoint.PpSlideShowState state;
            try { state = _window.View.State; }
            catch (Exception) { return; }
            bool shouldPause = state == PowerPoint.PpSlideShowState.ppSlideShowBlackScreen
                            || state == PowerPoint.PpSlideShowState.ppSlideShowWhiteScreen
                            || state == PowerPoint.PpSlideShowState.ppSlideShowDone;
            if (shouldPause && !_pausedByState)
            {
                _pausedByState = true;
                HideAll();
            }
            else if (!shouldPause && _pausedByState)
            {
                _pausedByState = false;
                ShowSlide(_window);
            }
            PixelRect client;
            using (DpiScope.MatchWindow(Hwnd)) client = WindowFinder.ClientRect(Hwnd);
            if (!client.Equals(_lastClient)) Reposition();
        }

        public void HideAll()
        {
            foreach (var item in _items.Values) if (item.Surface.IsShown) item.Surface.HideSurface();
        }

        // ---- commands and diagnostics --------------------------------------------------------

        public IEnumerable<BrowserSurface> Surfaces => _items.Values.Select(i => i.Surface);

        public BrowserSurface FindSurface(string id) =>
            _items.Values.Where(i => i.Info.Config.Id == id || i.RuntimeKey == id).Select(i => i.Surface).FirstOrDefault();

        private static void ReleaseRcw(object o)
        {
            try { if (o != null && System.Runtime.InteropServices.Marshal.IsComObject(o)) System.Runtime.InteropServices.Marshal.ReleaseComObject(o); }
            catch { }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _safety.Stop();
            _safety.Dispose();
            _watcher.Dispose();
            foreach (var item in _items.Values)
            {
                try { item.Surface.HideSurface(); item.Surface.Dispose(); }
                catch (Exception ex) { Log.Warn("Disposing surface: " + ex.Message); }
                item.Info.Shape = null;
            }
            _items.Clear();
            // Drop our references to PowerPoint objects so the show window and presentation can go away.
            ReleaseRcw(_window);
            _window = null;
            _presentation = null;
            Log.Info("Slide show session ended; all browser surfaces released.");
        }
    }
}
