using System;
using System.Windows.Forms;
using LiveWebPresenter.Browser;
using LiveWebPresenter.Interop;
using LiveWebPresenter.Models;
using LiveWebPresenter.Services;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace LiveWebPresenter.AddIn
{
    /// <summary>
    /// One web page made live in normal (editing) view. The surface is a child of the slide
    /// editing pane, so it is clipped to the pane and moves with the window. PowerPoint raises no
    /// events for zoom or scroll, so while (and only while) a page is active its position is
    /// re-checked a few times per second; window moves are picked up by window events.
    /// </summary>
    internal sealed class EditingSession : IDisposable
    {
        private readonly AddInController _owner;
        private readonly Timer _tracker = new Timer { Interval = 150 };
        private readonly WindowEventWatcher _watcher;
        private PowerPoint.DocumentWindow _window;
        private IntPtr _pane;
        private bool _disposed;

        public BrowserSurface Surface { get; }
        public PowerPoint.Shape Shape { get; private set; }
        public WebPageConfig Config => Surface.Config;
        public int SlideId { get; }
        public int ShapeId { get; }

        public EditingSession(AddInController owner, PowerPoint.Shape shape, WebPageConfig cfg, PowerPoint.DocumentWindow window, LocalSite site)
        {
            _owner = owner;
            Shape = shape;
            _window = window;
            SlideId = WebShapes.SlideOf(shape)?.SlideID ?? -1;
            ShapeId = shape.Id;
            Surface = new BrowserSurface(cfg, SurfaceMode.Editing) { LocalSiteInfo = site, ShapeWidthPoints = shape.Width };
            if (cfg.UsePreviewWhenInactive) Surface.PreviewImage = PreviewImages.Load(shape, cfg.Id);
            Surface.EscapePressed += (s, e) => _owner.Deactivate();
            Surface.EditRequested += (s, e) => _owner.EditSelected();
            Surface.ShowPreviewRequested += (s, e) => _owner.Deactivate();
            _tracker.Tick += (s, e) => Track();
            _watcher = new WindowEventWatcher(IsWatched, (evt, h) => UiThread.Post(() => Track()));
        }

        private bool IsWatched(IntPtr hwnd)
        {
            if (_pane == IntPtr.Zero) return false;
            return hwnd == _pane || hwnd == NativeMethods.GetAncestor(_pane, NativeMethods.GA_ROOT);
        }

        public bool Start()
        {
            if (!Track()) return false;
            Surface.ShowSurface(takeFocus: true);
            _tracker.Start();
            Log.Info("Editing view activated for " + Config.Id + " in pane " + WindowFinder.Describe(_pane) + " " + DpiScope.DescribeThread());
            return true;
        }

        /// <summary>Re-computes the position. Returns false (and deactivates) when the shape is gone.</summary>
        private bool Track()
        {
            if (_disposed) return false;
            try
            {
                var app = _owner.Application;
                if (app.Windows.Count == 0) { _owner.Deactivate(); return false; }
                var active = app.ActiveWindow;
                var vt = active.ViewType;
                if (vt != PowerPoint.PpViewType.ppViewNormal && vt != PowerPoint.PpViewType.ppViewSlide) { _owner.Deactivate(); return false; }
                var slide = active.View.Slide as PowerPoint.Slide;
                if (slide == null || slide.SlideID != SlideId) { _owner.Deactivate(); return false; }
                _window = active;

                // Throws if the shape has been deleted.
                double l = Shape.Left, t = Shape.Top, w = Shape.Width, h = Shape.Height;
                if (Config.FitToSlide)
                {
                    var pres = active.Presentation;
                    l = 0; t = 0; w = pres.PageSetup.SlideWidth; h = pres.PageSetup.SlideHeight;
                }
                Surface.ShapeWidthPoints = w;
                var screen = LayoutMath.FromEdges(
                    _window.PointsToScreenPixelsX((float)l), _window.PointsToScreenPixelsY((float)t),
                    _window.PointsToScreenPixelsX((float)(l + w)), _window.PointsToScreenPixelsY((float)(t + h)));

                if (_pane == IntPtr.Zero || !NativeMethods.IsWindow(_pane) || !NativeMethods.IsWindowVisible(_pane))
                {
                    _pane = WindowFinder.FindSlidePane(screen);
                    if (_pane == IntPtr.Zero) { Log.Warn("Slide pane window not found"); _owner.Deactivate(); return false; }
                }
                IntPtr top = NativeMethods.GetAncestor(_pane, NativeMethods.GA_ROOT);
                if (NativeMethods.IsIconic(top)) { if (Surface.IsShown) Surface.Visible = false; return true; }
                if (!Surface.Visible && Surface.IsShown) Surface.Visible = true;

                Surface.AttachTo(_pane);
                PixelRect local;
                using (DpiScope.MatchWindow(_pane)) local = WindowFinder.ScreenToClient(_pane, screen);
                Surface.Place(local);
                return true;
            }
            catch (Exception ex)
            {
                Log.Info("Editing view ends: " + ex.Message);
                _owner.Deactivate();
                return false;
            }
        }

        public void Refresh() => Track();

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _tracker.Stop();
            _tracker.Dispose();
            _watcher.Dispose();
            try { Surface.HideSurface(); Surface.Dispose(); } catch (Exception ex) { Log.Warn("Disposing editing surface: " + ex.Message); }
            Log.Info("Editing view deactivated.");
        }
    }
}
