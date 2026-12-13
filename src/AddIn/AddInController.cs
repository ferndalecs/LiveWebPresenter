using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using LiveWebPresenter.Browser;
using LiveWebPresenter.Interop;
using LiveWebPresenter.Models;
using LiveWebPresenter.Security;
using LiveWebPresenter.Services;
using LiveWebPresenter.UI;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace LiveWebPresenter.AddIn
{
    /// <summary>
    /// The add-in's brain: listens to PowerPoint events, owns the editing and slide show
    /// sessions, and implements every ribbon command. Runs entirely on PowerPoint's UI thread.
    /// </summary>
    internal sealed class AddInController : IDisposable
    {
        private readonly Dictionary<IntPtr, SlideShowSession> _shows = new Dictionary<IntPtr, SlideShowSession>();
        private readonly HashSet<string> _sessionTrusted = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, string> _knownOwners = new Dictionary<string, string>(); // id → "presName|slideId:shapeId"
        private EditingSession _editing;
        private Office.IRibbonUI _ribbon;
        private bool _disposed;

        public PowerPoint.Application Application { get; }

        public AddInController(PowerPoint.Application app)
        {
            Application = app;
        }

        public void Start()
        {
            Log.Enabled = SettingsStore.Current.DiagnosticLogging || Log.ForcedByEnvironment;
            Log.Info("LiveWeb Presenter " + typeof(AddInController).Assembly.GetName().Version + " starting in PowerPoint " + SafeVersion + " (" + (Environment.Is64BitProcess ? "64" : "32") + "-bit), " + DpiScope.DescribeThread());
            var events = (PowerPoint.EApplication_Event)Application;
            events.SlideShowBegin += OnSlideShowBegin;
            events.SlideShowNextSlide += OnSlideShowNextSlide;
            events.SlideShowEnd += OnSlideShowEnd;
            events.WindowSelectionChange += OnSelectionChange;
            events.WindowBeforeDoubleClick += OnBeforeDoubleClick;
            events.WindowDeactivate += OnWindowDeactivate;
            events.PresentationClose += OnPresentationClose;
            events.PresentationBeforeSave += OnBeforeSave;
            events.AfterPresentationOpen += OnAfterOpen;
        }

        public string SafeVersion { get { try { return Application.Version + "." + Application.Build; } catch { return "?"; } } }

        public void SetRibbon(Office.IRibbonUI ribbon) { _ribbon = ribbon; }

        public void InvalidateRibbon()
        {
            try { _ribbon?.Invalidate(); } catch (Exception ex) { Log.Warn("Ribbon refresh failed: " + ex.Message); }
        }

        // ---- PowerPoint events --------------------------------------------------------------

        private void OnSlideShowBegin(PowerPoint.SlideShowWindow wn)
        {
            Guard("SlideShowBegin", () =>
            {
                Deactivate();
                var pres = wn.Presentation;
                FixDuplicateIds(pres);
                var denied = AskTrustForPresentation(pres, new IntPtr(wn.HWND));
                var hwnd = new IntPtr(wn.HWND);
                SlideShowSession existing;
                if (_shows.TryGetValue(hwnd, out existing)) existing.Dispose();
                _shows[hwnd] = new SlideShowSession(this, wn, denied);
            });
        }

        private void OnSlideShowNextSlide(PowerPoint.SlideShowWindow wn)
        {
            Guard("SlideShowNextSlide", () =>
            {
                var hwnd = new IntPtr(wn.HWND);
                SlideShowSession session;
                if (!_shows.TryGetValue(hwnd, out session) || session.IsEnded)
                {
                    session = new SlideShowSession(this, wn, AskTrustForPresentation(wn.Presentation, hwnd));
                    _shows[hwnd] = session;
                }
                session.ShowSlide(wn);
            });
        }

        private void OnSlideShowEnd(PowerPoint.Presentation pres)
        {
            Guard("SlideShowEnd", () =>
            {
                // The ending window is no longer listed; end sessions whose window is gone or belongs to this presentation.
                var live = new HashSet<IntPtr>();
                try { foreach (PowerPoint.SlideShowWindow w in Application.SlideShowWindows) live.Add(new IntPtr(w.HWND)); } catch { }
                foreach (var s in _shows.Values.ToList())
                    if (!live.Contains(s.Hwnd)) EndSlideShow(s);
            });
        }

        public void EndSlideShow(SlideShowSession session)
        {
            if (session == null) return;
            _shows.Remove(session.Hwnd);
            session.Dispose();
            InvalidateRibbon();
            ReleaseComReferences();
        }

        /// <summary>
        /// Lets the CLR release the wrappers it holds on PowerPoint objects (slides, shapes, windows).
        /// Without this, PowerPoint can keep running invisibly after it is closed, because those
        /// objects still look referenced. Called after a show ends and when a presentation closes.
        /// </summary>
        public static void ReleaseComReferences()
        {
            UiThread.Post(() =>
            {
                GC.Collect();
                GC.WaitForPendingFinalizers();
                GC.Collect();
                GC.WaitForPendingFinalizers();
            });
        }

        private void OnSelectionChange(PowerPoint.Selection sel)
        {
            Guard("SelectionChange", () =>
            {
                var shape = WebShapes.Selected(Application);
                if (_editing != null && (shape == null || !SameShape(shape, _editing))) Deactivate();
                if (shape != null) CheckDuplicate(shape);
                InvalidateRibbon();
            });
        }

        private void OnBeforeDoubleClick(PowerPoint.Selection sel, ref bool cancel)
        {
            try
            {
                var shape = WebShapes.Selected(Application);
                if (shape == null) return;
                cancel = true;
                UiThread.Post(() => Activate());
            }
            catch (Exception ex) { Log.Error("Double-click handler", ex); }
        }

        private void OnWindowDeactivate(PowerPoint.Presentation pres, PowerPoint.DocumentWindow wn)
        {
            // Switching to another window: keep things simple and predictable.
            Guard("WindowDeactivate", () => { if (_editing != null) Deactivate(); });
        }

        private void OnPresentationClose(PowerPoint.Presentation pres)
        {
            Guard("PresentationClose", () =>
            {
                if (_editing != null) Deactivate();
                foreach (var key in _knownOwners.Where(k => k.Value.StartsWith(SafeName(pres) + "|")).Select(k => k.Key).ToList())
                    _knownOwners.Remove(key);
                ReleaseComReferences();
            });
        }

        private void OnBeforeSave(PowerPoint.Presentation pres, ref bool cancel)
        {
            try { FixDuplicateIds(pres); EnsurePackages(pres); }
            catch (Exception ex) { Log.Error("Before-save check", ex); }
        }

        private void OnAfterOpen(PowerPoint.Presentation pres)
        {
            Guard("AfterPresentationOpen", () => FixDuplicateIds(pres));
        }

        private void Guard(string what, Action a)
        {
            try { a(); }
            catch (Exception ex) { Log.Error(what + " handler failed", ex); }
        }

        // ---- identifiers --------------------------------------------------------------------

        private static string SafeName(PowerPoint.Presentation p) { try { return p.FullName; } catch { return "?"; } }

        private static string OwnerKey(PowerPoint.Presentation p, WebShapeInfo i) => SafeName(p) + "|" + i.SlideId + ":" + i.ShapeId;

        /// <summary>Copies made by copy/paste or Duplicate Slide carry the same id: give each copy its own.</summary>
        public int FixDuplicateIds(PowerPoint.Presentation pres)
        {
            var all = WebShapes.InPresentation(pres);
            var fix = IdGenerator.PositionsNeedingNewId(all.Select(i => i.Config.Id).ToList());
            foreach (int index in fix)
            {
                string id = IdGenerator.NewId();
                WebShapes.SetId(all[index].Shape, id);
                all[index].Config.Id = id;
                Log.Info("Assigned a new id to a copied web page object.");
            }
            foreach (var i in all) _knownOwners[i.Config.Id] = OwnerKey(pres, i);
            return fix.Count;
        }

        private void CheckDuplicate(PowerPoint.Shape shape)
        {
            try
            {
                var slide = WebShapes.SlideOf(shape);
                var pres = WebShapes.PresentationOf(slide);
                var cfg = WebShapes.Read(shape);
                if (cfg == null || pres == null) return;
                var info = new WebShapeInfo { SlideId = slide.SlideID, ShapeId = shape.Id, Config = cfg };
                string me = OwnerKey(pres, info);
                string owner;
                if (IdGenerator.IsValid(cfg.Id) && (!_knownOwners.TryGetValue(cfg.Id, out owner) || owner == me))
                {
                    _knownOwners[cfg.Id] = me;
                    return;
                }
                // Another object (here or in another presentation) owns this id: this one is a copy.
                FixDuplicateIds(pres);
                EnsurePackages(pres);
            }
            catch (Exception ex) { Log.Warn("Duplicate check: " + ex.Message); }
        }

        private void EnsurePackages(PowerPoint.Presentation pres)
        {
            foreach (var i in WebShapes.InPresentation(pres).Where(x => !string.IsNullOrEmpty(x.Config.PackageId)))
                PackageStore.EnsureEmbedded(pres, i.Config.PackageId, i.Config.LocalEntry, i.Config.Describe());
        }

        // ---- trust --------------------------------------------------------------------------

        private bool IsTrusted(string key) => key == null || _sessionTrusted.Contains(key) || TrustStore.IsTrusted(SettingsStore.Current, key);

        /// <summary>Asks before loading content from sources this user has not approved. Returns the denied keys.</summary>
        private HashSet<string> AskTrustForPresentation(PowerPoint.Presentation pres, IntPtr ownerHwnd)
        {
            var denied = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var keys = WebShapes.InPresentation(pres)
                .Select(i => TrustStore.KeyFor(i.Config)).Where(k => k != null && !IsTrusted(k))
                .Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (keys.Count == 0) return denied;
            var decision = TrustDialog.Ask(new Win32Owner(ownerHwnd), keys);
            ApplyTrustDecision(decision, keys, denied);
            return denied;
        }

        private bool EnsureTrusted(WebPageConfig cfg)
        {
            string key = TrustStore.KeyFor(cfg);
            if (IsTrusted(key)) return true;
            var denied = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            ApplyTrustDecision(TrustDialog.Ask(MainOwner, new List<string> { key }), new List<string> { key }, denied);
            return denied.Count == 0;
        }

        private void ApplyTrustDecision(TrustDecision decision, List<string> keys, HashSet<string> denied)
        {
            if (decision == TrustDecision.AllowAlways)
            {
                var s = SettingsStore.Current;
                foreach (var k in keys) TrustStore.Trust(s, k);
                SettingsStore.Save(s);
            }
            else if (decision == TrustDecision.AllowOnce)
            {
                foreach (var k in keys) _sessionTrusted.Add(k);
            }
            else
            {
                foreach (var k in keys) denied.Add(k);
            }
        }

        private static void TrustBecauseUserInserted(WebPageConfig cfg)
        {
            var s = SettingsStore.Current;
            if (TrustStore.Trust(s, TrustStore.KeyFor(cfg))) SettingsStore.Save(s);
        }

        // ---- local sites --------------------------------------------------------------------

        public LocalSite ResolveSite(PowerPoint.Presentation pres, WebPageConfig cfg)
        {
            if (!cfg.IsLocal) return null;
            // Prefer the original folder (live edits show up); fall back to the embedded copy.
            var direct = LocalSiteService.Resolve(cfg);
            if (direct.Ok) return direct;
            if (!string.IsNullOrEmpty(cfg.PackageId))
            {
                string folder = PackageStore.ResolveFolder(pres, cfg.PackageId);
                if (folder != null)
                {
                    var packaged = LocalSiteService.Resolve(cfg, folder);
                    if (packaged.Ok) return packaged;
                }
            }
            return direct;
        }

        // ---- ribbon state -------------------------------------------------------------------

        public bool HasEditableSlide => WebShapes.ActiveSlide(Application) != null;
        public bool HasSelection => WebShapes.Selected(Application) != null;
        public bool IsEditingActive => _editing != null;
        public bool SelectedIsMuted { get { var c = SelectedConfig(); return c != null && c.StartMuted; } }

        private WebPageConfig SelectedConfig()
        {
            var s = WebShapes.Selected(Application);
            return s == null ? null : WebShapes.Read(s);
        }

        private static bool SameShape(PowerPoint.Shape s, EditingSession e)
        {
            try { return s.Id == e.ShapeId && WebShapes.SlideOf(s)?.SlideID == e.SlideId; } catch { return false; }
        }

        private IWin32Window MainOwner => new Win32Owner(SafeMainHwnd());
        private IntPtr SafeMainHwnd() { try { return new IntPtr(Application.HWND); } catch { return IntPtr.Zero; } }

        // ---- commands -----------------------------------------------------------------------

        public void InsertWebPage() => InsertCommon(InsertMode.Url);
        public void InsertLocalWebsite() => InsertCommon(InsertMode.Local);

        private void InsertCommon(InsertMode mode)
        {
            var slide = WebShapes.ActiveSlide(Application);
            if (slide == null)
            {
                MessageBox.Show(MainOwner, "Select a slide in Normal view first, then insert the web page.", "LiveWeb Presenter", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }
            Deactivate();
            var pres = WebShapes.PresentationOf(slide);
            var target = LayoutMath.DefaultSize(pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight);
            using (var dlg = new InsertDialog(mode, null, target.Width))
            {
                if (dlg.ShowDialog(MainOwner) != DialogResult.OK) return;
                var cfg = dlg.Result;
                cfg.Id = IdGenerator.NewId();
                if (!FinishLocal(pres, cfg, dlg)) return;
                var shape = CreateShape(slide, cfg, dlg.PreviewPath, target);
                TrustBecauseUserInserted(cfg);
                shape.Select();
            }
            InvalidateRibbon();
        }

        /// <summary>Embeds the local site when requested. Returns false to abort.</summary>
        private bool FinishLocal(PowerPoint.Presentation pres, WebPageConfig cfg, InsertDialog dlg)
        {
            if (!cfg.IsLocal) return true;
            if (!dlg.EmbedLocalSite) { cfg.PackageId = null; return true; }
            try
            {
                Cursor.Current = Cursors.WaitCursor;
                string folder = cfg.Kind == SourceKind.LocalFile ? Path.GetDirectoryName(cfg.LocalPath) : cfg.LocalPath;
                string entry = cfg.Kind == SourceKind.LocalFile ? Path.GetFileName(cfg.LocalPath) : cfg.LocalEntry;
                cfg.PackageId = PackageStore.Embed(pres, folder, entry, cfg.Describe());
                return true;
            }
            catch (PackageTooLargeException ex)
            {
                var r = MessageBox.Show(MainOwner, ex.Message + "\n\nInsert it as a link to the folder instead? (It will only work on computers that have the folder.)",
                    "LiveWeb Presenter", MessageBoxButtons.YesNo, MessageBoxIcon.Warning);
                cfg.PackageId = null;
                return r == DialogResult.Yes;
            }
            catch (Exception ex)
            {
                Log.Error("Embedding failed", ex);
                MessageBox.Show(MainOwner, "The website could not be embedded: " + ex.Message, "LiveWeb Presenter", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                cfg.PackageId = null;
                return true;
            }
            finally { Cursor.Current = Cursors.Default; }
        }

        public PowerPoint.Shape CreateShape(PowerPoint.Slide slide, WebPageConfig cfg, string previewPath, PointRect rect)
        {
            var shape = slide.Shapes.AddShape(Office.MsoAutoShapeType.msoShapeRectangle, (float)rect.Left, (float)rect.Top, (float)rect.Width, (float)rect.Height);
            try { shape.Line.Visible = Office.MsoTriState.msoFalse; } catch { }
            try { shape.Shadow.Visible = Office.MsoTriState.msoFalse; } catch { }
            try { shape.LockAspectRatio = Office.MsoTriState.msoFalse; } catch { }
            WebShapes.Write(shape, cfg);
            PreviewImages.Apply(shape, cfg, previewPath);
            WebShapes.ApplyDescriptiveProperties(shape, cfg);
            var pres = WebShapes.PresentationOf(slide);
            if (pres != null) _knownOwners[cfg.Id] = OwnerKey(pres, new WebShapeInfo { SlideId = slide.SlideID, ShapeId = shape.Id });
            Log.Info("Inserted web page object " + cfg.Id + " (" + cfg.Kind + ")");
            return shape;
        }

        public void EditSelected() => EditOrReplace(false);
        public void ReplaceSelected() => EditOrReplace(true);

        private void EditOrReplace(bool replace)
        {
            var shape = WebShapes.Selected(Application);
            if (shape == null) return;
            var cfg = WebShapes.Read(shape);
            bool wasActive = _editing != null;
            Deactivate();
            var pres = WebShapes.PresentationOf(WebShapes.SlideOf(shape));
            var mode = replace ? InsertMode.Replace : (cfg.IsLocal ? InsertMode.EditLocal : InsertMode.Edit);
            using (var dlg = new InsertDialog(mode, cfg, cfg.FitToSlide ? pres.PageSetup.SlideWidth : shape.Width))
            {
                if (dlg.ShowDialog(MainOwner) != DialogResult.OK) { if (wasActive) Activate(); return; }
                var updated = dlg.Result;
                updated.Id = cfg.Id;
                if (updated.IsLocal && (!FinishLocal(pres, updated, dlg))) return;
                WebShapes.Write(shape, updated);
                WebShapes.ApplyDescriptiveProperties(shape, updated);
                if (dlg.PreviewPath != null || SourceDiffers(cfg, updated)) PreviewImages.Apply(shape, updated, dlg.PreviewPath);
                TrustBecauseUserInserted(updated);
            }
            InvalidateRibbon();
            if (wasActive) Activate();
        }

        private static bool SourceDiffers(WebPageConfig a, WebPageConfig b) =>
            a.Kind != b.Kind || a.Url != b.Url || a.LocalPath != b.LocalPath || a.PackageId != b.PackageId;

        public void RemoveSelected()
        {
            var shape = WebShapes.Selected(Application);
            if (shape == null) return;
            Deactivate();
            shape.Delete(); // undoable with Ctrl+Z like any other shape
            InvalidateRibbon();
        }

        public void Refresh()
        {
            if (_editing != null) { _editing.Surface.Reload(false); return; }
            var _ = CapturePreviewAsync();
        }

        public void ReloadPage()
        {
            if (_editing != null) { _editing.Surface.Reload(true); return; }
            Activate();
        }

        public void Activate()
        {
            var shape = WebShapes.Selected(Application);
            if (shape == null) return;
            if (_editing != null && SameShape(shape, _editing)) { _editing.Surface.FocusPage(); return; }
            Deactivate();
            var cfg = WebShapes.Read(shape);
            if (cfg == null || !EnsureTrusted(cfg)) return;
            if (Math.Abs(shape.Rotation) > 0.01)
                Log.Info("Rotated web page object: the live page is shown upright within its bounds.");
            var pres = WebShapes.PresentationOf(WebShapes.SlideOf(shape));
            var session = new EditingSession(this, shape, cfg, Application.ActiveWindow, ResolveSite(pres, cfg));
            _editing = session;
            if (!session.Start())
            {
                if (_editing == session) _editing = null;
                session.Dispose();
            }
            InvalidateRibbon();
        }

        public void Deactivate()
        {
            if (_editing == null) return;
            var e = _editing;
            _editing = null;
            e.Dispose();
            InvalidateRibbon();
        }

        public async Task<bool> CapturePreviewAsync()
        {
            var shape = WebShapes.Selected(Application);
            if (shape == null) return false;
            bool activatedHere = false;
            if (_editing == null || !SameShape(shape, _editing))
            {
                Activate();
                activatedHere = true;
            }
            var session = _editing;
            if (session == null) return false;
            try
            {
                if (!session.Surface.IsLoaded)
                {
                    var tcs = new TaskCompletionSource<bool>();
                    EventHandler done = (s, e) => tcs.TrySetResult(true);
                    session.Surface.LoadFinished += done;
                    await Task.WhenAny(tcs.Task, Task.Delay(TimeSpan.FromSeconds(session.Config.LoadTimeoutSeconds + 2)));
                    session.Surface.LoadFinished -= done;
                }
                if (!session.Surface.IsLoaded)
                {
                    session.Surface.ShowToast("The page didn't load, so the preview was not updated.");
                    return false;
                }
                await Task.Delay(1200); // let animations and web fonts settle
                if (_editing != session) return false;
                string path = Path.Combine(AppPaths.Temp, "capture-" + Guid.NewGuid().ToString("N") + ".png");
                if (!await session.Surface.CapturePreviewAsync(path)) return false;
                PreviewImages.Apply(session.Shape, session.Config, path);
                session.Surface.ShowToast("Preview updated.");
                Log.Info("Preview captured for " + session.Config.Id);
                return true;
            }
            catch (Exception ex) { Log.Error("Capture preview failed", ex); return false; }
            finally
            {
                if (activatedHere) { await Task.Delay(900); if (_editing == session) Deactivate(); }
            }
        }

        public void FitToSlide() => Resize((pres, s) => LayoutMath.FitToSlide(pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight));
        public void FitToWidth() => Resize((pres, s) => LayoutMath.FitToWidth(new PointRect(s.Left, s.Top, s.Width, s.Height), pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight));
        public void ResetSize() => Resize((pres, s) => LayoutMath.DefaultSize(pres.PageSetup.SlideWidth, pres.PageSetup.SlideHeight));

        private void Resize(Func<PowerPoint.Presentation, PowerPoint.Shape, PointRect> compute)
        {
            var shape = WebShapes.Selected(Application);
            if (shape == null) return;
            var pres = WebShapes.PresentationOf(WebShapes.SlideOf(shape));
            var r = compute(pres, shape);
            shape.LockAspectRatio = Office.MsoTriState.msoFalse;
            shape.Left = (float)r.Left; shape.Top = (float)r.Top; shape.Width = (float)r.Width; shape.Height = (float)r.Height;
            _editing?.Refresh();
        }

        public void ZoomIn() => ChangeConfig(c => c.ZoomPercent = LayoutMath.ZoomIn(c.ZoomPercent));
        public void ZoomOut() => ChangeConfig(c => c.ZoomPercent = LayoutMath.ZoomOut(c.ZoomPercent));
        public void ResetZoom() => ChangeConfig(c => c.ZoomPercent = 100);
        public void Mute() => ChangeConfig(c => c.StartMuted = true);
        public void Unmute() => ChangeConfig(c => { c.StartMuted = false; c.AllowAudio = true; });

        private void ChangeConfig(Action<WebPageConfig> change)
        {
            var shape = WebShapes.Selected(Application);
            if (shape == null) return;
            var cfg = WebShapes.Read(shape);
            change(cfg);
            cfg.Normalize();
            WebShapes.Write(shape, cfg);
            if (_editing != null && SameShape(shape, _editing))
            {
                _editing.Surface.UpdateConfig(cfg);
                _editing.Surface.ShowToast("Zoom " + cfg.ZoomPercent + "%" + (cfg.StartMuted ? " · muted" : ""));
            }
            InvalidateRibbon();
        }

        public void ShowSettings()
        {
            Deactivate();
            using (var dlg = new SettingsDialog()) dlg.ShowDialog(MainOwner);
        }

        public void ShowAbout()
        {
            using (var dlg = new AboutDialog(SafeVersion)) dlg.ShowDialog(MainOwner);
        }

        public void ShowHelp()
        {
            string dir = Path.GetDirectoryName(typeof(AddInController).Assembly.Location);
            foreach (var candidate in new[] { Path.Combine(dir, "Help", "UserGuide.html"), Path.Combine(dir, "docs", "USER_GUIDE.md") })
            {
                if (File.Exists(candidate)) { Process.Start(new ProcessStartInfo(candidate) { UseShellExecute = true }); return; }
            }
            MessageBox.Show(MainOwner, "The user guide was not found. Reinstall LiveWeb Presenter to restore it.", "LiveWeb Presenter");
        }

        // ---- automation / diagnostics -------------------------------------------------------

        public EditingSession Editing => _editing;
        public IEnumerable<SlideShowSession> Shows => _shows.Values;

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            try
            {
                var events = (PowerPoint.EApplication_Event)Application;
                events.SlideShowBegin -= OnSlideShowBegin;
                events.SlideShowNextSlide -= OnSlideShowNextSlide;
                events.SlideShowEnd -= OnSlideShowEnd;
                events.WindowSelectionChange -= OnSelectionChange;
                events.WindowBeforeDoubleClick -= OnBeforeDoubleClick;
                events.WindowDeactivate -= OnWindowDeactivate;
                events.PresentationClose -= OnPresentationClose;
                events.PresentationBeforeSave -= OnBeforeSave;
                events.AfterPresentationOpen -= OnAfterOpen;
            }
            catch (Exception ex) { Log.Warn("Unhooking events: " + ex.Message); }
            Deactivate();
            foreach (var s in _shows.Values.ToList()) s.Dispose();
            _shows.Clear();
            Log.Info("LiveWeb Presenter shut down.");
        }
    }

    internal sealed class Win32Owner : IWin32Window
    {
        public Win32Owner(IntPtr h) { Handle = h; }
        public IntPtr Handle { get; }
    }
}
