using System;
using System.Collections.Generic;
using LiveWebPresenter.Models;
using LiveWebPresenter.Services;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace LiveWebPresenter.Interop
{
    /// <summary>A web page object found on a slide: the shape plus its stored settings.</summary>
    internal sealed class WebShapeInfo
    {
        public PowerPoint.Shape Shape;
        public WebPageConfig Config;
        public int SlideId;
        public int ShapeId;
        public PointRect Bounds;
        public bool Visible;
        public float Rotation;
    }

    /// <summary>
    /// Reads and writes web page objects. Each object is an ordinary rectangle shape whose
    /// picture fill is the preview image, with settings kept in the shape's tags (they survive
    /// save, copy/paste, duplicate slide and moving slides between presentations).
    /// </summary>
    internal static class WebShapes
    {
        public const string TagMarker = "LIVEWEB";
        public const string TagId = "LIVEWEB_ID";
        public const string TagConfig = "LIVEWEB_CONFIG";
        public const string TagVersion = "LIVEWEB_VER";
        public const string NamePrefix = "LiveWeb: ";

        public static bool IsWebShape(PowerPoint.Shape s)
        {
            try { return s != null && s.Tags[TagMarker] == "1"; }
            catch (Exception) { return false; }
        }

        public static WebPageConfig Read(PowerPoint.Shape s)
        {
            try
            {
                if (!IsWebShape(s)) return null;
                var cfg = ConfigSerializer.FromJson(s.Tags[TagConfig]) ?? new WebPageConfig();
                cfg.Id = s.Tags[TagId];
                return cfg;
            }
            catch (Exception ex) { Log.Error("Reading web page settings failed", ex); return null; }
        }

        public static void Write(PowerPoint.Shape s, WebPageConfig cfg)
        {
            s.Tags.Add(TagMarker, "1");
            s.Tags.Add(TagId, cfg.Id);
            s.Tags.Add(TagConfig, ConfigSerializer.ToJson(cfg));
            s.Tags.Add(TagVersion, WebPageConfig.CurrentSchemaVersion.ToString());
        }

        public static void SetId(PowerPoint.Shape s, string id)
        {
            var cfg = Read(s);
            if (cfg == null) return;
            cfg.Id = id;
            Write(s, cfg);
        }

        /// <summary>Name, alternative text and click-through hyperlink so the slide still makes sense without the add-in.</summary>
        public static void ApplyDescriptiveProperties(PowerPoint.Shape s, WebPageConfig cfg)
        {
            try { s.Name = NamePrefix + Truncate(cfg.Describe(), 60) + " (" + cfg.Id.Substring(Math.Max(0, cfg.Id.Length - 6)) + ")"; } catch { }
            try
            {
                s.AlternativeText = cfg.IsLocal
                    ? "Live web page (local website: " + cfg.Describe() + "). Shown live with LiveWeb Presenter."
                    : "Live web page: " + cfg.Url + ". Shown live with LiveWeb Presenter; otherwise click to open in a browser.";
            }
            catch { }
            try
            {
                var action = s.ActionSettings[PowerPoint.PpMouseActivation.ppMouseClick];
                if (!cfg.IsLocal && Security.UrlSafety.IsSafeForExternalBrowser(cfg.Url))
                {
                    action.Action = PowerPoint.PpActionType.ppActionHyperlink;
                    action.Hyperlink.Address = cfg.Url;
                    action.Hyperlink.ScreenTip = "Open " + cfg.Describe() + " in a web browser";
                }
                else
                {
                    action.Action = PowerPoint.PpActionType.ppActionNone;
                }
            }
            catch (Exception ex) { Log.Warn("Could not set fallback hyperlink: " + ex.Message); }
        }

        /// <summary>Every web page object on a slide, including those inside groups.</summary>
        public static List<WebShapeInfo> OnSlide(PowerPoint.Slide slide)
        {
            var result = new List<WebShapeInfo>();
            if (slide == null) return result;
            int slideId;
            try { slideId = slide.SlideID; } catch { return result; }
            try
            {
                foreach (PowerPoint.Shape s in slide.Shapes) Collect(s, slideId, result);
            }
            catch (Exception ex) { Log.Error("Enumerating slide shapes failed", ex); }
            return result;
        }

        private static void Collect(PowerPoint.Shape s, int slideId, List<WebShapeInfo> result)
        {
            try
            {
                if (s.Type == Office.MsoShapeType.msoGroup)
                {
                    foreach (PowerPoint.Shape child in s.GroupItems) Collect(child, slideId, result);
                    return;
                }
                if (!IsWebShape(s)) return;
                var cfg = Read(s);
                if (cfg == null) return;
                result.Add(new WebShapeInfo
                {
                    Shape = s,
                    Config = cfg,
                    SlideId = slideId,
                    ShapeId = s.Id,
                    Bounds = new PointRect(s.Left, s.Top, s.Width, s.Height),
                    Visible = s.Visible == Office.MsoTriState.msoTrue,
                    Rotation = s.Rotation,
                });
            }
            catch (Exception ex) { Log.Warn("Skipping a shape: " + ex.Message); }
        }

        public static List<WebShapeInfo> InPresentation(PowerPoint.Presentation p)
        {
            var all = new List<WebShapeInfo>();
            try { foreach (PowerPoint.Slide slide in p.Slides) all.AddRange(OnSlide(slide)); }
            catch (Exception ex) { Log.Error("Enumerating presentation failed", ex); }
            return all;
        }

        /// <summary>The single selected web page object in the active window, or null.</summary>
        public static PowerPoint.Shape Selected(PowerPoint.Application app)
        {
            try
            {
                if (app.Windows.Count == 0) return null;
                var sel = app.ActiveWindow.Selection;
                if (sel.Type != PowerPoint.PpSelectionType.ppSelectionShapes && sel.Type != PowerPoint.PpSelectionType.ppSelectionText) return null;
                var range = sel.HasChildShapeRange ? sel.ChildShapeRange : sel.ShapeRange;
                if (range.Count != 1) return null;
                var s = range[1];
                return IsWebShape(s) ? s : null;
            }
            catch (Exception) { return null; }
        }

        /// <summary>The slide shown in the active editing window, or null (e.g. slide sorter, no window).</summary>
        public static PowerPoint.Slide ActiveSlide(PowerPoint.Application app)
        {
            try
            {
                if (app.Windows.Count == 0) return null;
                var w = app.ActiveWindow;
                var vt = w.ViewType;
                if (vt != PowerPoint.PpViewType.ppViewNormal && vt != PowerPoint.PpViewType.ppViewSlide) return null;
                return w.View.Slide as PowerPoint.Slide;
            }
            catch (Exception) { return null; }
        }

        /// <summary>The presentation a slide belongs to (Parent is late-bound, so avoid dynamic).</summary>
        public static PowerPoint.Presentation PresentationOf(PowerPoint.Slide slide)
        {
            try { object p = slide?.Parent; return p as PowerPoint.Presentation; }
            catch (Exception) { return null; }
        }

        public static PowerPoint.Slide SlideOf(PowerPoint.Shape s)
        {
            try
            {
                object parent = s.Parent;
                // Shapes inside a group have the group as parent.
                while (parent is PowerPoint.Shape ps) parent = ps.Parent;
                return parent as PowerPoint.Slide;
            }
            catch (Exception) { return null; }
        }

        private static string Truncate(string s, int n) => s == null ? "" : (s.Length <= n ? s : s.Substring(0, n - 1) + "…");
    }
}
