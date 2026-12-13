using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Reflection;
using LiveWebPresenter.Models;
using LiveWebPresenter.Services;
using LiveWebPresenter.UI;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace LiveWebPresenter.AddIn
{
    /// <summary>Preview pictures: shape fills, the per-user cache, and placeholders.</summary>
    internal static class PreviewImages
    {
        public static string CachePath(string id) => Path.Combine(AppPaths.Previews, id + ".png");

        /// <summary>Puts the picture into the shape (picture fill) and remembers a copy for loading screens.</summary>
        public static void Apply(PowerPoint.Shape shape, WebPageConfig cfg, string pngPath)
        {
            if (string.IsNullOrEmpty(pngPath) || !File.Exists(pngPath)) pngPath = CreatePlaceholder(cfg);
            shape.Fill.Visible = Office.MsoTriState.msoTrue;
            shape.Fill.UserPicture(pngPath);
            try { File.Copy(pngPath, CachePath(cfg.Id), true); } catch (Exception ex) { Log.Warn("Preview cache: " + ex.Message); }
        }

        /// <summary>The preview as an in-memory image (cache first, otherwise exported from the shape).</summary>
        public static Image Load(PowerPoint.Shape shape, string id)
        {
            try
            {
                string cached = CachePath(id);
                if (!File.Exists(cached) && shape != null) Export(shape, cached);
                if (!File.Exists(cached)) return null;
                return Image.FromStream(new MemoryStream(File.ReadAllBytes(cached)));
            }
            catch (Exception ex) { Log.Warn("Loading preview failed: " + ex.Message); return null; }
        }

        /// <summary>Shape.Export is a hidden but long-standing PowerPoint method (PNG = 2).</summary>
        public static bool Export(PowerPoint.Shape shape, string path)
        {
            try
            {
                shape.GetType().InvokeMember("Export", BindingFlags.InvokeMethod, null, shape, new object[] { path, 2 });
                return File.Exists(path);
            }
            catch (Exception ex) { Log.Info("Shape export unavailable: " + ex.Message); return false; }
        }

        /// <summary>A clear "live web page" card, used when no screenshot could be taken.</summary>
        public static string CreatePlaceholder(WebPageConfig cfg)
        {
            string path = Path.Combine(AppPaths.Temp, "placeholder-" + Guid.NewGuid().ToString("N") + ".png");
            const int w = 1280, h = 720;
            using (var bmp = new Bitmap(w, h, PixelFormat.Format32bppArgb))
            using (var g = Graphics.FromImage(bmp))
            {
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = System.Drawing.Text.TextRenderingHint.AntiAliasGridFit;
                using (var bg = new LinearGradientBrush(new Rectangle(0, 0, w, h), Color.FromArgb(0xF7, 0xF7, 0xF7), Color.FromArgb(0xE9, 0xE9, 0xE9), 90f))
                    g.FillRectangle(bg, 0, 0, w, h);
                using (var bar = new SolidBrush(Color.FromArgb(0xE1, 0xE1, 0xE1))) g.FillRectangle(bar, 0, 0, w, 56);
                using (var dot = new SolidBrush(Color.FromArgb(0xC4, 0xC4, 0xC4)))
                    for (int i = 0; i < 3; i++) g.FillEllipse(dot, 24 + i * 28, 20, 16, 16);
                using (var pill = new SolidBrush(Color.White)) g.FillRectangle(pill, 120, 14, w - 160, 28);
                using (var accent = new SolidBrush(Theme.Accent)) g.FillEllipse(accent, w / 2 - 70, 190, 140, 140);
                using (var globe = Theme.IconFont(54f))
                using (var white = new SolidBrush(Color.White))
                {
                    var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
                    g.DrawString(Theme.GlyphGlobe, globe, white, new RectangleF(w / 2 - 70, 190, 140, 140), sf);
                }
                var center = new StringFormat { Alignment = StringAlignment.Center, Trimming = StringTrimming.EllipsisCharacter };
                using (var title = new Font("Segoe UI Semibold", 40f, GraphicsUnit.Pixel))
                using (var sub = new Font("Segoe UI", 26f, GraphicsUnit.Pixel))
                using (var url = new Font("Segoe UI", 18f, GraphicsUnit.Pixel))
                using (var dark = new SolidBrush(Color.FromArgb(0x24, 0x24, 0x24)))
                using (var grey = new SolidBrush(Color.FromArgb(0x5C, 0x5C, 0x5C)))
                {
                    g.DrawString(cfg.Describe(), title, dark, new RectangleF(60, 370, w - 120, 60), center);
                    g.DrawString("Live web page — shown live during the slide show with LiveWeb Presenter", sub, grey, new RectangleF(60, 440, w - 120, 40), center);
                    string address = cfg.IsLocal ? "Local website" : Security.UrlRedactor.Redact(cfg.Url);
                    g.DrawString(address, url, grey, new RectangleF(130, 18, w - 180, 24), new StringFormat { Trimming = StringTrimming.EllipsisCharacter });
                }
                bmp.Save(path, ImageFormat.Png);
            }
            return path;
        }
    }
}
