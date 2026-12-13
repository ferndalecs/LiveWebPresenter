using System;
using LiveWebPresenter.Models;

namespace LiveWebPresenter.Services
{
    /// <summary>Geometry shared by the editing and slide show overlays. Pure functions; unit tested.</summary>
    public static class LayoutMath
    {
        /// <summary>CSS pixels per PowerPoint point at 100% zoom (96 / 72).</summary>
        public const double CssPxPerPoint = 96.0 / 72.0;
        public const double MinZoomFactor = 0.25;
        public const double MaxZoomFactor = 5.0;

        private static readonly int[] ZoomSteps = { 25, 33, 50, 67, 75, 80, 90, 100, 110, 125, 150, 175, 200, 250, 300, 400, 500 };

        /// <summary>
        /// Slide show: PowerPoint scales the slide to fit the window and centres it (letterbox).
        /// Maps a shape on the slide to pixels relative to the window's client area.
        /// </summary>
        public static PixelRect MapToLetterboxedSlide(int clientWidth, int clientHeight, double slideWidthPts, double slideHeightPts, PointRect shape)
        {
            if (clientWidth <= 0 || clientHeight <= 0 || slideWidthPts <= 0 || slideHeightPts <= 0) return new PixelRect();
            double scale = Math.Min(clientWidth / slideWidthPts, clientHeight / slideHeightPts);
            double offX = (clientWidth - slideWidthPts * scale) / 2.0;
            double offY = (clientHeight - slideHeightPts * scale) / 2.0;
            return FromEdges(offX + shape.Left * scale, offY + shape.Top * scale,
                             offX + (shape.Left + shape.Width) * scale, offY + (shape.Top + shape.Height) * scale);
        }

        /// <summary>Builds a rectangle from floating point edges, rounding each edge so neighbours don't gap.</summary>
        public static PixelRect FromEdges(double left, double top, double right, double bottom)
        {
            int x0 = (int)Math.Round(left), y0 = (int)Math.Round(top), x1 = (int)Math.Round(right), y1 = (int)Math.Round(bottom);
            return new PixelRect(x0, y0, Math.Max(0, x1 - x0), Math.Max(0, y1 - y0));
        }

        /// <summary>
        /// The browser zoom factor to apply. With "scale with slide" the page lays out as if the shape
        /// were shown at 100% (shape width in points → CSS pixels), then is scaled to the actual size,
        /// so it looks the same in editing view, on a laptop and on a 4K projector.
        /// </summary>
        public static double EffectiveZoom(int pixelWidth, double shapeWidthPts, double rasterizationScale, int zoomPercent, bool scaleWithSlide)
        {
            double user = Clamp(zoomPercent / 100.0);
            if (!scaleWithSlide || pixelWidth <= 0 || shapeWidthPts <= 0) return user;
            if (rasterizationScale <= 0) rasterizationScale = 1.0;
            double cssWidth = shapeWidthPts * CssPxPerPoint;
            return Clamp(pixelWidth / (rasterizationScale * cssWidth) * user);
        }

        public static double Clamp(double factor) => Math.Max(MinZoomFactor, Math.Min(MaxZoomFactor, factor));

        public static PointRect FitToSlide(double slideW, double slideH) => new PointRect(0, 0, slideW, slideH);

        /// <summary>Full slide width, keeping the object's aspect ratio (limited to the slide height), centred vertically.</summary>
        public static PointRect FitToWidth(PointRect current, double slideW, double slideH)
        {
            double aspect = current.Width > 0 && current.Height > 0 ? current.Height / current.Width : 9.0 / 16.0;
            double h = Math.Min(slideH, slideW * aspect);
            return new PointRect(0, (slideH - h) / 2.0, slideW, h);
        }

        /// <summary>Default insert size: 16:9, 80% of the slide, centred.</summary>
        public static PointRect DefaultSize(double slideW, double slideH)
        {
            double w = slideW * 0.8, h = w * 9.0 / 16.0;
            if (h > slideH * 0.8) { h = slideH * 0.8; w = h * 16.0 / 9.0; }
            return new PointRect((slideW - w) / 2.0, (slideH - h) / 2.0, w, h);
        }

        public static int ZoomIn(int current)
        {
            foreach (int s in ZoomSteps) if (s > current) return s;
            return ZoomSteps[ZoomSteps.Length - 1];
        }

        public static int ZoomOut(int current)
        {
            for (int i = ZoomSteps.Length - 1; i >= 0; i--) if (ZoomSteps[i] < current) return ZoomSteps[i];
            return ZoomSteps[0];
        }
    }
}
