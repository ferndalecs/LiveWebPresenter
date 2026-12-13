using System;
using System.Globalization;
using System.IO;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using LiveWebPresenter.Services;
using Microsoft.Web.WebView2.Core;

namespace LiveWebPresenter.Browser
{
    /// <summary>
    /// Takes the preview picture of a page. The visible part of the page is re-rendered by Chromium at a
    /// higher scale (crisp text and graphics, not an enlarged bitmap), so the picture stays sharp when
    /// PowerPoint stretches it over a large shape, at high editing zoom or on a projector. Falls back to
    /// a normal viewport capture when the high-resolution path is unavailable.
    /// </summary>
    internal static class PreviewCapture
    {
        /// <summary>Target picture width in pixels (sharp at full-slide size on 4K displays after PowerPoint's 220 ppi compression).</summary>
        public const int TargetWidth = 2400;

        private static readonly Regex Number = new Regex(@"""(\w+)""\s*:\s*(-?[0-9.eE+-]+)", RegexOptions.Compiled);
        private static readonly Regex Data = new Regex(@"""data""\s*:\s*""([^""]+)""", RegexOptions.Compiled);

        /// <param name="rasterizationScale">The WebView2 controller's rasterization scale (display scaling, e.g. 1.25).</param>
        public static async Task<bool> CaptureAsync(CoreWebView2 core, string pngPath, double rasterizationScale)
        {
            try
            {
                // ExecuteScriptAsync returns JSON; our script returns a JSON string, so unwrap it first.
                string raw = await core.ExecuteScriptAsync(
                    "JSON.stringify({x: scrollX, y: scrollY, w: document.documentElement.clientWidth || innerWidth, h: document.documentElement.clientHeight || innerHeight})");
                string metrics = JsonUtil.Deserialize<string>(raw) ?? "";
                double x = 0, y = 0, w = 0, h = 0;
                double raster = rasterizationScale > 0 ? rasterizationScale : 1.0;
                foreach (Match m in Number.Matches(metrics))
                {
                    double v = double.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
                    switch (m.Groups[1].Value) { case "x": x = v; break; case "y": y = v; break; case "w": w = v; break; case "h": h = v; break; }
                }
                if (w < 1 || h < 1) throw new InvalidOperationException("page size unavailable");

                // The screenshot comes out at CSS size x scale x rasterization scale (display scaling; browser
                // zoom is not included). Verified at 125% scaling: scale s gave w x s x 1.25 pixels.
                double scale = Math.Max(1.0 / raster, Math.Min(4.0, TargetWidth / (w * raster)));
                string args = string.Format(CultureInfo.InvariantCulture,
                    "{{\"format\":\"png\",\"fromSurface\":true,\"captureBeyondViewport\":false,\"clip\":{{\"x\":{0},\"y\":{1},\"width\":{2},\"height\":{3},\"scale\":{4}}}}}",
                    x, y, w, h, scale);
                string result = await core.CallDevToolsProtocolMethodAsync("Page.captureScreenshot", args);
                var data = Data.Match(result);
                if (!data.Success) throw new InvalidOperationException("no image returned");
                File.WriteAllBytes(pngPath, Convert.FromBase64String(data.Groups[1].Value));
                Log.Info($"High-resolution preview: {w:0}x{h:0} CSS px at scale {scale:0.##}");
                return true;
            }
            catch (Exception ex)
            {
                Log.Warn("High-resolution capture unavailable (" + ex.Message + "); using a normal capture.");
                using (var fs = new FileStream(pngPath, FileMode.Create, FileAccess.Write))
                    await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png, fs);
                return new FileInfo(pngPath).Length > 0;
            }
        }
    }
}
