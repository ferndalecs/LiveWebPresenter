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
    /// Takes the preview picture of a page at high resolution. The page's device pixel ratio is raised
    /// temporarily (DevTools Emulation.setDeviceMetricsOverride, size unchanged), so Chromium re-renders
    /// text, images and scrollbars at that density with the same layout; then the viewport is captured
    /// and the override removed. This is how browser screenshot tools take "@2x" pictures.
    ///
    /// 1.0.1 used Page.captureScreenshot's clip.scale instead: on some pages (verified with a real school
    /// intranet) that enlarged the canvas but left the content at 1x in one corner, with oversized
    /// scrollbars. The result is now checked against an ordinary capture in the integration tests.
    /// Falls back to an ordinary viewport capture if anything goes wrong.
    /// </summary>
    internal static class PreviewCapture
    {
        /// <summary>Target picture width in pixels (sharp at full-slide size on large displays after PowerPoint's 220 ppi compression).</summary>
        public const int TargetWidth = 2400;

        private static readonly Regex Number = new Regex(@"""(\w+)""\s*:\s*(-?[0-9.eE+-]+)", RegexOptions.Compiled);
        private static readonly Regex Data = new Regex(@"""data""\s*:\s*""([^""]+)""", RegexOptions.Compiled);

        /// <param name="rasterizationScale">The WebView2 controller's rasterization scale (display scaling, e.g. 1.25).</param>
        public static async Task<bool> CaptureAsync(CoreWebView2 core, string pngPath, double rasterizationScale)
        {
            bool overridden = false;
            try
            {
                double raster = rasterizationScale > 0 ? rasterizationScale : 1.0;
                // innerWidth is in CSS px; devicePixelRatio = browser zoom x rasterization scale.
                string raw = await core.ExecuteScriptAsync("JSON.stringify({w: innerWidth, d: devicePixelRatio || 1})");
                string metrics = JsonUtil.Deserialize<string>(raw) ?? "";
                double w = 0, dpr = 1;
                foreach (Match m in Number.Matches(metrics))
                {
                    double v = double.Parse(m.Groups[2].Value, CultureInfo.InvariantCulture);
                    if (m.Groups[1].Value == "w") w = v; else if (m.Groups[1].Value == "d" && v > 0) dpr = v;
                }
                if (w < 1) throw new InvalidOperationException("page size unavailable");

                // The view is w x dpr / raster device-independent pixels wide; a screenshot at device scale
                // factor f is that many DIPs x f pixels wide. Never go below the current sharpness.
                double dipWidth = w * dpr / raster;
                double factor = Math.Max(raster, Math.Min(4.0, TargetWidth / dipWidth));

                await core.CallDevToolsProtocolMethodAsync("Emulation.setDeviceMetricsOverride",
                    string.Format(CultureInfo.InvariantCulture, "{{\"width\":0,\"height\":0,\"deviceScaleFactor\":{0},\"mobile\":false}}", factor));
                overridden = true;
                await Task.Delay(350); // let the page repaint at the new density (images, fonts, canvas)

                string result = await core.CallDevToolsProtocolMethodAsync("Page.captureScreenshot", "{\"format\":\"png\",\"fromSurface\":true}");
                var data = Data.Match(result);
                if (!data.Success) throw new InvalidOperationException("no image returned");
                File.WriteAllBytes(pngPath, Convert.FromBase64String(data.Groups[1].Value));
                Log.Info($"High-resolution preview: {dipWidth:0} DIP wide at device scale {factor:0.##}");
                return true;
            }
            catch (Exception ex)
            {
                Log.Warn("High-resolution capture unavailable (" + ex.Message + "); using a normal capture.");
                if (overridden) { await ClearOverride(core); overridden = false; }
                return await CaptureNativeAsync(core, pngPath);
            }
            finally
            {
                if (overridden) await ClearOverride(core);
            }
        }

        /// <summary>An ordinary capture at the view's own resolution.</summary>
        public static async Task<bool> CaptureNativeAsync(CoreWebView2 core, string pngPath)
        {
            using (var fs = new FileStream(pngPath, FileMode.Create, FileAccess.Write))
                await core.CapturePreviewAsync(CoreWebView2CapturePreviewImageFormat.Png, fs);
            return new FileInfo(pngPath).Length > 0;
        }

        private static async Task ClearOverride(CoreWebView2 core)
        {
            try { await core.CallDevToolsProtocolMethodAsync("Emulation.clearDeviceMetricsOverride", "{}"); }
            catch (Exception ex) { Log.Warn("Clearing device metrics override failed: " + ex.Message); }
        }
    }
}
