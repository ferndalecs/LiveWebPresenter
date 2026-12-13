using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using LiveWebPresenter.Models;

namespace LiveWebPresenter.Interop
{
    /// <summary>Finds PowerPoint's native windows that browser surfaces attach to.</summary>
    internal static class WindowFinder
    {
        /// <summary>
        /// Window classes PowerPoint uses for the slide editing area. Older builds draw the slide in a
        /// "paneClassDC" child; PowerPoint 2021 (16.0.14334, verified) uses the "mdiClass" document window.
        /// </summary>
        public static readonly string[] SlidePaneClasses = { "paneClassDC", "mdiClass" };

        public static List<IntPtr> ProcessTopLevelWindows()
        {
            var list = new List<IntPtr>();
            uint pid = (uint)Process.GetCurrentProcess().Id;
            NativeMethods.EnumWindows((h, l) =>
            {
                uint p;
                NativeMethods.GetWindowThreadProcessId(h, out p);
                if (p == pid && NativeMethods.IsWindowVisible(h)) list.Add(h);
                return true;
            }, IntPtr.Zero);
            return list;
        }

        public static List<IntPtr> DescendantsOfClass(IntPtr parent, params string[] classNames)
        {
            var list = new List<IntPtr>();
            NativeMethods.EnumChildWindows(parent, (h, l) =>
            {
                if (NativeMethods.IsWindowVisible(h) && Array.IndexOf(classNames, NativeMethods.ClassNameOf(h)) >= 0) list.Add(h);
                return true;
            }, IntPtr.Zero);
            return list;
        }

        /// <summary>
        /// The slide editing pane that best covers the given screen rectangle (where PowerPoint draws
        /// the shape). Z-order independent, so our own overlays don't confuse it.
        /// </summary>
        public static IntPtr FindSlidePane(PixelRect screenRect)
        {
            // Prefer the window that contains the shape's centre and overlaps it most; among equals,
            // the smallest (innermost) one, so a real slide pane wins over an enclosing document window.
            IntPtr best = IntPtr.Zero;
            long bestScore = 0, bestSize = long.MaxValue;
            int cx = screenRect.X + screenRect.Width / 2, cy = screenRect.Y + screenRect.Height / 2;
            foreach (var top in ProcessTopLevelWindows())
            {
                if (NativeMethods.ClassNameOf(top) != "PPTFrameClass") continue;
                foreach (var pane in DescendantsOfClass(top, SlidePaneClasses))
                {
                    NativeMethods.RECT r;
                    if (!NativeMethods.GetWindowRect(pane, out r)) continue;
                    long ix = Math.Max(0, Math.Min(r.Right, screenRect.Right) - Math.Max(r.Left, screenRect.X));
                    long iy = Math.Max(0, Math.Min(r.Bottom, screenRect.Bottom) - Math.Max(r.Top, screenRect.Y));
                    long score = ix * iy;
                    if (score == 0) continue;
                    bool containsCentre = cx >= r.Left && cx < r.Right && cy >= r.Top && cy < r.Bottom;
                    if (containsCentre) score += 1L << 40;
                    long size = (long)r.Width * r.Height;
                    if (score > bestScore || (score == bestScore && size < bestSize)) { bestScore = score; bestSize = size; best = pane; }
                }
            }
            return best;
        }

        /// <summary>
        /// The part of a slide show window PowerPoint uses for the slide. In a windowed show
        /// ("browsed by an individual") PowerPoint reserves room for its own vertical scrollbar (an
        /// Office-drawn "NUIScrollbar" child that reports zero width) and centres the slide in what
        /// remains. Full-screen shows have no scrollbar. Verified in PowerPoint 2021 at 125% scaling.
        /// </summary>
        public static PixelRect SlideShowArea(IntPtr showHwnd)
        {
            var client = ClientRect(showHwnd);
            uint dpi = 96;
            try { dpi = NativeMethods.GetDpiForWindow(showHwnd); } catch { }
            if (dpi == 0) dpi = 96;
            int vertical = 0, horizontal = 0;
            NativeMethods.EnumChildWindows(showHwnd, (h, l) =>
            {
                if (!NativeMethods.IsWindowVisible(h) || NativeMethods.ClassNameOf(h) != "NUIScrollbar") return true;
                var sb = new StringBuilder(32);
                NativeMethods.GetWindowText(h, sb, sb.Capacity);
                NativeMethods.RECT r;
                NativeMethods.GetWindowRect(h, out r);
                int metric;
                try { metric = NativeMethods.GetSystemMetricsForDpi(sb.ToString() == "Horizontal" ? NativeMethods.SM_CYHSCROLL : NativeMethods.SM_CXVSCROLL, dpi); }
                catch { metric = (int)Math.Round(17 * dpi / 96.0); }
                if (sb.ToString() == "Horizontal") horizontal = Math.Max(Math.Max(horizontal, r.Height), metric);
                else vertical = Math.Max(Math.Max(vertical, r.Width), metric);
                return true;
            }, IntPtr.Zero);
            return new PixelRect(0, 0, Math.Max(1, client.Width - vertical), Math.Max(1, client.Height - horizontal));
        }

        public static PixelRect ClientRect(IntPtr hwnd)
        {
            NativeMethods.RECT r;
            return NativeMethods.GetClientRect(hwnd, out r) ? new PixelRect(0, 0, r.Width, r.Height) : new PixelRect();
        }

        public static PixelRect ScreenToClient(IntPtr hwnd, PixelRect screen)
        {
            var p = new NativeMethods.POINT(screen.X, screen.Y);
            NativeMethods.ScreenToClient(hwnd, ref p);
            return new PixelRect(p.X, p.Y, screen.Width, screen.Height);
        }

        public static string Describe(IntPtr hwnd)
        {
            if (hwnd == IntPtr.Zero) return "0";
            NativeMethods.RECT r;
            NativeMethods.GetWindowRect(hwnd, out r);
            uint dpi = 0; int awareness = -1;
            try { dpi = NativeMethods.GetDpiForWindow(hwnd); awareness = NativeMethods.GetAwarenessFromDpiAwarenessContext(NativeMethods.GetWindowDpiAwarenessContext(hwnd)); } catch { }
            return $"0x{hwnd.ToInt64():X} {NativeMethods.ClassNameOf(hwnd)} [{r.Left},{r.Top} {r.Width}x{r.Height}] dpi={dpi} windowAwareness={awareness}";
        }
    }
}
