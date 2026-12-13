using System;
using System.Collections.Generic;
using System.Diagnostics;
using LiveWebPresenter.Models;

namespace LiveWebPresenter.Interop
{
    /// <summary>Finds PowerPoint's native windows that browser surfaces attach to.</summary>
    internal static class WindowFinder
    {
        /// <summary>PowerPoint's slide editing pane window class.</summary>
        public const string SlidePaneClass = "paneClassDC";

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

        public static List<IntPtr> DescendantsOfClass(IntPtr parent, string className)
        {
            var list = new List<IntPtr>();
            NativeMethods.EnumChildWindows(parent, (h, l) =>
            {
                if (NativeMethods.IsWindowVisible(h) && NativeMethods.ClassNameOf(h) == className) list.Add(h);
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
            IntPtr best = IntPtr.Zero;
            long bestArea = 0;
            int cx = screenRect.X + screenRect.Width / 2, cy = screenRect.Y + screenRect.Height / 2;
            foreach (var top in ProcessTopLevelWindows())
            {
                foreach (var pane in DescendantsOfClass(top, SlidePaneClass))
                {
                    NativeMethods.RECT r;
                    if (!NativeMethods.GetWindowRect(pane, out r)) continue;
                    long ix = Math.Max(0, Math.Min(r.Right, screenRect.Right) - Math.Max(r.Left, screenRect.X));
                    long iy = Math.Max(0, Math.Min(r.Bottom, screenRect.Bottom) - Math.Max(r.Top, screenRect.Y));
                    long area = ix * iy;
                    bool containsCentre = cx >= r.Left && cx < r.Right && cy >= r.Top && cy < r.Bottom;
                    if (containsCentre) area += 1L << 40;
                    if (area > bestArea) { bestArea = area; best = pane; }
                }
            }
            return best;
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
            uint dpi = 0;
            try { dpi = NativeMethods.GetDpiForWindow(hwnd); } catch { }
            return $"0x{hwnd.ToInt64():X} {NativeMethods.ClassNameOf(hwnd)} [{r.Left},{r.Top} {r.Width}x{r.Height}] dpi={dpi}";
        }
    }
}
