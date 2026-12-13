using System;

namespace LiveWebPresenter.Interop
{
    /// <summary>
    /// Temporarily switches the thread's DPI awareness to match a PowerPoint window, so that the
    /// child windows we create inside it use the same coordinate system (Windows refuses or
    /// mis-scales child windows whose DPI awareness differs from their parent).
    /// </summary>
    internal sealed class DpiScope : IDisposable
    {
        private readonly IntPtr _previous;
        private readonly bool _changed;

        private DpiScope(IntPtr context)
        {
            try
            {
                if (context != IntPtr.Zero)
                {
                    _previous = NativeMethods.SetThreadDpiAwarenessContext(context);
                    _changed = _previous != IntPtr.Zero;
                }
            }
            catch (EntryPointNotFoundException) { }
        }

        public static DpiScope MatchWindow(IntPtr hwnd)
        {
            IntPtr ctx = IntPtr.Zero;
            try { ctx = NativeMethods.GetWindowDpiAwarenessContext(hwnd); } catch (EntryPointNotFoundException) { }
            return new DpiScope(ctx);
        }

        public static string DescribeThread()
        {
            try { return "awareness=" + NativeMethods.GetAwarenessFromDpiAwarenessContext(NativeMethods.GetThreadDpiAwarenessContext()); }
            catch (EntryPointNotFoundException) { return "awareness=unknown"; }
        }

        public void Dispose()
        {
            if (_changed) { try { NativeMethods.SetThreadDpiAwarenessContext(_previous); } catch { } }
        }
    }
}
