using System;
using System.Collections.Generic;
using System.Diagnostics;
using LiveWebPresenter.Services;

namespace LiveWebPresenter.Interop
{
    /// <summary>
    /// Event-driven notification when PowerPoint's windows move, resize, minimise, restore, hide
    /// or are destroyed (SetWinEventHook, out of context, this process only). Events are delivered
    /// through the UI thread's message loop, so handlers run on PowerPoint's main thread.
    /// </summary>
    internal sealed class WindowEventWatcher : IDisposable
    {
        private readonly NativeMethods.WinEventDelegate _proc;   // kept alive while hooked
        private readonly List<IntPtr> _hooks = new List<IntPtr>();
        private readonly Func<IntPtr, bool> _isRelevant;
        private readonly Action<uint, IntPtr> _onEvent;

        public WindowEventWatcher(Func<IntPtr, bool> isRelevant, Action<uint, IntPtr> onEvent)
        {
            _isRelevant = isRelevant;
            _onEvent = onEvent;
            _proc = Callback;
            uint pid = (uint)Process.GetCurrentProcess().Id;
            Hook(NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, NativeMethods.EVENT_OBJECT_LOCATIONCHANGE, pid);
            Hook(NativeMethods.EVENT_OBJECT_DESTROY, NativeMethods.EVENT_OBJECT_HIDE, pid);
            Hook(NativeMethods.EVENT_SYSTEM_MOVESIZEEND, NativeMethods.EVENT_SYSTEM_MOVESIZEEND, pid);
            Hook(NativeMethods.EVENT_SYSTEM_MINIMIZESTART, NativeMethods.EVENT_SYSTEM_MINIMIZEEND, pid);
        }

        private void Hook(uint min, uint max, uint pid)
        {
            IntPtr h = NativeMethods.SetWinEventHook(min, max, IntPtr.Zero, _proc, pid, 0, NativeMethods.WINEVENT_OUTOFCONTEXT);
            if (h != IntPtr.Zero) _hooks.Add(h); else Log.Warn("SetWinEventHook failed for 0x" + min.ToString("X"));
        }

        private void Callback(IntPtr hook, uint evt, IntPtr hwnd, int idObject, int idChild, uint thread, uint time)
        {
            if (idObject != NativeMethods.OBJID_WINDOW || idChild != 0 || hwnd == IntPtr.Zero) return;
            try
            {
                if (_isRelevant(hwnd)) _onEvent(evt, hwnd);
            }
            catch (Exception ex) { Log.Error("Window event handler failed", ex); }
        }

        public void Dispose()
        {
            foreach (var h in _hooks) NativeMethods.UnhookWinEvent(h);
            _hooks.Clear();
        }
    }
}
