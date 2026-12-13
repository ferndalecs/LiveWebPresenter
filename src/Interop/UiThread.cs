using System;
using System.Threading;
using System.Windows.Forms;
using LiveWebPresenter.Services;

namespace LiveWebPresenter.Interop
{
    /// <summary>
    /// Marshals work onto PowerPoint's main (STA) thread. PowerPoint COM objects and WebView2 must
    /// only be used there; async continuations come back here through the installed
    /// WindowsFormsSynchronizationContext.
    /// </summary>
    internal static class UiThread
    {
        private static Control _marshal;
        public static int ThreadId { get; private set; }

        public static void Initialize()
        {
            ThreadId = Thread.CurrentThread.ManagedThreadId;
            if (!(SynchronizationContext.Current is WindowsFormsSynchronizationContext))
                SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
            _marshal = new Control();
            _marshal.CreateControl();
            var _ = _marshal.Handle;
        }

        public static bool IsUiThread => Thread.CurrentThread.ManagedThreadId == ThreadId;

        /// <summary>Queues an action to run on the UI thread after the current message completes.</summary>
        public static void Post(Action action)
        {
            if (_marshal == null || _marshal.IsDisposed) return;
            try
            {
                _marshal.BeginInvoke((MethodInvoker)(() =>
                {
                    try { action(); }
                    catch (Exception ex) { Log.Error("Posted action failed", ex); }
                }));
            }
            catch (InvalidOperationException) { }
        }

        public static void Shutdown()
        {
            try { _marshal?.Dispose(); } catch { }
            _marshal = null;
        }
    }
}
