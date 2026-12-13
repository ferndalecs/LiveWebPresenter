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

        /// <summary>
        /// Runs a function on the UI thread and returns its result. Needed for calls that arrive from
        /// other processes (automation): .NET COM objects are free-threaded, so such calls come in on
        /// COM worker threads, where PowerPoint objects and WebView2 must not be used.
        /// </summary>
        public static T Invoke<T>(Func<T> func)
        {
            if (IsUiThread || _marshal == null) return func();
            object result = _marshal.Invoke(func);
            return (T)result;
        }

        public static void Invoke(Action action) => Invoke<object>(() => { action(); return null; });

        public static void Shutdown()
        {
            try { _marshal?.Dispose(); } catch { }
            _marshal = null;
        }
    }
}
