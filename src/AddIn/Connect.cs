using System;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using LiveWebPresenter.Interop;
using LiveWebPresenter.Services;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace LiveWebPresenter.AddIn
{
    /// <summary>
    /// The COM entry point PowerPoint loads (registered per user under
    /// HKCU\Software\Microsoft\Office\PowerPoint\Addins\LiveWebPresenter.Connect). Implements
    /// IDTExtensibility2 for lifetime and IRibbonExtensibility for the "LiveWeb" tab.
    /// Every callback is guarded: an exception here must never take PowerPoint down.
    /// </summary>
    [ComVisible(true)]
    [Guid(ClassId)]
    [ProgId(ProgIdName)]
    [ClassInterface(ClassInterfaceType.AutoDispatch)]
    public sealed class Connect : IDTExtensibility2, Office.IRibbonExtensibility
    {
        public const string ClassId = "6F2B7C3A-5E1D-4B8A-9C47-2D3E8F1A0B51";
        public const string ProgIdName = "LiveWebPresenter.Connect";

        private AddInController _controller;
        private Ribbon _ribbon;

        static Connect()
        {
            // Only framework types here: LiveWebPresenter.Core and WebView2 must not be needed
            // before the resolver below is in place.
            EarlyTrace("static constructor");
            AppDomain.CurrentDomain.AssemblyResolve += ResolveFromAddInFolder;
        }

        public Connect()
        {
            EarlyTrace("instance created");
        }

        private static Assembly ResolveFromAddInFolder(object sender, ResolveEventArgs args)
        {
            try
            {
                string name = new AssemblyName(args.Name).Name;
                if (!(name.StartsWith("LiveWebPresenter", StringComparison.OrdinalIgnoreCase) || name.StartsWith("Microsoft.Web.WebView2", StringComparison.OrdinalIgnoreCase)))
                    return null;
                string dir = Path.GetDirectoryName(typeof(Connect).Assembly.Location);
                string path = Path.Combine(dir, name + ".dll");
                EarlyTrace("resolve " + name + (File.Exists(path) ? " (found)" : " (missing)"));
                return File.Exists(path) ? Assembly.LoadFrom(path) : null;
            }
            catch { return null; }
        }

        private static bool? _traceOn;

        /// <summary>
        /// Start-up trace that depends on nothing but the .NET Framework, for diagnosing load
        /// failures before the normal log is available. On only with the dev/test switch
        /// (HKCU\Software\LiveWebPresenter\EnableTestHooks = 1) or LIVEWEB_LOG=1.
        /// </summary>
        internal static void EarlyTrace(string step)
        {
            try
            {
                if (_traceOn == null)
                {
                    bool on = Environment.GetEnvironmentVariable("LIVEWEB_LOG") == "1";
                    using (var k = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(@"Software\LiveWebPresenter"))
                        on |= k?.GetValue("EnableTestHooks") is int v && v == 1;
                    _traceOn = on;
                }
                if (_traceOn != true) return;
                string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiveWebPresenter");
                Directory.CreateDirectory(dir);
                File.AppendAllText(Path.Combine(dir, "startup-trace.txt"),
                    DateTime.Now.ToString("HH:mm:ss.fff") + " [" + System.Diagnostics.Process.GetCurrentProcess().Id + "] " + step + Environment.NewLine);
            }
            catch { }
        }

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            EarlyTrace("OnConnection " + connectMode);
            try
            {
                StartUp(application, addInInst);
            }
            catch (Exception ex)
            {
                Log.Enabled = true;
                Log.Error("Add-in failed to start", ex);
            }
        }

        [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        private void StartUp(object application, object addInInst)
        {
            EarlyTrace("UiThread.Initialize");
            UiThread.Initialize();
            EarlyTrace("EnableVisualStyles");
            Application.EnableVisualStyles();
            var app = (PowerPoint.Application)application;
            EarlyTrace("AddInController.Start");
            _controller = new AddInController(app);
            _controller.Start();
            _ribbon = new Ribbon(_controller);
            EarlyTrace("COMAddIn.Object");
            // Exposes a small automation surface (COMAddIn.Object) used by the integration tests.
            if (addInInst is Office.COMAddIn comAddIn) comAddIn.Object = new AutomationApi(_controller);
            EarlyTrace("OnConnection done");
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom) => Shutdown();
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) => Shutdown();

        private void Shutdown()
        {
            if (_controller == null) return;
            EarlyTrace("Shutdown");
            var app = _controller.Application;
            try { _controller.Dispose(); } catch (Exception ex) { Log.Error("Shutdown failed", ex); }
            _controller = null;
            _ribbon = null;
            UiThread.Shutdown();
            // Release every runtime-callable wrapper we hold on PowerPoint objects, otherwise PowerPoint
            // can stay running invisibly after the user (or an automation client) closes it.
            try { if (app != null) Marshal.FinalReleaseComObject(app); } catch { }
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
            GC.WaitForPendingFinalizers();
        }

        // ---- IRibbonExtensibility and callbacks (called by Office through IDispatch) --------
        // Callback parameters are typed 'object': this class is exposed through an IDispatch class
        // interface, and embedded (NoPIA) interop types must not appear in such signatures — the
        // CLR fails fatally when it has to describe them to a native caller.

        public string GetCustomUI(string ribbonId) { Trace("GetCustomUI"); return Ribbon.LoadXml(); }

        public void Ribbon_Load(object ui) { Trace("Ribbon_Load"); _ribbon?.OnLoad((Office.IRibbonUI)ui); }
        public void OnAction(object control) => _ribbon?.OnAction((Office.IRibbonControl)control);
        public bool GetEnabled(object control) => _ribbon?.GetEnabled((Office.IRibbonControl)control) ?? false;
        public bool GetVisible(object control) => _ribbon?.GetVisible((Office.IRibbonControl)control) ?? false;
        public object LoadImage(string imageId) { Trace("LoadImage " + imageId); return Ribbon.LoadImage(imageId); }

        private static void Trace(string step) => EarlyTrace(step);
    }
}
