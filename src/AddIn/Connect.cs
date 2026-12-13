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
            // PowerPoint's AppDomain probes its own folder; find our dependencies next to this DLL.
            AppDomain.CurrentDomain.AssemblyResolve += ResolveFromAddInFolder;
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
                return File.Exists(path) ? Assembly.LoadFrom(path) : null;
            }
            catch { return null; }
        }

        public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
        {
            try
            {
                UiThread.Initialize();
                Application.EnableVisualStyles();
                var app = (PowerPoint.Application)application;
                _controller = new AddInController(app);
                _controller.Start();
                _ribbon = new Ribbon(_controller);
                // Exposes a small automation surface (COMAddIn.Object) used by the integration tests.
                ((Office.COMAddIn)addInInst).Object = new AutomationApi(_controller);
            }
            catch (Exception ex)
            {
                Log.Enabled = true;
                Log.Error("Add-in failed to start", ex);
            }
        }

        public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom) => Shutdown();
        public void OnAddInsUpdate(ref Array custom) { }
        public void OnStartupComplete(ref Array custom) { }
        public void OnBeginShutdown(ref Array custom) => Shutdown();

        private void Shutdown()
        {
            try { _controller?.Dispose(); } catch (Exception ex) { Log.Error("Shutdown failed", ex); }
            _controller = null;
            UiThread.Shutdown();
        }

        // ---- IRibbonExtensibility and callbacks (called by Office through IDispatch) --------

        public string GetCustomUI(string ribbonId) => Ribbon.LoadXml();

        public void Ribbon_Load(Office.IRibbonUI ui) => _ribbon?.OnLoad(ui);
        public void OnAction(Office.IRibbonControl control) => _ribbon?.OnAction(control);
        public bool GetEnabled(Office.IRibbonControl control) => _ribbon?.GetEnabled(control) ?? false;
        public bool GetVisible(Office.IRibbonControl control) => _ribbon?.GetVisible(control) ?? false;
        public object LoadImage(string imageId) => Ribbon.LoadImage(imageId);
    }
}
