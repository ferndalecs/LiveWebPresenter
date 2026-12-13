using System;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using LiveWebPresenter.Services;
using Office = Microsoft.Office.Core;

namespace LiveWebPresenter.AddIn
{
    /// <summary>The "LiveWeb" ribbon tab and shape context menu.</summary>
    internal sealed class Ribbon
    {
        private readonly AddInController _c;

        public Ribbon(AddInController controller) { _c = controller; }

        public static string LoadXml()
        {
            using (var s = typeof(Ribbon).Assembly.GetManifestResourceStream("LiveWebPresenter.Ribbon.xml"))
            using (var r = new StreamReader(s)) return r.ReadToEnd();
        }

        public void OnLoad(Office.IRibbonUI ui) => _c.SetRibbon(ui);

        public void OnAction(Office.IRibbonControl control)
        {
            string id = control.Id;
            try { Execute(id); }
            catch (Exception ex)
            {
                Log.Error("Command " + id + " failed", ex);
                MessageBox.Show("Sorry, that didn't work: " + ex.Message, "LiveWeb Presenter", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        /// <summary>Runs a command by its ribbon id (also used by the automation interface).</summary>
        public void Execute(string id)
        {
            switch (id)
            {
                case "InsertWebPage": _c.InsertWebPage(); break;
                case "InsertLocalWebsite": _c.InsertLocalWebsite(); break;
                case "EditWebPage": case "CtxEdit": _c.EditSelected(); break;
                case "RefreshWebPage": _c.Refresh(); break;
                case "ReplaceWebPage": _c.ReplaceSelected(); break;
                case "RemoveWebPage": _c.RemoveSelected(); break;
                case "CapturePreview": case "CtxCapture": var _ = _c.CapturePreviewAsync(); break;
                case "FitToSlide": _c.FitToSlide(); break;
                case "FitToWidth": _c.FitToWidth(); break;
                case "ResetSize": _c.ResetSize(); break;
                case "ZoomIn": _c.ZoomIn(); break;
                case "ZoomOut": _c.ZoomOut(); break;
                case "ResetZoom": _c.ResetZoom(); break;
                case "Activate": case "CtxActivate": _c.Activate(); break;
                case "Deactivate": _c.Deactivate(); break;
                case "Mute": _c.Mute(); break;
                case "Unmute": _c.Unmute(); break;
                case "Reload": _c.ReloadPage(); break;
                case "Settings": _c.ShowSettings(); break;
                case "Help": _c.ShowHelp(); break;
                case "About": _c.ShowAbout(); break;
                default: Log.Warn("Unknown command " + id); break;
            }
        }

        public bool GetEnabled(Office.IRibbonControl control)
        {
            try
            {
                switch (control.Id)
                {
                    case "InsertWebPage":
                    case "InsertLocalWebsite":
                        return _c.HasEditableSlide;
                    case "Deactivate":
                        return _c.IsEditingActive;
                    case "Mute":
                        return _c.HasSelection && !_c.SelectedIsMuted;
                    case "Unmute":
                        return _c.HasSelection && _c.SelectedIsMuted;
                    case "Settings":
                    case "Help":
                    case "About":
                        return true;
                    default:
                        return _c.HasSelection;
                }
            }
            catch { return false; }
        }

        public bool GetVisible(Office.IRibbonControl control)
        {
            try { return _c.HasSelection; } catch { return false; }
        }

        /// <summary>Ribbon icons: 32 px at 100–125% scaling, 64 px above, so they stay crisp.</summary>
        public static object LoadImage(string imageId)
        {
            try
            {
                int dpi;
                using (var g = Graphics.FromHwnd(IntPtr.Zero)) dpi = (int)g.DpiX;
                string size = dpi > 120 ? "64" : "32";
                var stream = typeof(Ribbon).Assembly.GetManifestResourceStream("LiveWebPresenter.Icons." + imageId + "_" + size + ".png")
                          ?? typeof(Ribbon).Assembly.GetManifestResourceStream("LiveWebPresenter.Icons." + imageId + "_32.png");
                if (stream == null) return null;
                using (stream) return PictureConverter.ToPictureDisp(new Bitmap(stream));
            }
            catch (Exception ex) { Log.Warn("Icon " + imageId + ": " + ex.Message); return null; }
        }

        private sealed class PictureConverter : AxHost
        {
            private PictureConverter() : base(string.Empty) { }
            public static object ToPictureDisp(Image image) => GetIPictureDispFromPicture(image);
        }
    }
}
