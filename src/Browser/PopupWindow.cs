using System;
using System.Drawing;
using System.Windows.Forms;
using LiveWebPresenter.Interop;
using LiveWebPresenter.Security;
using LiveWebPresenter.Services;
using LiveWebPresenter.UI;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace LiveWebPresenter.Browser
{
    /// <summary>
    /// A small window for sign-in pop-ups (OAuth / SSO). It stays linked to the page that opened
    /// it (window.opener), is owned by PowerPoint's window so it never hides behind the slide show,
    /// and closes when the page closes it.
    /// </summary>
    internal sealed class PopupWindow : Form
    {
        private readonly WebView2 _view = new WebView2();

        private PopupWindow()
        {
            Theme.Apply(this);
            Text = "Sign in";
            ShowInTaskbar = false;
            StartPosition = FormStartPosition.Manual;
            MinimizeBox = false;
            _view.Dock = DockStyle.Fill;
            Controls.Add(_view);
        }

        public static async void OpenAsync(BrowserSurface owner, CoreWebView2NewWindowRequestedEventArgs e, CoreWebView2Deferral deferral)
        {
            PopupWindow form = null;
            try
            {
                var env = await BrowserEnvironment.GetAsync();
                form = new PopupWindow();
                var f = e.WindowFeatures;
                int w = f.HasSize ? (int)Math.Max(360, Math.Min(1200, f.Width)) : 520;
                int h = f.HasSize ? (int)Math.Max(360, Math.Min(900, f.Height)) : 640;
                IntPtr top = NativeMethods.GetAncestor(owner.ParentHwnd, NativeMethods.GA_ROOT);
                NativeMethods.RECT r;
                NativeMethods.GetWindowRect(top, out r);
                form.ClientSize = new Size(w, h);
                form.Location = new Point(r.Left + Math.Max(0, (r.Width - form.Width) / 2), r.Top + Math.Max(0, (r.Height - form.Height) / 2));
                form.Show(new OwnerWindow(top));
                await form._view.EnsureCoreWebView2Async(env);
                var core = form._view.CoreWebView2;
                core.Settings.AreDevToolsEnabled = false;
                core.Settings.AreHostObjectsAllowed = false;
                core.Settings.IsWebMessageEnabled = false;
                core.WindowCloseRequested += (s, a) => form.Close();
                core.DocumentTitleChanged += (s, a) => form.Text = string.IsNullOrWhiteSpace(core.DocumentTitle) ? "Sign in" : core.DocumentTitle;
                core.NavigationStarting += (s, a) => { if (!UrlSafety.IsNavigationAllowed(a.Uri)) a.Cancel = true; };
                core.NewWindowRequested += (s, a) => { a.Handled = true; if (UrlSafety.IsNavigationAllowed(a.Uri)) core.Navigate(a.Uri); };
                e.NewWindow = core;
                e.Handled = true;
                Log.Info("Opened sign-in pop-up for " + UrlRedactor.Redact(e.Uri));
            }
            catch (Exception ex)
            {
                Log.Error("Pop-up failed", ex);
                e.Handled = true;
                form?.Close();
            }
            finally
            {
                deferral.Complete();
            }
        }

        private sealed class OwnerWindow : IWin32Window
        {
            public OwnerWindow(IntPtr h) { Handle = h; }
            public IntPtr Handle { get; }
        }
    }
}
