using System;
using System.IO;
using System.Threading.Tasks;
using LiveWebPresenter.Services;
using Microsoft.Web.WebView2.Core;

namespace LiveWebPresenter.Browser
{
    /// <summary>
    /// One shared WebView2 environment (browser process group) for the whole PowerPoint session,
    /// with its profile in %LOCALAPPDATA%\LiveWebPresenter\BrowserData. Recreated after a browser
    /// process failure.
    /// </summary>
    internal static class BrowserEnvironment
    {
        private static Task<CoreWebView2Environment> _task;
        private static bool _loaderConfigured;
        private static string _argumentsInUse;

        /// <summary>Raised (on the UI thread) after the browser process died and the environment was reset.</summary>
        public static event EventHandler EnvironmentLost;

        public static Task<CoreWebView2Environment> GetAsync()
        {
            if (_task == null || _task.IsFaulted || _task.IsCanceled) _task = CreateAsync();
            return _task;
        }

        /// <summary>Installed Evergreen runtime version, or null when the runtime is missing.</summary>
        public static string RuntimeVersion
        {
            get
            {
                try { ConfigureLoader(); return CoreWebView2Environment.GetAvailableBrowserVersionString(); }
                catch (WebView2RuntimeNotFoundException) { return null; }
                catch (Exception ex) { Log.Error("Runtime detection failed", ex); return null; }
            }
        }

        /// <summary>True when the settings that need a restart differ from those in use.</summary>
        public static bool RestartNeededForSettings => _argumentsInUse != null && _argumentsInUse != BuildArguments();

        private static async Task<CoreWebView2Environment> CreateAsync()
        {
            ConfigureLoader();
            string version = CoreWebView2Environment.GetAvailableBrowserVersionString(); // throws WebView2RuntimeNotFoundException
            string args = BuildArguments();
            var options = new CoreWebView2EnvironmentOptions(args, null, null, allowSingleSignOnUsingOSPrimaryAccount: true);
            var env = await CoreWebView2Environment.CreateAsync(null, AppPaths.BrowserData, options);
            _argumentsInUse = args;
            env.BrowserProcessExited += (s, e) =>
            {
                Log.Warn("WebView2 browser process exited: " + e.BrowserProcessExitKind);
            };
            Log.Info("WebView2 environment ready. Runtime " + version + ", " + (Environment.Is64BitProcess ? "64" : "32") + "-bit process, args '" + args + "'");
            return env;
        }

        private static string BuildArguments()
        {
            // Presentations are usually started deliberately, so media may play without a click when allowed.
            return SettingsStore.Current.AllowAutoplayWithSound ? "--autoplay-policy=no-user-gesture-required" : "";
        }

        /// <summary>Called after a browser process failure: the next GetAsync creates a new environment.</summary>
        public static void Reset()
        {
            _task = null;
            EnvironmentLost?.Invoke(null, EventArgs.Empty);
        }

        /// <summary>Points WebView2 at the native loader matching PowerPoint's bitness (x86, x64 or ARM64).</summary>
        public static void ConfigureLoader()
        {
            if (_loaderConfigured) return;
            _loaderConfigured = true;
            string dir = Path.GetDirectoryName(typeof(BrowserEnvironment).Assembly.Location);
            string arch = System.Runtime.InteropServices.RuntimeInformation.ProcessArchitecture.ToString().ToLowerInvariant(); // x86, x64, arm64
            foreach (var candidate in new[] { Path.Combine(dir, "runtimes", "win-" + arch, "native"), Path.Combine(dir, arch) })
            {
                if (File.Exists(Path.Combine(candidate, "WebView2Loader.dll")))
                {
                    try { CoreWebView2Environment.SetLoaderDllFolderPath(candidate); Log.Info("WebView2 loader: " + candidate); }
                    catch (Exception ex) { Log.Warn("SetLoaderDllFolderPath failed: " + ex.Message); }
                    return;
                }
            }
            Log.Warn("WebView2Loader.dll for " + arch + " not found next to the add-in; relying on default search.");
        }
    }
}
