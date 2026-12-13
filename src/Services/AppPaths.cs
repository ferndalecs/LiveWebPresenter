using System;
using System.IO;

namespace LiveWebPresenter.Services
{
    /// <summary>Per-user folders. Everything lives under %LOCALAPPDATA%\LiveWebPresenter.</summary>
    public static class AppPaths
    {
        private static string _rootOverride;

        /// <summary>For tests: redirect all per-user data.</summary>
        public static void OverrideRoot(string root) { _rootOverride = root; }

        public static string Root => Ensure(_rootOverride ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LiveWebPresenter"));
        /// <summary>The WebView2 browser profile: cookies, local storage, cache. Never stored in presentations.</summary>
        public static string BrowserData => Ensure(Path.Combine(Root, "BrowserData"));
        public static string Logs => Ensure(Path.Combine(Root, "Logs"));
        public static string Previews => Ensure(Path.Combine(Root, "Previews"));
        /// <summary>Embedded local websites are unpacked here before they are shown.</summary>
        public static string Packages => Ensure(Path.Combine(Root, "Packages"));
        public static string SettingsFile => Path.Combine(Root, "settings.json");
        public static string Temp => Ensure(Path.Combine(Root, "Temp"));

        private static string Ensure(string dir)
        {
            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
            return dir;
        }
    }
}
