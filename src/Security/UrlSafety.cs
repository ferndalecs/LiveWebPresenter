using System;
using System.Linq;

namespace LiveWebPresenter.Security
{
    /// <summary>Decides which URL schemes the embedded browser may open.</summary>
    public static class UrlSafety
    {
        /// <summary>Schemes a web page object may be created with.</summary>
        private static readonly string[] InsertableSchemes = { "http", "https" };

        /// <summary>Schemes the page itself may navigate to (top level or frames).</summary>
        private static readonly string[] NavigableSchemes = { "http", "https", "about", "blob", "data" };

        /// <summary>Schemes that are always refused, even when a page asks for them.</summary>
        private static readonly string[] BlockedSchemes =
        {
            "javascript", "vbscript", "file", "ms-msdt", "search-ms", "ms-officecmd", "ms-word", "ms-excel",
            "ms-powerpoint", "ms-settings", "ms-appinstaller", "shell", "res", "mk", "its", "ms-its",
            "edge", "chrome", "view-source", "devtools", "chrome-extension", "jar", "hcp", "ms-cxh", "ms-cxh-full",
        };

        public static bool IsInsertable(Uri uri) =>
            uri != null && uri.IsAbsoluteUri && InsertableSchemes.Contains(uri.Scheme.ToLowerInvariant());

        /// <summary>True when a navigation inside the browser may proceed.</summary>
        public static bool IsNavigationAllowed(string url)
        {
            if (string.IsNullOrEmpty(url)) return false;
            Uri uri;
            if (!Uri.TryCreate(url, UriKind.Absolute, out uri)) return false;
            string scheme = uri.Scheme.ToLowerInvariant();
            if (BlockedSchemes.Contains(scheme)) return false;
            if (scheme == "about") return url.Equals("about:blank", StringComparison.OrdinalIgnoreCase) || url.StartsWith("about:srcdoc", StringComparison.OrdinalIgnoreCase);
            return NavigableSchemes.Contains(scheme);
        }

        /// <summary>True when the URL may be handed to the default external browser.</summary>
        public static bool IsSafeForExternalBrowser(string url)
        {
            Uri uri;
            return Uri.TryCreate(url ?? "", UriKind.Absolute, out uri) && IsInsertable(uri);
        }

        public static bool IsBlockedScheme(string scheme) =>
            !string.IsNullOrEmpty(scheme) && BlockedSchemes.Contains(scheme.ToLowerInvariant());
    }
}
