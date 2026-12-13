using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using LiveWebPresenter.Models;
using LiveWebPresenter.Services;

namespace LiveWebPresenter.Security
{
    /// <summary>
    /// Remembers which web origins and local sites the user allowed to load automatically.
    /// Content the user inserts is trusted automatically; content found in a presentation
    /// from elsewhere triggers a prompt before it loads.
    /// </summary>
    public static class TrustStore
    {
        /// <summary>The key a source is trusted under: an origin, or a local path / package marker.</summary>
        public static string KeyFor(WebPageConfig cfg)
        {
            if (cfg == null) return null;
            if (cfg.Kind == SourceKind.Url)
            {
                Uri u;
                if (!Uri.TryCreate(cfg.Url ?? "", UriKind.Absolute, out u)) return null;
                return OriginOf(u);
            }
            if (!string.IsNullOrEmpty(cfg.PackageId)) return "package:" + cfg.PackageId.ToLowerInvariant();
            if (string.IsNullOrEmpty(cfg.LocalPath)) return null;
            try { return "local:" + Path.GetFullPath(cfg.LocalPath).TrimEnd('\\').ToLowerInvariant(); }
            catch { return "local:" + cfg.LocalPath.ToLowerInvariant(); }
        }

        public static string OriginOf(Uri u) =>
            (u.Scheme + "://" + u.Host + (u.IsDefaultPort ? "" : ":" + u.Port)).ToLowerInvariant();

        /// <summary>Friendly label for a trust key ("example.com", "Local website: C:\...").</summary>
        public static string Describe(string key)
        {
            if (key == null) return "";
            if (key.StartsWith("package:")) return "Website embedded in this presentation";
            if (key.StartsWith("local:")) return "Local website: " + key.Substring(6);
            return key;
        }

        public static bool IsTrusted(GlobalSettings s, string key)
        {
            if (key == null) return true;
            if (!s.AskBeforeLoadingUnfamiliarContent) return true;
            return s.TrustedSources.Any(t => string.Equals(t, key, StringComparison.OrdinalIgnoreCase));
        }

        public static bool Trust(GlobalSettings s, string key)
        {
            if (key == null || s.TrustedSources.Contains(key, StringComparer.OrdinalIgnoreCase)) return false;
            s.TrustedSources.Add(key);
            return true;
        }

        /// <summary>The distinct untrusted keys among the given objects.</summary>
        public static IList<string> Untrusted(GlobalSettings s, IEnumerable<WebPageConfig> configs) =>
            configs.Select(KeyFor).Where(k => k != null && !IsTrusted(s, k)).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
    }
}
