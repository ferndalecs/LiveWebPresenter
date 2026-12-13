using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using LiveWebPresenter.Models;

namespace LiveWebPresenter.Services
{
    /// <summary>The folder, entry page and virtual https address for a local website.</summary>
    public sealed class LocalSite
    {
        public string Folder { get; set; }
        public string Entry { get; set; }
        public string VirtualHost { get; set; }
        public string Url { get; set; }
        public string Error { get; set; }
        public bool Ok => Error == null;
    }

    /// <summary>
    /// Local websites are served through a WebView2 virtual host mapping
    /// (https://lwp-xxxx.liveweb.example/ → folder). Only that folder is reachable, relative
    /// paths, modules, fetch() of local JSON, fonts and media work as on a web server.
    /// </summary>
    public static class LocalSiteService
    {
        public const string VirtualHostSuffix = ".liveweb.example";
        private static readonly string[] EntryCandidates = { "index.html", "index.htm", "default.html", "default.htm" };

        public static string FindEntry(string folder)
        {
            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder)) return null;
            foreach (var c in EntryCandidates)
                if (File.Exists(Path.Combine(folder, c))) return c;
            return Directory.GetFiles(folder, "*.htm*").Select(Path.GetFileName)
                .Where(f => f.EndsWith(".html", StringComparison.OrdinalIgnoreCase) || f.EndsWith(".htm", StringComparison.OrdinalIgnoreCase))
                .OrderBy(f => f, StringComparer.OrdinalIgnoreCase).FirstOrDefault();
        }

        public static string VirtualHostFor(string folder)
        {
            string key = Path.GetFullPath(folder).TrimEnd('\\', '/').ToLowerInvariant();
            using (var sha = SHA256.Create())
            {
                byte[] h = sha.ComputeHash(Encoding.UTF8.GetBytes(key));
                return "lwp-" + BitConverter.ToString(h, 0, 8).Replace("-", "").ToLowerInvariant() + VirtualHostSuffix;
            }
        }

        public static string BuildUrl(string host, string entry)
        {
            string rel = (entry ?? "").Replace('\\', '/').TrimStart('/');
            return "https://" + host + "/" + string.Join("/", rel.Split('/').Select(Uri.EscapeDataString));
        }

        public static bool IsVirtualHost(string host) =>
            host != null && host.EndsWith(VirtualHostSuffix, StringComparison.OrdinalIgnoreCase);

        /// <summary>
        /// Folders that are too broad to expose to a page (the whole Desktop, Downloads, profile, a drive root).
        /// A single HTML file must sit in its own folder because its folder becomes readable by the page.
        /// </summary>
        public static bool IsTooBroad(string folder)
        {
            try
            {
                string f = Path.GetFullPath(folder).TrimEnd('\\');
                if (Path.GetPathRoot(f).TrimEnd('\\').Equals(f, StringComparison.OrdinalIgnoreCase)) return true;
                string profile = Environment.GetFolderPath(Environment.SpecialFolder.UserProfile);
                string[] broad =
                {
                    profile,
                    Environment.GetFolderPath(Environment.SpecialFolder.Desktop),
                    Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                    Path.Combine(profile, "Downloads"),
                    Environment.GetFolderPath(Environment.SpecialFolder.Windows),
                    Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles),
                    Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86),
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                };
                return broad.Any(b => !string.IsNullOrEmpty(b) && b.TrimEnd('\\').Equals(f, StringComparison.OrdinalIgnoreCase));
            }
            catch { return true; }
        }

        /// <summary>Resolves a local config. <paramref name="packageFolder"/> overrides the path when an embedded copy is used.</summary>
        public static LocalSite Resolve(WebPageConfig cfg, string packageFolder = null)
        {
            var site = new LocalSite();
            string folder, entry;
            if (packageFolder != null)
            {
                folder = packageFolder;
                entry = !string.IsNullOrEmpty(cfg.LocalEntry) ? cfg.LocalEntry : FindEntry(folder);
            }
            else if (cfg.Kind == SourceKind.LocalFile)
            {
                folder = string.IsNullOrEmpty(cfg.LocalPath) ? null : Path.GetDirectoryName(cfg.LocalPath);
                entry = string.IsNullOrEmpty(cfg.LocalPath) ? null : Path.GetFileName(cfg.LocalPath);
            }
            else
            {
                folder = cfg.LocalPath;
                entry = !string.IsNullOrEmpty(cfg.LocalEntry) ? cfg.LocalEntry : FindEntry(folder);
            }

            if (string.IsNullOrEmpty(folder) || !Directory.Exists(folder))
            {
                site.Error = "The website folder could not be found" + (string.IsNullOrEmpty(folder) ? "." : ": " + folder);
                return site;
            }
            if (string.IsNullOrEmpty(entry))
            {
                site.Error = "No index.html (or other HTML page) was found in " + folder;
                return site;
            }
            string full = Path.GetFullPath(Path.Combine(folder, entry));
            if (!IsInside(folder, full) || !File.Exists(full))
            {
                site.Error = "The start page \"" + entry + "\" is missing from " + folder;
                return site;
            }
            site.Folder = Path.GetFullPath(folder);
            site.Entry = entry.Replace('\\', '/');
            site.VirtualHost = VirtualHostFor(site.Folder);
            site.Url = BuildUrl(site.VirtualHost, site.Entry);
            return site;
        }

        public static bool IsInside(string root, string candidate)
        {
            string r = Path.GetFullPath(root).TrimEnd('\\') + "\\";
            string c = Path.GetFullPath(candidate);
            return c.StartsWith(r, StringComparison.OrdinalIgnoreCase);
        }
    }
}
