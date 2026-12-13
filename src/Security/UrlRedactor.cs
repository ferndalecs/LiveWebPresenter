using System;
using System.Linq;

namespace LiveWebPresenter.Security
{
    /// <summary>Makes URLs safe to write into diagnostic logs.</summary>
    public static class UrlRedactor
    {
        /// <summary>
        /// Keeps scheme, host, port and path; drops user info and replaces every query and
        /// fragment value. Long path segments (often tokens) are shortened.
        /// </summary>
        public static string Redact(string url)
        {
            if (string.IsNullOrEmpty(url)) return "";
            Uri uri;
            if (!Uri.TryCreate(url, UriKind.Absolute, out uri)) return "[unparsed address]";
            if (uri.Scheme == "data") return "data:[redacted]";
            if (uri.Scheme == "blob") return "blob:[redacted]";
            if (uri.Scheme == "about") return uri.Scheme + ":" + uri.AbsolutePath;

            string path = string.Join("/", uri.AbsolutePath.Split('/').Select(s => s.Length > 32 ? s.Substring(0, 6) + "…" : s));
            string result = uri.Scheme + "://" + uri.Host + (uri.IsDefaultPort ? "" : ":" + uri.Port) + path;
            int q = uri.Query.Length > 1 ? uri.Query.TrimStart('?').Split('&').Length : 0;
            if (q > 0) result += "?[" + q + " parameter" + (q == 1 ? "" : "s") + " redacted]";
            if (uri.Fragment.Length > 1) result += "#[redacted]";
            return result;
        }
    }
}
