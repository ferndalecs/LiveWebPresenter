using System;
using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;
using LiveWebPresenter.Security;

namespace LiveWebPresenter.Services
{
    /// <summary>Result of turning what the user typed into a loadable address.</summary>
    public sealed class UrlNormalizationResult
    {
        public bool Success { get; internal set; }
        public string Url { get; internal set; }
        public string Error { get; internal set; }
        /// <summary>True when the user typed a file path and should use Insert Local Website.</summary>
        public bool LooksLikeLocalPath { get; internal set; }
    }

    /// <summary>Validates and completes web addresses ("example.com" → "https://example.com/").</summary>
    public static class UrlNormalizer
    {
        private static readonly Regex SchemePrefix = new Regex(@"^[a-zA-Z][a-zA-Z0-9+.\-]*:", RegexOptions.Compiled);
        private static readonly Regex HostPortPrefix = new Regex(@"^[^/:?#\s]+:\d{1,5}([/?#]|$)", RegexOptions.Compiled);

        public static UrlNormalizationResult Normalize(string input)
        {
            var r = new UrlNormalizationResult();
            string text = (input ?? "").Trim().Trim('"', '\'', '<', '>').Trim();
            if (text.Length == 0) return Fail(r, "Enter a website address, for example www.example.com.");

            if (Regex.IsMatch(text, @"^[a-zA-Z]:[\\/]") || text.StartsWith(@"\\") || text.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
            {
                r.LooksLikeLocalPath = true;
                return Fail(r, "This looks like a file on your computer. Use \"Insert Local Website\" for local files and folders.");
            }

            // "localhost:3000" or "intranet:8080/x" would parse as a scheme; treat host:port as having no scheme.
            bool hasScheme = SchemePrefix.IsMatch(text) && !HostPortPrefix.IsMatch(text);
            if (hasScheme)
            {
                int colon = text.IndexOf(':');
                string scheme = text.Substring(0, colon).ToLowerInvariant();
                if (scheme != "http" && scheme != "https")
                {
                    return Fail(r, UrlSafety.IsBlockedScheme(scheme)
                        ? "Addresses starting with \"" + scheme + ":\" are blocked for security reasons."
                        : "Only web addresses (http:// or https://) can be inserted.");
                }
                if (!text.Substring(colon + 1).StartsWith("//")) return Fail(r, "The address is incomplete. Check that it starts with https://");
            }
            else
            {
                if (text.StartsWith("//")) text = text.Substring(2);
                string hostPart = ExtractHost(text);
                text = (PrefersHttp(hostPart) ? "http://" : "https://") + text;
            }

            if (text.IndexOf(' ') >= 0)
            {
                // Spaces are only acceptable after the host (they get percent-encoded).
                string host = ExtractHost(text.Substring(text.IndexOf("//", StringComparison.Ordinal) + 2));
                if (host.IndexOf(' ') >= 0) return Fail(r, "A website address cannot contain spaces.");
            }

            Uri uri;
            if (!Uri.TryCreate(text, UriKind.Absolute, out uri) || string.IsNullOrEmpty(uri.Host))
                return Fail(r, "That doesn't look like a valid website address.");
            if (!UrlSafety.IsInsertable(uri)) return Fail(r, "Only web addresses (http:// or https://) can be inserted.");
            if (!IsValidHost(uri)) return Fail(r, "\"" + uri.Host + "\" is not a valid website name.");

            r.Success = true;
            r.Url = uri.AbsoluteUri;
            return r;
        }

        /// <summary>Local and intranet hosts default to http, everything else to https.</summary>
        public static bool PrefersHttp(string host)
        {
            if (string.IsNullOrEmpty(host)) return false;
            string h = host.ToLowerInvariant();
            if (h == "localhost" || h.EndsWith(".localhost") || h == "[::1]") return true;
            IPAddress ip;
            if (IPAddress.TryParse(h.Trim('[', ']'), out ip)) return IsPrivateOrLoopback(ip);
            // Single-label names ("intranet", "wiki") are almost always internal servers.
            return h.IndexOf('.') < 0;
        }

        public static bool IsPrivateOrLoopback(IPAddress ip)
        {
            if (IPAddress.IsLoopback(ip)) return true;
            if (ip.AddressFamily == System.Net.Sockets.AddressFamily.InterNetwork)
            {
                byte[] b = ip.GetAddressBytes();
                return b[0] == 10 || (b[0] == 172 && b[1] >= 16 && b[1] <= 31) || (b[0] == 192 && b[1] == 168) || (b[0] == 169 && b[1] == 254);
            }
            return ip.IsIPv6LinkLocal || ip.IsIPv6SiteLocal;
        }

        private static string ExtractHost(string afterScheme)
        {
            int end = afterScheme.IndexOfAny(new[] { '/', '?', '#' });
            string authority = end < 0 ? afterScheme : afterScheme.Substring(0, end);
            int at = authority.LastIndexOf('@');
            if (at >= 0) authority = authority.Substring(at + 1);
            if (authority.StartsWith("[")) { int close = authority.IndexOf(']'); return close > 0 ? authority.Substring(0, close + 1) : authority; }
            int colon = authority.IndexOf(':');
            return colon < 0 ? authority : authority.Substring(0, colon);
        }

        private static bool IsValidHost(Uri uri)
        {
            if (uri.HostNameType == UriHostNameType.IPv4 || uri.HostNameType == UriHostNameType.IPv6) return true;
            if (uri.HostNameType != UriHostNameType.Dns) return false;
            string idn;
            try { idn = new IdnMapping().GetAscii(uri.Host); } catch { return false; }
            if (idn.Length > 253) return false;
            foreach (string label in idn.Split('.'))
            {
                if (label.Length == 0 || label.Length > 63) return false;
                if (label.StartsWith("-") || label.EndsWith("-")) return false;
                foreach (char c in label) if (!(char.IsLetterOrDigit(c) || c == '-' || c == '_')) return false;
            }
            return true;
        }

        private static UrlNormalizationResult Fail(UrlNormalizationResult r, string message)
        {
            r.Success = false; r.Error = message; return r;
        }
    }
}
