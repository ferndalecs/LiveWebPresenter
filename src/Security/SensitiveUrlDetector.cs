using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace LiveWebPresenter.Security
{
    /// <summary>
    /// Spots addresses that look like they carry credentials or access tokens. Such URLs end up
    /// inside the presentation file, so the user is warned before inserting one.
    /// </summary>
    public static class SensitiveUrlDetector
    {
        private static readonly string[] SensitiveNames =
        {
            "token", "access_token", "id_token", "refresh_token", "auth", "authorization", "apikey", "api_key", "key",
            "password", "passwd", "pwd", "pass", "secret", "client_secret", "sig", "signature", "session", "sessionid",
            "sid", "jwt", "code", "credential", "credentials", "x-amz-signature", "x-amz-credential", "x-amz-security-token",
            "sv", "se", "sp", "skoid", "otp", "ticket", "saml", "samlresponse", "assertion",
        };

        private static readonly Regex JwtLike = new Regex(@"eyJ[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{8,}\.[A-Za-z0-9_-]{4,}", RegexOptions.Compiled);
        private static readonly Regex LongOpaque = new Regex(@"^[A-Za-z0-9_\-+/=%.]{40,}$", RegexOptions.Compiled);

        /// <summary>Returns human-readable reasons; empty when nothing suspicious was found.</summary>
        public static IList<string> Inspect(string url)
        {
            var reasons = new List<string>();
            Uri uri;
            if (string.IsNullOrWhiteSpace(url) || !Uri.TryCreate(url, UriKind.Absolute, out uri)) return reasons;

            if (!string.IsNullOrEmpty(uri.UserInfo))
                reasons.Add("The address contains a user name or password before the site name.");

            var names = new List<string>();
            foreach (var pair in ParsePairs(uri.Query.TrimStart('?')).Concat(ParsePairs(uri.Fragment.TrimStart('#'))))
            {
                string n = pair.Key.ToLowerInvariant();
                bool nameHit = SensitiveNames.Contains(n) || n.EndsWith("token") || n.EndsWith("_key") || n.EndsWith("secret") || n.Contains("password");
                bool valueHit = JwtLike.IsMatch(pair.Value) || LongOpaque.IsMatch(pair.Value);
                if ((nameHit && pair.Value.Length > 0) || valueHit) names.Add(pair.Key);
            }
            if (names.Count > 0)
                reasons.Add("The address contains values that look like access tokens or keys (" + string.Join(", ", names.Distinct().Take(5)) + ").");

            if (JwtLike.IsMatch(uri.AbsolutePath))
                reasons.Add("The address path contains what looks like a sign-in token.");
            return reasons;
        }

        public static bool IsSensitive(string url) => Inspect(url).Count > 0;

        internal static IEnumerable<KeyValuePair<string, string>> ParsePairs(string s)
        {
            if (string.IsNullOrEmpty(s)) yield break;
            foreach (var part in s.Split('&'))
            {
                if (part.Length == 0) continue;
                int eq = part.IndexOf('=');
                string k = eq < 0 ? part : part.Substring(0, eq);
                string v = eq < 0 ? "" : part.Substring(eq + 1);
                string dk, dv;
                try { dk = Uri.UnescapeDataString(k.Replace('+', ' ')); } catch { dk = k; }
                try { dv = Uri.UnescapeDataString(v.Replace('+', ' ')); } catch { dv = v; }
                yield return new KeyValuePair<string, string>(dk, dv);
            }
        }
    }
}
