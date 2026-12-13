using LiveWebPresenter.Security;
using LiveWebPresenter.Services;
using Xunit;

namespace LiveWebPresenter.Tests
{
    public class UrlNormalizerTests
    {
        [Theory]
        [InlineData("example.com", "https://example.com/")]
        [InlineData("  www.example.com/path?q=1#frag ", "https://www.example.com/path?q=1#frag")]
        [InlineData("http://example.com", "http://example.com/")]
        [InlineData("HTTPS://Example.com/A", "https://example.com/A")]
        [InlineData("localhost:3000", "http://localhost:3000/")]
        [InlineData("localhost:3000/app?x=1", "http://localhost:3000/app?x=1")]
        [InlineData("127.0.0.1:8080", "http://127.0.0.1:8080/")]
        [InlineData("192.168.1.20/dashboard", "http://192.168.1.20/dashboard")]
        [InlineData("intranet/wiki", "http://intranet/wiki")]
        [InlineData("8.8.8.8", "https://8.8.8.8/")]
        [InlineData("\"https://example.com/a b\"", "https://example.com/a%20b")]
        [InlineData("//cdn.example.com/x", "https://cdn.example.com/x")]
        [InlineData("bücher.example", "https://bücher.example/")]
        public void Normalizes(string input, string expected)
        {
            var r = UrlNormalizer.Normalize(input);
            Assert.True(r.Success, r.Error);
            Assert.Equal(expected, r.Url);
        }

        [Theory]
        [InlineData("")]
        [InlineData("   ")]
        [InlineData("javascript:alert(1)")]
        [InlineData("ftp://example.com")]
        [InlineData("file:///C:/x.html")]
        [InlineData("C:\\site\\index.html")]
        [InlineData("exa mple.com")]
        [InlineData("https:example.com")]
        [InlineData("-bad-.com")]
        [InlineData("ms-msdt:/id")]
        public void Rejects(string input)
        {
            var r = UrlNormalizer.Normalize(input);
            Assert.False(r.Success);
            Assert.False(string.IsNullOrEmpty(r.Error));
        }

        [Fact]
        public void LocalPathsSuggestInsertLocalWebsite()
        {
            Assert.True(UrlNormalizer.Normalize(@"C:\Sites\demo\index.html").LooksLikeLocalPath);
            Assert.True(UrlNormalizer.Normalize("file:///C:/demo/index.html").LooksLikeLocalPath);
        }

        [Theory]
        [InlineData("localhost", true)]
        [InlineData("app.localhost", true)]
        [InlineData("10.0.0.5", true)]
        [InlineData("172.20.1.1", true)]
        [InlineData("172.32.1.1", false)]
        [InlineData("wiki", true)]
        [InlineData("example.com", false)]
        public void PrefersHttpForLocalHosts(string host, bool expected) => Assert.Equal(expected, UrlNormalizer.PrefersHttp(host));
    }

    public class UrlSafetyTests
    {
        [Theory]
        [InlineData("https://example.com", true)]
        [InlineData("http://example.com", true)]
        [InlineData("about:blank", true)]
        [InlineData("about:settings", false)]
        [InlineData("javascript:alert(1)", false)]
        [InlineData("file:///C:/Windows/win.ini", false)]
        [InlineData("ms-msdt:/id PCWDiagnostic", false)]
        [InlineData("edge://settings", false)]
        [InlineData("view-source:https://example.com", false)]
        [InlineData("blob:https://example.com/uuid", true)]
        [InlineData("not a url", false)]
        public void Navigation(string url, bool allowed) => Assert.Equal(allowed, UrlSafety.IsNavigationAllowed(url));

        [Fact]
        public void ExternalBrowserOnlyGetsWebAddresses()
        {
            Assert.True(UrlSafety.IsSafeForExternalBrowser("https://example.com/x"));
            Assert.False(UrlSafety.IsSafeForExternalBrowser("file:///C:/x"));
            Assert.False(UrlSafety.IsSafeForExternalBrowser("cmd.exe"));
            Assert.False(UrlSafety.IsSafeForExternalBrowser(null));
        }
    }

    public class SensitiveUrlTests
    {
        [Theory]
        [InlineData("https://user:secret@example.com/")]
        [InlineData("https://example.com/?access_token=abc123")]
        [InlineData("https://example.com/cb#id_token=eyJhbGciOiJIUzI1NiJ9.eyJzdWIiOiIxMjM0NTY3ODkwIn0.abcdefgh")]
        [InlineData("https://example.com/?apikey=XYZ")]
        [InlineData("https://bucket.s3.amazonaws.com/f?X-Amz-Signature=deadbeef")]
        [InlineData("https://example.com/?password=hunter2")]
        [InlineData("https://example.com/?x=aaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaaa")]
        public void Flags(string url) => Assert.True(SensitiveUrlDetector.IsSensitive(url));

        [Theory]
        [InlineData("https://example.com/")]
        [InlineData("https://example.com/search?q=powerpoint&page=2")]
        [InlineData("https://www.youtube.com/watch?v=abc123XYZ")]
        [InlineData("https://example.com/?token=")]
        public void DoesNotFlag(string url) => Assert.False(SensitiveUrlDetector.IsSensitive(url));
    }

    public class UrlRedactorTests
    {
        [Fact]
        public void DropsQueryValuesFragmentsAndUserInfo()
        {
            string r = UrlRedactor.Redact("https://bob:pw@example.com:8443/a/b?token=secret&x=1#frag");
            Assert.Equal("https://example.com:8443/a/b?[2 parameters redacted]#[redacted]", r);
            Assert.DoesNotContain("secret", r);
            Assert.DoesNotContain("bob", r);
        }

        [Fact]
        public void ShortensLongPathSegments()
        {
            string r = UrlRedactor.Redact("https://example.com/reset/0123456789abcdef0123456789abcdef0123/done");
            Assert.Equal("https://example.com/reset/012345…/done", r);
        }

        [Fact]
        public void HandlesOddInput()
        {
            Assert.Equal("", UrlRedactor.Redact(null));
            Assert.Equal("[unparsed address]", UrlRedactor.Redact("::::"));
            Assert.Equal("data:[redacted]", UrlRedactor.Redact("data:text/html,<b>x</b>"));
        }
    }
}
