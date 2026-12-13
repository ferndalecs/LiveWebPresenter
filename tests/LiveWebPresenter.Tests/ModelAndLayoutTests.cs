using System.Linq;
using LiveWebPresenter.Models;
using LiveWebPresenter.Services;
using Xunit;

namespace LiveWebPresenter.Tests
{
    public class ConfigSerializerTests
    {
        [Fact]
        public void RoundTripsEverySetting()
        {
            var c = new WebPageConfig
            {
                Id = "lwp-abc", Kind = SourceKind.LocalFolder, LocalPath = @"C:\Sites\Demo", LocalEntry = "index.html", PackageId = "pkg-1",
                ZoomPercent = 150, AutoStart = false, StartMuted = true, AllowAudio = false, RefreshOnSlideEnter = true, RememberState = false,
                ShowNavigationControls = true, AllowScrolling = false, EnableInteraction = false, FitToSlide = true, LoadTimeoutSeconds = 45,
                UsePreviewWhenInactive = false, ScaleWithSlide = false, StopAudioOnLeave = false, DisplayName = "Demo",
            };
            var back = ConfigSerializer.FromJson(ConfigSerializer.ToJson(c));
            foreach (var p in typeof(WebPageConfig).GetProperties().Where(p => p.CanWrite))
                Assert.Equal(p.GetValue(c), p.GetValue(back));
        }

        [Fact]
        public void MissingFieldsGetDefaults()
        {
            var c = ConfigSerializer.FromJson("{\"url\":\"https://example.com/\"}");
            Assert.Equal("https://example.com/", c.Url);
            Assert.True(c.AutoStart);
            Assert.True(c.AllowAudio);
            Assert.True(c.StopAudioOnLeave);
            Assert.Equal(100, c.ZoomPercent);
            Assert.Equal(30, c.LoadTimeoutSeconds);
        }

        [Theory]
        [InlineData(null)]
        [InlineData("")]
        [InlineData("not json")]
        [InlineData("{\"zoom\":\"abc\"}")]
        public void DamagedDataReturnsNull(string json) => Assert.Null(ConfigSerializer.FromJson(json));

        [Fact]
        public void OutOfRangeValuesAreClamped()
        {
            var c = ConfigSerializer.FromJson("{\"zoom\":5000,\"timeout\":1,\"kind\":42}");
            Assert.Equal(WebPageConfig.MaxZoom, c.ZoomPercent);
            Assert.Equal(WebPageConfig.MinTimeoutSeconds, c.LoadTimeoutSeconds);
            Assert.Equal(SourceKind.Url, c.Kind);
        }

        [Fact]
        public void NeverContainsCookieOrPasswordFields()
        {
            var names = typeof(WebPageConfig).GetProperties().Select(p => p.Name.ToLowerInvariant());
            Assert.DoesNotContain(names, n => n.Contains("cookie") || n.Contains("password") || n.Contains("token") || n.Contains("session"));
        }

        [Fact]
        public void DescribeHidesQueryString()
        {
            Assert.Equal("example.com", new WebPageConfig { Url = "https://example.com/a?token=x" }.Describe());
            Assert.Equal("Demo", new WebPageConfig { Kind = SourceKind.LocalFolder, LocalPath = @"C:\Sites\Demo\" }.Describe());
        }
    }

    public class LayoutMathTests
    {
        [Fact]
        public void MapsShapeOnExactFit()
        {
            // 16:9 slide (960x540 pt) on a 1920x1080 window: scale 2.
            var r = LayoutMath.MapToLetterboxedSlide(1920, 1080, 960, 540, new PointRect(96, 54, 768, 432));
            Assert.Equal(new PixelRect(192, 108, 1536, 864), r);
        }

        [Fact]
        public void PillarboxesWideWindows()
        {
            // 4:3 slide (720x540) on 1920x1080: scale 2, 240 px bars left and right.
            var r = LayoutMath.MapToLetterboxedSlide(1920, 1080, 720, 540, new PointRect(0, 0, 720, 540));
            Assert.Equal(new PixelRect(240, 0, 1440, 1080), r);
        }

        [Fact]
        public void LetterboxesTallWindows()
        {
            var r = LayoutMath.MapToLetterboxedSlide(1000, 1000, 960, 540, new PointRect(0, 0, 960, 540));
            Assert.Equal(0, r.X);
            Assert.Equal(1000, r.Width);
            Assert.Equal(219, r.Y); // (1000 - 562.5) / 2 = 218.75
        }

        [Fact]
        public void AdjacentShapesShareEdges()
        {
            var a = LayoutMath.MapToLetterboxedSlide(1366, 768, 960, 540, new PointRect(0, 0, 333.3, 100));
            var b = LayoutMath.MapToLetterboxedSlide(1366, 768, 960, 540, new PointRect(333.3, 0, 333.3, 100));
            Assert.Equal(a.Right, b.X);
        }

        [Fact]
        public void DegenerateInputGivesEmptyRect() =>
            Assert.True(LayoutMath.MapToLetterboxedSlide(0, 0, 960, 540, new PointRect(0, 0, 10, 10)).IsEmpty);

        [Theory]
        // shape 720 pt = 960 CSS px. Shown 1920 px wide at 100% scaling → zoom 2.
        [InlineData(1920, 720, 1.0, 100, true, 2.0)]
        // Same at 200% Windows scaling: rasterization already doubles, zoom stays 1.
        [InlineData(1920, 720, 2.0, 100, true, 1.0)]
        // User zoom 150% multiplies.
        [InlineData(960, 720, 1.0, 150, true, 1.5)]
        // Without scale-with-slide only the user zoom applies.
        [InlineData(400, 720, 1.0, 125, false, 1.25)]
        // Clamped to WebView2's supported range.
        [InlineData(10, 720, 1.0, 100, true, 0.25)]
        [InlineData(20000, 720, 1.0, 500, true, 5.0)]
        public void EffectiveZoom(int px, double pts, double raster, int zoom, bool scale, double expected) =>
            Assert.Equal(expected, LayoutMath.EffectiveZoom(px, pts, raster, zoom, scale), 3);

        [Fact]
        public void FitAndResetSizes()
        {
            var fit = LayoutMath.FitToSlide(960, 540);
            Assert.Equal(960, fit.Width);
            var w = LayoutMath.FitToWidth(new PointRect(100, 100, 400, 300), 960, 540);
            Assert.Equal(960, w.Width);
            Assert.Equal(540, w.Height); // 4:3 at full width would be 720 tall, limited to the slide
            var d = LayoutMath.DefaultSize(960, 540);
            Assert.Equal(768, d.Width, 3);
            Assert.Equal(432, d.Height, 3);
            Assert.Equal(96, d.Left, 3);
            var d43 = LayoutMath.DefaultSize(720, 540);
            Assert.True(d43.Height <= 540 * 0.8 + 0.001);
        }

        [Fact]
        public void ZoomSteps()
        {
            Assert.Equal(110, LayoutMath.ZoomIn(100));
            Assert.Equal(90, LayoutMath.ZoomOut(100));
            Assert.Equal(500, LayoutMath.ZoomIn(500));
            Assert.Equal(25, LayoutMath.ZoomOut(25));
            Assert.Equal(125, LayoutMath.ZoomIn(115));
        }
    }

    public class IdGeneratorTests
    {
        [Fact]
        public void NewIdsAreValidAndUnique()
        {
            var ids = Enumerable.Range(0, 1000).Select(_ => IdGenerator.NewId()).ToList();
            Assert.All(ids, id => Assert.True(IdGenerator.IsValid(id)));
            Assert.Equal(ids.Count, ids.Distinct().Count());
        }

        [Fact]
        public void CopiesAfterTheFirstNeedNewIds()
        {
            var positions = IdGenerator.PositionsNeedingNewId(new[] { "lwp-aaaaaaaa", "lwp-bbbbbbbb", "lwp-aaaaaaaa", null, "bad", "lwp-aaaaaaaa" });
            Assert.Equal(new[] { 2, 3, 4, 5 }, positions);
        }

        [Fact]
        public void NoDuplicatesNoChanges() =>
            Assert.Empty(IdGenerator.PositionsNeedingNewId(new[] { "lwp-aaaaaaaa", "lwp-bbbbbbbb" }));
    }

    public class ErrorCatalogTests
    {
        [Theory]
        [InlineData("HostNameNotResolved", true, ErrorKind.DnsFailure)]
        [InlineData("HostNameNotResolved", false, ErrorKind.NoInternet)]
        [InlineData("Disconnected", true, ErrorKind.NoInternet)]
        [InlineData("Timeout", true, ErrorKind.Timeout)]
        [InlineData("CertificateExpired", true, ErrorKind.Certificate)]
        [InlineData("CertificateIsInvalid", true, ErrorKind.Certificate)]
        [InlineData("CannotConnect", true, ErrorKind.SiteUnavailable)]
        [InlineData("ValidAuthenticationCredentialsRequired", true, ErrorKind.AuthenticationRequired)]
        [InlineData("SomethingNew", true, ErrorKind.Unknown)]
        public void MapsWebView2Statuses(string status, bool online, ErrorKind expected) =>
            Assert.Equal(expected, ErrorCatalog.FromWebErrorStatus(status, online));

        [Fact]
        public void EveryKindHasFriendlyTextAndARecovery()
        {
            foreach (ErrorKind k in System.Enum.GetValues(typeof(ErrorKind)))
            {
                var info = ErrorCatalog.For(k, "example.com");
                Assert.False(string.IsNullOrWhiteSpace(info.Title));
                Assert.False(string.IsNullOrWhiteSpace(info.Message));
                Assert.NotEqual(RecoveryAction.None, info.Actions);
            }
        }

        [Fact]
        public void CertificateErrorsNeverOfferToOpenAnyway() =>
            Assert.Equal(RecoveryAction.None, ErrorCatalog.For(ErrorKind.Certificate).Actions & RecoveryAction.OpenExternal);

        [Fact]
        public void CancelledNavigationsAreIgnored() => Assert.True(ErrorCatalog.IsIgnorable("OperationCanceled"));
    }
}
