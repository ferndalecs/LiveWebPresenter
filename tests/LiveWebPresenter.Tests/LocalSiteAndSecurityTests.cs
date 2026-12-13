using System;
using System.IO;
using System.IO.Compression;
using System.Security;
using LiveWebPresenter.Models;
using LiveWebPresenter.Security;
using LiveWebPresenter.Services;
using Xunit;

namespace LiveWebPresenter.Tests
{
    public sealed class TempDir : IDisposable
    {
        public string Path { get; } = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "lwp-test-" + Guid.NewGuid().ToString("N"));
        public TempDir() { Directory.CreateDirectory(Path); }
        public string File(string rel, string content = "x")
        {
            string f = System.IO.Path.Combine(Path, rel);
            Directory.CreateDirectory(System.IO.Path.GetDirectoryName(f));
            System.IO.File.WriteAllText(f, content);
            return f;
        }
        public void Dispose() { try { Directory.Delete(Path, true); } catch { } }
    }

    public class LocalSiteTests
    {
        [Fact]
        public void FindsIndexFirst()
        {
            using (var d = new TempDir())
            {
                d.File("about.html"); d.File("index.html");
                Assert.Equal("index.html", LocalSiteService.FindEntry(d.Path));
            }
        }

        [Fact]
        public void FallsBackToAnyHtml()
        {
            using (var d = new TempDir())
            {
                d.File("zeta.htm"); d.File("alpha.html"); d.File("notes.txt");
                Assert.Equal("alpha.html", LocalSiteService.FindEntry(d.Path));
            }
        }

        [Fact]
        public void NoHtmlNoEntry()
        {
            using (var d = new TempDir()) { d.File("a.txt"); Assert.Null(LocalSiteService.FindEntry(d.Path)); }
        }

        [Fact]
        public void ResolvesFolderToVirtualHttpsAddress()
        {
            using (var d = new TempDir())
            {
                d.File("index.html");
                var site = LocalSiteService.Resolve(new WebPageConfig { Kind = SourceKind.LocalFolder, LocalPath = d.Path });
                Assert.True(site.Ok, site.Error);
                Assert.StartsWith("https://lwp-", site.Url);
                Assert.EndsWith(".liveweb.example/index.html", site.Url);
                Assert.True(LocalSiteService.IsVirtualHost(new Uri(site.Url).Host));
            }
        }

        [Fact]
        public void ResolvesSingleFileWithEscapedName()
        {
            using (var d = new TempDir())
            {
                string f = d.File(@"site\my page.html");
                var site = LocalSiteService.Resolve(new WebPageConfig { Kind = SourceKind.LocalFile, LocalPath = f });
                Assert.True(site.Ok, site.Error);
                Assert.EndsWith("/my%20page.html", site.Url);
            }
        }

        [Fact]
        public void MissingFolderIsExplained()
        {
            var site = LocalSiteService.Resolve(new WebPageConfig { Kind = SourceKind.LocalFolder, LocalPath = @"C:\does\not\exist\lwp" });
            Assert.False(site.Ok);
            Assert.Contains("could not be found", site.Error);
        }

        [Fact]
        public void EntryCannotEscapeTheFolder()
        {
            using (var d = new TempDir())
            {
                d.File("index.html");
                var site = LocalSiteService.Resolve(new WebPageConfig { Kind = SourceKind.LocalFolder, LocalPath = d.Path, LocalEntry = @"..\..\Windows\win.ini" });
                Assert.False(site.Ok);
            }
        }

        [Fact]
        public void VirtualHostIsStablePerFolder()
        {
            Assert.Equal(LocalSiteService.VirtualHostFor(@"C:\Sites\A"), LocalSiteService.VirtualHostFor(@"c:\sites\a\"));
            Assert.NotEqual(LocalSiteService.VirtualHostFor(@"C:\Sites\A"), LocalSiteService.VirtualHostFor(@"C:\Sites\B"));
        }

        [Fact]
        public void BroadFoldersAreRefused()
        {
            Assert.True(LocalSiteService.IsTooBroad(@"C:\"));
            Assert.True(LocalSiteService.IsTooBroad(Environment.GetFolderPath(Environment.SpecialFolder.Desktop)));
            Assert.True(LocalSiteService.IsTooBroad(Environment.GetFolderPath(Environment.SpecialFolder.UserProfile)));
            using (var d = new TempDir()) Assert.False(LocalSiteService.IsTooBroad(d.Path));
        }
    }

    public class SitePackagerTests
    {
        [Fact]
        public void PackAndUnpackRoundTrip()
        {
            using (var src = new TempDir())
            using (var cache = new TempDir())
            {
                src.File("index.html", "<h1>hi</h1>");
                src.File(@"assets\img\a.txt", "nested");
                src.File(@".git\config", "should be skipped");
                byte[] zip = SitePackager.CreateZip(src.Path);
                string id = SitePackager.ComputeId(zip);
                string folder = SitePackager.Extract(zip, id, cache.Path);
                Assert.Equal("<h1>hi</h1>", File.ReadAllText(Path.Combine(folder, "index.html")));
                Assert.Equal("nested", File.ReadAllText(Path.Combine(folder, "assets", "img", "a.txt")));
                Assert.False(Directory.Exists(Path.Combine(folder, ".git")));
                Assert.Equal(folder, SitePackager.Extract(zip, id, cache.Path)); // cached
            }
        }

        [Fact]
        public void RejectsZipSlip()
        {
            using (var cache = new TempDir())
            {
                byte[] evil;
                using (var ms = new MemoryStream())
                {
                    using (var z = new ZipArchive(ms, ZipArchiveMode.Create, true))
                    using (var w = new StreamWriter(z.CreateEntry("../../evil.txt").Open())) w.Write("x");
                    evil = ms.ToArray();
                }
                Assert.Throws<SecurityException>(() => SitePackager.Extract(evil, "pkg-evil", cache.Path));
                Assert.False(File.Exists(Path.Combine(cache.Path, "..", "evil.txt")));
                Assert.False(Directory.Exists(Path.Combine(cache.Path, "pkg-evil")));
            }
        }

        [Fact]
        public void RejectsBadIds()
        {
            using (var cache = new TempDir())
                Assert.Throws<ArgumentException>(() => SitePackager.Extract(new byte[0], @"..\x", cache.Path));
        }

        [Fact]
        public void XmlRoundTrip()
        {
            var p = new SitePackage { Id = "pkg-1", Name = "Demo & co", Entry = "index.html", Zip = new byte[] { 1, 2, 3 } };
            var back = SitePackager.FromXml(SitePackager.ToXml(p));
            Assert.Equal("pkg-1", back.Id);
            Assert.Equal("Demo & co", back.Name);
            Assert.Equal(new byte[] { 1, 2, 3 }, back.Zip);
            Assert.Null(SitePackager.FromXml("<other/>"));
            Assert.Null(SitePackager.FromXml("not xml"));
        }
    }

    public class TrustStoreTests
    {
        [Fact]
        public void KeysAreOrigins()
        {
            Assert.Equal("https://example.com", TrustStore.KeyFor(new WebPageConfig { Url = "https://Example.com/a?b=c" }));
            Assert.Equal("http://localhost:3000", TrustStore.KeyFor(new WebPageConfig { Url = "http://localhost:3000/x" }));
            Assert.Equal("package:pkg-1", TrustStore.KeyFor(new WebPageConfig { Kind = SourceKind.LocalFolder, PackageId = "PKG-1" }));
            Assert.StartsWith("local:", TrustStore.KeyFor(new WebPageConfig { Kind = SourceKind.LocalFolder, LocalPath = @"C:\Sites\X" }));
        }

        [Fact]
        public void UntrustedUntilTrusted()
        {
            var s = new GlobalSettings();
            var cfg = new WebPageConfig { Url = "https://example.com/" };
            Assert.Single(TrustStore.Untrusted(s, new[] { cfg, cfg }));
            Assert.True(TrustStore.Trust(s, TrustStore.KeyFor(cfg)));
            Assert.False(TrustStore.Trust(s, TrustStore.KeyFor(cfg)));
            Assert.Empty(TrustStore.Untrusted(s, new[] { cfg }));
        }

        [Fact]
        public void PromptCanBeTurnedOff()
        {
            var s = new GlobalSettings { AskBeforeLoadingUnfamiliarContent = false };
            Assert.True(TrustStore.IsTrusted(s, "https://unknown.example"));
        }
    }

    public class SettingsStoreTests
    {
        [Fact]
        public void SavesAndLoads()
        {
            using (var d = new TempDir())
            {
                AppPaths.OverrideRoot(d.Path);
                try
                {
                    SettingsStore.ResetForTests();
                    var s = SettingsStore.Load();
                    Assert.True(s.AllowAutoplayWithSound);
                    s.AllowDownloads = true;
                    s.TrustedSources.Add("https://example.com");
                    SettingsStore.Save(s);
                    var back = SettingsStore.Load();
                    Assert.True(back.AllowDownloads);
                    Assert.Contains("https://example.com", back.TrustedSources);
                    File.WriteAllText(AppPaths.SettingsFile, "{ broken");
                    Assert.False(SettingsStore.Load().AllowDownloads); // damaged file → defaults, no exception
                }
                finally { AppPaths.OverrideRoot(null); SettingsStore.ResetForTests(); }
            }
        }
    }
}
