using System;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security;
using System.Security.Cryptography;
using System.Xml.Linq;

namespace LiveWebPresenter.Services
{
    public sealed class PackageTooLargeException : Exception
    {
        public PackageTooLargeException(string message) : base(message) { }
    }

    /// <summary>A local website stored inside the presentation (as a custom XML part).</summary>
    public sealed class SitePackage
    {
        public string Id { get; set; }
        public string Name { get; set; }
        public string Entry { get; set; }
        public byte[] Zip { get; set; }
    }

    /// <summary>
    /// Packs a local website folder into a zip so it can travel inside the .pptx, and unpacks it
    /// safely (no paths outside the target, size limits) on the presenting computer.
    /// </summary>
    public static class SitePackager
    {
        public const string XmlNamespace = "urn:liveweb-presenter:package:v1";
        public const long MaxZipBytes = 25L * 1024 * 1024;
        public const long MaxUnpackedBytes = 200L * 1024 * 1024;
        public const int MaxFiles = 5000;

        public static byte[] CreateZip(string folder)
        {
            string root = Path.GetFullPath(folder).TrimEnd('\\');
            var files = Directory.EnumerateFiles(root, "*", SearchOption.AllDirectories)
                .Where(f => !f.Substring(root.Length).Split('\\').Any(p => p.Equals(".git", StringComparison.OrdinalIgnoreCase)))
                .ToList();
            if (files.Count > MaxFiles) throw new PackageTooLargeException("The website has more than " + MaxFiles + " files.");
            long total = files.Sum(f => new FileInfo(f).Length);
            if (total > MaxUnpackedBytes) throw new PackageTooLargeException("The website is larger than " + (MaxUnpackedBytes / 1024 / 1024) + " MB.");

            using (var ms = new MemoryStream())
            {
                using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
                {
                    foreach (var f in files)
                    {
                        string rel = f.Substring(root.Length + 1).Replace('\\', '/');
                        zip.CreateEntryFromFile(f, rel, CompressionLevel.Optimal);
                    }
                }
                if (ms.Length > MaxZipBytes)
                    throw new PackageTooLargeException("The compressed website is " + (ms.Length / 1024 / 1024) + " MB; the limit for embedding is " + (MaxZipBytes / 1024 / 1024) + " MB.");
                return ms.ToArray();
            }
        }

        public static string ComputeId(byte[] zip)
        {
            using (var sha = SHA256.Create())
                return "pkg-" + BitConverter.ToString(sha.ComputeHash(zip), 0, 12).Replace("-", "").ToLowerInvariant();
        }

        /// <summary>Unpacks into <paramref name="packagesRoot"/>\id (reused when already complete). Returns the folder.</summary>
        public static string Extract(byte[] zipBytes, string id, string packagesRoot)
        {
            if (string.IsNullOrEmpty(id) || id.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || id.Contains(".."))
                throw new ArgumentException("Invalid package id.");
            string dest = Path.Combine(packagesRoot, id);
            string marker = Path.Combine(dest, ".liveweb-complete");
            if (File.Exists(marker)) return dest;

            string tmp = dest + ".partial-" + Guid.NewGuid().ToString("N").Substring(0, 8);
            Directory.CreateDirectory(tmp);
            try
            {
                long total = 0; int count = 0;
                using (var zip = new ZipArchive(new MemoryStream(zipBytes), ZipArchiveMode.Read))
                {
                    foreach (var entry in zip.Entries)
                    {
                        if (++count > MaxFiles) throw new PackageTooLargeException("Too many files in package.");
                        total += entry.Length;
                        if (total > MaxUnpackedBytes) throw new PackageTooLargeException("Package too large.");
                        string rel = entry.FullName.Replace('/', '\\');
                        if (rel.Length == 0 || rel.EndsWith("\\")) continue;
                        if (Path.IsPathRooted(rel) || rel.Split('\\').Any(p => p == ".." || p.Contains(":")))
                            throw new SecurityException("The package contains an unsafe path: " + entry.FullName);
                        string target = Path.GetFullPath(Path.Combine(tmp, rel));
                        if (!LocalSiteService.IsInside(tmp, target)) throw new SecurityException("The package contains an unsafe path.");
                        Directory.CreateDirectory(Path.GetDirectoryName(target));
                        entry.ExtractToFile(target, true);
                    }
                }
                File.WriteAllText(Path.Combine(tmp, ".liveweb-complete"), DateTime.UtcNow.ToString("o"));
                if (Directory.Exists(dest)) Directory.Delete(dest, true);
                Directory.Move(tmp, dest);
                return dest;
            }
            catch
            {
                try { Directory.Delete(tmp, true); } catch { }
                throw;
            }
        }

        public static string ToXml(SitePackage p)
        {
            XNamespace ns = XmlNamespace;
            return new XDocument(new XElement(ns + "package",
                new XAttribute("id", p.Id), new XAttribute("name", p.Name ?? ""), new XAttribute("entry", p.Entry ?? ""),
                new XElement(ns + "data", Convert.ToBase64String(p.Zip)))).ToString(SaveOptions.DisableFormatting);
        }

        public static SitePackage FromXml(string xml)
        {
            try
            {
                XNamespace ns = XmlNamespace;
                var root = XDocument.Parse(xml).Root;
                if (root == null || root.Name != ns + "package") return null;
                return new SitePackage
                {
                    Id = (string)root.Attribute("id"),
                    Name = (string)root.Attribute("name"),
                    Entry = (string)root.Attribute("entry"),
                    Zip = Convert.FromBase64String((string)root.Element(ns + "data") ?? ""),
                };
            }
            catch (Exception) { return null; }
        }
    }
}
