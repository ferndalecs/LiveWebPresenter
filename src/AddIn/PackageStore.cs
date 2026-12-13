using System;
using System.IO;
using LiveWebPresenter.Services;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace LiveWebPresenter.AddIn
{
    /// <summary>
    /// Local websites embedded in a presentation are stored as custom XML parts (zip, base64)
    /// so they travel with the .pptx/.pptm/.ppsx file. Unpacked copies are cached per user.
    /// </summary>
    internal static class PackageStore
    {
        /// <summary>Packs <paramref name="folder"/> into the presentation and returns the package id.</summary>
        public static string Embed(PowerPoint.Presentation pres, string folder, string entry, string name)
        {
            byte[] zip = SitePackager.CreateZip(folder);
            string id = SitePackager.ComputeId(zip);
            if (FindPart(pres, id) == null)
                pres.CustomXMLParts.Add(SitePackager.ToXml(new SitePackage { Id = id, Name = name, Entry = entry, Zip = zip }));
            SitePackager.Extract(zip, id, AppPaths.Packages);
            Log.Info("Embedded local website " + id + " (" + zip.Length / 1024 + " KB)");
            return id;
        }

        /// <summary>The unpacked folder for a package: from the cache, or unpacked from the presentation.</summary>
        public static string ResolveFolder(PowerPoint.Presentation pres, string id)
        {
            if (string.IsNullOrEmpty(id)) return null;
            string cached = Path.Combine(AppPaths.Packages, id);
            if (File.Exists(Path.Combine(cached, ".liveweb-complete"))) return cached;
            var part = FindPart(pres, id);
            if (part == null) return null;
            try
            {
                var pkg = SitePackager.FromXml(part.XML);
                return pkg == null ? null : SitePackager.Extract(pkg.Zip, id, AppPaths.Packages);
            }
            catch (Exception ex) { Log.Error("Unpacking embedded website failed", ex); return null; }
        }

        /// <summary>
        /// After slides were copied into another presentation, the shape refers to a package that
        /// presentation does not contain yet: copy it over from the local cache so it keeps working.
        /// </summary>
        public static bool EnsureEmbedded(PowerPoint.Presentation pres, string id, string entry, string name)
        {
            if (string.IsNullOrEmpty(id) || FindPart(pres, id) != null) return false;
            string cached = Path.Combine(AppPaths.Packages, id);
            if (!File.Exists(Path.Combine(cached, ".liveweb-complete"))) return false;
            try
            {
                string marker = Path.Combine(cached, ".liveweb-complete");
                string tmpMarker = marker + ".hold";
                File.Move(marker, tmpMarker);
                byte[] zip;
                try { zip = SitePackager.CreateZip(cached); }
                finally { File.Move(tmpMarker, marker); }
                pres.CustomXMLParts.Add(SitePackager.ToXml(new SitePackage { Id = id, Name = name, Entry = entry, Zip = zip }));
                Log.Info("Re-embedded package " + id + " into another presentation");
                return true;
            }
            catch (Exception ex) { Log.Error("Re-embedding package failed", ex); return false; }
        }

        private static Office.CustomXMLPart FindPart(PowerPoint.Presentation pres, string id)
        {
            try
            {
                foreach (Office.CustomXMLPart part in pres.CustomXMLParts.SelectByNamespace(SitePackager.XmlNamespace))
                {
                    var root = part.DocumentElement;
                    if (root == null) continue;
                    foreach (Office.CustomXMLNode attr in root.Attributes)
                        if (attr.BaseName == "id" && attr.NodeValue == id) return part;
                }
            }
            catch (Exception ex) { Log.Warn("Searching embedded websites failed: " + ex.Message); }
            return null;
        }
    }
}
