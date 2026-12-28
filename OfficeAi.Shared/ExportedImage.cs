using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Xml.Linq;

namespace OfficeAi.Shared
{
    /// <summary>export_image (Word, PowerPoint): a picture of the open document written to a file the model can pass on, for example in
    /// save_skill's images. The files go to a staging folder in the app's data folder; the ones older than a week are removed on the next export.</summary>
    public static class ExportedImage
    {
        public static string StagingFolder(string addIn) { return Path.Combine(DataPaths.For(addIn), "Images"); }

        /// <summary>A new, unused path in the staging folder: name made safe, ext (".png") added or kept when it is one a skill stores.</summary>
        public static string NewPath(string addIn, string name, string fallbackName, string ext)
        {
            string dir = StagingFolder(addIn);
            Directory.CreateDirectory(dir);
            foreach (string old in Directory.GetFiles(dir))
                try { if (File.GetLastWriteTimeUtc(old) < DateTime.UtcNow.AddDays(-7)) File.Delete(old); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            string safe = SkillEmailTemplate.SafeName(string.IsNullOrWhiteSpace(name) ? fallbackName : name);
            string stem = Path.GetFileNameWithoutExtension(safe);
            string given = Path.GetExtension(safe).ToLowerInvariant();
            string useExt = SkillSave.ImageExtensions.Contains(given) ? given : ext;
            string path = Path.Combine(dir, stem + useExt);
            for (int n = 2; File.Exists(path); n++) path = Path.Combine(dir, stem + "-" + n + useExt);
            return path;
        }

        /// <summary>The media files (/word/media/..) of a Word Range.WordOpenXML document (flat OPC), name to bytes, in package order.</summary>
        public static List<KeyValuePair<string, byte[]>> FlatOpcMedia(string xml)
        {
            XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
            var found = new List<KeyValuePair<string, byte[]>>();
            foreach (XElement part in XDocument.Parse(xml).Descendants(pkg + "part"))
            {
                string name = (string)part.Attribute(pkg + "name") ?? "";
                XElement data = part.Element(pkg + "binaryData");
                if (data == null || name.IndexOf("/media/", StringComparison.OrdinalIgnoreCase) < 0) continue;
                found.Add(new KeyValuePair<string, byte[]>(name, Convert.FromBase64String(string.Concat(data.Value.Where(c => !char.IsWhiteSpace(c))))));
            }
            return found;
        }
    }
}
