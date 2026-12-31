using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;

namespace OfficeAi.Shared
{
    /// <summary>save_skill's images: local image files stored under templates/images/ (a logo, a photo). Checked here before
    /// anything is written; SkillSave reads the bytes.</summary>
    public static class SkillImages
    {
        public const string Folder = "templates/images/";

        /// <returns>Skill path to source file.</returns>
        public static Dictionary<string, string> Read(JsonElement images)
        {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (JsonElement item in images.EnumerateArray())
            {
                string source = item.ValueKind == JsonValueKind.Object && item.TryGetProperty("path", out var p) && p.ValueKind == JsonValueKind.String ? p.GetString() : null;
                string error = PathGuard.LocalFileError(source);
                if (error != null) throw SkillPackage.Bad("bad_file", "images: " + error);
                string asName = item.TryGetProperty("name", out var n) && n.ValueKind == JsonValueKind.String && !string.IsNullOrWhiteSpace(n.GetString()) ? n.GetString() : Path.GetFileName(source.Trim());
                // The file itself must be an image: the name it is stored under is only a label.
                if (!SkillSave.ImageExtensions.Contains(Path.GetExtension(source.Trim()).ToLowerInvariant()))
                    throw SkillPackage.Bad("bad_file", "images: '" + Path.GetFileName(source.Trim()) + "' is not an image type a skill can store (" + string.Join(", ", SkillSave.ImageExtensions) + ").");
                string name = SkillEmailTemplate.SafeName(asName);
                string ext = Path.GetExtension(name).ToLowerInvariant();
                if (!SkillSave.ImageExtensions.Contains(ext))
                    throw SkillPackage.Bad("bad_file", "images: '" + name + "' is not an image type a skill can store (" + string.Join(", ", SkillSave.ImageExtensions) + ").");
                long size = new FileInfo(source.Trim()).Length;
                if (size > SkillSave.MaxImageBytes)
                    throw SkillPackage.Bad("file_too_large", "images: '" + name + "' is " + size / 1024 + " KB; an image can be at most " + SkillSave.MaxImageBytes / 1024 / 1024 + " MB.");
                string key = Folder + name;
                if (result.ContainsKey(key)) throw SkillPackage.Bad("duplicate_path", key + " is listed twice.");
                result[key] = source.Trim();
            }
            return result;
        }
    }
}
