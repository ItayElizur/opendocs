using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace OfficeAi.Shared
{
    /// <summary>Office's own installed .thmx themes, chosen by plain name ("Film Burn"), never by path. The pure part: name checks and matching.</summary>
    public static class OfficeThemes
    {
        /// <summary>Null when name is a plain theme name; else why not. No separators, drive, dots or other path characters.</summary>
        public static string CheckName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return "officeTheme is empty.";
            if (name.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0 || name.Contains("..") || name.EndsWith(".", StringComparison.Ordinal))
                return "officeTheme must be a plain theme name such as \"Film Burn\", not a path.";
            return null;
        }

        /// <summary>The .thmx files whose name (without extension) equals name, ignoring case; the earliest in the list wins (folder order).</summary>
        public static string Pick(string name, IEnumerable<string> files)
        {
            return files.FirstOrDefault(f => string.Equals(Path.GetExtension(f), ".thmx", StringComparison.OrdinalIgnoreCase)
                && string.Equals(Path.GetFileNameWithoutExtension(f), name.Trim(), StringComparison.OrdinalIgnoreCase));
        }

        /// <summary>Distinct theme names of the .thmx files, in order.</summary>
        public static List<string> Names(IEnumerable<string> files)
        {
            return files.Where(f => string.Equals(Path.GetExtension(f), ".thmx", StringComparison.OrdinalIgnoreCase))
                .Select(Path.GetFileNameWithoutExtension).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
        }
    }
}
