using System.Collections.Generic;

namespace OfficeAi.Shared
{
    /// <summary>
    /// One line describing a paragraph a write tool just created, so the model can compare it with what it
    /// asked for: "[7] Body Text, bullet L2, RTL, centered, Calibri 11, bold".
    /// </summary>
    public static class ParagraphReport
    {
        /// <param name="list">null for a plain paragraph, otherwise e.g. "bullet L2" or "number L1".</param>
        /// <param name="alignment">null for the default (left or start), otherwise e.g. "centered".</param>
        /// <param name="direct">Formatting that differs from the style: font name, size, "bold", ...</param>
        /// <param name="mixed">Some formatting varies inside the paragraph.</param>
        public static string Line(int index, string style, string list, bool rtl, string alignment, IEnumerable<string> direct, bool mixed)
        {
            var parts = new List<string> { string.IsNullOrEmpty(style) ? "(no style)" : style };
            if (!string.IsNullOrEmpty(list)) parts.Add(list);
            if (rtl) parts.Add("RTL");
            if (!string.IsNullOrEmpty(alignment)) parts.Add(alignment);
            if (direct != null) parts.AddRange(direct);
            if (mixed) parts.Add("mixed formatting");
            return "[" + index + "] " + string.Join(", ", parts);
        }

        /// <summary>The lines for a run of paragraphs, capped so a big insert stays short.</summary>
        public static string Join(IReadOnlyList<string> lines, int total, int max)
        {
            var shown = new List<string>(lines);
            if (shown.Count > max) shown.RemoveRange(max, shown.Count - max);
            string text = string.Join("\n", shown);
            return total > shown.Count ? text + "\n... and " + (total - shown.Count) + " more" : text;
        }
    }
}
