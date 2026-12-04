using System.Collections.Generic;

namespace OfficeAi.Shared
{
    /// <summary>
    /// What a write tool reports about the paragraphs it created, so the model can compare them with what it asked
    /// for: "[7] Body Text, bullet L2, RTL, centered, Calibri, bold". Consecutive paragraphs that read the same
    /// share one line, "[8-27] Normal, bullet L1", so a long list costs one line and none of it is left unchecked.
    /// </summary>
    public static class ParagraphReport
    {
        /// <param name="list">null for a plain paragraph, otherwise e.g. "bullet L2" or "number L1".</param>
        /// <param name="alignment">null for the default (left or start), otherwise e.g. "centered".</param>
        /// <param name="direct">Formatting that differs from the style: font name, size, "bold", ...</param>
        /// <param name="mixed">Some formatting varies inside the paragraph.</param>
        public static string Describe(string style, string list, bool rtl, string alignment, IEnumerable<string> direct, bool mixed)
        {
            var parts = new List<string> { string.IsNullOrEmpty(style) ? "(no style)" : style };
            if (!string.IsNullOrEmpty(list)) parts.Add(list);
            if (rtl) parts.Add("RTL");
            if (!string.IsNullOrEmpty(alignment)) parts.Add(alignment);
            if (direct != null) parts.AddRange(direct);
            if (mixed) parts.Add("mixed formatting");
            return string.Join(", ", parts);
        }

        /// <summary>One line per run of equal descriptions, starting at paragraph index <paramref name="first"/>.</summary>
        public static string Lines(int first, IReadOnlyList<string> descriptions)
        {
            var lines = new List<string>();
            int i = 0;
            while (i < descriptions.Count)
            {
                int j = i;
                while (j + 1 < descriptions.Count && descriptions[j + 1] == descriptions[i]) j++;
                lines.Add((j == i ? "[" + (first + i) + "]" : "[" + (first + i) + "-" + (first + j) + "]") + " " + descriptions[i]);
                i = j + 1;
            }
            return string.Join("\n", lines);
        }
    }
}
