using System;
using System.Text;

namespace OfficeAi.Shared
{
    public enum TextDirection { Neutral, Ltr, Rtl }

    /// <summary>
    /// Pure string helpers shared by the Word/Excel/PowerPoint tool layers.
    /// Before adding anything new here, read the seam rules in
    /// TextUtil.cs.md - in short: no COM/Office-interop types, and never
    /// expose one as a generic type argument (carry int/string and cast at
    /// the app-side call site instead; see ColorUtil.HexToOle, ShapeTypes.ByName).
    /// </summary>
    public static class TextUtil
    {
        // Order matters: & must be escaped first, or a literal "<" would
        // become "&amp;lt;" instead of "&lt;".
        public static string HtmlEscape(string s)
        {
            return s.Replace("&", "&amp;").Replace("<", "&lt;").Replace(">", "&gt;");
        }

        public static string ColumnLetter(int col)
        {
            string result = "";
            while (col > 0)
            {
                int rem = (col - 1) % 26;
                result = (char)('A' + rem) + result;
                col = (col - 1) / 26;
            }
            return result;
        }

        // PowerPoint ends a paragraph with \r; a bare \n (or \r\n) would become a soft line break (Shift+Enter),
        // which breaks bullets. A deliberate \v (vertical tab) is kept as the soft break.
        public static string NormalizeParagraphBreaks(string text)
            => text?.Replace("\r\n", "\r").Replace('\n', '\r');

        // Nesting is a paragraph's list level (PowerPoint IndentLevel 1-5), not leading whitespace. Takes text already
        // split into paragraphs by \r: each leading tab is one level, each run of 4 leading spaces one more; those
        // are stripped, level = 1 + count clamped to maxLevel. A remainder of 1-3 spaces is kept as text. levels is
        // null (text returned as-is) when no paragraph has a whole level.
        public static string ParseIndentLevels(string text, int maxLevel, out int[] levels)
        {
            levels = null;
            if (string.IsNullOrEmpty(text)) return text;
            string[] paras = text.Split('\r');
            var found = new int[paras.Length];
            bool any = false;
            for (int i = 0; i < paras.Length; i++)
            {
                int n = 0, pos = 0;
                while (pos < paras[i].Length)
                {
                    if (paras[i][pos] == '\t') pos++;
                    else if (string.CompareOrdinal(paras[i], pos, "    ", 0, 4) == 0) pos += 4;
                    else break;
                    n++;
                }
                found[i] = Math.Min(1 + n, maxLevel);
                if (n > 0) { any = true; paras[i] = paras[i].Substring(pos); }
            }
            if (!any) return text;
            levels = found;
            return string.Join("\r", paras);
        }

        // .NET Framework 4.8 has no String.Replace(string, string, StringComparison)
        // overload - hence the hand-rolled scan.
        public static string ReplaceAllOccurrences(string input, string find, string replace, StringComparison comparison)
        {
            if (comparison == StringComparison.Ordinal) return input.Replace(find, replace);
            var sb = new StringBuilder();
            int pos = 0;
            while (true)
            {
                int idx = input.IndexOf(find, pos, comparison);
                if (idx < 0) { sb.Append(input, pos, input.Length - pos); break; }
                sb.Append(input, pos, idx - pos);
                sb.Append(replace);
                pos = idx + find.Length;
            }
            return sb.ToString();
        }

        public static int CountOccurrences(string haystack, string needle, StringComparison comparison)
        {
            if (string.IsNullOrEmpty(needle)) return 0;
            int count = 0, pos = 0;
            while (true)
            {
                int idx = haystack.IndexOf(needle, pos, comparison);
                if (idx < 0) break;
                count++;
                pos = idx + needle.Length;
            }
            return count;
        }

        // A COM text write (PowerPoint or Word) never auto-flips paragraph
        // direction the way typing does - direction has to be decided per
        // write from the text's own script mix.
        public static bool IsRtlMajority(string text) => DetectDirection(text) == TextDirection.Rtl;

        // Neutral = no letters at all (digits, punctuation, empty): carries no direction of its own.
        public static TextDirection DetectDirection(string text)
        {
            if (string.IsNullOrEmpty(text)) return TextDirection.Neutral;
            int rtl = 0, ltr = 0;
            foreach (char c in text)
            {
                bool isRtlChar = (c >= '֐' && c <= '׿') // Hebrew
                    || (c >= '؀' && c <= 'ۿ') // Arabic
                    || (c >= 'ݐ' && c <= 'ݿ') // Arabic Supplement
                    || (c >= 'יִ' && c <= '﷿') // Hebrew/Arabic presentation forms A
                    || (c >= 'ﹰ' && c <= '﻿'); // Arabic presentation forms B
                if (isRtlChar) rtl++;
                else if (char.IsLetter(c)) ltr++;
            }
            if (rtl == 0 && ltr == 0) return TextDirection.Neutral;
            return rtl > 0 && rtl >= ltr ? TextDirection.Rtl : TextDirection.Ltr;
        }
    }
}
