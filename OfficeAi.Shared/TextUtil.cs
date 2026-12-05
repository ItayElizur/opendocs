using System.Collections.Generic;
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

        private static bool IsRunChar(char c) => char.IsLetterOrDigit(c) || MailHtml.IsRtlChar(c) || "%$#@&".IndexOf(c) >= 0;

        // Offsets of the spaces and punctuation in a Hebrew paragraph that must be marked right-to-left (Word: RtlRun,
        // PowerPoint: Hebrew language ID), as typing with a Hebrew keyboard marks them. A COM write leaves them in the
        // surrounding Latin run, and then "iPhone הוא" loses its space, a closing "(" lands on the wrong side and the
        // final period jumps (all seen in real Word and PowerPoint). Marked: a neutral that touches a Hebrew letter,
        // follows the nearest letter/digit that is Hebrew (or starts the paragraph), or has none after it. Not marked:
        // neutrals inside a Latin or number run ("Q3 12%"), which marking would reorder, and a closing bracket that
        // Hebrew follows ("(CEO) אמר") unless its opening bracket is marked. Text without Hebrew returns nothing.
        public static List<int> RtlNeutralOffsets(string text)
        {
            var offsets = new List<int>();
            if (string.IsNullOrEmpty(text) || !MailHtml.ContainsRtl(text)) return offsets;
            var pairs = new Dictionary<int, int>();   // closing bracket -> its opening bracket
            var open = new Stack<int>();
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c == '(' || c == '[' || c == '{') open.Push(i);
                if ((c == ')' || c == ']' || c == '}') && open.Count > 0) pairs[i] = open.Pop();
                if (IsRunChar(c) || char.IsControl(c)) continue;
                if ((i > 0 && MailHtml.IsRtlChar(text[i - 1])) || (i + 1 < text.Length && MailHtml.IsRtlChar(text[i + 1]))) { offsets.Add(i); continue; }
                int p = i - 1;
                while (p >= 0 && !IsRunChar(text[p]) && !char.IsControl(text[p])) p--;
                int n = i + 1;
                while (n < text.Length && !IsRunChar(text[n]) && !char.IsControl(text[n])) n++;
                bool noneBefore = p < 0 || char.IsControl(text[p]);
                bool noneAfter = n >= text.Length || char.IsControl(text[n]);
                if (noneBefore || MailHtml.IsRtlChar(text[p]) || noneAfter) offsets.Add(i);
            }
            // A bracket pair is marked together or not at all, or it renders as "((Q3 12%".
            var set = new HashSet<int>(offsets);
            foreach (var pair in pairs)
                if (set.Contains(pair.Key) != set.Contains(pair.Value)) { set.Add(pair.Key); set.Add(pair.Value); }
            offsets = new List<int>(set);
            offsets.Sort();
            return offsets;
        }

        // A COM text write (PowerPoint or Word) never auto-flips paragraph direction the way typing does, so it is
        // decided per write. A first strong letter in Hebrew/Arabic decides (the Unicode rule, as in Outlook's MailHtml).
        // A Latin first letter ("iPhone הוא...", "Q3 סיכום...") is a name or acronym leading a Hebrew sentence as often as
        // an English sentence, and rendered left to right the sentence's punctuation lands on the wrong side (checked in
        // real Word), so those go right to left when the Hebrew letters are at least as many as the Latin ones.
        // Neutral = no letters at all.
        public static TextDirection DetectDirection(string text)
        {
            bool? rtl = MailHtml.FirstStrongIsRtl(text);
            if (rtl == null) return TextDirection.Neutral;
            if (rtl.Value) return TextDirection.Rtl;
            int rtlLetters = 0, latinLetters = 0;
            foreach (char c in text)
            {
                if (MailHtml.IsRtlChar(c)) rtlLetters++;
                else if (char.IsLetter(c)) latinLetters++;
            }
            return rtlLetters >= latinLetters ? TextDirection.Rtl : TextDirection.Ltr;
        }
    }
}
