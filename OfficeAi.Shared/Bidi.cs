using System.Collections.Generic;

namespace OfficeAi.Shared
{
    public enum TextDirection { Neutral, Ltr, Rtl }

    /// <summary>
    /// Hebrew/Arabic direction rules shared by Word, PowerPoint and Outlook (pure, no COM). A COM text write or
    /// pasted HTML never gets the direction and run direction that typing gives it, so the tool layers decide them
    /// from the text with these.
    /// </summary>
    public struct TextSpan
    {
        public int Start, Length;
        public TextSpan(int start, int length) { Start = start; Length = length; }
    }

    public static class Bidi
    {
        public static bool IsRtlChar(char c) =>
            (c >= '֐' && c <= 'ࣿ') || (c >= 'יִ' && c <= '﷿') || (c >= 'ﹰ' && c <= '﻿');

        /// <summary>First strong character decides: Hebrew/Arabic (incl. presentation forms) = true, any other letter =
        /// false, null if there is none (digits, punctuation, spaces are skipped).</summary>
        public static bool? FirstStrongIsRtl(string text)
        {
            if (text == null) return null;
            foreach (char c in text)
            {
                if (IsRtlChar(c)) return true;
                if (char.IsLetter(c)) return false;
            }
            return null;
        }

        /// <summary>True if any character is Hebrew or Arabic, wherever it sits in the text.</summary>
        public static bool ContainsRtl(string text)
        {
            if (text == null) return false;
            foreach (char c in text) if (IsRtlChar(c)) return true;
            return false;
        }

        // Without a Latin letter or digit there is no Latin run to confuse, and inside a right-to-left paragraph the
        // neutrals between Hebrew letters already resolve right to left, so there is nothing to mark.
        private static bool HasNonRtlLetterOrDigit(string text)
        {
            foreach (char c in text) if (char.IsLetterOrDigit(c) && !IsRtlChar(c)) return true;
            return false;
        }

        private static bool IsRunChar(char c) => char.IsLetterOrDigit(c) || IsRtlChar(c) || "%$#@&".IndexOf(c) >= 0;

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
            if (string.IsNullOrEmpty(text) || !ContainsRtl(text) || !HasNonRtlLetterOrDigit(text)) return offsets;
            var pairs = new Dictionary<int, int>();   // closing bracket -> its opening bracket
            var open = new Stack<int>();
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c == '(' || c == '[' || c == '{') open.Push(i);
                if ((c == ')' || c == ']' || c == '}') && open.Count > 0) pairs[i] = open.Pop();
                if (IsRunChar(c) || char.IsControl(c)) continue;
                if ((i > 0 && IsRtlChar(text[i - 1])) || (i + 1 < text.Length && IsRtlChar(text[i + 1]))) { offsets.Add(i); continue; }
                int p = i - 1;
                while (p >= 0 && !IsRunChar(text[p]) && !char.IsControl(text[p])) p--;
                int n = i + 1;
                while (n < text.Length && !IsRunChar(text[n]) && !char.IsControl(text[n])) n++;
                bool noneBefore = p < 0 || char.IsControl(text[p]);
                bool noneAfter = n >= text.Length || char.IsControl(text[n]);
                if (noneBefore || IsRtlChar(text[p]) || noneAfter) offsets.Add(i);
            }
            // A bracket pair is marked together or not at all, or it renders as "((Q3 12%".
            var set = new HashSet<int>(offsets);
            foreach (var pair in pairs)
                if (set.Contains(pair.Key) != set.Contains(pair.Value)) { set.Add(pair.Key); set.Add(pair.Value); }
            offsets = new List<int>(set);
            offsets.Sort();
            return offsets;
        }

        // The ranges to mark right-to-left: each stretch of Hebrew/Arabic letters joined with the neutrals that
        // RtlNeutralOffsets picked beside it, which is the run typing in Hebrew would have made. One COM call per span,
        // not per character (a Selection call costs about 50 ms in Word), and the Hebrew letters in it are already RTL.
        public static List<TextSpan> RtlSpans(string text)
        {
            var spans = new List<TextSpan>();
            var marked = new HashSet<int>(RtlNeutralOffsets(text));
            if (marked.Count == 0) return spans;
            int start = -1;
            for (int i = 0; i <= text.Length; i++)
            {
                bool inSpan = i < text.Length && (IsRtlChar(text[i]) || marked.Contains(i));
                if (inSpan && start < 0) start = i;
                else if (!inSpan && start >= 0) { spans.Add(new TextSpan(start, i - start)); start = -1; }
            }
            return spans;
        }

        private static bool IsLatinLetter(char c) => char.IsLetter(c) && !IsRtlChar(c);
        private static bool IsLatinDigit(char c) => char.IsDigit(c) && !IsRtlChar(c);
        private static bool Closes(char open, char c) => (open == '(' && c == ')') || (open == '[' && c == ']') || (open == '{' && c == '}');

        // Characters Word always keeps in a right-to-left run, even between Latin letters; they also end a Latin span.
        private const string AlwaysRtl = "\"'<>&";

        /// <summary>For a right-to-left paragraph: which characters are right-to-left runs (w:rtl) when the text is written
        /// as Word XML; true = right-to-left run, false = left-to-right run. Reproduces what Word's own HTML import makes:
        /// only "Latin spans" are left-to-right. A span starts at a Latin letter and runs over Latin letters, digits and
        /// neutrals that are followed by another Latin letter or digit, ending at the last letter or digit; a % right after
        /// a digit, and a closing bracket whose opening bracket is inside the span, are included. The characters
        /// " ' &lt; &gt; &amp; always end a span, and digits outside a span (for example after Hebrew) are right-to-left.
        /// Checked against Word on the BidiRunFixture rows in the tests.</summary>
        public static bool[] RtlRunFlags(string text)
        {
            int n = text == null ? 0 : text.Length;
            var rtl = new bool[n];
            for (int k = 0; k < n; k++) rtl[k] = true;
            int i = 0;
            while (i < n)
            {
                if (!IsLatinLetter(text[i])) { i++; continue; }
                int start = i, end = i, j = i + 1;
                var open = new Stack<char>();
                while (j < n)
                {
                    char c = text[j];
                    if (IsLatinLetter(c) || IsLatinDigit(c)) { end = j; j++; continue; }
                    if (IsRtlChar(c)) break;
                    if (open.Count > 0 && Closes(open.Peek(), c)) { open.Pop(); end = j; j++; continue; }
                    int next = j;
                    while (next < n && !IsRtlChar(text[next]) && !IsLatinLetter(text[next]) && !IsLatinDigit(text[next])) next++;
                    bool breaker = false;
                    for (int q = j; q < next; q++) if (AlwaysRtl.IndexOf(text[q]) >= 0) breaker = true;
                    if (!breaker && next < n && (IsLatinLetter(text[next]) || IsLatinDigit(text[next])))
                    {
                        for (int q = j; q < next; q++) if (text[q] == '(' || text[q] == '[' || text[q] == '{') open.Push(text[q]);
                        j = next;
                        continue;
                    }
                    if (c == '%' && j == end + 1 && IsLatinDigit(text[end])) { end = j; j++; continue; }
                    break;
                }
                for (int m = start; m <= end; m++) rtl[m] = false;
                i = end + 1;
            }
            return rtl;
        }

        // A COM text write (PowerPoint or Word) never auto-flips paragraph direction the way typing does, so it is
        // decided per write. A first strong letter in Hebrew/Arabic decides (the Unicode rule, as in Outlook's MailHtml).
        // A Latin first letter ("iPhone הוא...", "Q3 סיכום...") is a name or acronym leading a Hebrew sentence as often as
        // an English sentence, and rendered left to right the sentence's punctuation lands on the wrong side (checked in
        // real Word), so those go right to left when the Hebrew letters are at least as many as the Latin ones.
        // Neutral = no letters at all.
        public static TextDirection DetectDirection(string text)
        {
            bool? rtl = FirstStrongIsRtl(text);
            if (rtl == null) return TextDirection.Neutral;
            if (rtl.Value) return TextDirection.Rtl;
            int rtlLetters = 0, latinLetters = 0;
            foreach (char c in text)
            {
                if (IsRtlChar(c)) rtlLetters++;
                else if (char.IsLetter(c)) latinLetters++;
            }
            return rtlLetters >= latinLetters ? TextDirection.Rtl : TextDirection.Ltr;
        }
    }
}
