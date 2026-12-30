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

        /// <summary>The direction of a paragraph: its own when it has letters, otherwise the previous paragraph's (a line of
        /// numbers or dashes after a Hebrew paragraph stays right to left). `previous` is Neutral for the first paragraph of
        /// a write, which then keeps whatever the document gives it. One rule for Word, PowerPoint and Outlook.</summary>
        public static TextDirection Resolve(string text, TextDirection previous)
        {
            TextDirection own = DetectDirection(text);
            return own == TextDirection.Neutral ? previous : own;
        }

        /// <summary>Whether text is read and described with the complex-script font set (Word's ...Bi properties,
        /// PowerPoint's complex-script font): the same test as the paragraph direction, so a paragraph the tools treat as
        /// right to left is also described by the font Hebrew is drawn with.</summary>
        public static bool ReadsComplexScript(string text) => DetectDirection(text) == TextDirection.Rtl;

        /// <summary>The Office language ID of the first right-to-left letter in the text (Hebrew 1037, Arabic 1025, Syriac
        /// 1114, Divehi/Thaana 1125); 0 when there is none or the script has no ID here. PowerPoint marks the spaces and
        /// punctuation of a right-to-left paragraph with it, so the spell checker uses the right language.</summary>
        public static int RtlLanguageId(string text)
        {
            if (text == null) return 0;
            foreach (char c in text)
            {
                if (!IsRtlChar(c)) continue;
                if ((c >= '֐' && c <= '׿') || (c >= 'יִ' && c <= 'ﭏ')) return 1037;
                if ((c >= '܀' && c <= 'ݏ') || (c >= 'ࡠ' && c <= '࡯')) return 1114;
                if (c >= 'ހ' && c <= '޿') return 1125;
                if ((c >= '؀' && c <= 'ۿ') || (c >= 'ݐ' && c <= 'ݿ') || (c >= 'ࢠ' && c <= 'ࣿ') || (c >= 'ﭐ' && c <= '﷿') || (c >= 'ﹰ' && c <= '﻿')) return 1025;
                return 0;
            }
            return 0;
        }

        // The ranges of a right-to-left paragraph to mark right-to-left when text is written with a COM call (Word:
        // Selection.RtlRun, PowerPoint: Hebrew language ID): everything RtlRunFlags makes a right-to-left run, which is the
        // run typing in Hebrew would have made. A COM write leaves the spaces and punctuation next to Hebrew in the
        // surrounding Latin run, and then "iPhone הוא" loses its space, a closing "(" lands on the wrong side and the final
        // period jumps (all seen in real Word and PowerPoint). One COM call per span, not per character (a Selection call
        // costs about 50 ms in Word). Nothing is returned for text with no Hebrew or no Latin letter or digit: there is no
        // Latin run to confuse, so there is nothing to mark. Control characters (the paragraph mark) are left out.
        public static List<TextSpan> RtlSpans(string text) => Spans(text, true);

        // The other half: the Latin runs (RtlRunFlags false). PowerPoint needs them marked English too: new text in a Hebrew-default
        // Office carries the Hebrew language on every character, and then "F-16" is drawn as "-16F" (checked in real PowerPoint).
        public static List<TextSpan> LatinSpans(string text) => Spans(text, false);

        private static List<TextSpan> Spans(string text, bool rtlRuns)
        {
            var spans = new List<TextSpan>();
            if (string.IsNullOrEmpty(text) || !ContainsRtl(text) || !HasNonRtlLetterOrDigit(text)) return spans;
            bool[] rtl = RtlRunFlags(text);
            int start = -1;
            for (int i = 0; i <= text.Length; i++)
            {
                bool inSpan = i < text.Length && rtl[i] == rtlRuns && !char.IsControl(text[i]);
                if (inSpan && start < 0) start = i;
                else if (!inSpan && start >= 0) { spans.Add(new TextSpan(start, i - start)); start = -1; }
            }
            return spans;
        }

        // For a left-to-right paragraph that holds some Hebrew: the Hebrew runs (right-to-left letters; spaces between two such runs
        // belong to them). Everything else in the paragraph is English for PowerPoint, so "Forward (הבא)" keeps its bracket.
        public static List<TextSpan> RtlLetterRuns(string text)
        {
            var spans = new List<TextSpan>();
            if (string.IsNullOrEmpty(text)) return spans;
            int start = -1, last = -1;
            for (int i = 0; i < text.Length; i++)
            {
                if (IsRtlChar(text[i])) { if (start < 0) start = i; last = i; }
                else if (start >= 0 && !char.IsWhiteSpace(text[i]))
                {
                    spans.Add(new TextSpan(start, last - start + 1)); start = -1;
                }
            }
            if (start >= 0) spans.Add(new TextSpan(start, last - start + 1));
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
