using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAi.Shared
{
    // Finds a phrase in a Word paragraph's raw text the way a reader sees it. Range.Text carries control characters
    // that are not part of the visible words - footnote/endnote reference marks (0x02), field begin/separator/end
    // marks (0x13-0x15), inline-picture anchors (0x01) - and they sit between words, so a plain search for
    // "the mouse" misses "the<0x02> mouse". Clean() drops them and remembers where each kept character came from.
    // Read with field codes included (which keeps every character at its document position), a field also carries its
    // code text ("PAGE") before the result the reader sees ("3"); the code part is dropped too, so only what is
    // displayed can be matched.
    public sealed class CleanText
    {
        public string Text;
        public int[] Map; // Map[i] = index in the raw string of Text[i]
    }

    public enum LocateStatus { Found, NotFound, MatchOutOfRange, Ambiguous }

    public sealed class Located
    {
        public LocateStatus Status;
        public int Start, End; // document positions of the passage, when Found
        public int Count;      // how many times the passage appears
        public readonly List<string> Snippets = new List<string>(); // up to 5, when Ambiguous
    }

    public static class TextAnchors
    {
        // keepBreaks: paragraph marks, line breaks and cell ends (\r, \v) become "\n" instead of being dropped, so a whole
        // body can be searched across paragraphs.
        public static CleanText Clean(string raw, bool keepBreaks = false)
        {
            raw = raw ?? "";
            var sb = new StringBuilder(raw.Length);
            var map = new List<int>(raw.Length);
            // one entry per open field: false = inside its code part (not displayed), true = inside its result
            var fields = new Stack<bool>();
            for (int i = 0; i < raw.Length; i++)
            {
                char c = raw[i];
                if (c == '\u0013') { fields.Push(false); continue; }
                if (c == '\u0014') { if (fields.Count > 0) { fields.Pop(); fields.Push(true); } continue; }
                if (c == '\u0015') { if (fields.Count > 0) fields.Pop(); continue; }
                if (fields.Contains(false)) continue;
                if (keepBreaks && (c == '\r' || c == '\v')) { sb.Append('\n'); map.Add(i); continue; }
                if (c < ' ' && c != '\t') continue;
                sb.Append(c == ' ' ? ' ' : c);
                map.Add(i);
            }
            return new CleanText { Text = sb.ToString(), Map = map.ToArray() };
        }

        // Range.Text is only a usable map of document positions when it has one character per position. The one known
        // exception is the end-of-cell mark, which reads "\r\a" (two characters) but occupies a single position; every
        // character before it still lines up.
        public static bool PositionsAlign(string raw, int span)
        {
            raw = raw ?? "";
            return raw.Length == span || (raw.EndsWith("\r\a", StringComparison.Ordinal) && raw.Length == span + 1);
        }

        // The document position of each character of a whole story's Range.Text: one per character, except that an
        // end-of-cell or end-of-row mark reads "\r\a" but is one position, so both of its characters get the same one.
        public static int[] DocumentPositions(string raw)
        {
            raw = raw ?? "";
            var pos = new int[raw.Length];
            int shift = 0;
            for (int i = 0; i < raw.Length; i++)
            {
                if (raw[i] == '\a' && i > 0 && raw[i - 1] == '\r') shift++;
                pos[i] = i - shift;
            }
            return pos;
        }

        // Index into raw of the first character at or after document position docPos (raw.Length when there is none), so
        // the text above a boundary such as the start of a quoted original can be cut off.
        public static int RawIndexAt(int[] positions, int docPos)
        {
            for (int i = 0; i < positions.Length; i++) if (positions[i] >= docPos) return i;
            return positions.Length;
        }

        // The same for the cleaned text: the index of its first kept character at or after docPos.
        public static int CleanIndexAt(CleanText clean, int[] positions, int docPos)
        {
            for (int i = 0; i < clean.Map.Length; i++) if (positions[clean.Map[i]] >= docPos) return i;
            return clean.Text.Length;
        }

        // Start indices (into text) of non-overlapping, case-insensitive matches, at most max of them.
        public static List<int> FindAll(string text, string needle, int max)
        {
            var found = new List<int>();
            if (string.IsNullOrEmpty(needle)) return found;
            needle = needle.Replace(' ', ' ');
            int from = 0, i;
            while (found.Count < max && from <= text.Length && (i = text.IndexOf(needle, from, StringComparison.OrdinalIgnoreCase)) >= 0)
            {
                found.Add(i);
                from = i + needle.Length;
            }
            return found;
        }

        // Finds a passage in a whole story's Range.Text (read with field codes and hidden text) and returns its document
        // positions. needle uses a newline for paragraph breaks. match (1-based) picks one of several occurrences;
        // without it, several is Ambiguous. shortcut: the map assumes one position per character (bar the end-of-cell
        // mark), and a character Range.Text counts differently shifts every position after it, so the caller must read
        // the range back and compare it with the passage before writing (EditCurrentBody does).
        public static Located Locate(string raw, string needle, int? match)
        {
            raw = raw ?? "";
            int[] pos = DocumentPositions(raw);
            CleanText clean = Clean(raw, true);
            List<int> starts = FindAll(clean.Text, needle, 20);
            var r = new Located { Count = starts.Count };
            if (starts.Count == 0) { r.Status = LocateStatus.NotFound; return r; }
            if (match.HasValue && (match.Value < 1 || match.Value > starts.Count)) { r.Status = LocateStatus.MatchOutOfRange; return r; }
            if (starts.Count > 1 && !match.HasValue)
            {
                for (int i = 0; i < starts.Count && i < 5; i++) r.Snippets.Add(Snippet(clean.Text, starts[i], needle.Length, 30));
                r.Status = LocateStatus.Ambiguous;
                return r;
            }
            int s = starts[(match ?? 1) - 1];
            r.Start = pos[clean.Map[s]];
            r.End = pos[clean.Map[s + needle.Length - 1]] + 1;
            r.Status = LocateStatus.Found;
            return r;
        }

        // The stretch of text that shares the most words with a needle that was not found, so the model can see how its
        // copy differs. An exact substring of text. Null when fewer than half of the needle's words are in any stretch.
        public static string Closest(string text, string needle)
        {
            MatchCollection words = Regex.Matches(text ?? "", @"\w+");
            MatchCollection wanted = Regex.Matches(needle ?? "", @"\w+");
            // how many of each needed word the window still lacks (negative: it has spares)
            var lacking = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            foreach (Match m in wanted) { int n; lacking.TryGetValue(m.Value, out n); lacking[m.Value] = n + 1; }
            int size = Math.Min(wanted.Count, words.Count), score = 0, best = 0, from = 0;
            for (int i = 0; size > 0 && i < words.Count; i++)
            {
                int n;
                if (lacking.TryGetValue(words[i].Value, out n)) { if (n > 0) score++; lacking[words[i].Value] = n - 1; }
                if (i >= size && lacking.TryGetValue(words[i - size].Value, out n)) { if (n >= 0) score--; lacking[words[i - size].Value] = n + 1; }
                if (i >= size - 1 && score > best) { best = score; from = i - size + 1; }
            }
            if (best == 0 || best * 2 < wanted.Count) return null;
            Match last = words[from + size - 1];
            return text.Substring(words[from].Index, last.Index + last.Length - words[from].Index);
        }

        // "...before[[match]]after..." with up to `context` characters each side; the match is marked so close-together
        // matches stay distinguishable.
        public static string Snippet(string text, int start, int length, int context)
        {
            int from = Math.Max(0, start - context);
            int to = Math.Min(text.Length, start + length + context);
            return "..." + text.Substring(from, start - from) + "[[" + text.Substring(start, length) + "]]"
                + text.Substring(start + length, to - start - length) + "...";
        }
    }
}
