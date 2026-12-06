using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using OfficeAi.Shared;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddIn
{
    // Real COM tool execution against the live Word document, called from the
    // WebView2-hosted AgentLoop via the JSON WebMessage bridge.
    public static partial class WordTools
    {
        // Resolves a Range's 0-based paragraph index via a forward-marching
        // Paragraph.Next() chain instead of Word's slow positional Paragraphs[i]
        // lookup; callers must request positions in non-decreasing document order.
        // See WordTools.Content.cs.md.
        private sealed class ParagraphIndexResolver
        {
            private Word.Paragraph _current;
            private int _index;

            public ParagraphIndexResolver(Word.Document doc)
            {
                _current = doc.Paragraphs.First;
                _index = 0;
            }

            public int IndexAt(int rangeStart)
            {
                while (_current != null && _current.Range.End <= rangeStart)
                {
                    _index++;
                    try { _current = _current.Next(); }
                    catch (System.Runtime.InteropServices.COMException) { _current = null; }
                }
                return _index;
            }
        }

        // Read-only search (never mutates, unlike find_replace). Plain-substring
        // queries use Word's native Find engine (cost proportional to match count,
        // not paragraph count); a regex:true query falls back to a per-paragraph
        // scan via the cheap Paragraph.Next() chain, since Word's Find has no regex
        // mode. See WordTools.Content.cs.md.
        private static ToolResult FindText(JsonElement input)
        {
            string query = input.GetProperty("query").GetString();
            bool useRegex = input.TryGetProperty("regex", out var rx) && rx.ValueKind == JsonValueKind.True;
            bool matchCase = input.TryGetProperty("matchCase", out var mc) && mc.ValueKind == JsonValueKind.True;
            int maxResults = input.GetProperty("max_results").GetInt32();

            Word.Document doc = ActiveDoc;
            var sb = new System.Text.StringBuilder();
            int found = 0;
            var resolver = new ParagraphIndexResolver(doc);

            if (useRegex)
            {
                var regex = SafeRegex.Create(query, !matchCase);
                Word.Paragraph p = doc.Paragraphs.First;
                while (p != null && found < maxResults)
                {
                    string text = p.Range.Text.TrimEnd('\r', '\a', '\n');
                    if (SafeRegex.IsMatch(regex, text))
                    {
                        int index = resolver.IndexAt(p.Range.Start);
                        sb.AppendLine($"[{index}] {text}{TableTag(doc, p.Range)}");
                        found++;
                    }
                    try { p = p.Next(); }
                    catch (System.Runtime.InteropServices.COMException) { p = null; }
                }
            }
            else
            {
                Word.Range searchRange = doc.Content;
                Word.Find findObj = searchRange.Find;
                findObj.ClearFormatting();
                findObj.Text = query;
                findObj.MatchCase = matchCase;
                findObj.MatchWildcards = false;
                findObj.Forward = true;
                findObj.Wrap = Word.WdFindWrap.wdFindStop;
                while (found < maxResults && findObj.Execute())
                {
                    int index = resolver.IndexAt(searchRange.Start);
                    Word.Paragraph containing = searchRange.Paragraphs[1];
                    string text = containing.Range.Text.TrimEnd('\r', '\a', '\n');
                    sb.AppendLine($"[{index}] {text}{TableTag(doc, searchRange)}");
                    found++;
                }
            }

            return new ToolResult { Output = found > 0 ? sb.ToString() : "No matches. Do not guess other wording: read the document with get_document_context or read_blocks and pick the paragraph from what is there.", Summary = "find_text" };
        }

        // " {table#N row R, col C}" for a hit inside a table (0-based, as read_object and edit_table number them; Word
        // numbers a row's cells in order), else "". A handful of COM calls, and only for a hit.
        private static string TableTag(Word.Document doc, Word.Range range)
        {
            try
            {
                Word.Tables tables = range.Tables;
                if (tables.Count == 0) return "";
                // A nested table is not in doc.Tables, so edit_table cannot address it: no tag rather than a wrong one.
                if (tables.NestingLevel > 1) return "";
                Word.Cell cell = range.Cells[1];
                return " {table#" + TableIndexAt(doc, tables[1].Range.Start) + " row " + (cell.RowIndex - 1) + ", col " + (cell.ColumnIndex - 1) + "}";
            }
            catch { return ""; }
        }

        private sealed class HeadingInfo
        {
            public int Index;   // 0-based paragraph index - the same one read_blocks uses
            public int Level;   // 1-9
            public string Text;
        }

        // Navigation-Pane-style outline of the Heading-styled paragraphs, found via Word's own wdGoToHeading jump (the
        // index behind the Navigation Pane) rather than by scanning every paragraph's style. Returns at most `cap`
        // headings (0 = all); `more` says the document has further ones. Used by get_headings and by the outline in
        // get_document_context. See WordTools.Content.cs.md.
        private static List<HeadingInfo> ReadHeadings(Word.Document doc, int cap, out bool more)
        {
            var list = new List<HeadingInfo>();
            more = false;

            // The jump below only finds headings AFTER the cursor, so a heading in the very first paragraph has to be
            // picked up separately (a document that opens with its title heading is the usual case).
            Word.Paragraph first = doc.Paragraphs.First;
            if (first.OutlineLevel != Word.WdOutlineLevel.wdOutlineLevelBodyText) list.Add(HeadingOf(first, 0));

            // A heading's paragraph index is the previous heading's index plus the paragraphs in between. Counting a
            // range's paragraphs is one cheap call; the earlier approach marched Paragraph.Next() from the top of the
            // document to each heading (about 3-4 ms per paragraph passed).
            int prevStart = 0, prevIndex = 0;
            Word.Range cursor = doc.Content;
            cursor.Collapse(Word.WdCollapseDirection.wdCollapseStart);

            // wdGoToHeading wraps back to the first heading once it runs out, rather than signaling "no more" (detected
            // via next.Start <= cursor.Start below). safetyLimit is a defensive backstop against an uncaught wrap.
            int safetyLimit = doc.Paragraphs.Count + 1;
            for (int i = 0; i < safetyLimit; i++)
            {
                if (cap > 0 && list.Count > cap) break; // one past the cap is enough to know there is more
                Word.Range next;
                try
                {
                    next = cursor.GoTo(What: Word.WdGoToItem.wdGoToHeading, Which: Word.WdGoToDirection.wdGoToNext);
                }
                catch (System.Runtime.InteropServices.COMException)
                {
                    break; // no headings in the document at all
                }
                if (next.Start <= cursor.Start) break; // wrapped back to the start - no more headings ahead

                int start = next.Start;
                int index = prevIndex + doc.Range(prevStart, start).Paragraphs.Count;
                list.Add(HeadingOf(next.Paragraphs[1], index));
                prevStart = start;
                prevIndex = index;

                cursor = next.Duplicate;
                cursor.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                cursor.Move(Word.WdUnits.wdCharacter, 1);
            }

            if (cap > 0 && list.Count > cap)
            {
                more = true;
                list.RemoveRange(cap, list.Count - cap);
            }
            return list;
        }

        private static HeadingInfo HeadingOf(Word.Paragraph para, int index)
        {
            int level = (int)para.OutlineLevel;
            if (level < 1 || level > 9)
            {
                // Not an outline-level paragraph after all: fall back to the digits in the style name ("Heading 3").
                string styleName = para.Range.get_Style().NameLocal;
                string digits = new string(styleName.Where(char.IsDigit).ToArray());
                level = int.TryParse(digits, out int lvl) && lvl >= 1 && lvl <= 9 ? lvl : 1;
            }
            return new HeadingInfo { Index = index, Level = level, Text = para.Range.Text.TrimEnd('\r', '\a', '\n') };
        }

        private static ToolResult GetHeadings()
        {
            bool more;
            List<HeadingInfo> headings = ReadHeadings(ActiveDoc, 0, out more);
            var sb = new System.Text.StringBuilder();
            foreach (HeadingInfo h in headings) sb.AppendLine($"[{h.Index}] H{h.Level}: {h.Text}");
            return new ToolResult { Output = headings.Count > 0 ? sb.ToString() : "No headings in this document.", Summary = "get_headings" };
        }

        // Shorter than it used to be (the opening text is the least useful part); the outline below it is the map.
        private const int ContextPreviewChars = 150;
        private const int ContextOutlineHeadings = 25;
        private const int ContextOutlineTextChars = 80;

        private static ToolResult GetDocumentContext()
        {
            Word.Document doc = ActiveDoc;
            int paraCount = doc.Paragraphs.Count;
            int wordCount = doc.Words.Count;
            // Only the opening characters are needed - not the whole document's text.
            string preview = doc.Range(0, Math.Min(doc.Content.End, ContextPreviewChars + 1)).Text ?? "";
            if (preview.Length > ContextPreviewChars) preview = preview.Substring(0, ContextPreviewChars) + "...";
            string output = $"Paragraphs: {paraCount}, Words: {wordCount}\nPreview: {preview}";

            bool more;
            List<HeadingInfo> headings = ReadHeadings(doc, ContextOutlineHeadings, out more);
            if (headings.Count > 0)
            {
                var outline = new System.Text.StringBuilder();
                outline.Append("Outline (" + (more ? "first " + headings.Count + " headings; get_headings lists all" : "all headings") + "):");
                foreach (HeadingInfo h in headings)
                {
                    string text = h.Text.Length > ContextOutlineTextChars ? h.Text.Substring(0, ContextOutlineTextChars) + "..." : h.Text;
                    outline.Append("\n[" + h.Index + "] H" + h.Level + ": " + text);
                }
                output += "\n" + outline;
            }

            string objects = ObjectCountsLine(doc);
            if (objects.Length > 0) output += "\n" + objects;
            return new ToolResult { Output = output, Summary = "read document context" };
        }

        // 'html' mode emits the same restricted subset the insert tools accept (HtmlFragment), so
        // read_blocks -> replace_blocks/insert_content round-trips (anything outside
        // the subset, e.g. font color, doesn't survive). Capped well below text mode
        // since a per-word COM property read per paragraph is far slower than a flat
        // Range.Text read.
        private const int HtmlReadBlocksMaxParagraphs = 100;

        // Chosen conservatively (not benchmarked like the html-mode cap above).
        // See WordTools.Content.cs.md.
        private const int TextReadBlocksMaxParagraphs = 1000;

        private const int MaxObjectLabelsPerBlock = 8;

        private static bool IsOn(int fontToggle) => fontToggle != 0 && fontToggle != WordUndefined;

        private static string ReadBlockAsHtml(Word.Paragraph p)
        {
            var sb = new System.Text.StringBuilder();
            bool bold = false, italic = false, underline = false;
            foreach (Word.Range word in p.Range.Words)
            {
                // Word reports true as -1, not 1, and draws Hebrew and Arabic with the complex-script (Bi) set.
                bool script = Bidi.ReadsComplexScript(word.Text);
                bool wBold = IsOn(script ? (int)word.Font.BoldBi : (int)word.Font.Bold);
                bool wItalic = IsOn(script ? (int)word.Font.ItalicBi : (int)word.Font.Italic);
                bool wUnderline = word.Font.Underline != Word.WdUnderline.wdUnderlineNone;
                // Close/open tags in a fixed order (u, i, b) so nesting is
                // always well-formed regardless of which properties changed.
                if (underline && !wUnderline) { sb.Append("</u>"); underline = false; }
                if (italic && !wItalic) { sb.Append("</i>"); italic = false; }
                if (bold && !wBold) { sb.Append("</b>"); bold = false; }
                if (wBold && !bold) { sb.Append("<b>"); bold = true; }
                if (wItalic && !italic) { sb.Append("<i>"); italic = true; }
                if (wUnderline && !underline) { sb.Append("<u>"); underline = true; }
                sb.Append(TextUtil.HtmlEscape(word.Text));
            }
            if (underline) sb.Append("</u>");
            if (italic) sb.Append("</i>");
            if (bold) sb.Append("</b>");
            return sb.ToString().TrimEnd('\r', '\a', '\n');
        }

        private static ToolResult ReadBlocks(JsonElement input)
        {
            int startIndex = input.GetProperty("startIndex").GetInt32();
            int endIndex = input.GetProperty("endIndex").GetInt32();
            string format = input.TryGetProperty("format", out var fmtEl) && fmtEl.ValueKind == JsonValueKind.String ? fmtEl.GetString() : "text";
            Word.Document doc = ActiveDoc;
            Word.Paragraphs paragraphs = doc.Paragraphs;
            int count = paragraphs.Count;
            endIndex = Math.Min(endIndex, count - 1);
            if (startIndex < 0 || startIndex > endIndex)
            {
                return new ToolResult { Output = "Invalid range.", IsError = true, Summary = "read_blocks" };
            }

            int maxParagraphs = format == "html" ? HtmlReadBlocksMaxParagraphs : TextReadBlocksMaxParagraphs;
            if ((endIndex - startIndex + 1) > maxParagraphs)
            {
                throw new ArgumentException("read_blocks: format:'" + format + "' is capped at " + maxParagraphs +
                    " paragraphs per call - page the request into smaller ranges.");
            }

            var sb = new System.Text.StringBuilder();
            var lists = new ListHtmlWriter(sb);

            // Walks forward via Paragraph.Next(), not positional indexing - same
            // O(n^2) trap as ParagraphIndexResolver above (and find_text/get_headings/
            // ResolveTargetParagraphs).
            Word.Paragraph p = paragraphs.First;
            for (int skip = 0; skip < startIndex && p != null; skip++) p = p.Next();

            // Objects (tables, shapes, footnotes, ...) anchored in a block are listed after it as
            // "{table#0, shape "Text Box 3" textbox hasText}". Only the objects inside the requested paragraphs are
            // collected (Word's range-scoped collections, a few ms; a document-wide pass cost seconds on shape-heavy
            // documents) and merged during this forward walk; the per-paragraph Range reads are skipped entirely when
            // the range holds none. The end of the range is one positional lookup, the walk itself stays forward-only.
            List<ObjectAnchor> anchors = p == null
                ? new List<ObjectAnchor>()
                : CollectObjectAnchorsInRange(doc, p.Range.Start, paragraphs[endIndex + 1].Range.End);
            int nextAnchor = 0;

            for (int i = startIndex; i <= endIndex && p != null; i++)
            {
                // finally guarantees p advances exactly once per iteration even
                // though several branches `continue` early.
                try
                {
                    string objs = "";
                    if (anchors.Count > 0)
                    {
                        Word.Range pr = p.Range;
                        objs = ObjectAnchors.LabelsFor(anchors, ref nextAnchor, pr.Start, pr.End, MaxObjectLabelsPerBlock);
                    }

                    if (format != "html")
                    {
                        string plain = p.Range.Text.TrimEnd('\r', '\a', '\n');
                        sb.AppendLine($"[{i}] {plain}{objs}");
                        continue;
                    }

                    string styleName = p.Range.get_Style().NameLocal;
                    bool isListItem = p.Range.ListFormat.ListType != Word.WdListType.wdListNoNumbering;
                    bool isNumbered = isListItem && !IsBulletItem(p.Range);
                    string content = ReadBlockAsHtml(p);

                    if (isListItem)
                    {
                        lists.Item(isNumbered ? "ol" : "ul", p.Range.ListFormat.ListLevelNumber, i, content + objs);
                        continue;
                    }
                    lists.End();

                    int headingLevel = 0;
                    if (styleName.StartsWith("Heading", StringComparison.OrdinalIgnoreCase))
                    {
                        string digits = new string(styleName.Where(char.IsDigit).ToArray());
                        if (int.TryParse(digits, out int lvl) && lvl >= 1 && lvl <= 3) headingLevel = lvl;
                    }
                    string tag = headingLevel > 0 ? "h" + headingLevel : "p";
                    sb.AppendLine($"[{i}] <{tag}>{content}</{tag}>{objs}");
                }
                finally
                {
                    p = p.Next();
                }
            }
            lists.End();

            return new ToolResult { Output = sb.ToString(), Summary = "read_blocks" };
        }

        // The replacement paragraphs start at startIndex. Their count is what the document gained over what the replaced
        // range lost; with Track Changes on the old paragraphs stay (struck through), so only the gain counts.
        private static string ReportAfterReplace(Word.Document doc, int startIndex, int endIndex, int countBefore)
        {
            int removed = doc.TrackRevisions ? 0 : endIndex - startIndex + 1;
            return ReportNewParagraphs(doc, startIndex, doc.Paragraphs.Count - (countBefore - removed));
        }

    }
}

