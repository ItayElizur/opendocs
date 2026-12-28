using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using System.Xml.Linq;
using OfficeAi.Shared;
using static OfficeAi.Shared.WordBody;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddIn
{
    // insert_content and replace_blocks: the model's text or restricted HTML becomes Word XML (OfficeAi.Shared.WordXml) and
    // goes into the document in one Range.InsertXML call. See WordTools.Insert.cs.md.
    public static partial class WordTools
    {
        // The list a new paragraph may continue: what the paragraph before it (or the one being replaced) was.
        private struct ListContext
        {
            public Word.ListTemplate Template;
            public int Level;
            public bool Bullet;
            // A copy of the paragraph's format. Assigning it to a paragraph puts that paragraph in the same list (see JoinList).
            public Word.ParagraphFormat Format;
        }

        private static ListContext? ListOf(Word.Paragraph p)
        {
            if (p == null) return null;
            Word.ListFormat lf = p.Range.ListFormat;
            if (lf.ListType == Word.WdListType.wdListNoNumbering || lf.ListTemplate == null) return null;
            return new ListContext { Template = lf.ListTemplate, Level = lf.ListLevelNumber, Bullet = IsBulletItem(p.Range) };
        }

        // `text` becomes one paragraph per line, `html` is the restricted subset (HtmlFragment). Both are validated before
        // any write.
        private static XElement ContentFragment(JsonElement input, string tool, bool allowEmptyText, out bool hasHtml, out string text)
        {
            bool hasText = input.TryGetProperty("text", out var textEl) && textEl.ValueKind == JsonValueKind.String;
            hasHtml = input.TryGetProperty("html", out var htmlEl) && htmlEl.ValueKind == JsonValueKind.String;
            if (hasText && hasHtml)
                throw new ArgumentException(tool + ": pass exactly one of text or html, not both.");
            if (!hasText && !hasHtml)
                throw new ArgumentException(tool + ": text or html is required" + (allowEmptyText ? " (pass an empty text to delete the range)." : "."));
            text = hasText ? textEl.GetString() ?? "" : null;
            if (hasText && allowEmptyText && text.Length == 0) return null;
            XElement fragment = hasHtml ? HtmlFragment.Parse(htmlEl.GetString()) : HtmlFragment.FromText(text);
            if (!fragment.Elements().Any())
                throw new ArgumentException(tool + ": the html has no content" + (allowEmptyText ? " (to delete the range, pass an empty text)." : "."));
            return fragment;
        }

        // Positional insert. Backward compatible: {text} with no afterBlockIndex keeps the original end-of-document
        // behavior, since existing prompts/history depend on it.
        private static ToolResult InsertContent(JsonElement input)
        {
            XElement fragment = ContentFragment(input, "insert_content", false, out bool hasHtml, out string text);
            // Built before anything is changed, so a fragment that cannot be built leaves the document as it was.
            WordXmlBuild build = WordXml.Build(fragment);
            Word.Document doc = ActiveDoc;

            int? afterBlockIndex = input.TryGetProperty("afterBlockIndex", out var abEl) && abEl.ValueKind == JsonValueKind.Number
                ? abEl.GetInt32() : (int?)null;
            if (ToolArgs.OptionalFlag(input, "atCursor"))
            {
                if (afterBlockIndex.HasValue) throw new ArgumentException("insert_content: give atCursor or afterBlockIndex, not both.");
                afterBlockIndex = CursorBlockIndex();
            }
            int paragraphsBefore = doc.Paragraphs.Count;
            // After the last paragraph (or no anchor) the content appends; anywhere else it goes before the next paragraph.
            bool atEnd = !afterBlockIndex.HasValue || afterBlockIndex.Value >= paragraphsBefore - 1;
            Word.Range anchor = afterBlockIndex.HasValue ? RangeAfterBlock(afterBlockIndex.Value) : null; // also range-checks the index

            Word.Paragraph before = !afterBlockIndex.HasValue ? doc.Paragraphs.Last
                : afterBlockIndex.Value >= 0 ? doc.Paragraphs[afterBlockIndex.Value + 1] : null;
            ListContext? continuing = ListOf(before);

            Word.Range at;
            if (atEnd)
            {
                // The XML goes into a paragraph added for the purpose (it inherits the last paragraph's list, style and
                // direction, which InsertFragment clears).
                doc.Paragraphs.Last.Range.InsertParagraphAfter();
                at = doc.Paragraphs.Last.Range;
                at.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            }
            else at = anchor;

            int firstInserted = atEnd ? paragraphsBefore : afterBlockIndex.Value + 1;
            InsertFragment(doc, at, build, atEnd);

            int paragraphsAfter = doc.Paragraphs.Count;
            int insertedCount = paragraphsAfter - paragraphsBefore;
            // A plain-text insert right after a list item continues that list (as Enter does); html says for itself.
            if (continuing.HasValue)
            {
                if (!hasHtml) JoinList(doc, firstInserted, insertedCount, continuing.Value, null);
                else if (build.FirstBlockIsList && build.FirstListOrdered == !continuing.Value.Bullet)
                    JoinList(doc, firstInserted, insertedCount, continuing.Value, build.FirstListItems);
            }

            int lastInserted = firstInserted + insertedCount - 1;
            return new ToolResult
            {
                Output = $"Inserted paragraphs [{firstInserted}-{lastInserted}]: {(hasHtml ? "(HTML fragment)" : text)}" + ReportNewParagraphs(doc, firstInserted, insertedCount),
                Mutated = true,
                Summary = "insert_content",
            };
        }

        // A text box's text (edit_textbox): one paragraph per line, written as XML like insert_content's text, so Hebrew gets the
        // paragraph direction and the right-to-left runs and Latin paragraphs stay left to right. The box's one paragraph is
        // emptied and cleared first, as for an append.
        private static void SetTextFrameText(Word.Range frame, string text)
        {
            WordXmlBuild build = WordXml.Build(HtmlFragment.FromText(text)); // before the box is changed
            frame.Text = "";
            Word.Range at = frame.Duplicate;
            at.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            InsertFragment(frame.Document, at, build, true);
        }

        // Puts the new paragraphs into the list described by `context`, continuing its numbering, at the list level of the
        // paragraph they follow. `items` are the paragraphs of an html list (counted from `first`, with their depth); null
        // joins every paragraph [first, first+count), as plain text after a list item does. Nested items are lists of their
        // own with their own bullets or numbers, so they only move to the level below their parent, they are not joined.
        private static void JoinList(Word.Document doc, int first, int count, ListContext context, List<ListItemPosition> items)
        {
            if (context.Template == null) return;
            if (items == null) items = Enumerable.Range(0, count).Select(i => new ListItemPosition { Offset = i, Depth = 1 }).ToList();
            object cont = true;
            object applyTo = Word.WdListApplyTo.wdListApplyToSelection;
            object behavior = Word.WdDefaultListBehavior.wdWord10ListBehavior;
            // One paragraph at a time, in order: each continues the list before it. The numbering is removed first: a paragraph
            // that already has an equivalent template (the new list's own) ignores "continue" and restarts at 1 (checked in
            // Word: "four" stayed 1. while "five" joined; with the numbering removed first they came out 3. and 4.).
            foreach (ListItemPosition item in items)
            {
                Word.ListFormat lf = doc.Paragraphs[first + item.Offset + 1].Range.ListFormat;
                if (item.Depth == 1 && context.Format != null)
                {
                    // Checked in Word: after a replace, ApplyListTemplate(continue) gives the new items a list of their own (they restart
                    // at 1) whatever the apply-to or behavior arguments; assigning the old item's format joins the old list. See WordTools.Insert.cs.md.
                    doc.Paragraphs[first + item.Offset + 1].Format = context.Format;
                    // The copy carries the level too, and setting ListLevelNumber would reset the indent to the template's (checked in Word:
                    // 36 pt against the old items' 21.45 pt).
                    continue;
                }
                else if (item.Depth == 1)
                {
                    lf.RemoveNumbers();
                    lf.ApplyListTemplate(context.Template, ref cont, ref applyTo, ref behavior);
                }
                lf.ListLevelNumber = Math.Min(HtmlLists.MaxDepth, context.Level + item.Depth - 1);
            }
        }

        // Non-destructive replace: the first replaced paragraph's style (and list) carries over to a text replacement by
        // default instead of silently stripping heading/list identity. The html alternative takes its styles from its tags.
        private static ToolResult ReplaceBlocks(JsonElement input)
        {
            int startIndex = input.GetProperty("startIndex").GetInt32();
            int endIndex = input.GetProperty("endIndex").GetInt32();
            XElement fragment = ContentFragment(input, "replace_blocks", true, out bool hasHtml, out string text);
            // Default true: an absent preserveFormatting field means preserve.
            bool preserveFormatting = !input.TryGetProperty("preserveFormatting", out var pf) || pf.ValueKind != JsonValueKind.False;

            Word.Document doc = ActiveDoc;
            Word.Paragraphs paragraphs = doc.Paragraphs;
            endIndex = Math.Min(endIndex, paragraphs.Count - 1);
            if (startIndex < 0 || startIndex > endIndex)
            {
                return new ToolResult { Output = "Invalid range.", IsError = true, Summary = "replace_blocks" };
            }

            Word.Paragraph first = paragraphs[startIndex + 1];
            string capturedStyle = (preserveFormatting && !hasHtml) ? first.Range.get_Style().NameLocal : null;
            ListContext? capturedList = preserveFormatting ? ListOf(first) : null;
            // The old paragraph is deleted below, so its format is copied now (Duplicate is detached and survives the delete).
            if (capturedList.HasValue) { ListContext c = capturedList.Value; c.Format = first.Format.Duplicate; capturedList = c; }
            // The old item's text often carries direct formatting (a size the style does not have); the new text would come out in the style's.
            Word.Font oldFont = capturedList.HasValue ? first.Range.Font.Duplicate : null;

            Word.Range range = doc.Range(first.Range.Start, paragraphs[endIndex + 1].Range.End);
            int countBefore = paragraphs.Count;

            if (fragment == null)
            {
                // Empty text deletes the range.
                range.Text = "";
                return new ToolResult
                {
                    Output = $"Replaced paragraphs {startIndex}-{endIndex} with: " + ReportAfterReplace(doc, startIndex, endIndex, countBefore),
                    Mutated = true,
                    Summary = "replace_blocks",
                };
            }

            // Built before anything is deleted, so a fragment that cannot be built changes nothing.
            WordXmlBuild build = WordXml.Build(fragment);

            // The document's last paragraph mark cannot be deleted, so when the range reaches the end the emptied last
            // paragraph stays: the new content goes into it.
            bool toEnd = endIndex == paragraphs.Count - 1;
            if (toEnd) range.End -= 1;
            // With Track Changes on the deleted text stays and Word leaves the range after it: insert at the start
            // instead, so the new paragraphs come before the struck-through old ones, not inside them.
            int start = range.Start;
            range.Delete();
            // Reaching the end without Track Changes leaves the emptied last paragraph: the new content goes into it.
            Word.Range last = doc.Paragraphs.Last.Range;
            bool intoEmptyLast = toEnd && last.Text == "\r" && last.Start == start;
            // The old paragraphs are already gone. If Word refuses the insert, say so: the model would otherwise retry with
            // the same paragraph numbers, which now point at other paragraphs.
            try { InsertFragment(doc, doc.Range(start, start), build, intoEmptyLast); }
            catch (Exception ex)
            {
                throw new InvalidOperationException("replace_blocks: paragraphs " + startIndex + "-" + endIndex + " were deleted but Word refused the new content (" + ex.Message
                    + "). Call undo_last_action to bring them back before anything else; paragraph numbers have shifted.", ex);
            }

            string preservedNote = "";
            int removed = doc.TrackRevisions ? 0 : endIndex - startIndex + 1;
            int newCount = doc.Paragraphs.Count - (countBefore - removed);
            if (capturedStyle != null)
            {
                // Reapply the FIRST replaced paragraph's style to every resulting paragraph - multi-paragraph replacements
                // with differing source styles are genuinely ambiguous, so a per-paragraph mapping isn't attempted.
                for (int i = 0; i < newCount; i++)
                {
                    Word.Paragraph p = doc.Paragraphs[startIndex + 1 + i];
                    // Setting a style, even the one the paragraph already has, drops its list membership, so only touch
                    // paragraphs that differ.
                    if (((Word.Style)p.get_Style()).NameLocal != capturedStyle) p.Range.set_Style(capturedStyle);
                }
                if (capturedList.HasValue)
                {
                    JoinList(doc, startIndex, newCount, capturedList.Value, null);
                    // Plain text has no formatting of its own: it takes the old item's font (checked in Word on a scratch copy: 12 pt became 16 pt).
                    doc.Range(doc.Paragraphs[startIndex + 1].Range.Start, doc.Paragraphs[startIndex + newCount].Range.End).Font = oldFont;
                }
                preservedNote = $" (preserved '{capturedStyle}' style)";
            }
            else if (hasHtml && capturedList.HasValue && build.FirstBlockIsList && build.FirstListOrdered == !capturedList.Value.Bullet)
            {
                // A replacement list of the same kind as the list it replaces into continues that list (as insert_content does),
                // so its numbering does not restart at 1. The old items after it are in that list already and follow on.
                JoinList(doc, startIndex, newCount, capturedList.Value, build.FirstListItems);
                // Only the size: the html's own bold, underline and links stay. An undefined size (mixed old text) is left alone.
                if (oldFont.Size < WordUndefined)
                    doc.Range(doc.Paragraphs[startIndex + 1].Range.Start, doc.Paragraphs[startIndex + newCount].Range.End).Font.Size = oldFont.Size;
            }
            else if (!preserveFormatting)
            {
                preservedNote = " (formatting stripped, preserveFormatting:false)";
            }

            return new ToolResult
            {
                Output = $"Replaced paragraphs {startIndex}-{endIndex} with {(hasHtml ? "HTML fragment" : text)}{preservedNote}." + ReportAfterReplace(doc, startIndex, endIndex, countBefore),
                Mutated = true,
                Summary = "replace_blocks",
            };
        }
    }
}
