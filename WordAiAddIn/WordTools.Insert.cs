using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using System.Xml.Linq;
using OfficeAi.Shared;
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

        // Inserts the built XML as new paragraphs at `at`, which is collapsed at the start of a paragraph. Into an existing
        // paragraph the XML ends with an empty paragraph that merges into it, so it keeps its own text and formatting. Into
        // an empty paragraph made for the purpose (`intoEmptyParagraph`, when appending) that paragraph is cleared first and
        // the XML's last paragraph takes its place; left with the old list, style or direction, it would hand them to the
        // last new paragraph when they merge (a new "five" came out as item 3 of the old list).
        private static void InsertFragment(Word.Document doc, Word.Range at, WordXmlBuild build, bool intoEmptyParagraph)
        {
            if (intoEmptyParagraph)
            {
                Word.Paragraph empty = at.Paragraphs[1];
                empty.Range.ListFormat.RemoveNumbers();
                empty.set_Style(Word.WdBuiltinStyle.wdStyleNormal);
                empty.Reset();
                empty.Range.Font.Reset();
            }
            // The story's length, not the document's: the same code writes into a text box.
            int start = at.Start;
            int lengthBefore = at.StoryLength;
            at.InsertXML(intoEmptyParagraph ? build.XmlForEmptyParagraph : build.XmlForExistingParagraph);
            int inserted = at.StoryLength - lengthBefore;
            Word.Range insertedRange = at.Duplicate;
            insertedRange.SetRange(start, start + inserted);
            // Before the table clean-up: deleting the extra paragraph shortens the document, and the range would then run
            // into the paragraph that was already there.
            KeepLatinParagraphsLeftToRight(doc, insertedRange);
            if (build.EndsWithTable) TrimEmptyParagraphsAfterLastTable(doc, insertedRange);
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

        // The XML says nothing for left-to-right paragraphs, so they take the document's default direction: right for a
        // document whose Normal style is right to left, which is what a paragraph with no letters should do. Paragraphs
        // with Latin text must still be left to right, and Word drops an explicit <w:bidi w:val="0"/> on insert (checked),
        // so they are set by hand, only in such documents.
        private static void KeepLatinParagraphsLeftToRight(Word.Document doc, Word.Range inserted)
        {
            object normal = Word.WdBuiltinStyle.wdStyleNormal;
            if (doc.Styles[ref normal].ParagraphFormat.ReadingOrder != Word.WdReadingOrder.wdReadingOrderRtl) return;
            // A paragraph with no letters follows the one before it (Bidi.Resolve), so "12%" after an English paragraph is left to
            // right too; the first one of the insert keeps the document's default.
            TextDirection previous = TextDirection.Neutral;
            foreach (Word.Paragraph p in inserted.Paragraphs)
            {
                previous = Bidi.Resolve(p.Range.Text, previous);
                if (p.ReadingOrder == Word.WdReadingOrder.wdReadingOrderRtl && previous == TextDirection.Ltr)
                    p.ReadingOrder = Word.WdReadingOrder.wdReadingOrderLtr;
            }
        }

        // Word leaves an empty paragraph after an inserted table even when other text follows; it is only needed when the
        // table is the last thing in the document.
        private static void TrimEmptyParagraphsAfterLastTable(Word.Document doc, Word.Range inserted)
        {
            if (inserted.Tables.Count == 0) return;
            Word.Range after = inserted.Tables[inserted.Tables.Count].Range;
            after.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            while (true)
            {
                Word.Paragraph p = after.Paragraphs[1];
                if (p.Range.Text != "\r" || p.Range.End >= doc.Content.End) return; // not empty, or the last paragraph: keep
                p.Range.Delete();
            }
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
                if (item.Depth == 1)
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
            ListContext? capturedList = (preserveFormatting && !hasHtml) ? ListOf(first) : null;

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
                if (capturedList.HasValue) JoinList(doc, startIndex, newCount, capturedList.Value, null);
                preservedNote = $" (preserved '{capturedStyle}' style)";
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
