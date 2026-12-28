using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Text.Json;
using Word = Microsoft.Office.Interop.Word;

namespace OfficeAi.Shared
{
    // COM operations on a Word.Document that both Word's own tools and Outlook's mail body (a compose window's WordEditor
    // is a Word.Document) use: text styling, table edits, inserting built XML, and paragraph direction. They take the
    // document or range to work on and never look for "the active document" themselves. NOT VERIFIED AGAINST LIVE OUTLOOK:
    // moved out of WordAiAddIn unchanged; Word's use is the old code.
    public static class WordBody
    {
        // A COM text write never flips a paragraph's reading order for Hebrew, so each write sets it from the
        // paragraph's own text. ReadingOrder also mirrors a left/right alignment and keeps centered or justified,
        // so alignment is never written. See WordBody.cs.md.
        public static void ApplyAutoDirection(Word.Range range)
        {
            // A collapsed range (a deleted block, an empty line) has no text of its own; Paragraphs would return the
            // neighbouring paragraph and flip it.
            if (range.Start == range.End) return;
            // A paragraph with no letters follows the one before it (Bidi.Resolve); the first keeps what the document gave it.
            TextDirection previous = TextDirection.Neutral;
            foreach (Word.Paragraph paragraph in range.Paragraphs)
            {
                // The text is already written, so a refused direction must not turn a successful edit into an error.
                try
                {
                    previous = Bidi.Resolve(paragraph.Range.Text, previous);
                    switch (previous)
                    {
                        case TextDirection.Rtl:
                            paragraph.ReadingOrder = Word.WdReadingOrder.wdReadingOrderRtl;
                            MarkRtlNeutrals(paragraph.Range);
                            break;
                        case TextDirection.Ltr:
                            paragraph.ReadingOrder = Word.WdReadingOrder.wdReadingOrderLtr;
                            break;
                    }
                }
                catch (COMException) { }
            }
        }

        // Spaces and punctuation next to Hebrew get a right-to-left run, as typing in Hebrew gives them; left in the
        // Latin run, Word puts the space of "iPhone הוא" on the wrong side. Only Selection has RtlRun, so the user's
        // selection is restored afterwards. See WordBody.cs.md.
        // shortcut: main text only (Select on another story would switch the view) and plain-text paragraphs (offsets
        // must match Range positions); headers, text boxes and footnotes keep the default run direction until needed.
        private static void MarkRtlNeutrals(Word.Range paragraph)
        {
            if (paragraph.StoryType != Word.WdStoryType.wdMainTextStory) return;
            string text = paragraph.Text;
            // A table cell's text ends with "\r\a" (two characters) but its range counts the end-of-cell mark once.
            if (text != null && text.EndsWith("\r\a")) text = text.Substring(0, text.Length - 1);
            if (text == null || text.Length != paragraph.End - paragraph.Start) return;
            List<TextSpan> spans = Bidi.RtlSpans(text);
            if (spans.Count == 0) return;
            Word.Document doc = paragraph.Document;
            Word.Selection selection = doc.ActiveWindow.Selection;
            int selStart = selection.Start, selEnd = selection.End;
            try
            {
                foreach (TextSpan span in spans)
                {
                    doc.Range(paragraph.Start + span.Start, paragraph.Start + span.Start + span.Length).Select();
                    selection.RtlRun();
                }
            }
            finally { doc.Range(selStart, selEnd).Select(); }
        }

        // Inserts the built XML as new paragraphs at `at`, which is collapsed at the start of a paragraph. Into an existing
        // paragraph the XML ends with an empty paragraph that merges into it, so it keeps its own text and formatting. Into
        // an empty paragraph made for the purpose (`intoEmptyParagraph`, when appending) that paragraph is cleared first and
        // the XML's last paragraph takes its place; left with the old list, style or direction, it would hand them to the
        // last new paragraph when they merge (a new "five" came out as item 3 of the old list).
        public static void InsertFragment(Word.Document doc, Word.Range at, WordXmlBuild build, bool intoEmptyParagraph)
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

        // Word highlighting is a fixed 16-entry palette (WdColorIndex), NOT arbitrary
        // RGB like Font.Color's "color" field. Accept only these names; anything else
        // is an error rather than a silent nearest-match.
        // Values are WdColorIndex numbers: an embedded interop enum cannot be a generic argument in a public member.
        public static readonly Dictionary<string, int> HighlightColors =
            new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
        {
            ["none"] = (int)Word.WdColorIndex.wdNoHighlight,
            ["yellow"] = (int)Word.WdColorIndex.wdYellow,
            ["brightGreen"] = (int)Word.WdColorIndex.wdBrightGreen,
            ["turquoise"] = (int)Word.WdColorIndex.wdTurquoise,
            ["pink"] = (int)Word.WdColorIndex.wdPink,
            ["blue"] = (int)Word.WdColorIndex.wdBlue,
            ["red"] = (int)Word.WdColorIndex.wdRed,
            ["darkBlue"] = (int)Word.WdColorIndex.wdDarkBlue,
            ["teal"] = (int)Word.WdColorIndex.wdTeal,
            ["green"] = (int)Word.WdColorIndex.wdGreen,
            ["violet"] = (int)Word.WdColorIndex.wdViolet,
            ["darkRed"] = (int)Word.WdColorIndex.wdDarkRed,
            ["darkYellow"] = (int)Word.WdColorIndex.wdDarkYellow,
            ["gray50"] = (int)Word.WdColorIndex.wdGray50,
            ["gray25"] = (int)Word.WdColorIndex.wdGray25,
            ["black"] = (int)Word.WdColorIndex.wdBlack,
            ["white"] = (int)Word.WdColorIndex.wdWhite,
        };

        // Shared by UpdateTextStyle (parses from JSON) and CopyFormatCmd (reads live
        // from a source Font). Takes native-enum params, not the JSON bool/string
        // shapes, so a copy never loses fidelity the JSON schema doesn't need anyway.
        public static void ApplyTextStyle(
            Word.Range range, bool? bold, bool? italic, int? underline, bool? strike,
            float? sizePoints, string font, int? color, bool? superscript, bool? subscript,
            int? highlight)
        {
            // Word keeps a second set of font properties (Bi = complex script) and draws Hebrew and Arabic with it, so
            // setting only the Latin set changes nothing on Hebrew text (checked in Word: bold and size did not show).
            // Setting both is harmless on Latin text.
            if (bold.HasValue) { range.Font.Bold = bold.Value ? 1 : 0; range.Font.BoldBi = bold.Value ? 1 : 0; }
            if (italic.HasValue) { range.Font.Italic = italic.Value ? 1 : 0; range.Font.ItalicBi = italic.Value ? 1 : 0; }
            if (underline.HasValue) range.Font.Underline = (Word.WdUnderline)underline.Value;
            if (strike.HasValue) range.Font.StrikeThrough = strike.Value ? 1 : 0;
            if (sizePoints.HasValue) { range.Font.Size = sizePoints.Value; range.Font.SizeBi = sizePoints.Value; }
            if (font != null) { range.Font.Name = font; range.Font.NameBi = font; }
            if (color.HasValue) range.Font.Color = (Word.WdColor)color.Value;
            if (superscript.HasValue) range.Font.Superscript = superscript.Value ? 1 : 0;
            if (subscript.HasValue) range.Font.Subscript = subscript.Value ? 1 : 0;
            if (highlight.HasValue) range.HighlightColorIndex = (Word.WdColorIndex)highlight.Value;
        }

        public static ToolResult EditTable(Word.Table table, JsonElement input)
        {
            string kind = ToolArgs.RequiredString(input, "kind");
            TableEditArgs.CheckWord(kind, input);
            switch (kind)
            {
                case "set_cell":
                {
                    int row = input.GetProperty("row").GetInt32();
                    int col = input.GetProperty("col").GetInt32();
                    if (row < 0 || row >= table.Rows.Count)
                        throw new ArgumentOutOfRangeException("row", "row must be between 0 and " + (table.Rows.Count - 1) + ".");
                    if (col < 0 || col >= table.Columns.Count)
                        throw new ArgumentOutOfRangeException("col", "col must be between 0 and " + (table.Columns.Count - 1) + ".");
                    Word.Range cellRange = table.Cell(row + 1, col + 1).Range;
                    cellRange.Text = input.GetProperty("text").GetString();
                    ApplyAutoDirection(cellRange);
                    return new ToolResult { Output = "Cell [" + row + "," + col + "] updated.", Mutated = true, Summary = "edit_table" };
                }
                case "insert_row":
                case "delete_row":
                case "insert_col":
                case "delete_col":
                {
                    // Delete: index addresses an existing row/column (0-based).
                    // Insert: also accepts index == count to append; see TableInsert.
                    int index = input.GetProperty("index").GetInt32();
                    bool before = input.TryGetProperty("before", out var b) && b.ValueKind == JsonValueKind.True;
                    bool isRow = kind == "insert_row" || kind == "delete_row";
                    int count = isRow ? table.Rows.Count : table.Columns.Count;
                    if (kind.StartsWith("delete") && (index < 0 || index >= count))
                        throw new ArgumentOutOfRangeException("index", "index must be between 0 and " + (count - 1) + " for " + kind + ".");
                    try
                    {
                        if (kind == "insert_row" || kind == "insert_col")
                        {
                            int? at = TableInsert.InsertBefore(index, before, count, kind);
                            if (isRow) { if (at.HasValue) table.Rows.Add(table.Rows[at.Value]); else table.Rows.Add(); }
                            else { if (at.HasValue) table.Columns.Add(table.Columns[at.Value]); else table.Columns.Add(); }
                        }
                        else if (isRow) table.Rows[index + 1].Delete();
                        else table.Columns[index + 1].Delete();
                    }
                    catch (System.Runtime.InteropServices.COMException ex)
                    {
                        throw new InvalidOperationException("edit_table " + kind + " failed (index " + index + ", " + count + (isRow ? " rows" : " columns") + "): " + ex.Message, ex);
                    }
                    return new ToolResult
                    {
                        Output = kind + " applied at index " + index + ". Row/column indices after this point have shifted - re-read the table before another structural edit in the same run.",
                        Mutated = true,
                        Summary = "edit_table",
                    };
                }
                case "set_style":
                {
                    if (input.TryGetProperty("styleName", out var styleEl) && styleEl.ValueKind == JsonValueKind.String)
                    {
                        try { table.set_Style(styleEl.GetString()); }
                        catch (Exception ex) { throw new ArgumentException("edit_table: '" + styleEl.GetString() + "' is not a valid table style name in this document/template. " + ex.Message); }
                    }
                    if (input.TryGetProperty("headerRow", out var hdr))
                        table.ApplyStyleHeadingRows = hdr.ValueKind == JsonValueKind.True;
                    if (input.TryGetProperty("bandedRows", out var band))
                        table.ApplyStyleRowBands = band.ValueKind == JsonValueKind.True;
                    // "borders" mirrors updateParagraphStyle's border field, applied at
                    // the whole-table level (previously unsupported here - the call
                    // silently did nothing). See WordTools.Tables.cs.md.
                    if (input.TryGetProperty("borders", out var bordersEl))
                    {
                        bool on = bordersEl.ValueKind == JsonValueKind.True;
                        Word.WdColor color = input.TryGetProperty("borderColor", out var bc) && bc.ValueKind == JsonValueKind.String
                            ? (Word.WdColor)ColorUtil.HexToOle(bc.GetString())
                            : (Word.WdColor)ColorUtil.HexToOle("#000000");
                        // table.Borders also includes the diagonal cell-split sides
                        // (wdBorderDiagonalDown/Up) - enumerate only the real grid sides
                        // explicitly, or a blind foreach turns on crisscrossing diagonals.
                        // See WordTools.Tables.cs.md.
                        Word.WdBorderType[] sides =
                        {
                            Word.WdBorderType.wdBorderTop, Word.WdBorderType.wdBorderLeft,
                            Word.WdBorderType.wdBorderBottom, Word.WdBorderType.wdBorderRight,
                            Word.WdBorderType.wdBorderHorizontal, Word.WdBorderType.wdBorderVertical,
                        };
                        foreach (Word.WdBorderType side in sides)
                        {
                            Word.Border border = table.Borders[side];
                            border.LineStyle = on ? Word.WdLineStyle.wdLineStyleSingle : Word.WdLineStyle.wdLineStyleNone;
                            if (on) border.Color = color;
                        }
                    }
                    return new ToolResult { Output = "Table style updated.", Mutated = true, Summary = "edit_table" };
                }
                case "set_shading":
                {
                    // Fills background color at cell/row/col/table scope via per-cell
                    // Shading.BackgroundPatternColor (Word tables have no single "shade
                    // this row" API; matches PowerPoint's EditTableStyle). See WordTools.Tables.cs.md.
                    string scope = input.GetProperty("scope").GetString();
                    Word.WdColor color = (Word.WdColor)ColorUtil.HexToOle(input.GetProperty("color").GetString());
                    int rowCount = table.Rows.Count, colCount = table.Columns.Count;
                    switch (scope)
                    {
                        case "cell":
                        {
                            int row = input.GetProperty("row").GetInt32();
                            int col = input.GetProperty("col").GetInt32();
                            if (row < 0 || row >= rowCount)
                                throw new ArgumentOutOfRangeException("row", "row must be between 0 and " + (rowCount - 1) + ".");
                            if (col < 0 || col >= colCount)
                                throw new ArgumentOutOfRangeException("col", "col must be between 0 and " + (colCount - 1) + ".");
                            table.Cell(row + 1, col + 1).Shading.BackgroundPatternColor = color;
                            break;
                        }
                        case "row":
                        {
                            int row = input.GetProperty("row").GetInt32();
                            if (row < 0 || row >= rowCount)
                                throw new ArgumentOutOfRangeException("row", "row must be between 0 and " + (rowCount - 1) + ".");
                            for (int c = 1; c <= colCount; c++)
                            {
                                // A merged cell's non-anchor positions throw on
                                // direct Cell(r,c) access - skip those rather
                                // than failing the whole row, same tolerance
                                // ReadTable already applies.
                                try { table.Cell(row + 1, c).Shading.BackgroundPatternColor = color; } catch { }
                            }
                            break;
                        }
                        case "col":
                        {
                            int col = input.GetProperty("col").GetInt32();
                            if (col < 0 || col >= colCount)
                                throw new ArgumentOutOfRangeException("col", "col must be between 0 and " + (colCount - 1) + ".");
                            for (int r = 1; r <= rowCount; r++)
                            {
                                try { table.Cell(r, col + 1).Shading.BackgroundPatternColor = color; } catch { }
                            }
                            break;
                        }
                        case "table":
                        {
                            for (int r = 1; r <= rowCount; r++)
                                for (int c = 1; c <= colCount; c++)
                                {
                                    try { table.Cell(r, c).Shading.BackgroundPatternColor = color; } catch { }
                                }
                            break;
                        }
                        default:
                            throw new ArgumentException("edit_table: unknown scope '" + scope + "' for set_shading. Valid: cell, row, col, table.");
                    }
                    return new ToolResult { Output = "Table shading applied (" + scope + ").", Mutated = true, Summary = "edit_table" };
                }
                default:
                    throw new ArgumentException("edit_table: unknown kind '" + kind + "'. Valid: set_cell, insert_row, delete_row, insert_col, delete_col, set_style, set_shading.");
            }
        }
    }
}
