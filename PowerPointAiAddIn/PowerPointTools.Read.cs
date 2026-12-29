using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using OfficeAi.Shared;

namespace PowerPointAiAddIn
{
    public static partial class PowerPointTools
    {
        // Returns a shape's readable text content, covering plain text frames,
        // table cells, and SmartArt nodes (not just HasTextFrame). See
        // PowerPointTools.Read.cs.md for why all three are needed.
        // A shape with several paragraphs: their level, bullet and direction, so nesting can be seen instead of guessed from the text.
        private static string TextStructure(PowerPoint.Shape shape)
        {
            if (shape.HasTextFrame != Microsoft.Office.Core.MsoTriState.msoTrue || shape.TextFrame.HasText != Microsoft.Office.Core.MsoTriState.msoTrue) return "";
            PowerPoint.TextRange range = shape.TextFrame.TextRange;
            if (range.Paragraphs().Count < 2) return "";
            return "\n    paragraphs (index: level, bullet, direction):\n    " + DescribeTextParagraphs(range, 0, true).Replace("\n", "\n    ");
        }

        private static string ShapeText(PowerPoint.Shape shape)
        {
            if (shape.HasTextFrame == Microsoft.Office.Core.MsoTriState.msoTrue && shape.TextFrame.HasText == Microsoft.Office.Core.MsoTriState.msoTrue)
            {
                return shape.TextFrame.TextRange.Text;
            }
            if (shape.HasTable == Microsoft.Office.Core.MsoTriState.msoTrue)
            {
                // A one-line preview (get_deck_context, group children): only the part TableText shows is read.
                PowerPoint.Table table = shape.Table;
                int rows = table.Rows.Count, cols = table.Columns.Count;
                string[,] cells = ReadTableCells(table, System.Math.Min(rows, TableText.MaxRows), System.Math.Min(cols, TableText.MaxCols));
                var rowsOut = new List<string>();
                for (int r = 0; r < cells.GetLength(0); r++)
                {
                    var cellsOut = new List<string>();
                    for (int c = 0; c < cells.GetLength(1); c++)
                        if (cells[r, c] != null) cellsOut.Add(cells[r, c].Replace("\r", " ").Trim());
                    rowsOut.Add(string.Join(" | ", cellsOut));
                }
                return "[table " + rows + "x" + cols + ": " + string.Join(" / ", rowsOut) + "]";
            }
            dynamic dshape = shape;
            bool hasSmartArt = false;
            // Post-hoc fix (2026-08-24, PP-23): HasSmartArt is an MsoTriState,
            // not a real bool - see WordTools.cs's ListSmartArtShapes for the
            // identical fix and the confirmed symptom this caused there.
            try { hasSmartArt = (int)dshape.HasSmartArt == -1 /* msoTrue */; } catch { }
            if (hasSmartArt)
            {
                dynamic nodes = dshape.SmartArt.Nodes;
                int count = (int)nodes.Count;
                var nodeTexts = new List<string>();
                for (int i = 1; i <= count; i++)
                {
                    try { nodeTexts.Add(((string)nodes.Item(i).TextFrame2.TextRange.Text).Replace("\r", " ").Trim()); }
                    catch { }
                }
                return "[SmartArt " + count + " node(s): " + string.Join(", ", nodeTexts) + "]";
            }
            return "";
        }

        // Reads the first shownRows x shownCols cells (each is a handful of COM calls, so callers cap it). A cell that
        // cannot be read becomes empty instead of failing the whole read. PowerPoint answers Cell(r,c) for every
        // position a merge covers with the merged cell itself (same text, same Left/Top), so a position that shares
        // its Left/Top with the one above or to the left is reported as covered (null) rather than as a repeat.
        private static string[,] ReadTableCells(PowerPoint.Table table, int shownRows, int shownCols)
        {
            var cells = new string[shownRows, shownCols];
            var lefts = new float[shownRows, shownCols];
            var tops = new float[shownRows, shownCols];
            for (int r = 0; r < shownRows; r++)
                for (int c = 0; c < shownCols; c++)
                {
                    try
                    {
                        PowerPoint.Shape cell = table.Cell(r + 1, c + 1).Shape;
                        lefts[r, c] = cell.Left; tops[r, c] = cell.Top;
                        cells[r, c] = TableText.IsCovered(lefts, tops, r, c) ? null : cell.TextFrame.TextRange.Text;
                    }
                    catch { cells[r, c] = ""; }
                }
            return cells;
        }

        private static string TableShapeText(PowerPoint.Table table)
        {
            int rows = table.Rows.Count, cols = table.Columns.Count;
            return TableText.Format(ReadTableCells(table, System.Math.Min(rows, TableText.MaxRows), System.Math.Min(cols, TableText.MaxCols)), rows, cols);
        }

        private static ToolResult GetDeckContext()
        {
            var sb = new StringBuilder();
            int i = 0;
            foreach (PowerPoint.Slide slide in ActivePresentation.Slides)
            {
                var texts = new System.Collections.Generic.List<string>();
                foreach (PowerPoint.Shape shape in slide.Shapes)
                {
                    string t = ShapeText(shape).Replace("\r", " ").Trim();
                    if (t.Length > 0) texts.Add(t);
                }
                string preview = string.Join(" | ", texts);
                if (preview.Length > 120) preview = preview.Substring(0, 120) + "...";
                sb.AppendLine($"[{i}] {preview}");
                i++;
            }
            return new ToolResult { Output = sb.ToString() };
        }

        // Every view is read-only, so the whole tool stays in the always-allowed tier.
        private static ToolResult ReadSlideView(JsonElement input)
        {
            string view = input.TryGetProperty("view", out var v) && v.ValueKind == JsonValueKind.String ? v.GetString() : "slide";
            switch (view)
            {
                case "slide": return ReadSlide(input);
                case "group": return ReadGroup(input);
                case "animations": return ReadAnimations(input);
                case "smartart": return ReadSmartArt(input);
                default: throw new ArgumentException("read_slide: unknown view '" + view + "'. Valid: slide, group, animations, smartart.");
            }
        }

        private static ToolResult ReadSlide(JsonElement input)
        {
            PowerPoint.Slide slide = ResolveSlide(input);
            var sb = new StringBuilder();

            // Surfaces layout/transition/animation-count so the model isn't blind to
            // state set_slide/edit_animation just created.
            string layoutName = null;
            foreach (var kv in SlideLayoutMap) { if (kv.Value == slide.Layout) { layoutName = kv.Key; break; } }
            if (layoutName != null) sb.AppendLine("Layout: " + layoutName);
            else if (slide.Layout == PowerPoint.PpSlideLayout.ppLayoutCustom) sb.AppendLine("Layout: custom ('" + slide.CustomLayout.Name + "')");
            else sb.AppendLine("Layout: " + slide.Layout);

            string transitionName = null;
            foreach (var kv in TransitionEffectMap) { if (kv.Value == slide.SlideShowTransition.EntryEffect) { transitionName = kv.Key; break; } }
            sb.AppendLine("Transition: " + (transitionName ?? (slide.SlideShowTransition.EntryEffect == PowerPoint.PpEntryEffect.ppEffectNone ? "none" : slide.SlideShowTransition.EntryEffect.ToString())));

            sb.AppendLine(slide.FollowMasterBackground == Microsoft.Office.Core.MsoTriState.msoTrue
                ? "Background: follows the slide master (the theme's)."
                : "Background: its own, not the theme's (set_slide background \"master\" returns it to the theme's).");

            int animCount = slide.TimeLine.MainSequence.Count;
            if (animCount > 0) sb.AppendLine(animCount + " animation(s) - call read_slide (view=animations) to see them.");

            // Guarded: HeadersFooters access can throw "HeaderFooter (unknown member)"
            // in several real COM states (see PowerPointTools.Master.cs.md) - don't let
            // that discard everything already built into `sb` above.
            try { sb.AppendLine(DescribeHeadersFooters(slide)); }
            catch (Exception ex) { DebugLog.WriteException("ReadSlide DescribeHeadersFooters", ex); sb.AppendLine("Headers/footers: unavailable."); }

            // slide.Shapes is already ordered back-to-front by z-order; this just states
            // that explicitly rather than needing a new read tool. See .md.
            if (slide.Shapes.Count > 1) sb.AppendLine("Shapes below are listed back-to-front (z-order) - index 0 is furthest back, the last index is drawn on top. Use set_element_transform (order) to change this.");

            int shapeIndex = 0;
            foreach (PowerPoint.Shape shape in slide.Shapes)
            {
                if (shape.Type == Microsoft.Office.Core.MsoShapeType.msoGroup)
                {
                    int n = shape.GroupItems.Count;
                    sb.AppendLine($"[{shapeIndex}] {shape.Name}: (group, {n} child{(n == 1 ? "" : "ren")} - call read_slide (view=group) for its contents)");
                }
                else
                {
                    // A table is shown as indexed rows/cells (TableText); ShapeText's flat form stays for find_text and previews.
                    bool isTable = shape.HasTable == Microsoft.Office.Core.MsoTriState.msoTrue;
                    sb.AppendLine($"[{shapeIndex}] {shape.Name}: " + (isTable ? TableShapeText(shape.Table) : ShapeText(shape) + TextStructure(shape) + ShapeBox(shape)));
                }
                shapeIndex++;
            }

            string notesText = GetSlideNotesText(slide);
            if (!string.IsNullOrWhiteSpace(notesText)) sb.AppendLine("Notes: " + notesText.Replace("\r", " ").Trim());

            return new ToolResult { Output = sb.ToString() };
        }

        // Box, font size and whether the text fits, so the model can fix a spill by looking at the numbers instead of guessing sizes.
        private static string ShapeBox(PowerPoint.Shape shape)
        {
            try
            {
                string s = " {box " + Math.Round(shape.Left) + "," + Math.Round(shape.Top) + " " + Math.Round(shape.Width) + "x" + Math.Round(shape.Height) + " pt";
                if (shape.HasTextFrame == Microsoft.Office.Core.MsoTriState.msoTrue && shape.TextFrame.HasText == Microsoft.Office.Core.MsoTriState.msoTrue)
                {
                    PowerPoint.TextRange tr = shape.TextFrame.TextRange;
                    float size = tr.Font.Size;
                    s += "; font " + (size > 0 ? Math.Round(size, 1).ToString() + " pt" : "mixed sizes");
                    bool wraps = shape.TextFrame.WordWrap == Microsoft.Office.Core.MsoTriState.msoTrue;
                    double over = Math.Max(wraps ? 0 : tr.BoundWidth - shape.Width, tr.BoundHeight - shape.Height);
                    if (over > 2) s += "; TEXT OVERFLOWS the box (text " + Math.Round(tr.BoundWidth) + "x" + Math.Round(tr.BoundHeight) + " pt) - make the text smaller or the box bigger";
                }
                return s + "}";
            }
            catch (Exception) { return ""; }
        }

        // Recursive listing of a group's contents, nested groups indented in place.
        // Each line's dotted "[path]" (e.g. "3.1.0") is accepted directly by
        // set_element_text and format_element; positional/structural edits still
        // require group_element with action:"ungroup" first.
        private static ToolResult ReadGroup(JsonElement input)
        {
            ShapeRef r = ResolveShapeRef(input);
            if (r.Shape.Type != Microsoft.Office.Core.MsoShapeType.msoGroup)
                throw new ArgumentException("Shape " + r.Path + " is a " + ShapeKindLabel(r.Shape) + ", not a group. Call read_slide to see which shapes are groups.");

            var sb = new StringBuilder();
            sb.AppendLine($"[{r.Path}] {r.Shape.Name} (group, {r.Shape.GroupItems.Count} children)");
            AppendGroupChildren(sb, r.Shape, r.Path, 1);
            return new ToolResult { Output = sb.ToString() };
        }

        private static void AppendGroupChildren(StringBuilder sb, PowerPoint.Shape group, string parentPath, int depth)
        {
            string indent = new string(' ', depth * 2);
            int i = 0;
            foreach (PowerPoint.Shape child in group.GroupItems)
            {
                string path = parentPath + "." + i;
                if (child.Type == Microsoft.Office.Core.MsoShapeType.msoGroup)
                {
                    sb.AppendLine($"{indent}[{path}] {child.Name} (group, {child.GroupItems.Count} children)");
                    AppendGroupChildren(sb, child, path, depth + 1);
                }
                else
                {
                    string txt = ShapeText(child).Replace("\r", " ").Trim();
                    sb.AppendLine($"{indent}[{path}] {child.Name} ({ShapeKindLabel(child)}){(txt.Length > 0 ? ": " + txt : "")}");
                }
                i++;
            }
        }

        // Read-only search across every slide's shape text (via ShapeText, so text
        // boxes/placeholders/tables/SmartArt are all covered) plus speaker notes -
        // previously the only way to locate text was read_slide plus manual scanning.
        private static ToolResult FindTextPpt(JsonElement input)
        {
            string query = input.GetProperty("query").GetString();
            bool useRegex = ToolArgs.OptionalFlag(input, "regex");
            bool matchCase = ToolArgs.OptionalFlag(input, "matchCase");
            int maxResults = input.GetProperty("max_results").GetInt32();

            System.Text.RegularExpressions.Regex regex = BuildRegex(query, useRegex, matchCase);
            StringComparison comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            bool IsMatch(string text) => regex != null ? SafeRegex.IsMatch(regex, text) : text.IndexOf(query, comparison) >= 0;

            var sb = new StringBuilder();
            int found = 0;
            int slideIndex = 0;
            foreach (PowerPoint.Slide slide in ActivePresentation.Slides)
            {
                if (found >= maxResults) break;
                int shapeIndex = 0;
                foreach (PowerPoint.Shape shape in slide.Shapes)
                {
                    if (found >= maxResults) break;
                    if (shape.HasTable == Microsoft.Office.Core.MsoTriState.msoTrue)
                    {
                        // Read once, then match in our own code: the cell address comes with the hit and a merged
                        // region is searched once, not at every position it covers.
                        PowerPoint.Table table = shape.Table;
                        string[,] cells = ReadTableCells(table, table.Rows.Count, table.Columns.Count);
                        for (int r = 0; r < cells.GetLength(0) && found < maxResults; r++)
                            for (int c = 0; c < cells.GetLength(1) && found < maxResults; c++)
                            {
                                string cellText = (cells[r, c] ?? "").Replace("\r", " ").Trim();
                                if (cellText.Length > 0 && IsMatch(cellText))
                                {
                                    sb.AppendLine($"[slide {slideIndex}, shape {shapeIndex}, row {r}, col {c}] {cellText}");
                                    found++;
                                }
                            }
                        shapeIndex++;
                        continue;
                    }
                    string text = ShapeText(shape).Replace("\r", " ").Trim();
                    if (text.Length > 0 && IsMatch(text))
                    {
                        sb.AppendLine($"[slide {slideIndex}, shape {shapeIndex}] {text}");
                        found++;
                    }
                    shapeIndex++;
                }
                if (found < maxResults)
                {
                    string notes = GetSlideNotesText(slide).Replace("\r", " ").Trim();
                    if (notes.Length > 0 && IsMatch(notes))
                    {
                        sb.AppendLine($"[slide {slideIndex}, notes] {notes}");
                        found++;
                    }
                }
                slideIndex++;
            }
            return new ToolResult { Output = found > 0 ? sb.ToString() : "No matches." };
        }

        private static System.Text.RegularExpressions.Regex BuildRegex(string pattern, bool useRegex, bool matchCase)
        {
            if (!useRegex) return null;
            return SafeRegex.Create(pattern, !matchCase);
        }

        // Scoped to simple text-frame shapes (title/body placeholders, text
        // boxes) and speaker notes - NOT table cells or SmartArt node text,
        // which have their own dedicated edit tools (edit_table,
        // edit_smartart) and aren't safely addressable by a single
        // TextRange.Text assignment the way a plain text frame is.
        private static ToolResult ReplaceTextPpt(JsonElement input)
        {
            // range.Text uses \r between paragraphs, so a model-written \n must match as \r.
            string find = TextUtil.NormalizeParagraphBreaks(input.GetProperty("find").GetString());
            string replace = input.GetProperty("replace").GetString();
            bool useRegex = ToolArgs.OptionalFlag(input, "regex");
            bool matchCase = ToolArgs.OptionalFlag(input, "matchCase");
            bool includeNotes = !input.TryGetProperty("includeNotes", out var inEl) || inEl.ValueKind != JsonValueKind.False;

            System.Text.RegularExpressions.Regex regex = BuildRegex(find, useRegex, matchCase);
            StringComparison comparison = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;

            string ApplyReplace(string text, out int count)
            {
                if (regex != null)
                {
                    count = SafeRegex.Matches(regex, text).Count;
                    return count > 0 ? SafeRegex.Replace(regex, text, replace) : text;
                }
                count = TextUtil.CountOccurrences(text, find, comparison);
                return count > 0 ? TextUtil.ReplaceAllOccurrences(text, find, replace, comparison) : text;
            }

            int replaced = 0;
            foreach (PowerPoint.Slide slide in ActivePresentation.Slides)
            {
                foreach (PowerPoint.Shape shape in slide.Shapes)
                {
                    if (shape.HasTextFrame != Microsoft.Office.Core.MsoTriState.msoTrue) continue;
                    if (shape.TextFrame.HasText != Microsoft.Office.Core.MsoTriState.msoTrue) continue;
                    PowerPoint.TextRange range = shape.TextFrame.TextRange;
                    string newText = ApplyReplace(range.Text, out int count);
                    if (count == 0) continue;
                    SetText(range, newText);
                    replaced += count;
                }
                if (includeNotes)
                {
                    PowerPoint.Shape notesBody = ResolveNotesBodyPlaceholder(slide);
                    if (notesBody != null && notesBody.HasTextFrame == Microsoft.Office.Core.MsoTriState.msoTrue &&
                        notesBody.TextFrame.HasText == Microsoft.Office.Core.MsoTriState.msoTrue)
                    {
                        PowerPoint.TextRange notesRange = notesBody.TextFrame.TextRange;
                        string newNotes = ApplyReplace(notesRange.Text, out int notesCount);
                        if (notesCount > 0)
                        {
                            SetText(notesRange, newNotes);
                            replaced += notesCount;
                        }
                    }
                }
            }
            return new ToolResult { Output = replaced + " replacement(s).", Mutated = replaced > 0 };
        }

    }
}

