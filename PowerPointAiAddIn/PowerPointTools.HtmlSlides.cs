using System;
using System.IO;
using System.Text.Json;
using OfficeAi.Shared;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PowerPointAiAddIn
{
    public static partial class PowerPointTools
    {
        private const int MaxHtmlSlideBytes = 20 * 1024 * 1024;

        // add_html_slide: the pane (web-src/htmlSlides.ts) turned the model's HTML into a .pptx in a sandboxed frame and sends
        // the bytes here; the model never supplies them. The file is inserted with Slides.InsertFromFile (never opened for
        // editing), so the slides take this presentation's design, then Hebrew/Arabic paragraphs are set right-to-left, which the
        // converter does not do. See PowerPointTools.HtmlSlides.cs.md.
        private static ToolResult AddHtmlSlide(JsonElement input)
        {
            string base64 = ToolArgs.RequiredString(input, "pptxBase64");
            byte[] bytes;
            try { bytes = Convert.FromBase64String(base64); }
            catch (FormatException) { return HtmlSlideError("the converted slide is not valid base64."); }
            if (bytes.Length < 4 || bytes[0] != (byte)'P' || bytes[1] != (byte)'K') return HtmlSlideError("the converted slide is not a .pptx file.");
            if (bytes.Length > MaxHtmlSlideBytes) return HtmlSlideError("the converted slide is over 20 MB; use fewer or smaller pictures and gradients.");

            PowerPoint.Slides slides = ActivePresentation.Slides;
            int after = Math.Max(0, Math.Min(ToolArgs.OptionalInt(input, "position", slides.Count), slides.Count));
            string dir = Path.Combine(Path.GetTempPath(), "OpenDocs");
            Directory.CreateDirectory(dir);
            string file = Path.Combine(dir, "html-slide-" + Guid.NewGuid().ToString("N") + ".pptx");
            int inserted;
            // A new blank deck holds an empty title slide; the designed slides replace it, so the model need not delete it and ask the user to continue.
            var blank = new System.Collections.Generic.List<int>();
            for (int i = 1; i <= slides.Count; i++) if (IsBlankSlide(slides[i])) blank.Add(i);
            if (blank.Count != slides.Count) blank.Clear(); // only when every slide is empty: never delete a slide with anything on it
            try
            {
                File.WriteAllBytes(file, bytes);
                inserted = slides.InsertFromFile(file, after);
            }
            finally
            {
                try { File.Delete(file); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            }
            if (inserted <= 0) return HtmlSlideError("PowerPoint inserted no slide from the converted file.");

            // The slide is already in the deck: a failure here must not fail the call, or the model would insert it a second time.
            int rtl = 0;
            string warning = "";
            try
            {
                for (int i = 1; i <= inserted; i++) rtl += MarkRtlInShapes(slides[after + i].Shapes, false);
                // On a Hebrew/Arabic slide a number or symbol that stands alone (24/7, 1948) was left-aligned by the converter and ends up on the wrong side of its card.
                if (rtl > 0) for (int i = 1; i <= inserted; i++) MarkRtlInShapes(slides[after + i].Shapes, true);
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("add_html_slide right-to-left pass", ex);
                warning = " WARNING: setting right-to-left failed after " + rtl + " paragraph(s) (" + ex.Message + "); check the slide's Hebrew or Arabic text. Do not insert the slide again.";
            }
            int first = after + 1;
            for (int k = blank.Count - 1; k >= 0; k--)
            {
                slides[blank[k] <= after ? blank[k] : blank[k] + inserted].Delete();
                if (blank[k] <= after) first--;
            }
            return new ToolResult
            {
                Output = "Inserted " + inserted + " slide(s) " + (blank.Count > 0 ? "and removed the " + blank.Count + " empty slide(s) the deck started with" : "after slide " + after) + ", now slide " + first + (inserted > 1 ? " to " + (first + inserted - 1) : "")
                    + " of " + slides.Count + ". Text and tables are editable; fonts are not embedded. " + rtl + " right-to-left paragraph(s) fixed (unsaved until the user saves)." + warning,
                Mutated = true,
                Summary = "add_html_slide",
            };
        }

        private static ToolResult HtmlSlideError(string message)
        {
            return new ToolResult { Output = "add_html_slide: " + message, IsError = true, Summary = "add_html_slide" };
        }

        // Every paragraph holding a Hebrew or Arabic letter becomes right-to-left (and, if it was left-aligned, right-aligned),
        // in text shapes, table cells and groups. Returns how many paragraphs changed.
        private static bool IsBlankSlide(PowerPoint.Slide slide)
        {
            foreach (PowerPoint.Shape shape in slide.Shapes)
            {
                if (shape.Type != Office.MsoShapeType.msoPlaceholder) return false;
                // A picture, chart, table or SmartArt in a content placeholder is still a placeholder: only a placeholder that holds text (empty) counts as blank.
                if (shape.HasTable == Office.MsoTriState.msoTrue || shape.HasChart == Office.MsoTriState.msoTrue || shape.HasSmartArt == Office.MsoTriState.msoTrue) return false;
                if (shape.HasTextFrame != Office.MsoTriState.msoTrue || shape.TextFrame.HasText == Office.MsoTriState.msoTrue) return false;
            }
            return true;
        }

        private static int MarkRtlInShapes(System.Collections.IEnumerable shapes, bool neutralsOnly)
        {
            int changed = 0;
            foreach (PowerPoint.Shape shape in shapes)
            {
                if (shape.Type == Office.MsoShapeType.msoGroup)
                {
                    changed += MarkRtlInShapes(shape.GroupItems, neutralsOnly);
                }
                else if (shape.HasTable == Office.MsoTriState.msoTrue)
                {
                    PowerPoint.Table table = shape.Table;
                    for (int r = 1; r <= table.Rows.Count; r++)
                        for (int c = 1; c <= table.Columns.Count; c++)
                            changed += MarkRtlInText(table.Cell(r, c).Shape.TextFrame.TextRange, neutralsOnly);
                }
                else if (shape.HasTextFrame == Office.MsoTriState.msoTrue && shape.TextFrame.HasText == Office.MsoTriState.msoTrue)
                {
                    changed += MarkRtlInText(shape.TextFrame.TextRange, neutralsOnly);
                }
            }
            return changed;
        }

        private static bool HasDigitButNoLetter(string text)
        {
            bool digit = false;
            foreach (char c in text)
            {
                if (char.IsLetter(c)) return false;
                if (char.IsDigit(c)) digit = true;
            }
            return digit;
        }

        private static int MarkRtlInText(PowerPoint.TextRange range, bool neutralsOnly)
        {
            int changed = 0;
            int count = range.Paragraphs().Count;
            for (int i = 1; i <= count; i++)
            {
                PowerPoint.TextRange paragraph = range.Paragraphs(i, 1);
                string text = paragraph.Text;
                if (neutralsOnly)
                {
                    // No letter at all, but a digit: a figure or a code. Words in Latin letters stay as the converter left them.
                    if (!HasDigitButNoLetter(text)) continue;
                    ApplyParagraphDirection(paragraph, TextDirection.Rtl);
                    continue;
                }
                if (!Bidi.ContainsRtl(text)) continue;
                // The converter writes lang="en-US" on every run; PowerPoint then places commas, hyphens and brackets inside Hebrew text as for English
                // ("word ,word"). Checked in a scratch deck: with the Hebrew language set they land correctly. Set first: ApplyParagraphDirection
                // then marks the Latin runs English again (F-16), which a later whole-paragraph write would undo.
                int lang = Bidi.RtlLanguageId(text);
                if (lang > 0) paragraph.LanguageID = (Office.MsoLanguageID)lang;
                ApplyParagraphDirection(paragraph, TextDirection.Rtl);
                changed++;
            }
            return changed;
        }
    }
}
