using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using Microsoft.Office.Core;
using OfficeAi.Shared;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PowerPointAiAddIn
{
    public static partial class PowerPointTools
    {
        // Resolves a 0-based slide index argument to the slide; throws (Execute turns it into an IsError result).
        private static PowerPoint.Slide ResolveSlide(JsonElement input, string key = "slideIndex")
        {
            int index = input.GetProperty(key).GetInt32();
            PowerPoint.Slides slides = ActivePresentation.Slides;
            if (index < 0 || index >= slides.Count)
                throw new ArgumentException(key + " must be between 0 and " + (slides.Count - 1) + ".");
            return slides[index + 1];
        }

        // Required left/top/width/height (add_shape).
        private static void ReadRect(JsonElement input, out float left, out float top, out float width, out float height)
        {
            left = (float)input.GetProperty("left").GetDouble();
            top = (float)input.GetProperty("top").GetDouble();
            width = (float)input.GetProperty("width").GetDouble();
            height = (float)input.GetProperty("height").GetDouble();
        }

        // Optional left/top/width/height with the 100,100,400,defaultHeight fallback (new table/chart/SmartArt).
        private static void ReadRectDefaulted(JsonElement input, float defaultHeight, out float left, out float top, out float width, out float height)
        {
            left = input.TryGetProperty("left", out var l) ? (float)l.GetDouble() : 100f;
            top = input.TryGetProperty("top", out var t) ? (float)t.GetDouble() : 100f;
            width = input.TryGetProperty("width", out var w) ? (float)w.GetDouble() : 400f;
            height = input.TryGetProperty("height", out var h) ? (float)h.GetDouble() : defaultHeight;
        }

        // Applies whichever of left/top/width/height/rotation are present; returns the names applied.
        private static List<string> ApplyTransform(PowerPoint.Shape shape, JsonElement input)
        {
            var applied = new List<string>();
            if (input.TryGetProperty("left", out var left)) { shape.Left = (float)left.GetDouble(); applied.Add("left"); }
            if (input.TryGetProperty("top", out var top)) { shape.Top = (float)top.GetDouble(); applied.Add("top"); }
            if (input.TryGetProperty("width", out var width)) { shape.Width = (float)width.GetDouble(); applied.Add("width"); }
            if (input.TryGetProperty("height", out var height)) { shape.Height = (float)height.GetDouble(); applied.Add("height"); }
            if (input.TryGetProperty("rotation", out var rotation)) { shape.Rotation = (float)rotation.GetDouble(); applied.Add("rotation"); }
            return applied;
        }

        // Writes text and applies the RTL auto-direction in one step. withLevels turns leading tabs/4-space runs into
        // bullet nesting (IndentLevel, skipped on empty paragraphs); only the bullet-list writers (set_element_text, text box) opt in.
        private static void SetText(PowerPoint.TextRange range, string text, bool withLevels = false)
        {
            text = OfficeAi.Shared.TextUtil.NormalizeParagraphBreaks(text);
            int[] levels = null;
            if (withLevels) text = OfficeAi.Shared.TextUtil.ParseIndentLevels(text, 5, out levels);
            range.Text = text;
            if (levels != null)
            {
                int count = range.Paragraphs().Count;
                string[] paras = text.Split('\r');
                for (int i = 0; i < levels.Length && i < count; i++)
                    if (levels[i] > 1 && paras[i].Trim().Length > 0) range.Paragraphs(i + 1, 1).IndentLevel = levels[i];
            }
            ApplyAutoDirection(range, text);
        }

        private const int MaxDescribedTextParagraphs = 50;

        // One description per paragraph of `range` (level, bullet, direction and, unless `brief`, alignment and font), joined
        // into index ranges that start at `first` (the paragraph's index within its shape). The writers append this to their
        // result, and read_slide and the selection use the brief form, so the model can see nesting and bullets it set or has to
        // change. Hebrew text reads its font from the complex-script name (Font.Name is only the Latin font).
        // " 1." / " a." / " A." / " i." / " I." for the numbering styles numberStyle can set (what the readback shows after "numbered").
        private static string NumberLabel(PowerPoint.PpNumberedBulletStyle style)
        {
            switch (style)
            {
                case PowerPoint.PpNumberedBulletStyle.ppBulletArabicPeriod: return " 1.";
                case PowerPoint.PpNumberedBulletStyle.ppBulletAlphaLCPeriod: return " a.";
                case PowerPoint.PpNumberedBulletStyle.ppBulletAlphaUCPeriod: return " A.";
                case PowerPoint.PpNumberedBulletStyle.ppBulletRomanLCPeriod: return " i.";
                case PowerPoint.PpNumberedBulletStyle.ppBulletRomanUCPeriod: return " I.";
                default: return "";
            }
        }

        internal static string DescribeTextParagraphs(PowerPoint.TextRange range, int first, bool brief)
        {
            int count = range.Paragraphs().Count;
            var descriptions = new List<string>();
            for (int i = 1; i <= Math.Min(count, MaxDescribedTextParagraphs); i++)
            {
                PowerPoint.TextRange p = range.Paragraphs(i, 1);
                PowerPoint.ParagraphFormat pf = p.ParagraphFormat;
                string bullet = pf.Bullet.Visible == MsoTriState.msoTrue
                    ? (pf.Bullet.Type == PowerPoint.PpBulletType.ppBulletNumbered ? "numbered" + NumberLabel(pf.Bullet.Style) : "bullet")
                    : pf.Bullet.Visible == MsoTriState.msoFalse ? "no bullet" : "mixed bullets";
                bool rtl = pf.TextDirection == PowerPoint.PpDirection.ppDirectionRightToLeft;
                string align = null;
                var direct = new List<string>();
                bool mixed = false;
                if (!brief)
                {
                    switch (pf.Alignment)
                    {
                        case PowerPoint.PpParagraphAlignment.ppAlignLeft: break;
                        case PowerPoint.PpParagraphAlignment.ppAlignCenter: align = "centered"; break;
                        case PowerPoint.PpParagraphAlignment.ppAlignRight: align = "right-aligned"; break;
                        case PowerPoint.PpParagraphAlignment.ppAlignJustify: align = "justified"; break;
                        default: align = "aligned " + (int)pf.Alignment; break;
                    }
                    PowerPoint.Font f = p.Font;
                    string name = MailHtml.FirstStrongIsRtl(p.Text ?? "") == true ? f.NameComplexScript : f.Name;
                    if (string.IsNullOrEmpty(name)) mixed = true; else direct.Add(name);
                    if (f.Size <= 0) mixed = true; else direct.Add(f.Size.ToString("0.##") + "pt");
                    foreach (var emphasis in new[] { new KeyValuePair<string, MsoTriState>("bold", f.Bold), new KeyValuePair<string, MsoTriState>("italic", f.Italic), new KeyValuePair<string, MsoTriState>("underline", f.Underline) })
                    {
                        if (emphasis.Value == MsoTriState.msoTrue) direct.Add(emphasis.Key);
                        else if (emphasis.Value != MsoTriState.msoFalse) mixed = true;
                    }
                }
                descriptions.Add(ParagraphReport.Describe("level " + p.IndentLevel, bullet, rtl, align, direct, mixed));
            }
            string text = ParagraphReport.Lines(first, descriptions);
            return count > descriptions.Count ? text + "\n... and " + (count - descriptions.Count) + " more" : text;
        }

        // Appended to a write tool's result.
        private static string ReportTextParagraphs(PowerPoint.TextRange range, int first) =>
            "\nParagraphs (index: level, bullet, direction, alignment, font): compare with what you asked for and fix any difference.\n" + DescribeTextParagraphs(range, first, false);

        // A call changes one kind of thing, so it is one edit and one undo step. Each group is a name plus the
        // input keys that select it; returns the name of the single group present, and throws when none or
        // several are.
        private static string RequireOneGroup(string tool, JsonElement input, params KeyValuePair<string, string[]>[] groups)
        {
            var present = new List<string>();
            foreach (var g in groups)
            {
                foreach (string key in g.Value)
                {
                    if (input.TryGetProperty(key, out _)) { present.Add(g.Key); break; }
                }
            }
            if (present.Count == 0)
                throw new ArgumentException(tool + ": nothing to change - give fields for one of: " + string.Join(", ", groups.Select(g => g.Key)) + ".");
            if (present.Count > 1)
                throw new ArgumentException(tool + ": change one thing per call - got " + string.Join(", ", present) + ". Make a separate " + tool + " call for each.");
            return present[0];
        }

        private static KeyValuePair<string, string[]> Group(string name, params string[] keys)
        {
            return new KeyValuePair<string, string[]>(name, keys);
        }

        private static MsoTriState Tri(bool value) => value ? MsoTriState.msoTrue : MsoTriState.msoFalse;
    }
}
