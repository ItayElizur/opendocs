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
        // The new paragraph inherits the previous one's list, and Apply*Default toggles an
        // existing list off, so only apply when the paragraph is not already the wanted kind.
        internal static void ApplyListIfNeeded(Word.Range range, ListWant want)
        {
            ListStep step = ListToggle.Decide((int)range.ListFormat.ListType, want);
            if (step == ListStep.None) return;
            if (step == ListStep.RemoveThenApply) range.ListFormat.RemoveNumbers();
            if (want == ListWant.Bullet) range.ListFormat.ApplyBulletDefault();
            else range.ListFormat.ApplyNumberDefault();
        }

        // Outline-numbered lists (the ones the insert tools make) report ListType wdListOutlineNumbering even for bullets, so ask the level.
        internal static bool IsBulletItem(Word.Range range)
        {
            Word.ListFormat lf = range.ListFormat;
            return lf.ListType == Word.WdListType.wdListBullet ||
                (lf.ListTemplate != null && lf.ListTemplate.ListLevels[lf.ListLevelNumber].NumberStyle == Word.WdListNumberStyle.wdListNumberStyleBullet);
        }

        private const int MaxDescribedParagraphs = 50;
        private const int WordUndefined = 9999999; // Word's "mixed" value for a numeric Font property

        // What a write tool created, per paragraph from `first` (style, list, direction, alignment, formatting that
        // differs from the style), so the model can check it against what it asked for. Equal neighbours share a line.
        // See ParagraphReport.
        private static string DescribeParagraphs(Word.Document doc, int first, int count)
        {
            if (count <= 0) return "";
            var descriptions = new List<string>();
            Word.Paragraph p = doc.Paragraphs[first + 1];
            for (int i = 0; i < Math.Min(count, MaxDescribedParagraphs) && p != null; i++, p = p.Next())
            {
                Word.Range r = p.Range;
                // The paragraph's own style: Range.get_Style() gives a character style when one covers the whole paragraph.
                Word.Style style = (Word.Style)p.get_Style();
                string list = r.ListFormat.ListType == Word.WdListType.wdListNoNumbering ? null
                    : (IsBulletItem(r) ? "bullet" : "number") + " L" + r.ListFormat.ListLevelNumber;
                // A paragraph in the list style that is not in a list (a bullet lost in an edit) would read as a plain one.
                if (list == null && style.NameLocal == ListParagraphStyleName(doc)) list = "not a list item";
                string align = p.Alignment == Word.WdParagraphAlignment.wdAlignParagraphLeft ? null
                    : p.Alignment == Word.WdParagraphAlignment.wdAlignParagraphCenter ? "centered"
                    : p.Alignment == Word.WdParagraphAlignment.wdAlignParagraphRight ? "right-aligned" : "justified";
                var direct = new List<string>();
                bool mixed = false;
                Word.Font f = r.Font, sf = style.Font;
                // Hebrew text reads its font properties from the complex-script set: Font.Name says "Arial" for a Hebrew
                // paragraph in a style whose font is Aptos, though nothing was applied. Compare the Bi set for it.
                bool script = Bidi.FirstStrongIsRtl(r.Text) == true;
                string name = script ? f.NameBi : f.Name;
                if (string.IsNullOrEmpty(name)) mixed = true; else if (name != (script ? sf.NameBi : sf.Name)) direct.Add(name);
                float size = script ? f.SizeBi : f.Size;
                if (size >= WordUndefined) mixed = true; else if (size != (script ? sf.SizeBi : sf.Size)) direct.Add(size.ToString("0.##"));
                int underline = f.Underline == Word.WdUnderline.wdUnderlineNone ? 0 : (int)f.Underline == WordUndefined ? WordUndefined : 1;
                AddEmphasis(direct, ref mixed, "bold", script ? (int)f.BoldBi : (int)f.Bold, script ? (int)sf.BoldBi : (int)sf.Bold);
                AddEmphasis(direct, ref mixed, "italic", script ? (int)f.ItalicBi : (int)f.Italic, script ? (int)sf.ItalicBi : (int)sf.Italic);
                AddEmphasis(direct, ref mixed, "underline", underline, sf.Underline == Word.WdUnderline.wdUnderlineNone ? 0 : 1);
                descriptions.Add(ParagraphReport.Describe(style.NameLocal, list, p.ReadingOrder == Word.WdReadingOrder.wdReadingOrderRtl, align, direct, mixed));
            }
            string text = ParagraphReport.Lines(first, descriptions);
            return count > descriptions.Count ? text + "\n... and " + (count - descriptions.Count) + " more" : text;
        }

        private static string ListParagraphStyleName(Word.Document doc)
        {
            object id = Word.WdBuiltinStyle.wdStyleListParagraph;
            return doc.Styles[ref id].NameLocal;
        }

        private static void AddEmphasis(List<string> direct, ref bool mixed, string label, int value, int styleValue)
        {
            if (value >= WordUndefined) mixed = true;
            else if ((value != 0) != (styleValue != 0)) direct.Add(label);
        }

        // Appended to a write tool's result: the new paragraphs and how they came out.
        private static string ReportNewParagraphs(Word.Document doc, int first, int count) =>
            count <= 0 ? "" : "\nFormat of the new paragraphs (index: style, list, direction, alignment, direct formatting):\n" + DescribeParagraphs(doc, first, count);

    }
}
