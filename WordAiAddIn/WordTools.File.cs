using System;
using System.Text.Json;
using OfficeAi.Shared;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddIn
{
    public static partial class WordTools
    {
        // save: the flow lives in OfficeAi.Shared.SaveTool. See WordTools.File.cs.md.
        private static ToolResult SaveDocument(JsonElement input)
        {
            Word.Document doc = ActiveDoc;
            return SaveTool.Run(input, doc.Path, () => doc.Save(), ShowSaveAsDialog, () => ActiveDoc.FullName);
        }

        // Dialog.Show() returns -1 when the user confirmed (Word has already saved) and 0 on cancel.
        private static bool ShowSaveAsDialog()
        {
            ActiveDoc.Activate(); // the built-in dialog saves whichever document is in front
            return Globals.ThisAddIn.Application.Dialogs[Word.WdWordDialog.wdDialogFileSaveAs].Show() != 0;
        }

        // insert_skill_template: a skill's .docx inserted into THIS document (Range.InsertFile). Not a new document: tools
        // act on the pane's own document, and a new one would get its own pane and chat. See WordTools.File.cs.md.
        private static ToolResult InsertSkillTemplate(JsonElement input)
        {
            string full;
            ToolResult bad;
            if (!SkillCatalog.ResolveFile(SkillCatalog.For("WordAiAddIn"), input, "insert_skill_template", ".docx", out full, out bad)) return bad;
            Word.Document doc = ActiveDoc;
            int after;
            if (ToolArgs.OptionalFlag(input, "atCursor"))
            {
                if (input.TryGetProperty("position", out _)) throw new ArgumentException("insert_skill_template: give atCursor or position, not both.");
                after = CursorBlockIndex();
            }
            else after = ToolArgs.OptionalInt(input, "position", doc.Paragraphs.Count - 1);
            // InsertFile keeps this document's definition of a same-named style, so into a blank document the
            // template's styles are copied first (that replaces ALL styles, so never into one that has content).
            bool blank = SkillOfficeFile.IsBlankDocument(doc.Content.Text, doc.Tables.Count, doc.InlineShapes.Count + doc.Shapes.Count);
            if (blank) doc.CopyStylesFromTemplate(full);
            Word.Range at;
            // After the last paragraph InsertFile would glue the template's first paragraph onto that paragraph's text (and the
            // direction fix below would then flip the user's own line). So the template goes into a paragraph of its own,
            // cleared of the last one's list and style as insert_content does, which the template's last paragraph then fills.
            if (after >= doc.Paragraphs.Count - 1 && doc.Paragraphs.Last.Range.Text.Length > 1)
            {
                doc.Paragraphs.Last.Range.InsertParagraphAfter();
                Word.Paragraph added = doc.Paragraphs.Last;
                added.Range.ListFormat.RemoveNumbers();
                added.set_Style(Word.WdBuiltinStyle.wdStyleNormal);
                added.Reset();
                added.Range.Font.Reset();
                at = added.Range;
                at.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            }
            else at = RangeAfterBlock(after);
            int start = at.Start;
            int lengthBefore = doc.Content.End;
            at.InsertFile(full, Type.Missing, false, false, false);
            // A right-to-left template's direction (and the alignment that goes with it) comes from its Normal style, which this document's
            // own Normal replaces, so in a left-to-right document the inserted paragraphs would come out left to right. One call on the
            // inserted range; Word flips the alignment with it. A paragraph the template set left to right on purpose is flipped too.
            bool rtlApplied = false;
            object normalStyle = Word.WdBuiltinStyle.wdStyleNormal;
            if (!blank && SkillOfficeFile.DefaultParagraphIsRtl(full) && doc.Styles[ref normalStyle].ParagraphFormat.ReadingOrder != Word.WdReadingOrder.wdReadingOrderRtl)
            {
                // Tracking off for this one change: on, it adds a formatting revision per inserted paragraph (2 revisions became 9 in a
                // check with this template), noise on top of the insertion that is already tracked.
                bool tracking = doc.TrackRevisions;
                try
                {
                    doc.TrackRevisions = false;
                    doc.Range(start, start + (doc.Content.End - lengthBefore)).ParagraphFormat.ReadingOrder = Word.WdReadingOrder.wdReadingOrderRtl;
                }
                finally { doc.TrackRevisions = tracking; }
                rtlApplied = true;
            }
            return new ToolResult
            {
                Output = "Inserted the template after block " + after + " of the open document (unsaved until the user saves)."
                    + (blank ? " The document was empty, so the template's styles were applied." : " The document already had content, so a style with the same name keeps this document's look.")
                    + (rtlApplied ? " The template is right to left and this document's Normal style is not, so the inserted paragraphs were set to right to left." : "") + " The inserted content is example material from the skill: keep its structure and formatting, but do not copy its example-specific facts, names or figures; replace them with the user's own content.",
                Mutated = true,
                Summary = "insert_skill_template",
            };
        }
    }
}
