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
            return Globals.ThisAddIn.Application.Dialogs[Word.WdWordDialog.wdDialogFileSaveAs].Show() != 0;
        }

        // insert_skill_template: a skill's .docx inserted into THIS document (Range.InsertFile). Not a new document: tools
        // act on the active document, and a new one would get its own pane and chat. See WordTools.File.cs.md.
        private static ToolResult InsertSkillTemplate(JsonElement input)
        {
            string full;
            ToolResult bad;
            if (!SkillCatalog.ResolveFile(SkillCatalog.For("WordAiAddIn"), input, "insert_skill_template", ".docx", out full, out bad)) return bad;
            Word.Document doc = ActiveDoc;
            int after = ToolArgs.OptionalInt(input, "position", doc.Paragraphs.Count - 1);
            // InsertFile keeps this document's definition of a same-named style, so into a blank document the
            // template's styles are copied first (that replaces ALL styles, so never into one that has content).
            bool blank = SkillOfficeFile.IsBlankDocument(doc.Content.Text, doc.Tables.Count, doc.InlineShapes.Count + doc.Shapes.Count);
            if (blank) doc.CopyStylesFromTemplate(full);
            RangeAfterBlock(after).InsertFile(full, Type.Missing, false, false, false);
            return new ToolResult
            {
                Output = "Inserted the template after block " + after + " of the open document (unsaved until the user saves)."
                    + (blank ? " The document was empty, so the template's styles were applied." : " The document already had content, so a style with the same name keeps this document's look.") + " The inserted content is example material from the skill: keep its structure and formatting, but do not copy its example-specific facts, names or figures; replace them with the user's own content.",
                Mutated = true,
                Summary = "insert_skill_template",
            };
        }
    }
}
