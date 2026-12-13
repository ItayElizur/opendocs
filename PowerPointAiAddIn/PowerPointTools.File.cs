using System;
using System.Text.Json;
using OfficeAi.Shared;
using Office = Microsoft.Office.Core;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;

namespace PowerPointAiAddIn
{
    public static partial class PowerPointTools
    {
        // save: the flow lives in OfficeAi.Shared.SaveTool. See PowerPointTools.File.cs.md.
        private static ToolResult SavePresentation(JsonElement input)
        {
            var pres = ActivePresentation;
            return SaveTool.Run(input, pres.Path, () => pres.Save(), ShowSaveAsDialog, () => ActivePresentation.FullName);
        }

        // PowerPoint's Application.Dialogs is an untyped object with no built-in dialog list (Word and Excel have
        // WdWordDialog / XlBuiltInDialog), so use FileDialog. Show() only picks the file (-1 confirmed, 0 cancelled);
        // Execute() performs the actual SaveAs with the chosen name and format.
        private static bool ShowSaveAsDialog()
        {
            Office.FileDialog dlg = Globals.ThisAddIn.Application.FileDialog[Office.MsoFileDialogType.msoFileDialogSaveAs];
            if (dlg.Show() == 0) return false;
            dlg.Execute();
            return true;
        }

        // insert_skill_template: a skill's .pptx slides inserted into THIS presentation (Slides.InsertFromFile; the file
        // is never opened for editing). The slides take this presentation's design. See PowerPointTools.File.cs.md.
        private static ToolResult InsertSkillTemplate(JsonElement input)
        {
            string full;
            ToolResult bad;
            if (!SkillCatalog.ResolveFile(SkillCatalog.For("PowerPointAiAddIn"), input, "insert_skill_template", ".pptx", out full, out bad)) return bad;
            PowerPoint.Slides slides = ActivePresentation.Slides;
            int after = Math.Max(0, Math.Min(ToolArgs.OptionalInt(input, "position", slides.Count), slides.Count));
            int inserted = slides.InsertFromFile(full, after);
            return new ToolResult
            {
                Output = "Inserted " + inserted + " slide(s) from the template after slide " + after + " of the open presentation, using this presentation's design (unsaved until the user saves)." + " The inserted content is example material from the skill: keep its structure and formatting, but do not copy its example-specific facts, names or figures; replace them with the user's own content.",
                Mutated = true,
                Summary = "insert_skill_template",
            };
        }
    }
}
