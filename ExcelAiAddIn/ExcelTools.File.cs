using System;
using System.Collections.Generic;
using System.Text.Json;
using OfficeAi.Shared;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAiAddIn
{
    public static partial class ExcelTools
    {
        // save: the flow lives in OfficeAi.Shared.SaveTool. See ExcelTools.File.cs.md.
        private static ToolResult SaveWorkbook(JsonElement input)
        {
            Excel.Workbook wb = Globals.ThisAddIn.Application.ActiveWorkbook;
            return SaveTool.Run(input, wb.Path, () => wb.Save(), ShowSaveAsDialog, () => Globals.ThisAddIn.Application.ActiveWorkbook.FullName);
        }

        // Dialog.Show() returns true when the user confirmed (Excel has already saved) and false on cancel.
        private static bool ShowSaveAsDialog()
        {
            // Sent from the chat pane the pointer can already be invisible; fix that before the dialog opens.
            HiddenPointer.Reset();
            return Globals.ThisAddIn.Application.Dialogs[Excel.XlBuiltInDialog.xlDialogSaveAs].Show();
        }

        // insert_skill_template: a skill's .xlsx sheets copied into THIS workbook. The file is opened read-only (never
        // edited) with events off, so no pane is built for it, then closed. See ExcelTools.File.cs.md.
        private static ToolResult InsertSkillTemplate(JsonElement input)
        {
            string full;
            ToolResult bad;
            if (!SkillCatalog.ResolveFile(SkillCatalog.For("ExcelAiAddIn"), input, "insert_skill_template", ".xlsx", out full, out bad)) return bad;
            Excel.Application app = Globals.ThisAddIn.Application;
            Excel.Workbook target = app.ActiveWorkbook;
            bool events = app.EnableEvents;
            Excel.Workbook source = null;
            int copied = 0;
            try
            {
                app.EnableEvents = false;
                source = app.Workbooks.Open(full, 0, true);
                var names = new List<object>();
                foreach (Excel.Worksheet ws in source.Worksheets)
                    if (ws.Visible == Excel.XlSheetVisibility.xlSheetVisible) names.Add(ws.Name);
                if (names.Count == 0) return new ToolResult { Output = "The template has no visible sheets.", IsError = true, Summary = "insert_skill_template" };
                // One call for all of them: sheets copied one by one would point their formulas at the template file.
                ((Excel.Sheets)source.Sheets[names.ToArray()]).Copy(After: target.Sheets[target.Sheets.Count]);
                copied = names.Count;
            }
            finally
            {
                if (source != null) source.Close(false);
                target.Activate();
                app.EnableEvents = events;
            }
            return new ToolResult
            {
                Output = "Copied " + copied + " sheet(s) from the template into the open workbook, after its last sheet (a name already in use gets a number added). Unsaved until the user saves." + " The inserted content is example material from the skill: keep its structure and formatting, but do not copy its example-specific facts, names or figures; replace them with the user's own content.",
                Mutated = true,
                Summary = "insert_skill_template",
            };
        }
    }
}
