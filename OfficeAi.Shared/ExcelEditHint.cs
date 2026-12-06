namespace OfficeAi.Shared
{
    // While a cell is open in Excel's editor, Excel refuses changes made from outside with a bare HRESULT (0x800A03EC, also
    // 0x800AC472), which tells neither the model nor the user what to do. See ExcelAiAddIn/TaskPaneHost.SheetFocus.cs.md.
    public static class ExcelEditHint
    {
        public const string Text = "Excel is editing a cell right now, which blocks changes from outside. Ask the user to press Enter or Esc in the cell, then try again.";

        // The tool's output with the hint added when it failed with one of those codes while a cell is being edited.
        public static string Add(string output, bool cellBeingEdited)
        {
            if (!cellBeingEdited || string.IsNullOrEmpty(output)) return output;
            if (!output.Contains("0x800A03EC") && !output.Contains("0x800AC472")) return output;
            return output + "\n\n" + Text;
        }
    }
}
