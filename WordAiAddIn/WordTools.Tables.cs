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
        // 0-based at the tool boundary (Document.Tables is 1-based in COM). No
        // inline-vs-floating split needed - Word tables are always flow content,
        // unlike charts/SmartArt.
        private static Word.Table ResolveTable(JsonElement input)
        {
            // Must use TryGetProperty, not GetProperty - tableIndex is optional, and
            // omitting it previously threw, contradicting the documented "omit to
            // target the first table" behavior.
            int tableIndex = input.TryGetProperty("tableIndex", out var ti) && ti.ValueKind == JsonValueKind.Number ? ti.GetInt32() : 0;
            Word.Tables tables = ActiveDoc.Tables;
            if (tableIndex < 0 || tableIndex >= tables.Count)
                throw new ArgumentOutOfRangeException("tableIndex",
                    "tableIndex must be between 0 and " + (tables.Count - 1) + " (" + tables.Count + " table(s) in the document).");
            return tables[tableIndex + 1];
        }

        private static ToolResult EditTable(JsonElement input) => WordBody.EditTable(ResolveTable(input), input);

        // Backs read_object kind "table"; read_object has already bounds-checked tableIndex.
        private static string ReadTable(int tableIndex)
        {
            Word.Tables tables = ActiveDoc.Tables;
            Word.Table table = tables[tableIndex + 1];

            // Word numbers the cells of a row in order, and edit_table's row/col use that numbering too. A merge
            // leaves a position with no cell (Cell throws): it is reported as covered (null). Only the part that
            // TableText shows is read, since each cell is a COM call.
            int rows = table.Rows.Count, cols = table.Columns.Count;
            var cells = new string[System.Math.Min(rows, TableText.MaxRows), System.Math.Min(cols, TableText.MaxCols)];
            for (int r = 0; r < cells.GetLength(0); r++)
                for (int c = 0; c < cells.GetLength(1); c++)
                {
                    try { cells[r, c] = table.Cell(r + 1, c + 1).Range.Text.TrimEnd('\r', '\a'); }
                    catch { cells[r, c] = null; }
                }
            return TableText.Format(cells, rows, cols);
        }

        // See WordTools.Tables.cs.md for a historical note on SmartArtLayouts.ByName.

    }
}

