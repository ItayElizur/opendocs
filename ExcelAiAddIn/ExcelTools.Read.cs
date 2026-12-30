using System;
using System.Collections.Generic;
using System.Text.Json;
using Excel = Microsoft.Office.Interop.Excel;
using OfficeAi.Shared;

namespace ExcelAiAddIn
{
    public static partial class ExcelTools
    {
        private static ToolResult GetWorkbookContext()
        {
            // The active sheet can be a chart sheet, which has no cells: say so instead of failing.
            object active = Book.ActiveSheet;
            Excel.Worksheet sheet = active as Excel.Worksheet;
            string activeName = sheet != null ? sheet.Name : (string)((dynamic)active).Name + " (a chart sheet, no cells)";
            string usedRange = sheet != null ? sheet.UsedRange.Address[false, false] : "(none)";
            // A chart, picture or shape can be selected instead of cells (#126); casting that to a range threw "No such interface".
            object current = Book.Windows[1].Selection;
            string selection = current is Excel.Range range
                ? range.Address[false, false]
                : TaskPaneHost.DescribeObjectSelection(Book, current);

            var sb = new System.Text.StringBuilder();
            sb.AppendLine($"Active sheet: {activeName}");
            sb.AppendLine($"UsedRange: {usedRange}");
            sb.AppendLine($"Selection: {selection}");
            sb.AppendLine("Sheets:");
            // Mirrors get_deck_context's per-slide preview pattern (one line
            // per sheet) so the model gets the whole workbook's shape in one
            // call instead of needing a round-trip per sheet.
            Excel.Workbook wb = Book;
            foreach (Excel.Worksheet s in wb.Worksheets)
            {
                sb.AppendLine($"- {s.Name}: {s.UsedRange.Address[false, false]}");
            }

            return new ToolResult { Output = sb.ToString(), Summary = "get_workbook_context" };
        }

        private static ToolResult ReadRange(JsonElement input)
        {
            string address = input.GetProperty("address").GetString();
            Excel.Range range = Sheet(input).Range[address];
            if (range.Cells.Count > 2000)
            {
                return new ToolResult { Output = "Range exceeds 2000-cell cap.", IsError = true, Summary = "read_range" };
            }
            // Also read get_Value() so date cells come back as ISO strings instead of raw serials - see ExcelTools.Read.cs.md.
            object raw = range.Value2;
            object typed = range.get_Value(Type.Missing);
            // One number format for the whole range when it is uniform (a string; DBNull when mixed); then a few cell lookups at most, and only
            // for doubles (a time cell is a plain double).
            // Then each column's format once (a table's columns are usually uniform), and per cell only inside a mixed column.
            string uniform = range.NumberFormat as string;
            var columnFormat = new string[range.Columns.Count + 1];
            var columnRead = new bool[columnFormat.Length];
            int lookups = 0;
            Func<int, int, string> formatAt = (r, c) =>
            {
                if (uniform != null) return uniform;
                if (!columnRead[c]) { columnRead[c] = true; columnFormat[c] = ((Excel.Range)range.Columns[c, Type.Missing]).NumberFormat as string; }
                if (columnFormat[c] != null) return columnFormat[c];
                return ++lookups <= 500 ? ((Excel.Range)range.Cells[r, c]).NumberFormat as string : null;
            };
            return new ToolResult { Output = ExcelCellValue.FormatRange(raw, typed, formatAt), Summary = "read_range" };
        }

        private static ToolResult ReadCells(JsonElement input)
        {
            Excel.Worksheet sheet = Sheet(input);
            var sb = new System.Text.StringBuilder();
            foreach (JsonElement addr in input.GetProperty("addresses").EnumerateArray())
            {
                string a = addr.GetString();
                Excel.Range cell = sheet.Range[a];
                object raw = cell.Value2;
                object typed = cell.get_Value(Type.Missing);
                sb.AppendLine($"{a}: {ExcelCellValue.Format(raw, typed, () => cell.NumberFormat as string)}");
            }
            return new ToolResult { Output = sb.ToString(), Summary = "read_cells" };
        }

        private static ToolResult SelectRange(JsonElement input)
        {
            string address = input.GetProperty("address").GetString();
            Excel.Worksheet sheet = Sheet(input);
            Book.Activate(); // Select only works in the workbook in front
            sheet.Activate();
            Excel.Range range = sheet.Range[address];
            range.Select();
            return new ToolResult { Output = "Selected " + address + " on " + sheet.Name + ".", Summary = "select_range" };
        }

        // 200-cell cap kept as-is (PP-13 Task 3): measured ~1.1s for a 200-cell read with the widened
        // per-cell property set, comfortably under budget - see ExcelTools.Read.cs.md.
        private static ToolResult ReadFormats(JsonElement input)
        {
            string address = input.GetProperty("address").GetString();
            Excel.Range range = Sheet(input).Range[address];
            if (range.Cells.Count > 200)
            {
                return new ToolResult { Output = "Range exceeds 200-cell cap.", IsError = true, Summary = "read_formats" };
            }
            var found = new List<KeyValuePair<string, string>>();
            foreach (Excel.Range cell in range.Cells)
            {
                // A merged area reports once, from its top-left cell; the covered cells would repeat it.
                if (cell.MergeCells is bool merged && merged
                    && cell.Address[false, false] != ((Excel.Range)cell.MergeArea.Cells[1, 1]).Address[false, false]) continue;
                bool bold = (bool)(cell.Font.Bold ?? false);
                bool italic = (bool)(cell.Font.Italic ?? false);
                object underlineRaw = cell.Font.Underline;
                int underlineCode = underlineRaw != null ? Convert.ToInt32(underlineRaw) : -4142;
                bool underline = underlineCode != -4142; // -4142 == xlUnderlineStyleNone
                string numberFormat = cell.NumberFormat as string;
                bool strikethrough = (bool)(cell.Font.Strikethrough ?? false);
                string fontName = cell.Font.Name as string;
                double fontSize = cell.Font.Size is double sz ? sz : 0;
                Excel.XlHAlign hAlign = (Excel.XlHAlign)(int)cell.HorizontalAlignment;
                Excel.XlVAlign vAlign = (Excel.XlVAlign)(int)cell.VerticalAlignment;
                bool wrapText = (bool)(cell.WrapText ?? false);
                int rotation = cell.Orientation is int rot ? rot : 0;
                int indent = cell.IndentLevel is int ind ? ind : 0;
                bool hasBorder = false;
                var borderParts = new List<string>();
                foreach (string edge in new[] { "left", "top", "bottom", "right" })
                {
                    Excel.Border b = cell.Borders[BorderEdgeMap[edge]];
                    // LineStyle/Weight/Color are late-bound: ints, not the enums.
                    int ls = Convert.ToInt32(b.LineStyle);
                    if (ls == (int)Excel.XlLineStyle.xlLineStyleNone) continue;
                    hasBorder = true;
                    borderParts.Add(edge + "=" + CellFormatText.Border(ls, Convert.ToInt32(b.Weight), Convert.ToInt32(b.Color)));
                }
                // Diagonals and inside edges still count for the default-format test, as before.
                foreach (var idx in new[] { Excel.XlBordersIndex.xlDiagonalDown, Excel.XlBordersIndex.xlDiagonalUp })
                    if (Convert.ToInt32(cell.Borders[idx].LineStyle) != (int)Excel.XlLineStyle.xlLineStyleNone) { hasBorder = true; borderParts.Add(idx == Excel.XlBordersIndex.xlDiagonalDown ? "diagonalDown" : "diagonalUp"); }
                int fillPattern = Convert.ToInt32(cell.Interior.Pattern);
                string fillColor = CellFormatText.Fill(fillPattern, Convert.ToInt32(cell.Interior.Color));
                string patternName = CellFormatText.FillPattern(fillPattern);
                if (patternName != null) fillColor += " pattern=" + patternName + " patternColor=" + ColorUtil.OleToHex(Convert.ToInt32(cell.Interior.PatternColor));
                string fontColor = ColorUtil.OleToHex(Convert.ToInt32(cell.Font.Color));
                // Excel's default font colour is automatic (black); anything else is explicit formatting.
                bool hasFontColor = fontColor != "#000000";

                // Must cover everything format_range can set (PP-13) - missing a property here would filter
                // a cell as "unformatted" and drop it in a read-modify-write cycle.
                bool hasDefaultFormat = !bold && !italic && !underline && !strikethrough
                    && (numberFormat == "General" || numberFormat == null)
                    && hAlign == Excel.XlHAlign.xlHAlignGeneral && vAlign == Excel.XlVAlign.xlVAlignBottom
                    && !wrapText && rotation == 0 && indent == 0 && !hasBorder && fillColor == "none" && !hasFontColor;
                if (hasDefaultFormat) continue; // only explicitly-formatted cells

                found.Add(new KeyValuePair<string, string>(cell.Address[false, false], $"bold={bold}, italic={italic}, underline={underline}, " +
                    $"strikethrough={strikethrough}, fontName={fontName}, fontSize={fontSize}, numberFormat={numberFormat}, " +
                    $"horizontalAlignment={HAlignName(hAlign)}, verticalAlignment={VAlignName(vAlign)}, wrapText={wrapText}, " +
                    $"textRotation={rotation}, indent={indent}, " +
                    $"fillColor={fillColor}, fontColor={fontColor}, borders={(hasBorder ? string.Join(" ", borderParts) : "none")}"));
            }
            return new ToolResult { Output = string.Join("\n", CellFormatText.GroupByDescription(found)), Summary = "read_formats" };
        }

        private static string HAlignName(Excel.XlHAlign v)
        {
            foreach (var kv in HAlignMap) if (kv.Value == v) return kv.Key;
            return v.ToString();
        }

        private static string VAlignName(Excel.XlVAlign v)
        {
            foreach (var kv in VAlignMap) if (kv.Value == v) return kv.Key;
            return v.ToString();
        }

    }
}

