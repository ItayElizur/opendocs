using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using Excel = Microsoft.Office.Interop.Excel;
using OfficeAi.Shared;

namespace ExcelAiAddIn
{
    public static partial class ExcelTools
    {
        private static void InsertDeleteRows(JsonElement op, bool insert)
        {
            int startRow = op.GetProperty("startRow").GetInt32();
            int count = op.GetProperty("count").GetInt32();
            Excel.Range rows = Sheet(op).Range[$"{startRow}:{startRow + count - 1}"];
            if (insert) rows.EntireRow.Insert(); else rows.EntireRow.Delete();
        }

        // A column given as a number (4) or as letters ("D", or the string "4"); the model sends either.
        private static int ColArg(JsonElement op, string name)
        {
            JsonElement v = op.GetProperty(name);
            int n = v.ValueKind == JsonValueKind.Number ? v.GetInt32()
                : int.TryParse(v.GetString(), out int parsed) ? parsed : TextUtil.ColumnNumber(v.GetString());
            if (n < 1) throw new ArgumentException(name + ": '" + v + "' is not a column number or column letters like \"D\".");
            return n;
        }

        private static void InsertDeleteCols(JsonElement op, bool insert)
        {
            int startCol = ColArg(op, "startCol");
            int count = op.GetProperty("count").GetInt32();
            string startLetter = TextUtil.ColumnLetter(startCol);
            string endLetter = TextUtil.ColumnLetter(startCol + count - 1);
            Excel.Range cols = Sheet(op).Range[$"{startLetter}:{endLetter}"];
            if (insert) cols.EntireColumn.Insert(); else cols.EntireColumn.Delete();
        }

        private static void SortRange(JsonElement op)
        {
            string range = op.GetProperty("range").GetString();
            string byColumn = op.GetProperty("byColumn").GetString();
            string order = op.GetProperty("order").GetString();
            bool hasHeader = op.TryGetProperty("hasHeader", out var hh) && hh.ValueKind == JsonValueKind.True;
            Excel.Range target = Sheet(op).Range[range];
            Excel.Range key = Sheet(op).Range[byColumn + "1"];
            target.Sort(
                Key1: key,
                Order1: order == "desc" ? Excel.XlSortOrder.xlDescending : Excel.XlSortOrder.xlAscending,
                Header: hasHeader ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo);
        }

        private static void SetRowHeight(JsonElement op)
        {
            int row = op.GetProperty("row").GetInt32();
            int count = op.TryGetProperty("count", out var c) ? c.GetInt32() : 1;
            double heightPoints = op.GetProperty("heightPoints").GetDouble();
            Sheet(op).Range[$"{row}:{row + count - 1}"].RowHeight = heightPoints;
        }

        // ColumnWidth is character-width units, not pixels - converts the px schema via the Calibri-11
        // approximation (px-5)/7 (not exact for other default fonts).
        private static void SetColWidth(JsonElement op)
        {
            int col = ColArg(op, "column");
            int count = op.TryGetProperty("count", out var c) ? c.GetInt32() : 1;
            double widthPx = op.GetProperty("widthPx").GetDouble();
            double charWidth = Math.Max(0, (widthPx - 5) / 7.0);
            string startLetter = TextUtil.ColumnLetter(col);
            string endLetter = TextUtil.ColumnLetter(col + count - 1);
            Sheet(op).Range[$"{startLetter}:{endLetter}"].ColumnWidth = charWidth;
        }

        private static void SetRowsHidden(JsonElement op)
        {
            int row = op.GetProperty("row").GetInt32();
            int count = op.TryGetProperty("count", out var c) ? c.GetInt32() : 1;
            bool hidden = op.GetProperty("hidden").GetBoolean();
            Sheet(op).Range[$"{row}:{row + count - 1}"].EntireRow.Hidden = hidden;
        }

        private static void SetColsHidden(JsonElement op)
        {
            int col = ColArg(op, "column");
            int count = op.TryGetProperty("count", out var c) ? c.GetInt32() : 1;
            bool hidden = op.GetProperty("hidden").GetBoolean();
            string startLetter = TextUtil.ColumnLetter(col);
            string endLetter = TextUtil.ColumnLetter(col + count - 1);
            Sheet(op).Range[$"{startLetter}:{endLetter}"].EntireColumn.Hidden = hidden;
        }

        private static void SetFreeze(JsonElement op)
        {
            int rows = op.GetProperty("rows").GetInt32();
            int columns = op.GetProperty("columns").GetInt32();
            Excel.Worksheet sheet = Sheet(op);
            Book.Activate(); // Select only works in the workbook in front
            sheet.Activate();
            Excel.Window window = Book.Windows[1];
            window.FreezePanes = false;
            if (rows == 0 && columns == 0) return; // unfreeze only
            sheet.Cells[rows + 1, columns + 1].Select();
            window.FreezePanes = true;
        }

        private static void SetPageSetup(JsonElement op)
        {
            Excel.PageSetup setup = Sheet(op).PageSetup;
            if (op.TryGetProperty("orientation", out var orient) && orient.ValueKind == JsonValueKind.String)
                setup.Orientation = orient.GetString() == "landscape" ? Excel.XlPageOrientation.xlLandscape : Excel.XlPageOrientation.xlPortrait;

            bool hasScale = op.TryGetProperty("scale", out var scaleEl) && scaleEl.ValueKind == JsonValueKind.Number;
            bool hasFitWidth = op.TryGetProperty("fitToWidth", out var ftwEl) && ftwEl.ValueKind == JsonValueKind.Number;
            bool hasFitHeight = op.TryGetProperty("fitToHeight", out var fthEl) && fthEl.ValueKind == JsonValueKind.Number;
            bool hasFit = hasFitWidth || hasFitHeight;
            if (hasScale && hasFit)
                throw new ArgumentException(
                    "set_page_setup: 'scale' and 'fitToWidth'/'fitToHeight' are mutually exclusive in Excel " +
                    "(matching its own Page Setup UI). Pass either scale, or one/both fit values - not both.");

            if (hasFit)
            {
                setup.Zoom = false; // Zoom and FitToPages are mutually exclusive in Excel's own UI
                if (hasFitWidth) setup.FitToPagesWide = (int)ftwEl.GetDouble();
                // fitToHeight: 0 means "unlimited tall" - Excel expresses that as FitToPagesTall = false
                // (enables the common "fit on one page wide" request).
                if (hasFitHeight)
                {
                    double fth = fthEl.GetDouble();
                    if (fth == 0) setup.FitToPagesTall = false;
                    else setup.FitToPagesTall = (int)fth;
                }
            }
            else if (hasScale)
            {
                int scaleVal = (int)scaleEl.GetDouble();
                if (scaleVal < 10 || scaleVal > 400)
                    throw new ArgumentOutOfRangeException("scale", "set_page_setup: scale must be between 10 and 400.");
                setup.Zoom = scaleVal;
            }

            if (op.TryGetProperty("printGridlines", out var pg))
                setup.PrintGridlines = pg.ValueKind == JsonValueKind.True;
            if (op.TryGetProperty("printHeadings", out var ph))
                setup.PrintHeadings = ph.ValueKind == JsonValueKind.True;
            if (op.TryGetProperty("printArea", out var pa) && pa.ValueKind == JsonValueKind.String)
                setup.PrintArea = pa.GetString();
            if (op.TryGetProperty("margins", out var margins) && margins.ValueKind == JsonValueKind.String)
            {
                // Point values match Excel's own ribbon presets (Normal/Wide/Narrow).
                double top, bottom, leftRight, header, footer;
                switch (margins.GetString())
                {
                    case "wide": top = 72; bottom = 72; leftRight = 72; header = 36; footer = 36; break;
                    case "narrow": top = 27; bottom = 27; leftRight = 18; header = 13.5; footer = 13.5; break;
                    default: top = 54; bottom = 54; leftRight = 43.2; header = 22.5; footer = 22.5; break; // "normal"
                }
                setup.TopMargin = top; setup.BottomMargin = bottom;
                setup.LeftMargin = leftRight; setup.RightMargin = leftRight;
                setup.HeaderMargin = header; setup.FooterMargin = footer;
            }
        }

        // Shares this method with move_range (cut:false/true). 2000-cell cap matches ReadRange's but is
        // unmeasured for Copy/Cut specifically - see ExcelTools.Layout.cs.md.
        private static string CopyOrMoveRange(JsonElement op, bool cut)
        {
            string sourceAddr = op.GetProperty("sourceRange").GetString();
            Excel.Worksheet sourceSheet = Sheet(op);
            Excel.Range source = sourceSheet.Range[sourceAddr];

            if (source.Cells.Count > 2000)
                throw new ArgumentException((cut ? "move_range" : "copy_range") + ": source range exceeds 2000-cell cap.");

            string targetCellAddr = op.GetProperty("targetCell").GetString();
            Excel.Worksheet targetSheet = op.TryGetProperty("targetSheetId", out var tsid) && tsid.ValueKind == JsonValueKind.String
                ? (Excel.Worksheet)Book.Sheets[tsid.GetString()]
                : sourceSheet;
            // Plain indexer lookup only (no .Resize/.Offset chain) - defensive against a COM E_INVALIDARG
            // seen elsewhere with chained Range objects; see ExcelTools.Layout.cs.md.
            Excel.Range destination = targetSheet.Range[targetCellAddr];

            int rows = source.Rows.Count;
            int cols = source.Columns.Count;

            // No follow-up ClearContents(): Cut(Destination:) already empties the source, so a second
            // clear would be redundant on success and destructive on a hypothetical partial failure.
            if (cut) source.Cut(Destination: destination);
            else source.Copy(Destination: destination);

            string detail = rows + "x" + cols + " cell(s) " + (cut ? "moved" : "copied") + " to " + targetCellAddr;
            if (targetSheet != sourceSheet) detail += " on " + targetSheet.Name;
            return detail;
        }

        private static void AddSheet(JsonElement op)
        {
            Excel.Workbook wb = Book;
            Excel.Worksheet newSheet = (Excel.Worksheet)wb.Worksheets.Add(After: wb.Worksheets[wb.Worksheets.Count]);
            newSheet.Name = op.GetProperty("name").GetString();
        }

        private static void DeleteSheet(JsonElement op)
        {
            Excel.Application app = Globals.ThisAddIn.Application;
            bool prevAlerts = app.DisplayAlerts;
            app.DisplayAlerts = false;
            try
            {
                Sheet(op).Delete();
            }
            finally
            {
                app.DisplayAlerts = prevAlerts;
            }
        }

        private static void DuplicateSheet(JsonElement op)
        {
            Excel.Worksheet source = Sheet(op);
            Excel.Workbook wb = Book;
            source.Copy(After: wb.Worksheets[wb.Worksheets.Count]);
            // Copy(After: last) puts it at the end; the active sheet may not follow in a workbook that is not in front
            Excel.Worksheet copy = (Excel.Worksheet)wb.Worksheets[wb.Worksheets.Count];
            if (op.TryGetProperty("name", out var name) && name.ValueKind == JsonValueKind.String)
            {
                copy.Name = name.GetString();
            }
        }

        private static void SetSheetHidden(JsonElement op)
        {
            bool hidden = op.GetProperty("hidden").GetBoolean();
            Sheet(op).Visible = hidden ? Excel.XlSheetVisibility.xlSheetHidden : Excel.XlSheetVisibility.xlSheetVisible;
        }

        private static void MoveSheet(JsonElement op)
        {
            int position = op.GetProperty("position").GetInt32(); // 1-based, desired final position
            Excel.Workbook wb = Book;
            Excel.Worksheet target = Sheet(op);
            int count = wb.Worksheets.Count;
            int currentIndex = target.Index; // 1-based
            int clamped = Math.Max(1, Math.Min(position, count));
            if (clamped == currentIndex) return; // already there
            if (clamped > currentIndex)
            {
                int afterShift = clamped + 1;
                if (afterShift > count) target.Move(After: wb.Worksheets[count]);
                else target.Move(Before: wb.Worksheets[afterShift]);
            }
            else
            {
                target.Move(Before: wb.Worksheets[clamped]);
            }
        }

        private static void ProtectSheet(JsonElement op)
        {
            bool isProtected = op.GetProperty("protected").GetBoolean();
            Excel.Worksheet sheet = Sheet(op);
            if (isProtected) sheet.Protect();
            else sheet.Unprotect();
        }

    }
}

