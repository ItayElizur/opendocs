using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows.Forms;
using OfficeAi.Shared;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAiAddIn
{
    // #126: Excel raises SheetSelectionChange only for cells, so selecting a chart, picture or shape left the pane's scope on the
    // last cell range. The mouse hook (TaskPaneHost.SheetFocus.cs) calls this after a click on the grid, once Excel has handled
    // it. See TaskPaneHost.ObjectSelection.cs.md.
    public partial class TaskPaneHost
    {
        private bool _objectSelected;   // the last scope sent was an object, so a click back on cells must send the range again

        private Timer _objectCheck;
        private bool _objectCheckPosted;   // a check is already on its way; the hook posts at most one at a time

        // One check 150 ms after the last click on the grid; a click inside that time restarts the wait.
        internal void ScheduleObjectCheck()
        {
            _objectCheckPosted = false;
            if (IsDisposed || !IsHandleCreated) return;
            if (_objectCheck == null)
            {
                _objectCheck = new Timer { Interval = 150 };
                _objectCheck.Tick += (s, e) => { _objectCheck.Stop(); CheckObjectSelection(); };
            }
            _objectCheck.Stop();
            _objectCheck.Start();
        }

        internal void CheckObjectSelection()
        {
            try
            {
                if (IsDisposed || !IsHandleCreated || _cellBeingEdited) return;
                Excel.Application app = Globals.ThisAddIn.Application;
                if (!app.Ready) return; // Excel is busy (a menu, a drag, a dialog); the next click checks again
                if (app.ActiveWorkbook == null || app.ActiveWorkbook.FullName != _workbook.FullName) return; // another workbook's pane
                object selection = app.Selection;
                if (selection == null) return;

                var range = selection as Excel.Range;
                if (range != null)
                {
                    // Cells again: Excel's own event normally says so, but do not rely on it after an object.
                    if (_objectSelected && app.ActiveSheet is Excel.Worksheet sheet) OnSelectionChanged(sheet, range);
                    return;
                }

                Excel.Chart chart = null;
                try { chart = app.ActiveChart; } catch { }
                List<KeyValuePair<string, string>> objects = SelectedObjects(chart, selection);
                DebugLog.Write("object-check: " + string.Join(", ", objects.Select(o => o.Value + " " + o.Key)));
                if (objects.Count == 0) return;
                _objectSelected = true;
                string sheetName = (string)((dynamic)app.ActiveSheet).Name;
                PostSelection(new
                {
                    kind = "selection-changed",
                    app = "excel",
                    hasSelection = true,
                    selKind = "objects",
                    sheet = sheetName,
                    objects = objects.Select(o => new { name = o.Key, type = o.Value }).ToArray(),
                }, "excel-object:" + sheetName + ":" + string.Join("|", objects.Select(o => o.Key)));
            }
            catch (Exception ex) { DebugLog.WriteException("object-selection", ex); }
        }

        // Name and kind of each selected chart, picture or shape. Clicking inside a chart makes it the ActiveChart (its Parent is
        // the ChartObject that tools address by name); anything else that is selected has a ShapeRange.
        private static List<KeyValuePair<string, string>> SelectedObjects(Excel.Chart chart, object selection)
        {
            var result = new List<KeyValuePair<string, string>>();
            if (chart != null)
            {
                string name;
                try { name = ((Excel.ChartObject)chart.Parent).Name; } catch { name = chart.Name; } // a chart sheet's Parent is the workbook
                result.Add(new KeyValuePair<string, string>(name, "chart"));
                return result;
            }
            try
            {
                dynamic shapes = ((dynamic)selection).ShapeRange;
                int count = (int)shapes.Count;
                for (int i = 1; i <= count; i++)
                    result.Add(new KeyValuePair<string, string>((string)shapes.Item(i).Name, ShapeKind((int)shapes.Item(i).Type)));
            }
            catch { /* not a shape selection (for example the formula bar or a dialog) */ }
            return result;
        }

        // What a non-cell selection is, for get_workbook_context: the objects by kind and name, as the pane's pill shows them.
        internal static string DescribeObjectSelection(Excel.Workbook book, object selection)
        {
            if (selection == null) return "(nothing)";
            Excel.Chart chart = null;
            try { chart = book.ActiveChart; } catch { }
            List<KeyValuePair<string, string>> objects = SelectedObjects(chart, selection);
            return objects.Count == 0
                ? "(not cells)"
                : string.Join(", ", objects.Select(o => o.Value + " \"" + o.Key + "\"")) + " (an object, not cells)";
        }

        // MsoShapeType values.
        private static string ShapeKind(int msoShapeType)
        {
            switch (msoShapeType)
            {
                case 3: return "chart";
                case 13: return "picture";
                case 17: return "text box";
                case 6: return "group";
                case 8: return "form control";
                default: return "shape";
            }
        }
    }
}
