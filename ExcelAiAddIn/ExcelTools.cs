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
        // Per-document editing mode, keyed by TaskPaneHost.GetChatId() - see WordTools.cs for the identical pattern.
        private static readonly Dictionary<string, EditingMode> ModeByDoc = new Dictionary<string, EditingMode>();

        public static void SetMode(string docKey, EditingMode mode)
        {
            ModeByDoc[docKey] = mode;
        }

        private static EditingMode ModeFor(string docKey)
        {
            EditingMode m;
            return ModeByDoc.TryGetValue(docKey, out m) ? m : EditingMode.FullAutonomy;
        }

        private static readonly string[] ExcelErrorTexts = { "#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!" };

        private static readonly HashSet<string> AlwaysAllowedTools = new HashSet<string>
        {
            "get_workbook_context", "read_range", "read_cells", "select_range", "read_formats", "read_sheet_features", "find_cells", "trace_precedents", "trace_dependents", "read_chart",
            // Handled in TaskPaneHost (async, off the UI thread), never reaches Execute(); listed so both tier lists agree.
            "search_contacts",
        };

        // Shape names: OfficeAi.Shared.ShapeTypes; mirrors tools.ts's shapeType enum (PP-16) - edit both together.
        // Chart types: OfficeAi.Shared.ChartTypes, shared with Word and PowerPoint (PP-15).

        // The pane's own document for the call being run. Tools run synchronously on the UI thread; the previous value
        // is restored because a modal dialog can let another pane's call run inside this one.
        private static Excel.Workbook _paneWorkbook;

        public static ToolResult Execute(Excel.Workbook document, string docKey, string name, JsonElement input)
        {
            try { var unused = document.Name; }
            catch (Exception)
            {
                return new ToolResult { Output = "This chat's document is no longer open, so nothing was done.", IsError = true, Summary = name };
            }
            Excel.Workbook previous = _paneWorkbook;
            _paneWorkbook = document;
            try { return ExecuteCore(docKey, name, input); }
            finally { _paneWorkbook = previous; }
        }

        private static ToolResult ExecuteCore(string docKey, string name, JsonElement input)
        {
            try
            {
                EditingMode mode = ModeFor(docKey);
                // Comment Only blocks all mutating tools (no add_comment-equivalent tool yet); Track Changes
                // currently behaves like Full Autonomy - see ExcelTools.cs.md for why.
                bool isMutating = !AlwaysAllowedTools.Contains(name);
                if (mode == EditingMode.ReadOnly && isMutating)
                {
                    return new ToolResult { Output = "Blocked: editing mode is Read Only.", IsError = true, Summary = name };
                }
                if (mode == EditingMode.CommentOnly && isMutating)
                {
                    return new ToolResult { Output = "Blocked: editing mode is Comment Only.", IsError = true, Summary = name };
                }

                switch (name)
                {
                    case "get_workbook_context": return GetWorkbookContext();
                    case "read_range": return ReadRange(input);
                    case "read_cells": return ReadCells(input);
                    case "select_range": return SelectRange(input);
                    case "read_formats": return ReadFormats(input);
                    case "read_sheet_features": return ReadSheetFeatures(input);
                    case "read_chart": return ReadChart(input);
                    case "find_cells": return FindCells(input);
                    case "trace_precedents": return TracePrecedents(input);
                    case "trace_dependents": return TraceDependents(input);
                    case "propose_operations": return ProposeOperations(input);
                    case "save": return SaveWorkbook(input);
                    case "insert_skill_template": return InsertSkillTemplate(input);
                    default: return new ToolResult { Output = "Unknown tool: " + name, IsError = true, Summary = name };
                }
            }
            catch (Exception ex)
            {
                return new ToolResult { Output = ex.Message, IsError = true, Summary = name };
            }
        }

        private static Excel.Workbook Book => _paneWorkbook ?? Globals.ThisAddIn.Application.ActiveWorkbook;

        // Resolves in this pane's workbook: the named sheet, else its active one.
        private static Excel.Worksheet Sheet(JsonElement input)
        {
            Excel.Application app = Globals.ThisAddIn.Application;
            if (input.ValueKind == JsonValueKind.Object && input.TryGetProperty("sheet", out var s) && s.ValueKind == JsonValueKind.String)
            {
                return AsWorksheet(Book.Sheets[s.GetString()], s.GetString());
            }
            return ActiveWorksheet();
        }

        // A chart sheet (a chart on its own sheet, no cells) is also a "sheet": casting it to a worksheet failed with a bare COM
        // error in every tool that works on cells.
        private static Excel.Worksheet AsWorksheet(object sheet, string name)
        {
            if (sheet is Excel.Worksheet worksheet) return worksheet;
            throw new ArgumentException("\"" + name + "\" is a chart sheet, which has no cells. Use a worksheet.");
        }

        private static Excel.Worksheet ActiveWorksheet()
        {
            object active = Book.ActiveSheet;
            if (active is Excel.Worksheet worksheet) return worksheet;
            throw new ArgumentException("The active sheet is a chart sheet, which has no cells. Pass \"sheet\" with a worksheet's name, or ask the user to click a worksheet.");
        }

    }
}

