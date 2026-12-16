using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using PowerPoint = Microsoft.Office.Interop.PowerPoint;
using OfficeAi.Shared;

namespace PowerPointAiAddIn
{
    public static partial class PowerPointTools
    {
        // Editing-mode gating, per-document since PP-1: the client filters the tool list per
        // mode, but Execute() independently re-checks here as defense-in-depth. See
        // PowerPointTools.cs.md for the full rationale.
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

        // Tools always allowed regardless of editing mode (read-only, no document mutation).
        private static readonly System.Collections.Generic.HashSet<string> AlwaysAllowedTools =
            new System.Collections.Generic.HashSet<string> { "get_deck_context", "read_slide", "find_text", "read_master", "list_themes",
                // Handled in TaskPaneHost (async, off the UI thread), never reaches Execute(); listed so both tier lists agree.
                "search_contacts" };

        // Handlers leave Summary null; it defaults to the tool name here.
        public static ToolResult Execute(string docKey, string name, JsonElement input)
        {
            ToolResult result = ExecuteCore(docKey, name, input);
            if (result.Summary == null) result.Summary = name;
            return result;
        }

        private static ToolResult ExecuteCore(string docKey, string name, JsonElement input)
        {
            try
            {
                EditingMode mode = ModeFor(docKey);
                bool isAlwaysAllowed = AlwaysAllowedTools.Contains(name);
                if (!isAlwaysAllowed && !IsMutationAllowed(mode))
                {
                    return new ToolResult
                    {
                        Output = "Blocked: editing mode is " + ModeLabel(mode) + ".",
                        IsError = true,
                        Summary = name,
                    };
                }

                // PowerPoint can coalesce several back-to-back COM mutations into one
                // undo entry with no UI tick between them (confirmed live, 2026-10-02 -
                // see PowerPointTools.cs.md). StartNewUndoEntry() forces a fresh entry
                // before each mutating call so one tool call = one undo step; unlike
                // Word's equivalent fix, undo_last_action/redo_last_action are NOT
                // excluded here - live-tested harmless against an empty redo stack.
                if (!isAlwaysAllowed && name != "save")
                {
                    Globals.ThisAddIn.Application.StartNewUndoEntry();
                }

                switch (name)
                {
                    case "get_deck_context": return GetDeckContext();
                    case "read_slide": return ReadSlideView(input);
                    case "find_text": return FindTextPpt(input);
                    case "replace_text": return ReplaceTextPpt(input);
                    case "set_element_text": return SetElementText(input);
                    case "format_element": return FormatElement(input);
                    case "edit_table": return EditTable(input);
                    case "edit_picture": return EditPicture(input);
                    case "edit_master_element": return EditMasterElement(input);
                    case "read_master": return ReadMaster(input);
                    case "manage_slide": return ManageSlide(input);
                    case "set_slide": return SetSlide(input);
                    case "set_element_transform": return SetElementTransform(input);
                    case "add_shape": return AddShape(input);
                    case "delete_element": return DeleteElement(input);
                    case "group_element": return GroupElement(input);
                    case "edit_chart": return EditChart(input);
                    case "edit_smartart": return EditSmartArt(input);
                    case "edit_animation": return EditAnimation(input);
                    case "copy_element": return CopyElement(input);
                    case "copy_element_style": return CopyElementStyle(input);
                    case "set_headers_footers": return SetHeadersFooters(input);
                    case "save": return SavePresentation(input);
                    case "insert_skill_template": return InsertSkillTemplate(input);
                    case "apply_theme": return ApplyTheme(input);
                    case "list_themes": return ListThemes();
                    case "undo_last_action": return UndoLastAction();
                    case "redo_last_action": return RedoLastAction();
                    default: return new ToolResult { Output = "Unknown tool: " + name, IsError = true, Summary = name };
                }
            }
            catch (Exception ex)
            {
                return new ToolResult { Output = ex.Message, IsError = true, Summary = name };
            }
        }

        // Read Only and Comment Only both block all mutating tools (no comment-equivalent
        // tool exists yet, so the two currently behave identically). Track Changes is
        // simple allow/block gating, not a native revision-tracking UI. See .md for more.
        private static bool IsMutationAllowed(EditingMode mode)
        {
            return mode == EditingMode.TrackChanges || mode == EditingMode.FullAutonomy;
        }

        private static string ModeLabel(EditingMode mode)
        {
            switch (mode)
            {
                case EditingMode.ReadOnly: return "Read Only";
                case EditingMode.CommentOnly: return "Comment Only";
                case EditingMode.TrackChanges: return "Edits with approval";
                default: return "Full Autonomy";
            }
        }

        // Known limitation (PP-1 Task 5 Step 5): resolves whichever presentation is
        // ACTIVE right now, not necessarily the one whose pane initiated this call.
        // See WordTools.cs's ActiveDoc for the identical rationale and out-of-scope decision.
        private static PowerPoint.Presentation ActivePresentation => Globals.ThisAddIn.Application.ActivePresentation;

    }
}

