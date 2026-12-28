using System.Collections.Generic;
using System.Text.Json;

namespace OfficeAi.Shared
{
    // The fields each kind of the PowerPoint/Word edit_* tools needs (edit_table is in TableEditArgs). Without this check a
    // missing field surfaces as .NET's "The given key was not present in the dictionary". A kind not listed is left to the
    // tool's own "unknown kind" error.
    public static class EditToolArgs
    {
        private static readonly Dictionary<string, string[]> PptChart = new Dictionary<string, string[]>
        {
            { "create", new[] { "slideIndex", "chartType", "categories", "series" } },
            { "update", new[] { "slideIndex", "shapeIndex" } },
        };

        private static readonly Dictionary<string, string[]> PptSmartArt = new Dictionary<string, string[]>
        {
            { "create", new[] { "slideIndex", "layout", "items" } },
            { "set_text", new[] { "slideIndex", "nodeIndex", "text" } },
            { "add_node", new[] { "slideIndex" } },
            { "delete_node", new[] { "slideIndex", "nodeIndex" } },
            { "set_style", new[] { "slideIndex" } },
            { "set_layout", new[] { "slideIndex", "layout" } },
            { "set_direction", new[] { "slideIndex", "reverse" } },
        };

        private static readonly Dictionary<string, string[]> WordSmartArt = new Dictionary<string, string[]>
        {
            { "set_text", new[] { "nodeIndex", "text" } },
            { "delete_node", new[] { "nodeIndex" } },
            { "set_layout", new[] { "layout" } },
            { "set_direction", new[] { "reverse" } },
        };

        private static readonly Dictionary<string, string[]> PptPicture = new Dictionary<string, string[]>
        {
            { "add", new[] { "slideIndex", "localPath" } },
            { "crop", new[] { "slideIndex", "shapeIndex", "l", "t", "r", "b" } },
            { "replace", new[] { "slideIndex", "shapeIndex", "localPath" } },
        };

        private static readonly Dictionary<string, string[]> PptAnimation = new Dictionary<string, string[]>
        {
            { "add", new[] { "slideIndex", "shapeIndex", "effect" } },
            { "delete", new[] { "slideIndex", "animationIndex" } },
            { "set_timing", new[] { "slideIndex", "animationIndex" } },
            { "reorder", new[] { "slideIndex", "animationIndex", "toIndex" } },
        };

        private static readonly Dictionary<string, string[]> PptMaster = new Dictionary<string, string[]>
        {
            { "add", new[] { "contentType" } },
            { "move", new[] { "masterShapeIndex" } },
            { "remove", new[] { "masterShapeIndex" } },
        };

        // add: text for a text element, localPath for an icon.
        private static readonly Dictionary<string, string[]> PptMasterContent = new Dictionary<string, string[]>
        {
            { "text", new[] { "text" } },
            { "icon", new[] { "localPath" } },
        };

        // Excel's nested objects: set_data_validation's validation, add_conditional_format's rule, add_pivot's values entries.
        private static readonly Dictionary<string, string[]> XlValidation = new Dictionary<string, string[]>
        {
            { "list", new[] { "values" } },
            { "listRef", new[] { "range" } },
            { "numberBetween", new[] { "min", "max" } },
            { "dateBetween", new[] { "start", "end" } },
            { "formula", new[] { "formula" } },
        };

        private static readonly Dictionary<string, string[]> XlRule = new Dictionary<string, string[]>
        {
            { "number", new[] { "operator", "value" } },
            { "text", new[] { "text" } },
            { "formula", new[] { "formula" } },
        };

        public static void CheckExcelValidation(JsonElement validation) =>
            ToolArgs.ValidateRequired(ToolArgs.RequiredString(validation, "kind"), validation, XlValidation, "set_data_validation validation");

        public static void CheckExcelConditionalRule(string kind, JsonElement rule) =>
            ToolArgs.ValidateRequired(kind, rule, XlRule, "add_conditional_format rule");

        public static void CheckExcelPivotValue(JsonElement value) =>
            ToolArgs.ValidateRequired("value", value, new Dictionary<string, string[]> { { "value", new[] { "field" } } }, "add_pivot values entry");

        public static void CheckPowerPointChart(JsonElement input) => Check("edit_chart", PptChart, input);
        public static void CheckPowerPointSmartArt(JsonElement input) => Check("edit_smartart", PptSmartArt, input);
        public static void CheckWordSmartArt(JsonElement input) => Check("edit_smartart", WordSmartArt, input);
        public static void CheckPowerPointPicture(JsonElement input) => Check("edit_picture", PptPicture, input);
        public static void CheckPowerPointAnimation(JsonElement input) => Check("edit_animation", PptAnimation, input);

        public static void CheckPowerPointMaster(JsonElement input)
        {
            string kind = Check("edit_master_element", PptMaster, input);
            if (kind == "add")
                ToolArgs.ValidateRequired(ToolArgs.RequiredString(input, "contentType"), input, PptMasterContent, "edit_master_element add contentType");
        }

        private static string Check(string tool, Dictionary<string, string[]> fields, JsonElement input)
        {
            string kind = ToolArgs.RequiredString(input, "kind");
            ToolArgs.ValidateRequired(kind, input, fields, tool);
            return kind;
        }
    }
}
