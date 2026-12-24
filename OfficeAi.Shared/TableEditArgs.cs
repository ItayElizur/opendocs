using System.Collections.Generic;
using System.Text.Json;

namespace OfficeAi.Shared
{
    // The fields each edit_table kind needs. Without this check a missing field surfaces as .NET's "The given key was
    // not present in the dictionary", which does not tell the model what to add.
    public static class TableEditArgs
    {
        private static readonly Dictionary<string, string[]> Word = new Dictionary<string, string[]>
        {
            { "set_cell", new[] { "row", "col", "text" } },
            { "insert_row", new[] { "index" } }, { "delete_row", new[] { "index" } },
            { "insert_col", new[] { "index" } }, { "delete_col", new[] { "index" } },
            { "set_shading", new[] { "scope", "color" } },
        };

        private static readonly Dictionary<string, string[]> WordShadingScopes = new Dictionary<string, string[]>
        {
            { "cell", new[] { "row", "col" } }, { "row", new[] { "row" } }, { "col", new[] { "col" } },
        };

        private static readonly Dictionary<string, string[]> PowerPoint = new Dictionary<string, string[]>
        {
            { "create", new[] { "slideIndex", "rows", "cols" } },
            { "set_cell", new[] { "slideIndex", "shapeIndex", "row", "col", "paragraphs" } },
            { "insert-row", new[] { "slideIndex", "shapeIndex", "index" } }, { "delete-row", new[] { "slideIndex", "shapeIndex", "index" } },
            { "insert-col", new[] { "slideIndex", "shapeIndex", "index" } }, { "delete-col", new[] { "slideIndex", "shapeIndex", "index" } },
            { "style", new[] { "slideIndex", "shapeIndex" } },
        };

        public static void CheckWord(string kind, JsonElement input)
        {
            ToolArgs.ValidateRequired(kind, input, Word, "edit_table", Word);
            if (kind == "set_shading")
                ToolArgs.ValidateRequired(input.GetProperty("scope").GetString(), input, WordShadingScopes, "edit_table set_shading scope", WordShadingScopes);
        }

        public static void CheckPowerPoint(string kind, JsonElement input)
        {
            ToolArgs.ValidateRequired(kind, input, PowerPoint, "edit_table", PowerPoint);
        }
    }
}
