using System;
using System.Collections.Generic;
using System.Text.Json;

namespace OfficeAi.Shared
{
    /// <summary>
    /// Shared JSON-argument validation for apply_commands (Word) and
    /// propose_operations (Excel). The RequiredFields dictionaries themselves
    /// stay in each app's own file - they are app-specific data, each
    /// documented as mirroring that app's tools.ts schema, and that pairing
    /// must not be split up.
    /// </summary>
    public static class ToolArgs
    {
        /// <summary>
        /// Reads an optional boolean flag strictly. A missing property is false; true/false (or the numbers 1/0) are
        /// accepted; anything else (a string, another number, null, an object) throws, so a mistyped flag can never be
        /// guessed into the wrong behaviour.
        /// </summary>
        public static bool OptionalFlag(JsonElement input, string name)
        {
            if (input.ValueKind != JsonValueKind.Object || !input.TryGetProperty(name, out var e)) return false;
            if (e.ValueKind == JsonValueKind.True) return true;
            if (e.ValueKind == JsonValueKind.False) return false;
            if (e.ValueKind == JsonValueKind.Number && e.TryGetInt32(out int n) && (n == 0 || n == 1)) return n == 1;
            throw new ArgumentException(name + " must be true or false (got " + e.GetRawText() + ").");
        }

        /// <summary>
        /// Reads an optional number leniently: a missing property, or one that is not a JSON number, is null.
        /// Use OptionalFlag's strict style instead where a mistyped value must not be ignored.
        /// </summary>
        public static float? OptionalFloat(JsonElement input, string name)
        {
            if (input.ValueKind != JsonValueKind.Object || !input.TryGetProperty(name, out var e) || e.ValueKind != JsonValueKind.Number) return null;
            return (float)e.GetDouble();
        }

        /// <summary>
        /// The operation's name from its "kind" field. Models often write "type" instead (the usual name for the tag of a
        /// JSON object), so "type" is accepted when "kind" is absent and "type" names a known kind. Null when neither does.
        /// </summary>
        public static string OperationKind(JsonElement op, IReadOnlyCollection<string> knownKinds)
        {
            if (op.ValueKind != JsonValueKind.Object) return null;
            if (op.TryGetProperty("kind", out var kind) && kind.ValueKind == JsonValueKind.String) return kind.GetString();
            if (op.TryGetProperty("type", out var type) && type.ValueKind == JsonValueKind.String)
            {
                string name = type.GetString();
                foreach (string known in knownKinds) if (known == name) return name;
            }
            return null;
        }

        public static void ValidateRequired(string kind, JsonElement element, IReadOnlyDictionary<string, string[]> requiredFields, string noun,
            IReadOnlyDictionary<string, string[]> nonNullFields = null)
        {
            string[] required;
            if (!requiredFields.TryGetValue(kind, out required)) return;
            foreach (string f in required)
            {
                JsonElement value;
                if (!element.TryGetProperty(f, out value))
                    throw new System.ArgumentException(noun + " \"" + kind + "\" is missing required field \"" + f + "\".");

                // Null is a MEANINGFUL value for some fields (Excel's set_cell
                // uses it to clear a cell), so it is only rejected where the
                // owning app has opted in - never globally.
                if (value.ValueKind != JsonValueKind.Null || nonNullFields == null) continue;
                string[] nonNull;
                if (nonNullFields.TryGetValue(kind, out nonNull) && System.Array.IndexOf(nonNull, f) >= 0)
                    throw new System.ArgumentException(noun + " \"" + kind + "\" requires a non-null value for field \"" + f + "\".");
            }
        }

        public static void ValidateKnownFields(HashSet<string> fields, HashSet<string> known, string commandName)
        {
            foreach (string f in fields)
            {
                if (!known.Contains(f))
                    throw new System.ArgumentException(commandName + ": unknown style field '" + f + "'. Valid: " + string.Join(", ", known) + ".");
            }
        }
    }
}
