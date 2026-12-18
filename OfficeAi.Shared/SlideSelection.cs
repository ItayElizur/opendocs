using System.Collections.Generic;
using System.Text.Json;

namespace OfficeAi.Shared
{
    public static class SlideSelection
    {
        /// <summary>
        /// The optional `slides` argument: an array of 1-based slide numbers. Missing, null or empty means all slides (an empty list
        /// comes back). Returns false with the message when an item is not an integer, is out of 1..count, or appears twice.
        /// </summary>
        public static bool TryParse(JsonElement input, int count, out List<int> slides, out string error)
        {
            slides = new List<int>();
            error = null;
            JsonElement v;
            if (!input.TryGetProperty("slides", out v) || v.ValueKind == JsonValueKind.Null) return true;
            if (v.ValueKind != JsonValueKind.Array) { error = "slides must be an array of slide numbers."; return false; }
            var seen = new HashSet<int>();
            foreach (JsonElement e in v.EnumerateArray())
            {
                int n;
                if (e.ValueKind != JsonValueKind.Number || !e.TryGetInt32(out n)) { error = "slides must hold whole slide numbers."; return false; }
                if (n < 1 || n > count) { error = "slide " + n + " is out of range (the presentation has " + count + " slide(s))."; return false; }
                if (!seen.Add(n)) { error = "slide " + n + " is listed twice."; return false; }
                slides.Add(n);
            }
            return true;
        }
    }
}
