using System.Collections.Generic;

namespace OfficeAi.Shared
{
    /// <summary>
    /// Excel's chart colour palettes by name. Chart.ChartColor takes a number (10-13 the "colorful" palettes, 14-19 one colour in
    /// shades for the theme's accent colours 1-6, 20 grey; 1-9 and 21-26 are older and reversed forms), which a model cannot
    /// guess: asked for "something colorful" it wrote "colorful1". Checked against a real Excel by reading the series colours
    /// each number gives. See ChartEditArgs.cs.md.
    /// </summary>
    public static class ChartPalettes
    {
        public static readonly Dictionary<string, int> ByName = new Dictionary<string, int>
        {
            ["colorful1"] = 10, ["colorful2"] = 11, ["colorful3"] = 12, ["colorful4"] = 13,
            ["accent1"] = 14, ["accent2"] = 15, ["accent3"] = 16, ["accent4"] = 17, ["accent5"] = 18, ["accent6"] = 19,
            ["grey"] = 20,
        };

        /// <summary>The name of a palette number, or null when it has none (the older numbers).</summary>
        public static string NameOf(int number)
        {
            foreach (KeyValuePair<string, int> kv in ByName) if (kv.Value == number) return kv.Key;
            return null;
        }
    }
}
