using System;
using System.Collections.Generic;

namespace OfficeAi.Shared
{
    /// <summary>COM-free helpers for read_formats: Excel colour/border codes to text, and grouping of identical cell formats.</summary>
    public static class CellFormatText
    {
        private const int XlNone = -4142;

        /// <summary>Fill as "none" or "#RRGGBB". Pattern is Interior.Pattern, color is Interior.Color (resolved RGB, theme colours included).</summary>
        public static string Fill(int pattern, int oleColor) => pattern == XlNone ? "none" : ColorUtil.OleToHex(oleColor);

        /// <summary>One border edge as "none" or "style/weight/#RRGGBB" from XlLineStyle, XlBorderWeight and the OLE colour.</summary>
        public static string Border(int lineStyle, int weight, int oleColor)
        {
            if (lineStyle == XlNone) return "none";
            string style;
            switch (lineStyle)
            {
                case 1: style = "continuous"; break;
                case -4115: style = "dashed"; break;
                case -4118: style = "dotted"; break;
                case -4119: style = "double"; break;
                default: style = "style" + lineStyle; break; // dash-dot etc.: rare, keep the raw code
            }
            string w;
            switch (weight)
            {
                case 1: w = "hairline"; break;
                case 2: w = "thin"; break;
                case -4138: w = "medium"; break;
                case 4: w = "thick"; break;
                default: w = "w" + weight; break;
            }
            return style + "/" + w + "/" + ColorUtil.OleToHex(oleColor);
        }

        /// <summary>Joins cells that share an identical description: "A1, B1, C3: description". First-seen order.</summary>
        public static List<string> GroupByDescription(IEnumerable<KeyValuePair<string, string>> cells)
        {
            var order = new List<string>();
            var map = new Dictionary<string, List<string>>();
            foreach (var kv in cells)
            {
                if (!map.TryGetValue(kv.Value, out var list)) { list = new List<string>(); map[kv.Value] = list; order.Add(kv.Value); }
                list.Add(kv.Key);
            }
            var lines = new List<string>();
            foreach (string d in order) lines.Add(string.Join(", ", map[d]) + ": " + d);
            return lines;
        }
    }
}
