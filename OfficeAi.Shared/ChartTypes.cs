using System.Collections.Generic;

namespace OfficeAi.Shared
{
    /// <summary>
    /// Chart-type name to Office's xlChartType code, shared by Word, Excel and
    /// PowerPoint. Single-sourced to avoid the apps' tables drifting apart;
    /// add a chart type here AND to each app's tools.ts chartType enum
    /// (ChartTypesTests guards the two stay in step). Full history: ChartTypes.cs.md.
    /// </summary>
    public static class ChartTypes
    {
        public static readonly Dictionary<string, int> ByName = new Dictionary<string, int>
        {
            ["column"] = 51,        // xlColumnClustered
            ["columnStacked"] = 52, // xlColumnStacked
            ["bar"] = 57,           // xlBarClustered
            ["barStacked"] = 58,    // xlBarStacked
            ["line"] = 4,           // xlLine
            ["area"] = 1,           // xlArea
            ["pie"] = 5,            // xlPie
            ["doughnut"] = -4120,   // xlDoughnut
        };

        /// <summary>Types only Excel's tools offer. Word and PowerPoint build their charts from an embedded data sheet that this
        /// has not been tried against, so they keep ByName.</summary>
        public static readonly Dictionary<string, int> ExcelOnly = new Dictionary<string, int>
        {
            ["scatter"] = -4169,    // xlXYScatter: the first column is the X values and must be numbers
            ["radar"] = -4151,      // xlRadar
            ["bubble"] = 15,        // xlBubble: three columns, X, Y and the bubble size
        };

        /// <summary>Everything Excel's add_chart and edit_chart accept: ByName plus ExcelOnly.</summary>
        public static readonly Dictionary<string, int> ForExcel = Merge();

        private static Dictionary<string, int> Merge()
        {
            var all = new Dictionary<string, int>(ByName);
            foreach (KeyValuePair<string, int> kv in ExcelOnly) all[kv.Key] = kv.Value;
            return all;
        }
    }
}
