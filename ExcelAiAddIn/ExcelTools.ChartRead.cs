using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using OfficeAi.Shared;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAiAddIn
{
    public static partial class ExcelTools
    {
        // read_chart: what a chart is made of, in the vocabulary edit_chart takes, so a change can be asked for without guessing.
        // Every property is read on its own: a pie has no axes, a line series has no fill, and Excel answers those with a bare
        // HRESULT. See ExcelTools.ChartRead.cs.md.
        private static ToolResult ReadChart(JsonElement input)
        {
            Excel.Worksheet sheet = Sheet(input);
            dynamic chartObjects = sheet.ChartObjects();
            int count = (int)chartObjects.Count;
            if (count == 0) return new ToolResult { Output = "There are no charts on sheet \"" + sheet.Name + "\".", Summary = "read_chart" };

            dynamic chartObj;
            if (input.ValueKind == JsonValueKind.Object && input.TryGetProperty("chartPath", out var path) && path.ValueKind == JsonValueKind.String)
            {
                chartObj = null;
                foreach (dynamic co in chartObjects) if ((string)co.Name == path.GetString()) { chartObj = co; break; }
                if (chartObj == null)
                    throw new ArgumentException("No chart named \"" + path.GetString() + "\" on sheet \"" + sheet.Name + "\". Charts: " + string.Join(", ", ChartNames(chartObjects)) + ".");
            }
            else if (count == 1) chartObj = chartObjects.Item(1);
            else throw new ArgumentException("Sheet \"" + sheet.Name + "\" has " + count + " charts; pass chartPath. Charts: " + string.Join(", ", ChartNames(chartObjects)) + ".");

            dynamic chart = chartObj.Chart;
            var sb = new StringBuilder();
            string name = (string)chartObj.Name;
            int typeCode = Try(() => (int)chart.ChartType, 0);
            string type = ChartTypeName(typeCode);
            sb.AppendLine("Chart \"" + name + "\" on " + sheet.Name + ": " + type);
            sb.AppendLine("Position: " + Try(() => (string)chartObj.TopLeftCell.Address(false, false), "?") + " to " + Try(() => (string)chartObj.BottomRightCell.Address(false, false), "?") +
                          ", " + Math.Round((double)chartObj.Width) + " x " + Math.Round((double)chartObj.Height) + " pt, " +
                          Try(() => PlacementName((int)chartObj.Placement), "?"));
            sb.AppendLine("Title: " + (Try(() => (bool)chart.HasTitle, false) ? "\"" + Try(() => (string)chart.ChartTitle.Text, "") + "\"" : "none"));
            sb.AppendLine("Legend: " + (Try(() => (bool)chart.HasLegend, false) ? LegendName(Try(() => (int)chart.Legend.Position, 0)) : "none"));
            sb.AppendLine("Style: " + Try(() => ((int)chart.ChartStyle).ToString(), "?") + ", palette " + Try(() => { int n = (int)chart.ChartColor; return ChartPalettes.NameOf(n) ?? n.ToString(); }, "?") +
                          "; data table: " + (Try(() => (bool)chart.HasDataTable, false) ? "yes" : "no"));
            string chartFill = AreaFill(Try(() => chart.ChartArea.Format.Fill, null)), plotFill = AreaFill(Try(() => chart.PlotArea.Format.Fill, null));
            sb.AppendLine("Chart area fill: " + chartFill + "; plot area fill: " + plotFill);

            int seriesCount = Try(() => (int)chart.SeriesCollection().Count, 0);
            bool slices = typeCode == 5 || typeCode == -4120;
            for (int i = 1; i <= seriesCount; i++)
            {
                dynamic s = chart.SeriesCollection(i);
                var parts = new List<string>();
                parts.Add("\"" + Try(() => (string)s.Name, "") + "\"");
                parts.Add(Try(() => (string)s.Formula, ""));
                int st = Try(() => (int)s.ChartType, typeCode);
                if (st != typeCode) parts.Add("own type " + ChartTypeName(st));
                if (Try(() => (int)s.AxisGroup, 1) == 2) parts.Add("secondary axis");
                if (!slices)
                {
                    bool lineLike = st == 4 || (st >= 63 && st <= 66);
                    if (lineLike) parts.Add("line " + Try(() => ColorUtil.OleToHex((int)s.Format.Line.ForeColor.RGB), "?") + " " + Try(() => Math.Round((double)s.Format.Line.Weight, 2).ToString(System.Globalization.CultureInfo.InvariantCulture), "?") + " pt");
                    else parts.Add("fill " + Try(() => ColorUtil.OleToHex((int)s.Format.Fill.ForeColor.RGB), "?"));
                }
                if (Try(() => (bool)s.HasDataLabels, false)) parts.Add("data labels");
                int trend = Try(() => (int)s.Trendlines().Count, 0);
                if (trend > 0) parts.Add(trend + " trendline(s)");
                sb.AppendLine("Series " + (i - 1) + ": " + string.Join(", ", parts.Where(p => p.Length > 0)));
                if (slices && i == 1)
                {
                    // A slice's colour is read with a Point, its Interior and the colour: three COM objects each, and a pie takes one
                    // per category, so a pie of a thousand rows would hold Excel up for seconds. Slices not changed by hand have
                    // the palette's colours anyway, so the first MaxSlicesRead are listed and the rest only counted.
                    int points = Try(() => (int)s.Points().Count, 0);
                    int shown = Math.Min(points, MaxSlicesRead);
                    var colors = new List<string>();
                    dynamic slicePoints = s.Points();
                    for (int p = 1; p <= shown; p++) { int pp = p; colors.Add(Try(() => ColorUtil.OleToHex((int)slicePoints.Item(pp).Interior.Color), "?")); }
                    sb.AppendLine("  slice colors (pointColors): " + string.Join(", ", colors) + (points > shown ? " (" + (points - shown) + " more slices not read)" : ""));
                }
            }

            if (!slices)
            {
                bool xyChart = typeCode == -4169 || typeCode == 15 || (typeCode >= 72 && typeCode <= 75); // scatter and bubble: the first axis holds numbers, not categories
                sb.AppendLine(AxisLine(chart, 1, xyChart ? "X axis" : "Category axis"));
                sb.AppendLine(AxisLine(chart, 2, xyChart ? "Y axis" : "Value axis"));
            }
            return new ToolResult { Output = sb.ToString().TrimEnd(), Summary = "read_chart" };
        }

        private const int MaxSlicesRead = 30;

        private static string AxisLine(dynamic chart, int which, string label)
        {
            dynamic axis = Try(() => chart.Axes(which), null);
            if (axis == null) return label + ": none";
            var parts = new List<string>();
            parts.Add("title " + (Try(() => (bool)axis.HasTitle, false) ? "\"" + Try(() => (string)axis.AxisTitle.Text, "") + "\"" : "none"));
            parts.Add("major gridlines " + (Try(() => (bool)axis.HasMajorGridlines, false) ? "on" : "off") + ", minor " + (Try(() => (bool)axis.HasMinorGridlines, false) ? "on" : "off"));
            if (which == 2)
            {
                parts.Add("min " + (Try(() => (bool)axis.MinimumScaleIsAuto, true) ? "auto" : Try(() => ((double)axis.MinimumScale).ToString(System.Globalization.CultureInfo.InvariantCulture), "?")));
                parts.Add("max " + (Try(() => (bool)axis.MaximumScaleIsAuto, true) ? "auto" : Try(() => ((double)axis.MaximumScale).ToString(System.Globalization.CultureInfo.InvariantCulture), "?")));
                parts.Add("major unit " + (Try(() => (bool)axis.MajorUnitIsAuto, true) ? "auto" : Try(() => ((double)axis.MajorUnit).ToString(System.Globalization.CultureInfo.InvariantCulture), "?")));
                parts.Add("number format \"" + Try(() => (string)axis.TickLabels.NumberFormat, "") + "\"");
                if (Try(() => (int)axis.ScaleType, -4132) == -4133) parts.Add("log scale");
            }
            else if (Try(() => (bool)axis.ReversePlotOrder, false)) parts.Add("reversed");
            return label + ": " + string.Join(", ", parts);
        }

        private static string AreaFill(dynamic fill)
        {
            if (fill == null) return "?";
            if (!Try(() => (int)fill.Visible != 0, true)) return "none";
            return Try(() => ColorUtil.OleToHex((int)fill.ForeColor.RGB), "?");
        }

        // The edit_chart names for the types it can set, plus the ones Excel reports after a series gets its own type or markers.
        private static string ChartTypeName(int code)
        {
            string name = ChartTypes.ForExcel.Where(kv => kv.Value == code).Select(kv => kv.Key).FirstOrDefault();
            if (name != null) return name;
            if (code == -4111) return "combination (series have their own types)";
            if (code >= 63 && code <= 66) return "line with markers";
            return "type code " + code;
        }

        private static string PlacementName(int code) => code == 1 ? "moves and sizes with cells" : code == 2 ? "moves with cells" : "free floating";

        private static string LegendName(int code)
        {
            switch (code) { case -4152: return "right"; case -4160: return "top"; case -4131: return "left"; case -4107: return "bottom"; default: return "shown"; }
        }

        private static List<string> ChartNames(dynamic chartObjects)
        {
            var names = new List<string>();
            foreach (dynamic co in chartObjects) names.Add((string)co.Name);
            return names;
        }

        // One COM property read that may not exist for this chart (a pie has no axes), without failing the whole report.
        private static T Try<T>(Func<T> read, T fallback)
        {
            try { return read(); }
            catch (Exception ex) when (ex is System.Runtime.InteropServices.COMException || ex is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { return fallback; }
        }

        // read_sheet_features: each chart and each other shape by name, kind and where it starts.
        private static void AppendVisuals(StringBuilder sb, Excel.Worksheet sheet)
        {
            var lines = new List<string>();
            foreach (dynamic co in sheet.ChartObjects())
            {
                string type = ChartTypeName(Try(() => (int)co.Chart.ChartType, 0));
                lines.Add("- chart \"" + (string)co.Name + "\" (" + type + ") at " + Try(() => (string)co.TopLeftCell.Address(false, false), "?"));
            }
            foreach (dynamic shape in sheet.Shapes)
            {
                int kind = Try(() => (int)shape.Type, 0);
                if (kind == 3) continue; // a chart, listed above
                lines.Add("- " + ShapeKindName(kind) + " \"" + (string)shape.Name + "\" at " + Try(() => (string)shape.TopLeftCell.Address(false, false), "?"));
            }
            if (lines.Count == 0) return;
            sb.AppendLine("Charts and shapes (name addresses them in edit_chart, edit_shape, delete_visual):");
            foreach (string l in lines.Take(50)) sb.AppendLine(l);
            if (lines.Count > 50) sb.AppendLine("(" + (lines.Count - 50) + " more not shown)");
        }

        private static string ShapeKindName(int msoShapeType)
        {
            switch (msoShapeType) { case 13: return "picture"; case 17: return "text box"; case 6: return "group"; case 8: return "form control"; default: return "shape"; }
        }
    }
}
