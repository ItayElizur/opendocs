using System;
using System.Collections.Generic;
using System.Text.Json;
using OfficeAi.Shared;
using Excel = Microsoft.Office.Interop.Excel;

namespace ExcelAiAddIn
{
    public static partial class ExcelTools
    {
        // edit_chart's styling and structure properties (ChartEditArgs checks their shape first). Each one is a plain COM
        // property write that was tried in a real Excel. See ExcelTools.ChartStyle.cs.md.

        // The overall style and palette go first: applying one resets the colours and fonts set before it.
        private static void ApplyChartPreStyle(dynamic chart, JsonElement op)
        {
            if (op.TryGetProperty("chartStyle", out var style)) chart.ChartStyle = style.GetInt32();
            if (op.TryGetProperty("chartColor", out var palette)) chart.ChartColor = palette.GetInt32();
        }

        private static void ApplyChartExtras(dynamic chartObj, dynamic chart, Excel.Worksheet sheet, JsonElement op)
        {
            if (op.TryGetProperty("addSeries", out var add))
            {
                foreach (JsonElement s in add.EnumerateArray())
                {
                    if (!s.TryGetProperty("values", out var values)) throw new ArgumentException("edit_chart: each addSeries entry needs \"values\", a range such as \"D2:D10\".");
                    Excel.Worksheet from = s.TryGetProperty("sheet", out var sn) ? (Excel.Worksheet)Globals.ThisAddIn.Application.ActiveWorkbook.Sheets[sn.GetString()] : sheet;
                    dynamic series = chart.SeriesCollection().NewSeries();
                    series.Values = from.Range[values.GetString()];
                    if (s.TryGetProperty("name", out var name)) series.Name = name.GetString();
                }
            }
            if (op.TryGetProperty("seriesOptions", out var options))
                foreach (JsonElement o in options.EnumerateArray()) ApplySeriesOptions(chart, o);

            if (op.TryGetProperty("titleStyle", out var ts))
            {
                if (!(bool)chart.HasTitle) throw new ArgumentException("edit_chart: titleStyle needs a title; pass \"title\" too.");
                dynamic font = chart.ChartTitle.Format.TextFrame2.TextRange.Font;
                if (ts.TryGetProperty("size", out var size)) font.Size = (float)size.GetDouble();
                if (ts.TryGetProperty("bold", out var bold)) font.Bold = bold.GetBoolean() ? -1 : 0;
                if (ts.TryGetProperty("color", out var color)) font.Fill.ForeColor.RGB = ColorUtil.HexToOle(color.GetString());
            }
            if (op.TryGetProperty("chartArea", out var ca)) ApplyAreaFormat(chart.ChartArea.Format, ca, "fill", "border");
            if (op.TryGetProperty("plotArea", out var pa)) ApplyAreaFormat(chart.PlotArea.Format, pa, "fill", null);

            if (op.TryGetProperty("axisTitles", out var at))
            {
                if (at.TryGetProperty("category", out var cat)) SetAxisTitle(Axis(chart, 1), cat.GetString());
                if (at.TryGetProperty("value", out var val)) SetAxisTitle(Axis(chart, 2), val.GetString());
            }
            if (op.TryGetProperty("gridlines", out var gl))
            {
                dynamic axis = Axis(chart, 2);
                if (gl.TryGetProperty("major", out var major)) axis.HasMajorGridlines = major.GetBoolean();
                if (gl.TryGetProperty("minor", out var minor)) axis.HasMinorGridlines = minor.GetBoolean();
            }
            if (op.TryGetProperty("valueAxis", out var va))
            {
                dynamic axis = Axis(chart, 2);
                if (va.TryGetProperty("min", out var min)) { if (min.ValueKind == JsonValueKind.Null) axis.MinimumScaleIsAuto = true; else axis.MinimumScale = min.GetDouble(); }
                if (va.TryGetProperty("max", out var max)) { if (max.ValueKind == JsonValueKind.Null) axis.MaximumScaleIsAuto = true; else axis.MaximumScale = max.GetDouble(); }
                if (va.TryGetProperty("majorUnit", out var unit)) { if (unit.ValueKind == JsonValueKind.Null) axis.MajorUnitIsAuto = true; else axis.MajorUnit = unit.GetDouble(); }
                if (va.TryGetProperty("numberFormat", out var nf)) axis.TickLabels.NumberFormat = nf.GetString();
                if (va.TryGetProperty("log", out var log)) axis.ScaleType = log.GetBoolean() ? -4133 : -4132; // xlScaleLogarithmic / xlScaleLinear
            }
            if (op.TryGetProperty("categoryAxis", out var ca2) && ca2.TryGetProperty("reverse", out var rev)) Axis(chart, 1).ReversePlotOrder = rev.GetBoolean();
            if (op.TryGetProperty("dataTable", out var dt)) chart.HasDataTable = dt.GetBoolean();

            if (op.TryGetProperty("dataLabelPosition", out var pos))
            {
                int code = DataLabelPositionCode(pos.GetString());
                foreach (dynamic series in chart.SeriesCollection())
                {
                    series.HasDataLabels = true;
                    series.DataLabels().Position = code;
                }
            }
            if (op.TryGetProperty("gapWidth", out var gap)) chart.ChartGroups(1).GapWidth = gap.GetInt32();
            if (op.TryGetProperty("overlap", out var overlap)) chart.ChartGroups(1).Overlap = overlap.GetInt32();

            if (op.TryGetProperty("pointColors", out var pc))
            {
                dynamic points = chart.SeriesCollection(1).Points();
                int n = (int)points.Count, i = 0;
                foreach (JsonElement c in pc.EnumerateArray())
                {
                    if (++i > n) throw new ArgumentException("edit_chart: pointColors has " + pc.GetArrayLength() + " colors but the first series has " + n + " points.");
                    chart.SeriesCollection(1).Points(i).Format.Fill.ForeColor.RGB = ColorUtil.HexToOle(c.GetString());
                }
            }
            if (op.TryGetProperty("explode", out var ex))
            {
                int point = ex.TryGetProperty("point", out var p) ? p.GetInt32() : 0;
                chart.SeriesCollection(1).Points(point + 1).Explosion = ex.TryGetProperty("percent", out var pct) ? pct.GetInt32() : 10;
            }
            if (op.TryGetProperty("firstSliceAngle", out var angle)) chart.ChartGroups(1).FirstSliceAngle = angle.GetInt32();

            // The chart object itself: where it sits and how big it is.
            if (op.TryGetProperty("anchorCell", out var anchor))
            {
                Excel.Range cell = sheet.Range[anchor.GetString()];
                chartObj.Left = cell.Left;
                chartObj.Top = cell.Top;
            }
            if (op.TryGetProperty("width", out var w)) chartObj.Width = w.GetDouble();
            if (op.TryGetProperty("height", out var h)) chartObj.Height = h.GetDouble();
            if (op.TryGetProperty("placement", out var pl))
                chartObj.Placement = pl.GetString() == "moveAndSize" ? 1 : pl.GetString() == "move" ? 2 : 3; // xlMoveAndSize / xlMove / xlFreeFloating
        }

        private static void ApplySeriesOptions(dynamic chart, JsonElement o)
        {
            if (!o.TryGetProperty("index", out var index)) throw new ArgumentException("edit_chart: each seriesOptions entry needs \"index\", the 0-based series.");
            int count = (int)chart.SeriesCollection().Count;
            if (index.GetInt32() < 0 || index.GetInt32() >= count)
                throw new ArgumentException("edit_chart: seriesOptions index " + index.GetInt32() + " is out of range; the chart has " + count + " series (0-based).");
            dynamic series = chart.SeriesCollection(index.GetInt32() + 1);
            if (o.TryGetProperty("chartType", out var ct))
            {
                if (!ChartTypes.ByName.TryGetValue(ct.GetString(), out int type))
                    throw new ArgumentException("edit_chart: unknown chartType '" + ct.GetString() + "' in seriesOptions. Valid: " + string.Join(", ", ChartTypes.ByName.Keys) + ".");
                series.ChartType = type; // a different type for one series makes a combo chart
            }
            if (o.TryGetProperty("secondaryAxis", out var sec)) series.AxisGroup = sec.GetBoolean() ? 2 : 1;
            if (o.TryGetProperty("lineColor", out var lc)) series.Format.Line.ForeColor.RGB = ColorUtil.HexToOle(lc.GetString());
            if (o.TryGetProperty("lineWeight", out var lw)) series.Format.Line.Weight = (float)lw.GetDouble();
            if (o.TryGetProperty("marker", out var marker)) series.MarkerStyle = MarkerCode(marker.GetString());
            if (o.TryGetProperty("markerSize", out var ms)) series.MarkerSize = ms.GetInt32();
            if (o.TryGetProperty("smooth", out var smooth)) series.Smooth = smooth.GetBoolean();
            if (o.TryGetProperty("trendline", out var tl))
            {
                dynamic lines = series.Trendlines();
                for (int i = (int)lines.Count; i >= 1; i--) lines.Item(i).Delete();
                if (tl.GetString() != "none") lines.Add(TrendlineCode(tl.GetString()));
            }
        }

        private static void ApplyAreaFormat(dynamic format, JsonElement spec, string fillKey, string borderKey)
        {
            if (spec.TryGetProperty(fillKey, out var fill))
            {
                if (fill.GetString() == "none") format.Fill.Visible = 0;
                else { format.Fill.Visible = -1; format.Fill.ForeColor.RGB = ColorUtil.HexToOle(fill.GetString()); }
            }
            if (borderKey != null && spec.TryGetProperty(borderKey, out var border))
            {
                if (border.GetString() == "none") format.Line.Visible = 0;
                else { format.Line.Visible = -1; format.Line.ForeColor.RGB = ColorUtil.HexToOle(border.GetString()); }
            }
        }

        // A pie or doughnut chart has no axes; Excel says so with a bare HRESULT.
        private static dynamic Axis(dynamic chart, int which)
        {
            // Axes() hands back an object that fails on first use for a pie, so ask first.
            bool has;
            try { has = (bool)chart.HasAxis(which, 1); } catch (Exception) { has = false; }
            if (!has) throw new ArgumentException("edit_chart: this chart type has no " + (which == 1 ? "category" : "value") + " axis (a pie or doughnut chart has none).");
            return chart.Axes(which);
        }

        private static void SetAxisTitle(dynamic axis, string text)
        {
            if (string.IsNullOrEmpty(text)) { axis.HasTitle = false; return; }
            axis.HasTitle = true;
            axis.AxisTitle.Text = text;
        }

        private static int DataLabelPositionCode(string name)
        {
            switch (name)
            {
                case "center": return -4108;
                case "insideEnd": return 3;
                case "insideBase": return 4;
                case "outsideEnd": return 2;
                case "bestFit": return 5;
                case "above": return 0;
                case "below": return 1;
                case "left": return -4131;
                default: return -4152; // right
            }
        }

        private static int MarkerCode(string name)
        {
            switch (name)
            {
                case "none": return -4142;
                case "circle": return 8;
                case "square": return 1;
                case "diamond": return 2;
                case "triangle": return 3;
                case "x": return -4168;
                default: return 5; // star
            }
        }

        private static int TrendlineCode(string name)
        {
            switch (name)
            {
                case "exponential": return 5;
                case "logarithmic": return -4133;
                case "polynomial": return 3;
                case "movingAverage": return 6;
                default: return -4132; // linear
            }
        }
    }
}
