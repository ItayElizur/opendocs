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
            if (op.TryGetProperty("chartStyle", out var style)) Apply("chartStyle", () => chart.ChartStyle = style.GetInt32());
            if (op.TryGetProperty("chartColor", out var palette))
                Apply("chartColor", () => chart.ChartColor = palette.ValueKind == JsonValueKind.Number ? palette.GetInt32() : ChartPalettes.ByName[palette.GetString()]);
        }

        // Runs one property's COM writes and, when Excel refuses, says which property it was. Excel's own answer is a bare
        // HRESULT (0x800A03EC) for a label position that does not fit the chart type, a style number it does not have, a log scale
        // with a minimum of 0, and so on.
        private static void Apply(string property, Action write)
        {
            try { write(); }
            catch (ArgumentException ex) when (ex.Message.StartsWith("edit_chart:", StringComparison.Ordinal)) { throw; } // our own message already names the problem
            catch (Exception ex)
            {
                throw new ArgumentException("edit_chart: Excel did not accept \"" + property + "\" for this chart (" + ex.Message.Trim() + "). " +
                                            "Properties before it in this call were applied.");
            }
        }

        private static void ApplyChartExtras(dynamic chartObj, dynamic chart, Excel.Worksheet sheet, JsonElement op)
        {
            if (op.TryGetProperty("addSeries", out var add)) Apply("addSeries", () => AddSeries(chart, sheet, add));
            if (op.TryGetProperty("seriesOptions", out var options))
                Apply("seriesOptions", () => { foreach (JsonElement o in options.EnumerateArray()) ApplySeriesOptions(chart, o); });

            if (op.TryGetProperty("titleStyle", out var ts))
                Apply("titleStyle", () =>
                {
                    if (!(bool)chart.HasTitle) throw new ArgumentException("edit_chart: titleStyle needs a title; pass \"title\" too.");
                    dynamic font = chart.ChartTitle.Format.TextFrame2.TextRange.Font;
                    if (ts.TryGetProperty("size", out var size)) font.Size = (float)size.GetDouble();
                    if (ts.TryGetProperty("bold", out var bold)) font.Bold = bold.GetBoolean() ? -1 : 0;
                    if (ts.TryGetProperty("color", out var color)) font.Fill.ForeColor.RGB = ColorUtil.HexToOle(color.GetString());
                });
            if (op.TryGetProperty("chartArea", out var ca)) Apply("chartArea", () => ApplyAreaFormat(chart.ChartArea.Format, ca, "fill", "border"));
            if (op.TryGetProperty("plotArea", out var pa)) Apply("plotArea", () => ApplyAreaFormat(chart.PlotArea.Format, pa, "fill", null));

            if (op.TryGetProperty("axisTitles", out var at))
                Apply("axisTitles", () =>
                {
                    if (at.TryGetProperty("category", out var cat)) SetAxisTitle(Axis(chart, 1), cat.GetString());
                    if (at.TryGetProperty("value", out var val)) SetAxisTitle(Axis(chart, 2), val.GetString());
                });
            if (op.TryGetProperty("gridlines", out var gl))
                Apply("gridlines", () =>
                {
                    dynamic axis = Axis(chart, 2);
                    if (gl.TryGetProperty("major", out var major)) axis.HasMajorGridlines = major.GetBoolean();
                    if (gl.TryGetProperty("minor", out var minor)) axis.HasMinorGridlines = minor.GetBoolean();
                });
            if (op.TryGetProperty("valueAxis", out var va)) Apply("valueAxis", () => ApplyValueAxis(Axis(chart, 2), va));
            if (op.TryGetProperty("categoryAxis", out var ca2) && ca2.TryGetProperty("reverse", out var rev))
                Apply("categoryAxis", () => Axis(chart, 1).ReversePlotOrder = rev.GetBoolean());
            if (op.TryGetProperty("dataTable", out var dt)) Apply("dataTable", () => chart.HasDataTable = dt.GetBoolean());

            if (op.TryGetProperty("dataLabelPosition", out var pos))
                Apply("dataLabelPosition", () =>
                {
                    int code = DataLabelPositionCode(pos.GetString());
                    foreach (dynamic series in chart.SeriesCollection())
                    {
                        series.HasDataLabels = true;
                        series.DataLabels().Position = code;
                    }
                });
            if (op.TryGetProperty("gapWidth", out var gap)) Apply("gapWidth", () => chart.ChartGroups(1).GapWidth = gap.GetInt32());
            if (op.TryGetProperty("overlap", out var overlap)) Apply("overlap", () => chart.ChartGroups(1).Overlap = overlap.GetInt32());

            if (op.TryGetProperty("pointColors", out var pc))
                Apply("pointColors", () =>
                {
                    int n = (int)chart.SeriesCollection(1).Points().Count, i = 0;
                    foreach (JsonElement c in pc.EnumerateArray())
                    {
                        if (++i > n) throw new ArgumentException("edit_chart: pointColors has " + pc.GetArrayLength() + " colors but the first series has " + n + " points.");
                        chart.SeriesCollection(1).Points(i).Format.Fill.ForeColor.RGB = ColorUtil.HexToOle(c.GetString());
                    }
                });
            if (op.TryGetProperty("explode", out var ex))
                Apply("explode", () =>
                {
                    int point = ex.TryGetProperty("point", out var p) ? p.GetInt32() : 0;
                    chart.SeriesCollection(1).Points(point + 1).Explosion = ex.TryGetProperty("percent", out var pct) ? pct.GetInt32() : 10;
                });
            if (op.TryGetProperty("firstSliceAngle", out var angle)) Apply("firstSliceAngle", () => chart.ChartGroups(1).FirstSliceAngle = angle.GetInt32());

            // The chart object itself: where it sits and how big it is.
            if (op.TryGetProperty("anchorCell", out var anchor))
                Apply("anchorCell", () =>
                {
                    Excel.Range cell = sheet.Range[anchor.GetString()];
                    chartObj.Left = cell.Left;
                    chartObj.Top = cell.Top;
                });
            if (op.TryGetProperty("width", out var w)) Apply("width", () => chartObj.Width = w.GetDouble());
            if (op.TryGetProperty("height", out var h)) Apply("height", () => chartObj.Height = h.GetDouble());
            if (op.TryGetProperty("placement", out var pl))
                Apply("placement", () => chartObj.Placement = pl.GetString() == "moveAndSize" ? 1 : pl.GetString() == "move" ? 2 : 3); // xlMoveAndSize / xlMove / xlFreeFloating
        }

        // New series come with the first series' category labels (the new series would otherwise be numbered 1, 2, 3), unless
        // `categories` names a range.
        private static void AddSeries(dynamic chart, Excel.Worksheet sheet, JsonElement add)
        {
            foreach (JsonElement s in add.EnumerateArray())
            {
                if (!s.TryGetProperty("values", out var values)) throw new ArgumentException("edit_chart: each addSeries entry needs \"values\", a range such as \"D2:D10\".");
                Excel.Worksheet from = s.TryGetProperty("sheet", out var sn) ? (Excel.Worksheet)Globals.ThisAddIn.Application.ActiveWorkbook.Sheets[sn.GetString()] : sheet;
                string categories = null;
                if (s.TryGetProperty("categories", out var cats)) categories = "=" + from.Range[cats.GetString()].Address[true, true, Excel.XlReferenceStyle.xlA1, true];
                else if ((int)chart.SeriesCollection().Count > 0)
                {
                    string reference = ChartFormula.CategoryReference((string)chart.SeriesCollection(1).Formula);
                    if (reference != null) categories = "=" + reference;
                }
                dynamic series = chart.SeriesCollection().NewSeries();
                series.Values = from.Range[values.GetString()];
                if (categories != null) series.XValues = categories;
                if (s.TryGetProperty("name", out var name)) series.Name = name.GetString();
            }
        }

        private static void ApplyValueAxis(dynamic axis, JsonElement va)
        {
            if (va.TryGetProperty("auto", out var auto))
                foreach (JsonElement a in auto.EnumerateArray())
                {
                    switch (a.GetString())
                    {
                        case "min": axis.MinimumScaleIsAuto = true; break;
                        case "max": axis.MaximumScaleIsAuto = true; break;
                        default: axis.MajorUnitIsAuto = true; break;
                    }
                }
            if (va.TryGetProperty("min", out var min)) axis.MinimumScale = min.GetDouble();
            if (va.TryGetProperty("max", out var max)) axis.MaximumScale = max.GetDouble();
            if (va.TryGetProperty("majorUnit", out var unit)) axis.MajorUnit = unit.GetDouble();
            if (va.TryGetProperty("numberFormat", out var nf)) axis.TickLabels.NumberFormat = nf.GetString();
            if (va.TryGetProperty("log", out var log)) axis.ScaleType = log.GetBoolean() ? -4133 : -4132; // xlScaleLogarithmic / xlScaleLinear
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
                if (!ChartTypes.ForExcel.TryGetValue(ct.GetString(), out int type))
                    throw new ArgumentException("edit_chart: unknown chartType '" + ct.GetString() + "' in seriesOptions. Valid: " + string.Join(", ", ChartTypes.ForExcel.Keys) + ".");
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
