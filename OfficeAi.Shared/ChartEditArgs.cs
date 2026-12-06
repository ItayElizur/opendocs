using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;

namespace OfficeAi.Shared
{
    /// <summary>
    /// The arguments of Excel's edit_chart operation, checked before any chart is touched. A property of the wrong type, or one
    /// edit_chart does not have (for example a legend title, which Excel does not have), used to be skipped and the call still
    /// reported success; now it fails with a message the model can act on. Pure: no COM. See ChartEditArgs.cs.md.
    /// </summary>
    public static class ChartEditArgs
    {
        private sealed class Spec
        {
            public string Kind;                     // string | number | bool | enum | array | object
            public string[] Values;                 // enum
            public Spec Item;                       // array
            public Dictionary<string, Spec> Props;  // object
        }

        private static Spec Str() => new Spec { Kind = "string" };
        private static Spec Num() => new Spec { Kind = "number" };
        private static Spec Bool() => new Spec { Kind = "bool" };
        private static Spec Enum(params string[] values) => new Spec { Kind = "enum", Values = values };
        private static Spec Arr(Spec item) => new Spec { Kind = "array", Item = item };
        private static Spec Obj(params object[] nameAndSpec)
        {
            var props = new Dictionary<string, Spec>();
            for (int i = 0; i < nameAndSpec.Length; i += 2) props[(string)nameAndSpec[i]] = (Spec)nameAndSpec[i + 1];
            return new Spec { Kind = "object", Props = props };
        }

        public static readonly string[] DataLabelPositions = { "center", "insideEnd", "insideBase", "outsideEnd", "bestFit", "above", "below", "left", "right" };
        public static readonly string[] Markers = { "none", "circle", "square", "diamond", "triangle", "x", "star" };
        public static readonly string[] Trendlines = { "none", "linear", "exponential", "logarithmic", "polynomial", "movingAverage" };
        public static readonly string[] Placements = { "moveAndSize", "move", "free" };

        private static readonly Dictionary<string, Spec> Props = new Dictionary<string, Spec>
        {
            { "kind", Str() }, { "sheet", Str() }, { "chartPath", Str() },
            { "chartType", Str() }, { "dataRange", Str() }, { "dataSheet", Str() }, { "plotBy", Enum("rows", "columns") }, { "categoryRange", Str() },
            { "title", Str() },
            { "legend", Enum("none", "right", "top", "left", "bottom") },
            { "dataLabels", Enum("none", "value", "percent") },
            { "seriesColors", Obj() },   // keys are series indexes; checked by hand below
            { "seriesData", Arr(Obj("name", Str())) },
            { "chartStyle", Num() }, { "chartColor", new Spec { Kind = "palette" } },
            { "titleStyle", Obj("size", Num(), "bold", Bool(), "color", Str()) },
            { "chartArea", Obj("fill", Str(), "border", Str()) },
            { "plotArea", Obj("fill", Str()) },
            { "axisTitles", Obj("category", Str(), "value", Str()) },
            { "gridlines", Obj("major", Bool(), "minor", Bool()) },
            { "dataTable", Bool() },
            { "valueAxis", Obj("min", Num(), "max", Num(), "majorUnit", Num(), "numberFormat", Str(), "log", Bool(), "auto", Arr(Enum("min", "max", "majorUnit"))) },
            { "categoryAxis", Obj("reverse", Bool()) },
            { "dataLabelPosition", Enum(DataLabelPositions) },
            { "gapWidth", Num() }, { "overlap", Num() },
            { "pointColors", Arr(Str()) },
            { "explode", Obj("point", Num(), "percent", Num()) },
            { "firstSliceAngle", Num() },
            { "seriesOptions", Arr(Obj("index", Num(), "chartType", Str(), "secondaryAxis", Bool(), "lineColor", Str(), "lineWeight", Num(),
                                       "marker", Enum(Markers), "markerSize", Num(), "smooth", Bool(), "trendline", Enum(Trendlines))) },
            { "addSeries", Arr(Obj("name", Str(), "values", Str(), "categories", Str(), "sheet", Str())) },
            { "anchorCell", Str() }, { "width", Num() }, { "height", Num() },
            { "placement", Enum(Placements) },
        };

        // add_chart takes the data and a few basics; everything about how it looks is edit_chart's.
        private static readonly Dictionary<string, Spec> AddProps = new Dictionary<string, Spec>
        {
            { "kind", Str() }, { "sheet", Str() },
            { "dataRange", Str() }, { "categoryRange", Str() }, { "chartType", Str() }, { "title", Str() }, { "name", Str() },
        };

        /// <summary>Every property edit_chart accepts, for the tool schema's test.</summary>
        public static IEnumerable<string> PropertyNames => Props.Keys;

        /// <summary>Every property add_chart accepts, for the tool schema's test.</summary>
        public static IEnumerable<string> AddPropertyNames => AddProps.Keys;

        /// <summary>Throws ArgumentException naming the first problem: an unknown property, a value of the wrong type, or a value
        /// outside its list.</summary>
        public static void Validate(JsonElement op) => Validate(op, "edit_chart", Props);

        /// <summary>The same check for add_chart. It used to skip what it did not read, so "legend" on a new chart came back as success
        /// with no legend; now it fails and says to use edit_chart for the look.</summary>
        public static void ValidateAdd(JsonElement op) => Validate(op, "add_chart", AddProps);

        private static void Validate(JsonElement op, string tool, Dictionary<string, Spec> props)
        {
            if (op.ValueKind != JsonValueKind.Object) throw new ArgumentException(tool + ": the operation must be an object.");
            foreach (JsonProperty p in op.EnumerateObject())
            {
                if (!props.TryGetValue(p.Name, out Spec spec))
                    throw new ArgumentException(tool + ": unknown property \"" + p.Name + "\". Valid: " + string.Join(", ", props.Keys.Where(k => k != "kind")) + "." +
                                                (tool == "add_chart" && Props.ContainsKey(p.Name) ? " \"" + p.Name + "\" is set with edit_chart, using the name this call returns." : ""));
                if (tool == "add_chart") { Check(tool, p.Name, spec, p.Value); continue; }
                if (p.Name == "legend" && p.Value.ValueKind == JsonValueKind.Object)
                    throw new ArgumentException("edit_chart: \"legend\" is a position (none, right, top, left, bottom). A legend title is not supported: Excel's legend has no title. " +
                                                "Use \"title\" for the chart's title.");
                if (p.Name == "seriesColors")
                {
                    CheckSeriesColors(p.Value);
                    continue;
                }
                Check(tool, p.Name, spec, p.Value);
            }
        }

        /// <summary>A pie or doughnut has no axes. Called before anything is changed, with whether the chart will be one once the
        /// call's chartType (if any) is applied, so a call that cannot be finished does not change half of the chart first.</summary>
        public static void RequireAxesFor(JsonElement op, bool radialChart)
        {
            if (!radialChart) return;
            foreach (string name in new[] { "axisTitles", "gridlines", "valueAxis", "categoryAxis" })
                if (op.TryGetProperty(name, out _))
                    throw new ArgumentException("edit_chart: \"" + name + "\" needs axes, and a pie or doughnut chart has none. Nothing was changed.");
        }

        private static void CheckSeriesColors(JsonElement value)
        {
            if (value.ValueKind != JsonValueKind.Object)
                throw new ArgumentException("edit_chart: \"seriesColors\" must be an object mapping a 0-based series index to a hex color, like {\"0\":\"#FF0000\"}. " +
                                            "To colour the slices of a pie or doughnut one by one use \"pointColors\", a list of hex colors.");
            foreach (JsonProperty p in value.EnumerateObject())
            {
                if (!int.TryParse(p.Name, out int idx) || idx < 0)
                    throw new ArgumentException("edit_chart: \"seriesColors\" keys are 0-based series indexes (got \"" + p.Name + "\").");
                if (p.Value.ValueKind != JsonValueKind.String)
                    throw new ArgumentException("edit_chart: \"seriesColors\" values are hex colors like \"#FF0000\".");
            }
        }

        private static void Check(string tool, string path, Spec spec, JsonElement v)
        {
            switch (spec.Kind)
            {
                case "string":
                    if (v.ValueKind != JsonValueKind.String) throw Wrong(tool, path, "a string", v);
                    break;
                case "number":
                    if (v.ValueKind != JsonValueKind.Number) throw Wrong(tool, path, "a number", v);
                    break;
                case "palette":
                    if (v.ValueKind == JsonValueKind.Number) break; // the older numbers, 1-26
                    if (v.ValueKind != JsonValueKind.String || !ChartPalettes.ByName.ContainsKey(v.GetString()))
                        throw Wrong(tool, path, "a palette name (" + string.Join(", ", ChartPalettes.ByName.Keys) + ") or a number", v);
                    break;
                case "bool":
                    if (v.ValueKind != JsonValueKind.True && v.ValueKind != JsonValueKind.False) throw Wrong(tool, path, "true or false", v);
                    break;
                case "enum":
                    if (v.ValueKind != JsonValueKind.String || Array.IndexOf(spec.Values, v.GetString()) < 0)
                        throw Wrong(tool, path, "one of " + string.Join(", ", spec.Values), v);
                    break;
                case "array":
                    if (v.ValueKind != JsonValueKind.Array) throw Wrong(tool, path, "a list", v);
                    int i = 0;
                    foreach (JsonElement item in v.EnumerateArray()) Check(tool, path + "[" + i++ + "]", spec.Item, item);
                    break;
                case "object":
                    if (v.ValueKind != JsonValueKind.Object) throw Wrong(tool, path, "an object", v);
                    foreach (JsonProperty p in v.EnumerateObject())
                    {
                        if (!spec.Props.TryGetValue(p.Name, out Spec inner))
                            throw new ArgumentException(tool + ": \"" + path + "\" has no \"" + p.Name + "\". Valid: " + string.Join(", ", spec.Props.Keys) + ".");
                        Check(tool, path + "." + p.Name, inner, p.Value);
                    }
                    break;
            }
        }

        private static ArgumentException Wrong(string tool, string path, string expected, JsonElement got)
        {
            string text = got.GetRawText();
            if (text.Length > 40) text = text.Substring(0, 40) + "...";
            return new ArgumentException(tool + ": \"" + path + "\" must be " + expected + " (got " + text + ").");
        }
    }
}
