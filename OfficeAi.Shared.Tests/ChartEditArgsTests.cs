using System;
using System.Linq;
using System.Text.Json;
using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class ChartEditArgsTests
    {
        private static void Ok(string json) => ChartEditArgs.Validate(JsonDocument.Parse(json).RootElement);
        private static string Bad(string json) => Assert.Throws<ArgumentException>(() => Ok(json)).Message;

        [Fact]
        public void TheCallsThatWorkedBefore_StillPass()
        {
            Ok("{\"kind\":\"edit_chart\",\"sheet\":\"S\",\"chartPath\":\"Chart 1\",\"chartType\":\"pie\",\"title\":\"T\",\"legend\":\"right\",\"dataLabels\":\"percent\"," +
               "\"seriesColors\":{\"0\":\"#FF0000\"},\"seriesData\":[{\"name\":\"A\"}]}");
        }

        [Fact]
        public void ALegendObject_IsRefused_AndSaysThereIsNoLegendTitle()
        {
            string m = Bad("{\"chartPath\":\"C\",\"legend\":{\"title\":\"Legend of the black shwarma\"}}");
            Assert.Contains("no title", m);
            Assert.Contains("\"title\"", m);
        }

        [Fact]
        public void SeriesColorsAsAList_PointsToPointColors()
        {
            Assert.Contains("pointColors", Bad("{\"chartPath\":\"C\",\"seriesColors\":[\"#FF00FF\",\"#00FFFF\"]}"));
        }

        [Theory]
        [InlineData("{\"chartPath\":\"C\",\"colour\":\"red\"}", "unknown property \"colour\"")]
        [InlineData("{\"chartPath\":\"C\",\"legend\":\"middle\"}", "one of none, right, top, left, bottom")]
        [InlineData("{\"chartPath\":\"C\",\"gapWidth\":\"60\"}", "\"gapWidth\" must be a number")]
        [InlineData("{\"chartPath\":\"C\",\"valueAxis\":{\"minimum\":0}}", "\"valueAxis\" has no \"minimum\"")]
        [InlineData("{\"chartPath\":\"C\",\"seriesOptions\":[{\"index\":0,\"marker\":\"hexagon\"}]}", "seriesOptions[0].marker")]
        [InlineData("{\"chartPath\":\"C\",\"pointColors\":\"#FF0000\"}", "\"pointColors\" must be a list")]
        [InlineData("{\"chartPath\":\"C\",\"seriesColors\":{\"first\":\"#FF0000\"}}", "0-based series indexes")]
        public void MistypedOrUnknown_IsRefusedWithAClearMessage(string json, string contains) => Assert.Contains(contains, Bad(json));

        [Fact]
        public void TheNewProperties_Pass()
        {
            Ok("{\"chartPath\":\"C\",\"chartStyle\":201,\"chartColor\":12,\"titleStyle\":{\"size\":20,\"bold\":true,\"color\":\"#FF0000\"}," +
               "\"chartArea\":{\"fill\":\"#F2F2F2\",\"border\":\"none\"},\"plotArea\":{\"fill\":\"#FFFFFF\"},\"axisTitles\":{\"category\":\"Month\",\"value\":\"Sales\"}," +
               "\"gridlines\":{\"major\":false,\"minor\":true},\"dataTable\":true,\"valueAxis\":{\"min\":0,\"majorUnit\":5,\"numberFormat\":\"0\",\"log\":false,\"auto\":[\"max\"]}," +
               "\"categoryAxis\":{\"reverse\":true},\"dataLabelPosition\":\"outsideEnd\",\"gapWidth\":60,\"overlap\":20,\"pointColors\":[\"#FF0000\",\"#00FF00\"]," +
               "\"explode\":{\"point\":0,\"percent\":20},\"firstSliceAngle\":45,\"seriesOptions\":[{\"index\":1,\"chartType\":\"line\",\"secondaryAxis\":true,\"lineColor\":\"#FF0000\"," +
               "\"lineWeight\":3,\"marker\":\"circle\",\"markerSize\":8,\"smooth\":true,\"trendline\":\"linear\"}],\"addSeries\":[{\"name\":\"Extra\",\"values\":\"D2:D6\",\"categories\":\"A2:A6\"}]," +
               "\"anchorCell\":\"F2\",\"width\":400,\"height\":250,\"placement\":\"move\"}");
        }

        [Fact]
        public void NotAnObject_IsRefused() => Assert.Throws<ArgumentException>(() => ChartEditArgs.Validate(JsonDocument.Parse("[]").RootElement));

        [Fact]
        public void RequireAxesFor_ARadialChartWithAxisSettings_FailsBeforeAnythingChanges()
        {
            var op = JsonDocument.Parse("{\"chartPath\":\"C\",\"chartType\":\"pie\",\"gridlines\":{\"major\":true}}").RootElement;
            Assert.Contains("Nothing was changed", Assert.Throws<ArgumentException>(() => ChartEditArgs.RequireAxesFor(op, true)).Message);
            ChartEditArgs.RequireAxesFor(op, false); // the same call on a column chart is fine
        }

        [Fact]
        public void ValueAxisAuto_NamesWhatGoesBackToAutomatic()
        {
            Ok("{\"chartPath\":\"C\",\"valueAxis\":{\"auto\":[\"min\",\"max\",\"majorUnit\"]}}");
            Assert.Contains("valueAxis.auto[0]", Bad("{\"chartPath\":\"C\",\"valueAxis\":{\"auto\":[\"scale\"]}}"));
            Assert.Contains("\"valueAxis.min\" must be a number", Bad("{\"chartPath\":\"C\",\"valueAxis\":{\"min\":null}}"));
        }

        // The schema the model reads (tools.ts) and the argument check (ChartEditArgs) are two lists of the same properties. A
        // property in only one of them is refused as unknown, or never offered to the model, so they must agree.
        [Fact]
        public void EditChartProperties_AreTheSameInTheToolSchemaAndTheArgumentCheck()
        {
            string tools = System.IO.File.ReadAllText(System.IO.Path.Combine(TierListsAgreeTests.Repo(), "ExcelAiAddIn", "web-src", "tools.ts"));
            int at = tools.IndexOf("kind: 'edit_chart'", StringComparison.Ordinal);
            Assert.True(at >= 0, "edit_chart not found in tools.ts");
            int props = tools.IndexOf("props: {", at, StringComparison.Ordinal);
            int end = tools.IndexOf("required: ['chartPath']", props, StringComparison.Ordinal);
            Assert.True(props >= 0 && end > props, "edit_chart props block not found");
            var inSchema = new System.Collections.Generic.HashSet<string>(
                System.Text.RegularExpressions.Regex.Matches(tools.Substring(props, end - props), @"^      (\w+):", System.Text.RegularExpressions.RegexOptions.Multiline)
                    .Cast<System.Text.RegularExpressions.Match>().Select(m => m.Groups[1].Value));
            inSchema.UnionWith(new[] { "kind", "sheet" }); // routing fields every operation has
            var inCheck = new System.Collections.Generic.HashSet<string>(ChartEditArgs.PropertyNames);
            Assert.Empty(inSchema.Except(inCheck));   // offered to the model but refused
            Assert.Empty(inCheck.Except(inSchema));   // accepted but never offered
        }

        [Theory]
        [InlineData("\"colorful1\"")]
        [InlineData("\"accent3\"")]
        [InlineData("12")]      // the older numbers still pass
        public void ChartColor_TakesAPaletteNameOrANumber(string value) => Ok("{\"chartPath\":\"C\",\"chartColor\":" + value + "}");

        [Fact]
        public void ChartColor_RefusesAnUnknownName_ListingTheValidOnes()
        {
            string m = Bad("{\"chartPath\":\"C\",\"chartColor\":\"rainbow\"}");
            Assert.Contains("colorful1", m);
            Assert.Contains("accent6", m);
        }

        private static string BadAdd(string json) => Assert.Throws<ArgumentException>(() => ChartEditArgs.ValidateAdd(JsonDocument.Parse(json).RootElement)).Message;

        [Fact]
        public void AddChart_TakesTheDataAndTheBasics()
        {
            ChartEditArgs.ValidateAdd(JsonDocument.Parse("{\"kind\":\"add_chart\",\"sheet\":\"S\",\"dataRange\":\"A1:B6\",\"categoryRange\":\"A2:A6\",\"chartType\":\"pie\",\"title\":\"T\",\"name\":\"C1\"}").RootElement);
        }

        [Fact]
        public void AddChart_AnEditChartPropertyIsRefused_AndPointsToEditChart()
        {
            string m = BadAdd("{\"dataRange\":\"A1:B6\",\"legend\":\"bottom\"}");
            Assert.Contains("add_chart: unknown property \"legend\"", m);
            Assert.Contains("edit_chart", m);
        }

        [Fact]
        public void AddChart_AMistypedValue_NamesAddChart() =>
            Assert.Contains("add_chart: \"title\" must be a string", BadAdd("{\"dataRange\":\"A1:B6\",\"title\":5}"));

        [Fact]
        public void AddChart_AnUnknownPropertyThatEditChartAlsoLacks_DoesNotPointToEditChart()
        {
            string m = BadAdd("{\"dataRange\":\"A1:B6\",\"colour\":\"red\"}");
            Assert.DoesNotContain("is set with edit_chart", m);
        }

        // The same two-lists drift guard as for edit_chart, for add_chart's few properties.
        [Fact]
        public void AddChartProperties_AreTheSameInTheToolSchemaAndTheArgumentCheck()
        {
            string tools = System.IO.File.ReadAllText(System.IO.Path.Combine(TierListsAgreeTests.Repo(), "ExcelAiAddIn", "web-src", "tools.ts"));
            int at = tools.IndexOf("kind: 'add_chart'", StringComparison.Ordinal);
            int props = tools.IndexOf("props: {", at, StringComparison.Ordinal);
            int end = tools.IndexOf("required: ['dataRange']", props, StringComparison.Ordinal);
            Assert.True(at >= 0 && props > at && end > props, "add_chart props block not found");
            var inSchema = new System.Collections.Generic.HashSet<string>(
                System.Text.RegularExpressions.Regex.Matches(tools.Substring(props, end - props), @"^      (\w+):", System.Text.RegularExpressions.RegexOptions.Multiline)
                    .Cast<System.Text.RegularExpressions.Match>().Select(m => m.Groups[1].Value));
            inSchema.UnionWith(new[] { "kind", "sheet" });
            var inCheck = new System.Collections.Generic.HashSet<string>(ChartEditArgs.AddPropertyNames);
            Assert.Empty(inSchema.Except(inCheck));
            Assert.Empty(inCheck.Except(inSchema));
        }
    }
}
