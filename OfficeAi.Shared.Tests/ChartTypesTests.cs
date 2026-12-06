using System.Linq;
using Xunit;
using OfficeAi.Shared;

public class ChartTypesTests
{
    // Every chart-type name advertised by any app's tools.ts. All three now (11 with scatter, radar and bubble, #128; the count below is older)
    // advertise the same 11 (Word gained "barStacked" to reach parity; scatter, radar and bubble were added to all three, #128):
    //   Word:       edit_chart.chartType
    //   Excel:      add_chart.chartType, edit_chart.chartType
    //   PowerPoint: edit_chart.chartType (create and update)
    private static readonly string[] EntryTsNames =
    {
        "column", "columnStacked", "bar", "barStacked", "line", "area", "pie", "doughnut", "scatter", "radar", "bubble",
    };

    // Unlike ShapeTypes (where asserting raw ints would be brittle and
    // meaningless), asserting exact values here is the whole point: these are
    // documented xlChartType constants, and a wrong one is a SILENT wrong
    // result - a successful call that draws the wrong chart. That bug has
    // actually shipped in this repo: PowerPoint's copy mapped "bar" to 51
    // (xlColumnClustered) instead of 57 (xlBarClustered), so chartType:'bar'
    // produced a column chart and reported success.
    [Theory]
    [InlineData("column", 51)]        // xlColumnClustered
    [InlineData("columnStacked", 52)] // xlColumnStacked
    [InlineData("bar", 57)]           // xlBarClustered - NOT 51
    [InlineData("barStacked", 58)]    // xlBarStacked   - NOT 52
    [InlineData("line", 4)]           // xlLine
    [InlineData("area", 1)]           // xlArea
    [InlineData("pie", 5)]            // xlPie
    [InlineData("doughnut", -4120)]   // xlDoughnut
    [InlineData("scatter", -4169)]    // xlXYScatter
    [InlineData("radar", -4151)]      // xlRadar
    [InlineData("bubble", 15)]        // xlBubble
    public void ByName_MapsEachNameToItsDocumentedXlChartTypeCode(string name, int expected)
    {
        Assert.Equal(expected, ChartTypes.ByName[name]);
    }

    [Fact]
    public void ByName_BarIsDistinctFromColumn()
    {
        // The exact confusion behind the shipped bug - guard it explicitly
        // rather than relying on the table above being read carefully.
        Assert.NotEqual(ChartTypes.ByName["column"], ChartTypes.ByName["bar"]);
        Assert.NotEqual(ChartTypes.ByName["columnStacked"], ChartTypes.ByName["barStacked"]);
    }

    [Fact]
    public void ByName_ContainsEveryNameTheAppsEntryTsAdvertise()
    {
        foreach (string name in EntryTsNames)
        {
            Assert.True(ChartTypes.ByName.ContainsKey(name), "Missing chart type: " + name);
        }
    }

    [Fact]
    public void ByName_AdvertisesNothingTheAppsDoNot()
    {
        // The other direction of the drift guard: a name here but absent from
        // every tools.ts enum would be a capability no model can reach.
        foreach (string key in ChartTypes.ByName.Keys)
        {
            Assert.Contains(key, EntryTsNames);
        }
    }

    [Fact]
    public void ByName_UnknownKey_ReturnsFalse()
    {
        int value;
        Assert.False(ChartTypes.ByName.TryGetValue("not-a-chart-type", out value));
    }

    [Fact]
    public void EveryAppsToolSchema_OffersExactlyTheTypesInByName()
    {
        // Each add_chart / edit_chart / seriesOptions chartType enum in each app's tools.ts must list the same names as the table.
        foreach (string file in new[] { "ExcelAiAddIn", "WordAiAddIn", "PowerPointAiAddIn" })
        {
            string tools = System.IO.File.ReadAllText(System.IO.Path.Combine(OfficeAi.Shared.Tests.TierListsAgreeTests.Repo(), file, "web-src", "tools.ts"));
            var matches = System.Text.RegularExpressions.Regex.Matches(tools, @"chartType: \{ type: 'string', enum: \[([^\]]*)\]");
            Assert.True(matches.Count >= 1, file + " lists no chartType enum");
            foreach (System.Text.RegularExpressions.Match m in matches)
            {
                var names = new System.Collections.Generic.HashSet<string>(
                    System.Text.RegularExpressions.Regex.Matches(m.Groups[1].Value, "'([^']+)'").Cast<System.Text.RegularExpressions.Match>().Select(x => x.Groups[1].Value));
                Assert.True(names.SetEquals(ChartTypes.ByName.Keys), file + " has a chartType enum that differs from ChartTypes.ByName: " + string.Join(", ", names));
            }
        }
    }
}
