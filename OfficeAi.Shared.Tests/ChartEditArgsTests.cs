using System;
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
               "\"gridlines\":{\"major\":false,\"minor\":true},\"dataTable\":true,\"valueAxis\":{\"min\":0,\"max\":null,\"majorUnit\":5,\"numberFormat\":\"0\",\"log\":false}," +
               "\"categoryAxis\":{\"reverse\":true},\"dataLabelPosition\":\"outsideEnd\",\"gapWidth\":60,\"overlap\":20,\"pointColors\":[\"#FF0000\",\"#00FF00\"]," +
               "\"explode\":{\"point\":0,\"percent\":20},\"firstSliceAngle\":45,\"seriesOptions\":[{\"index\":1,\"chartType\":\"line\",\"secondaryAxis\":true,\"lineColor\":\"#FF0000\"," +
               "\"lineWeight\":3,\"marker\":\"circle\",\"markerSize\":8,\"smooth\":true,\"trendline\":\"linear\"}],\"addSeries\":[{\"name\":\"Extra\",\"values\":\"D2:D6\"}]," +
               "\"anchorCell\":\"F2\",\"width\":400,\"height\":250,\"placement\":\"move\"}");
        }

        [Fact]
        public void NotAnObject_IsRefused() => Assert.Throws<ArgumentException>(() => ChartEditArgs.Validate(JsonDocument.Parse("[]").RootElement));
    }
}
