using System;
using System.Text.Json;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class TableEditArgsTests
    {
        private static JsonElement Json(string s) => JsonDocument.Parse(s).RootElement;

        [Fact]
        public void SetCellWithoutColNamesTheField()
        {
            var ex = Assert.Throws<ArgumentException>(() => TableEditArgs.CheckWord("set_cell", Json("{\"row\":0,\"text\":\"a\"}")));
            Assert.Equal("edit_table \"set_cell\" is missing required field \"col\".", ex.Message);
        }

        [Fact]
        public void CellShadingNeedsItsPosition()
        {
            var ex = Assert.Throws<ArgumentException>(() => TableEditArgs.CheckWord("set_shading", Json("{\"scope\":\"cell\",\"color\":\"#FFFF00\",\"row\":0}")));
            Assert.Contains("\"col\"", ex.Message);
        }

        [Fact]
        public void PowerPointSetCellNeedsParagraphs()
        {
            var ex = Assert.Throws<ArgumentException>(() => TableEditArgs.CheckPowerPoint("set_cell", Json("{\"slideIndex\":0,\"shapeIndex\":0,\"row\":0,\"col\":0}")));
            Assert.Contains("\"paragraphs\"", ex.Message);
        }

        [Theory]
        [InlineData("create", "{\"slideIndex\":0,\"rows\":2}", "cols")]
        [InlineData("style", "{\"slideIndex\":0}", "shapeIndex")]
        public void PowerPointCreateAndStyleNeedTheirFields(string kind, string json, string missing)
        {
            var ex = Assert.Throws<ArgumentException>(() => TableEditArgs.CheckPowerPoint(kind, Json(json)));
            Assert.Contains("\"" + missing + "\"", ex.Message);
        }

        [Fact]
        public void CompleteCallsPass()
        {
            TableEditArgs.CheckWord("set_cell", Json("{\"row\":0,\"col\":1,\"text\":\"\"}"));
            TableEditArgs.CheckWord("set_shading", Json("{\"scope\":\"table\",\"color\":\"#FFFF00\"}"));
            TableEditArgs.CheckWord("set_style", Json("{}"));
        }
    }
}
