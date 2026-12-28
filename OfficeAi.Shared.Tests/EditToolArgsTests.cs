using System;
using System.Text.Json;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class EditToolArgsTests
    {
        private static JsonElement Json(string s) => JsonDocument.Parse(s).RootElement;

        [Theory]
        [InlineData("chart", "{\"kind\":\"create\",\"slideIndex\":0,\"chartType\":\"bar\",\"categories\":[]}", "series")]
        [InlineData("chart", "{\"kind\":\"update\",\"slideIndex\":0}", "shapeIndex")]
        [InlineData("smartart", "{\"kind\":\"set_text\",\"slideIndex\":0,\"text\":\"a\"}", "nodeIndex")]
        [InlineData("smartart", "{\"kind\":\"create\",\"slideIndex\":0,\"layout\":\"x\"}", "items")]
        [InlineData("picture", "{\"kind\":\"crop\",\"slideIndex\":0,\"shapeIndex\":0,\"l\":0,\"t\":0,\"r\":0}", "b")]
        [InlineData("picture", "{\"kind\":\"add\",\"slideIndex\":0}", "localPath")]
        [InlineData("animation", "{\"kind\":\"reorder\",\"slideIndex\":0,\"animationIndex\":0}", "toIndex")]
        [InlineData("animation", "{\"kind\":\"add\",\"slideIndex\":0,\"shapeIndex\":0}", "effect")]
        [InlineData("master", "{\"kind\":\"remove\"}", "masterShapeIndex")]
        [InlineData("master", "{\"kind\":\"add\",\"contentType\":\"icon\"}", "localPath")]
        [InlineData("master", "{\"kind\":\"add\",\"contentType\":\"text\"}", "text")]
        [InlineData("wordsmartart", "{\"kind\":\"delete_node\"}", "nodeIndex")]
        public void AMissingFieldIsNamed(string tool, string json, string missing)
        {
            var ex = Assert.Throws<ArgumentException>(() => Run(tool, Json(json)));
            Assert.Contains("\"" + missing + "\"", ex.Message);
        }

        [Theory]
        [InlineData("{\"kind\":\"list\"}", "values")]
        [InlineData("{\"kind\":\"numberBetween\",\"min\":1}", "max")]
        [InlineData("{\"kind\":\"dateBetween\",\"start\":\"a\"}", "end")]
        [InlineData("{}", "kind")]
        public void ExcelValidationNamesTheMissingField(string json, string missing)
        {
            var ex = Assert.Throws<ArgumentException>(() => EditToolArgs.CheckExcelValidation(Json(json)));
            Assert.Contains("\"" + missing + "\"", ex.Message);
        }

        [Fact]
        public void ExcelRuleAndPivotValueNameTheMissingField()
        {
            Assert.Contains("\"operator\"", Assert.Throws<ArgumentException>(() => EditToolArgs.CheckExcelConditionalRule("number", Json("{\"value\":1}"))).Message);
            Assert.Contains("\"text\"", Assert.Throws<ArgumentException>(() => EditToolArgs.CheckExcelConditionalRule("text", Json("{}"))).Message);
            Assert.Contains("\"field\"", Assert.Throws<ArgumentException>(() => EditToolArgs.CheckExcelPivotValue(Json("{\"agg\":\"sum\"}"))).Message);
            Assert.Contains("\"value\"", Assert.Throws<ArgumentException>(() => EditToolArgs.CheckExcelConditionalRule("number", Json("{\"operator\":\"greaterThan\"}"))).Message);
            Assert.Contains("\"formula\"", Assert.Throws<ArgumentException>(() => EditToolArgs.CheckExcelConditionalRule("formula", Json("{}"))).Message);
            EditToolArgs.CheckExcelConditionalRule("blank", Json("{}"));
        }

        [Fact]
        public void AMissingKindIsNamed()
        {
            var ex = Assert.Throws<ArgumentException>(() => EditToolArgs.CheckPowerPointPicture(Json("{\"slideIndex\":0}")));
            Assert.Contains("\"kind\"", ex.Message);
        }

        [Fact]
        public void CompleteCallsAndUnknownKindsPass()
        {
            EditToolArgs.CheckPowerPointAnimation(Json("{\"kind\":\"delete\",\"slideIndex\":0,\"animationIndex\":1}"));
            EditToolArgs.CheckPowerPointMaster(Json("{\"kind\":\"add\",\"contentType\":\"text\",\"text\":\"x\"}"));
            EditToolArgs.CheckPowerPointPicture(Json("{\"kind\":\"nonsense\"}")); // the tool's own unknown-kind error follows
        }

        private static void Run(string tool, JsonElement input)
        {
            switch (tool)
            {
                case "chart": EditToolArgs.CheckPowerPointChart(input); break;
                case "smartart": EditToolArgs.CheckPowerPointSmartArt(input); break;
                case "picture": EditToolArgs.CheckPowerPointPicture(input); break;
                case "animation": EditToolArgs.CheckPowerPointAnimation(input); break;
                case "master": EditToolArgs.CheckPowerPointMaster(input); break;
                default: EditToolArgs.CheckWordSmartArt(input); break;
            }
        }
    }
}
