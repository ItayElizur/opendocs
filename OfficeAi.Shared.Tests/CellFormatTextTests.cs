using System.Collections.Generic;
using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class CellFormatTextTests
    {
        [Fact]
        public void FillNoneAndSolid()
        {
            Assert.Equal("none", CellFormatText.Fill(-4142, 0));
            Assert.Equal("#4472C4", CellFormatText.Fill(1, 0xC47244)); // OLE is BGR
        }

        [Fact]
        public void FillPatternIsOnlyNamedForHatchesAndGradients()
        {
            Assert.Null(CellFormatText.FillPattern(-4142));
            Assert.Null(CellFormatText.FillPattern(1));
            Assert.Equal("gray50", CellFormatText.FillPattern(-4125));
            Assert.Equal("pattern13", CellFormatText.FillPattern(13));
        }

        [Fact]
        public void BorderText()
        {
            Assert.Equal("none", CellFormatText.Border(-4142, 2, 0));
            Assert.Equal("continuous/thin/#FF0000", CellFormatText.Border(1, 2, 0x0000FF));
            Assert.Equal("double/thick/#000000", CellFormatText.Border(-4119, 4, 0));
        }

        [Fact]
        public void GroupsIdenticalDescriptions()
        {
            var lines = CellFormatText.GroupByDescription(new[]
            {
                new KeyValuePair<string, string>("A1", "x"),
                new KeyValuePair<string, string>("B1", "y"),
                new KeyValuePair<string, string>("C1", "x"),
            });
            Assert.Equal(new[] { "A1, C1: x", "B1: y" }, lines);
        }
    }
}
