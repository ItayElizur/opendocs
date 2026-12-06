using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class ChartPalettesTests
    {
        // Numbers checked against a real Excel (the series colours each gives): 10-13 colorful, 14-19 shades of accent 1-6, 20 grey.
        [Theory]
        [InlineData("colorful1", 10)] [InlineData("colorful4", 13)]
        [InlineData("accent1", 14)] [InlineData("accent6", 19)]
        [InlineData("grey", 20)]
        public void ByName_IsTheNumberExcelTakes(string name, int number) => Assert.Equal(number, ChartPalettes.ByName[name]);

        [Fact]
        public void NameOf_IsTheReverse_AndNullForTheOlderNumbers()
        {
            Assert.Equal("colorful3", ChartPalettes.NameOf(12));
            Assert.Null(ChartPalettes.NameOf(3));
            Assert.Null(ChartPalettes.NameOf(26));
        }
    }
}
