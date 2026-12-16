using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class FolderNameTests
    {
        [Theory]
        [InlineData("Newsletters")]
        [InlineData("2026 / Q1")]
        public void Accepts(string name) => Assert.Null(FolderName.Error(name));

        [Theory]
        [InlineData(null)]
        [InlineData("")]
        [InlineData("   ")]
        [InlineData("a\\b")]
        public void Rejects(string name) => Assert.NotNull(FolderName.Error(name));
    }
}
