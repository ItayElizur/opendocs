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
    
        [Theory]
        [InlineData("\\", true)]
        [InlineData(" / ", true)]
        [InlineData("Inbox\\Sub", false)]
        [InlineData("", false)]
        [InlineData(null, false)]
        public void RootAlias(string name, bool expected) => Assert.Equal(expected, FolderName.IsRootAlias(name));
    
        [Theory]
        [InlineData("[Gmail]\\Trash", true)]
        [InlineData("[Gmail]/Bin", true)]
        [InlineData("Trash", true)]
        [InlineData("deleted items", true)]
        [InlineData("Finance\\Trash\\Old", true)]
        [InlineData("Trash talk", false)]
        [InlineData("My Trash folder", false)]
        [InlineData("Finance", false)]
        [InlineData("", false)]
        public void TrashPath(string path, bool expected) => Assert.Equal(expected, FolderName.IsTrashPath(new[] { path }, null));

        [Fact]
        public void TrashPathLocalizedAndAncestors()
        {
            Assert.True(FolderName.IsTrashPath(new[] { "Sub", "Papierkorb" }, "Papierkorb"));
            Assert.False(FolderName.IsTrashPath(new[] { "Sub", "Papierkorb" }, "Corbeille"));
            Assert.True(FolderName.IsTrashPath(new[] { "Sub", "Trash", "[Gmail]" }, null));
        }
    }
}
