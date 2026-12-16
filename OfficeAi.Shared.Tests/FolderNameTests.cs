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
    
        static string[] P(string path) => path.Length == 0 ? new string[0] : path.Split('\\');

        [Theory]
        [InlineData("[Gmail]\\Trash", true)]
        [InlineData("[Gmail]\\Trash\\Old", true)]
        [InlineData("[Google Mail]\\Bin", true)]
        [InlineData("Trash", true)]
        [InlineData("Trash\\x", true)]
        [InlineData("deleted items\\x", true)]
        [InlineData("Finance\\Bin", false)]
        [InlineData("Projects\\Deleted", false)]
        [InlineData("[Gmail]\\Finance", false)]
        [InlineData("Trash talk", false)]
        [InlineData("My Trash folder", false)]
        [InlineData("Finance", false)]
        [InlineData("", false)]
        public void TrashPath(string path, bool expected) => Assert.Equal(expected, FolderName.IsTrashPath(P(path), null));

        [Fact]
        public void TrashPathLocalized()
        {
            Assert.True(FolderName.IsTrashPath(new[] { "Papierkorb", "x" }, "Papierkorb"));
            Assert.True(FolderName.IsTrashPath(new[] { "[Gmail]", "Papierkorb" }, "Papierkorb"));
            Assert.False(FolderName.IsTrashPath(new[] { "Finance", "Papierkorb" }, "Papierkorb"));
        }

        [Theory]
        [InlineData("Inbox", true)]
        [InlineData("spam", true)]
        [InlineData("[Gmail]", true)]
        [InlineData("[Gmail]\\Sent Mail", true)]
        [InlineData("[Gmail]\\All Mail", true)]
        [InlineData("Inbox\\Sub", false)]
        [InlineData("[Gmail]\\Finance", false)]
        [InlineData("Finance\\Archive", false)]
        [InlineData("Finance", false)]
        [InlineData("", false)]
        public void SystemPath(string path, bool expected) => Assert.Equal(expected, FolderName.IsSystemPath(P(path)));
    }
}
