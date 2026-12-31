using Xunit;
using OfficeAi.Shared;

public class OfficeThemesTests
{
    private static readonly string[] Files = { @"C:\a\Film Burn.thmx", @"C:\a\Office Theme.thmx", @"C:\b\Film Burn.thmx", @"C:\a\notes.txt", @"C:\a\Slice.thmx" };

    [Theory]
    [InlineData("Film Burn")]
    [InlineData("Office 2013 - 2022 Theme")]
    public void PlainNames_Pass(string name) { Assert.Null(OfficeThemes.CheckName(name)); }

    [Theory]
    [InlineData("")]
    [InlineData("  ")]
    [InlineData(@"..\x")]
    [InlineData("a/b")]
    [InlineData(@"C:\x\Film Burn")]
    [InlineData("a..b")]
    [InlineData("x.")]
    [InlineData("a:b")]
    public void PathLikeNames_AreRefused(string name) { Assert.NotNull(OfficeThemes.CheckName(name)); }

    [Fact]
    public void Pick_IsCaseInsensitive_ExactOnly_AndFirstFolderWins()
    {
        Assert.Equal(@"C:\a\Film Burn.thmx", OfficeThemes.Pick("film burn", Files));
        Assert.Null(OfficeThemes.Pick("Burn", Files));
        Assert.Null(OfficeThemes.Pick("notes", Files));
    }

    [Fact]
    public void Names_AreDistinctThmxOnly()
    {
        Assert.Equal(new[] { "Film Burn", "Office Theme", "Slice" }, OfficeThemes.Names(Files));
    }
}
