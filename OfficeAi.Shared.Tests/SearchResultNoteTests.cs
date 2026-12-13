using OfficeAi.Shared;
using Xunit;

public class SearchResultNoteTests
{
    [Fact]
    public void Empty_NamesFolderAndForbidsInventing()
    {
        string s = SearchResultNote.Empty("Inbox", false);
        Assert.Contains("No matching messages in Inbox", s);
        Assert.Contains("do not describe any message", s);
        Assert.DoesNotContain("Partial", s);
    }

    [Fact]
    public void Empty_WithScanCap_SaysPartial() =>
        Assert.Contains("Partial: only the newest 500 messages were scanned.", SearchResultNote.Empty("Inbox", true));

    [Fact]
    public void Suffix_LimitReached_SaysMoreMayExist() =>
        Assert.Contains("more may exist", SearchResultNote.Suffix(20, 20, false));

    [Fact]
    public void Suffix_ScanCapped_SaysPartial() =>
        Assert.Contains("Partial", SearchResultNote.Suffix(3, 20, true));

    [Theory]
    [InlineData(500, 0, 20, true)]   // cap hit, nothing found: the false "nothing exists" case
    [InlineData(500, 20, 20, false)] // limit reached first: the "more may exist" note covers it
    [InlineData(37, 0, 20, false)]   // the whole folder was looked at
    public void IsScanCapped_OnlyWhenTheCapStoppedAnUnfinishedSearch(int scanned, int matches, int limit, bool expected) =>
        Assert.Equal(expected, SearchResultNote.IsScanCapped(scanned, matches, limit));

    [Fact]
    public void Suffix_Normal_IsEmpty() =>
        Assert.Equal("", SearchResultNote.Suffix(3, 20, false));
}
