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

    [Fact]
    public void Suffix_Normal_IsEmpty() =>
        Assert.Equal("", SearchResultNote.Suffix(3, 20, false));
}
