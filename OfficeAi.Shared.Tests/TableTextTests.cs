using Xunit;
using OfficeAi.Shared;

public class TableTextTests
{
    [Fact]
    public void EmptyCells_KeepTheirIndex()
    {
        var t = new string[,] { { "1", "", "1", "" }, { "2", "", "2", "" } };
        Assert.Equal("[table 2x4]\nr0: c0=1 | c1= | c2=1 | c3=\nr1: c0=2 | c1= | c2=2 | c3=", TableText.Format(t));
    }

    [Fact]
    public void LineBreaks_AreCollapsedToASpace()
    {
        Assert.Equal("[table 1x1]\nr0: c0=a b c d", TableText.Format(new string[,] { { "a\rb\r\nc\nd" } }));
    }

    [Fact]
    public void OneByOne_AndNullCell()
    {
        Assert.Equal("[table 1x1]\nr0: c0=x", TableText.Format(new string[,] { { " x " } }));
        Assert.Equal("[table 1x1]\nr0: c0=", TableText.Format(new string[,] { { null } }));
    }

    [Fact]
    public void ManyColumns_AreCappedWithANote()
    {
        var t = new string[1, 22];
        string s = TableText.Format(t);
        Assert.Contains("[table 1x22]", s);
        Assert.Contains("c19=", s);
        Assert.DoesNotContain("c20=", s);
        Assert.EndsWith("(+2 more columns)", s);
    }

    [Fact]
    public void ManyRows_AreCappedWithANote()
    {
        string s = TableText.Format(new string[53, 1]);
        Assert.Contains("r49:", s);
        Assert.DoesNotContain("r50:", s);
        Assert.EndsWith("(+3 more rows)", s);
    }

    [Fact]
    public void NullOrEmpty_GivesAnEmptyHeaderOnly()
    {
        Assert.Equal("[table 0x0]", TableText.Format(null));
        Assert.Equal("[table 0x0]", TableText.Format(new string[0, 0]));
    }

    [Fact]
    public void LeadingPartOfABigTable_ShowsTheRealSizeAndTheMoreNotes()
    {
        string s = TableText.Format(new string[50, 20], 300, 30);
        Assert.StartsWith("[table 300x30]", s);
        Assert.Contains("(+10 more columns)", s);
        Assert.EndsWith("(+250 more rows)", s);
    }
}
