using Xunit;
using OfficeAi.Shared;

public class TableTextTests
{
    [Fact]
    public void RowsAreNumberedFromZero_EmptyCellsKeepTheirPlace()
    {
        var t = new string[,] { { "Item", "Qty", "Price" }, { "Apple", "", "2.5" } };
        Assert.Equal("[table 2x3]\n[0] Item | Qty | Price\n[1] Apple |  | 2.5", TableText.Format(t));
    }

    [Fact]
    public void CoveredCells_AreMarkedMerged()
    {
        var t = new string[,] { { "wide", null }, { "a", "b" } };
        Assert.Equal("[table 2x2]\n[0] wide | (merged)\n[1] a | b", TableText.Format(t));
    }

    [Fact]
    public void LineBreaks_AreCollapsedToASpace()
    {
        Assert.Equal("[table 1x1]\n[0] a b c d", TableText.Format(new string[,] { { "a\rb\r\nc\nd" } }));
    }

    [Fact]
    public void OneByOne_AndTrimmed()
    {
        Assert.Equal("[table 1x1]\n[0] x", TableText.Format(new string[,] { { " x " } }));
    }

    [Fact]
    public void ManyColumns_AreCappedWithANote()
    {
        string s = TableText.Format(new string[1, 22].Fill(""));
        Assert.Contains("[table 1x22]", s);
        Assert.EndsWith("(+2 more columns)", s);
    }

    [Fact]
    public void ManyRows_AreCappedWithANote()
    {
        string s = TableText.Format(new string[53, 1].Fill("x"));
        Assert.Contains("[49] x", s);
        Assert.DoesNotContain("[50]", s);
        Assert.EndsWith("(+3 more rows)", s);
    }

    [Fact]
    public void LeadingPartOfABigTable_ShowsTheRealSizeAndTheMoreNotes()
    {
        string s = TableText.Format(new string[50, 20].Fill("x"), 300, 30);
        Assert.StartsWith("[table 300x30]", s);
        Assert.Contains("(+10 more columns)", s);
        Assert.EndsWith("(+250 more rows)", s);
    }

    [Fact]
    public void CellWithAPipe_DoesNotLookLikeTwoColumns()
    {
        Assert.Equal("[table 1x2]\n[0] Yes / No | x", TableText.Format(new string[,] { { "Yes | No", "x" } }));
    }

    // Positions measured live in PowerPoint: a 2x3 table whose row 0 has cols 1-2 merged and col 0 merged down.
    [Fact]
    public void IsCovered_FindsMergedPositions_ButNotNeighbours()
    {
        var lefts = new float[,] { { 50, 175, 175 }, { 50, 175, 300 } };
        var tops = new float[,] { { 50, 50, 50 }, { 50, 90, 90 } };
        Assert.False(TableText.IsCovered(lefts, tops, 0, 0));   // merged origin
        Assert.False(TableText.IsCovered(lefts, tops, 0, 1));   // merged origin
        Assert.True(TableText.IsCovered(lefts, tops, 0, 2));    // covered from the left
        Assert.True(TableText.IsCovered(lefts, tops, 1, 0));    // covered from above
        Assert.False(TableText.IsCovered(lefts, tops, 1, 1));
        Assert.False(TableText.IsCovered(lefts, tops, 1, 2));
    }

    [Fact]
    public void NullOrEmpty_GivesAnEmptyHeaderOnly()
    {
        Assert.Equal("[table 0x0]", TableText.Format(null));
        Assert.Equal("[table 0x0]", TableText.Format(new string[0, 0]));
    }
}

static class TableArrays
{
    public static string[,] Fill(this string[,] a, string v)
    {
        for (int r = 0; r < a.GetLength(0); r++) for (int c = 0; c < a.GetLength(1); c++) a[r, c] = v;
        return a;
    }
}
