using Xunit;
using OfficeAi.Shared;

public class ParagraphReportTests
{
    [Fact]
    public void PlainParagraphIsJustItsStyle() =>
        Assert.Equal("[3] Normal", ParagraphReport.Line(3, "Normal", null, false, null, null, false));

    [Fact]
    public void EverythingThatDiffersIsListedInOrder() =>
        Assert.Equal("[7] Body Text, bullet L2, RTL, centered, Calibri, 11, bold, mixed formatting",
            ParagraphReport.Line(7, "Body Text", "bullet L2", true, "centered", new[] { "Calibri", "11", "bold" }, true));

    [Fact]
    public void MissingStyleNameIsStillAReadableLine() =>
        Assert.Equal("[0] (no style)", ParagraphReport.Line(0, "", null, false, null, null, false));

    [Fact]
    public void LongRunsAreCappedWithACount() =>
        Assert.Equal("a\nb\n... and 3 more", ParagraphReport.Join(new[] { "a", "b" }, 5, 2));

    [Fact]
    public void ShortRunsAreNotTruncated() =>
        Assert.Equal("a\nb", ParagraphReport.Join(new[] { "a", "b" }, 2, 20));
}
