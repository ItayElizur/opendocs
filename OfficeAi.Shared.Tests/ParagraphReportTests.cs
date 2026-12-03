using Xunit;
using OfficeAi.Shared;

public class ParagraphReportTests
{
    [Fact]
    public void PlainParagraphIsJustItsStyle() =>
        Assert.Equal("Normal", ParagraphReport.Describe("Normal", null, false, null, null, false));

    [Fact]
    public void EverythingThatDiffersIsListedInOrder() =>
        Assert.Equal("Body Text, bullet L2, RTL, centered, Calibri, 11, bold, mixed formatting",
            ParagraphReport.Describe("Body Text", "bullet L2", true, "centered", new[] { "Calibri", "11", "bold" }, true));

    [Fact]
    public void MissingStyleNameIsStillAReadableDescription() =>
        Assert.Equal("(no style)", ParagraphReport.Describe("", null, false, null, null, false));

    [Fact]
    public void EqualNeighboursShareOneRangeLine() =>
        Assert.Equal("[8-10] Normal, bullet L1\n[11] Normal", ParagraphReport.Lines(8, new[] { "Normal, bullet L1", "Normal, bullet L1", "Normal, bullet L1", "Normal" }));

    [Fact]
    public void EqualParagraphsThatAreNotNeighboursStaySeparate() =>
        Assert.Equal("[0] A\n[1] B\n[2] A", ParagraphReport.Lines(0, new[] { "A", "B", "A" }));

    [Fact]
    public void NothingGivesNoLines() => Assert.Equal("", ParagraphReport.Lines(0, new string[0]));
}
