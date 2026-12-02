using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using Xunit;
using OfficeAi.Shared;

public class ListHtmlWriterTests
{
    private static string Write(params (string kind, int level)[] items)
    {
        var sb = new StringBuilder();
        var w = new ListHtmlWriter(sb);
        for (int i = 0; i < items.Length; i++) w.Item(items[i].kind, items[i].level, i, "t" + i);
        w.End();
        return sb.ToString().Replace("\r\n", "\n");
    }

    [Fact]
    public void FlatList() => Assert.Equal(
        "<ul>\n[0] <li>t0</li>\n[1] <li>t1</li>\n</ul>\n",
        Write(("ul", 1), ("ul", 1)));

    [Fact]
    public void NestedIsInsideParentLi() => Assert.Equal(
        "<ol>\n[0] <li>t0\n<ul>\n[1] <li>t1</li>\n</ul></li>\n[2] <li>t2</li>\n</ol>\n",
        Write(("ol", 1), ("ul", 2), ("ol", 1)));

    [Fact]
    public void DropsSeveralLevelsAtOnce() => Assert.Equal(
        "<ul>\n[0] <li>t0\n<ul>\n[1] <li>t1\n<ul>\n[2] <li>t2</li>\n</ul></li>\n</ul></li>\n[3] <li>t3</li>\n</ul>\n",
        Write(("ul", 1), ("ul", 2), ("ul", 3), ("ul", 1)));

    [Fact]
    public void SiblingKindSwitchClosesAndReopens() => Assert.Equal(
        "<ul>\n[0] <li>t0</li>\n</ul>\n<ol>\n[1] <li>t1</li>\n</ol>\n",
        Write(("ul", 1), ("ol", 1)));

    [Fact]
    public void LevelJumpIsWrittenOneDeeper() => Assert.Equal(
        "<ul>\n[0] <li>t0\n<ul>\n[1] <li>t1</li>\n</ul></li>\n</ul>\n",
        Write(("ul", 1), ("ul", 3)));

    [Fact]
    public void OutputParsesAndRoundTripsThroughFlatten()
    {
        string html = Write(("ol", 1), ("ul", 2), ("ul", 3), ("ol", 2), ("ol", 1));
        string xml = "<root>" + Regex.Replace(html, @"\[\d+\] ", "") + "</root>";
        var items = HtmlLists.Flatten(XElement.Parse(xml).Elements().First()).ToList();
        Assert.Equal(new[] { 1, 2, 3, 2 }, items.Take(4).Select(i => i.Depth));
    }
}
