using System;
using System.Linq;
using System.Xml.Linq;
using Xunit;
using OfficeAi.Shared;

public class HtmlListsTests
{
    private static string Dump(string xml) =>
        string.Join(",", HtmlLists.Flatten(XElement.Parse(xml)).Select(i =>
            (i.Ordered ? "o" : "u") + i.Depth + (i.StartsList ? "!" : "") + ":" + string.Concat(i.Inline.Select(n => n.ToString()))));

    [Fact]
    public void Flat() => Assert.Equal("u1!:a,u1:b", Dump("<ul><li>a</li><li>b</li></ul>"));

    [Fact]
    public void NestedUlInUl() => Assert.Equal(
        "u1!:Dairy,u2:Milk,u2:Cheese,u1:Produce,u2:Apples",
        Dump("<ul><li>Dairy<ul><li>Milk</li><li>Cheese</li></ul></li><li>Produce<ul><li>Apples</li></ul></li></ul>"));

    [Fact]
    public void MixedKinds() => Assert.Equal(
        "o1!:A,u2!:b,o3!:c",
        Dump("<ol><li>A<ul><li>b<ol><li>c</li></ol></li></ul></li></ol>"));

    [Fact]
    public void SameKindNestedContinuesList() => Assert.Equal(
        "o1!:A,o2:b,o1:B", Dump("<ol><li>A<ol><li>b</li></ol></li><li>B</li></ol>"));

    [Fact]
    public void InlineMarkupStaysWithItem() => Assert.Equal(
        "u1!:<b>x</b>y,u2:z",
        Dump("<ul><li><b>x</b>y<ul><li>z</li></ul></li></ul>"));

    [Fact]
    public void NineLevelsOk() => Assert.Equal(9, HtmlLists.Flatten(XElement.Parse(Deep(9))).Count);

    [Fact]
    public void TenLevelsRejected() => Assert.Throws<ArgumentException>(() => HtmlLists.Flatten(XElement.Parse(Deep(10))));

    [Fact]
    public void ContentAfterNestedListRejected() =>
        Assert.Throws<ArgumentException>(() => Dump("<ul><li>a<ul><li>b</li></ul>tail</li></ul>"));

    [Fact]
    public void NonLiChildRejected() => Assert.Throws<ArgumentException>(() => Dump("<ul><p>x</p></ul>"));

    private static string Deep(int n)
    {
        string s = "";
        for (int i = 0; i < n; i++) s += "<ul><li>x";
        for (int i = 0; i < n; i++) s += "</li></ul>";
        return s;
    }
}
