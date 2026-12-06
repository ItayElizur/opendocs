using System;
using System.Linq;
using System.Xml.Linq;
using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class WordXmlTests
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        private static XElement Body(WordXmlBuild b) =>
            XDocument.Parse(b.XmlForEmptyParagraph).Descendants(W + "body").Single();

        private static XElement Numbering(WordXmlBuild b) =>
            XDocument.Parse(b.XmlForEmptyParagraph).Descendants(W + "numbering").SingleOrDefault();

        private static WordXmlBuild FromHtml(string html) => WordXml.Build(HtmlFragment.Parse(html));

        private static string RunText(XElement r) => string.Concat(r.Elements(W + "t").Select(t => t.Value));

        // ---- HtmlFragment ----

        [Theory]
        [InlineData("<img src=\"x\"/>", "Unsupported HTML tag")]
        [InlineData("<p>unclosed", "Malformed")]
        [InlineData("<p><span>x</span></p>", "Unsupported HTML tag")]
        [InlineData("<table><li>x</li></table>", "<table> may only contain")]
        [InlineData("<table><tr><p>x</p></tr></table>", "<tr> may only contain")]
        [InlineData("<ul><li>a</li><p>b</p></ul>", "may only contain <li>")]
        [InlineData("<li>stray</li>", "<li> must be inside")]
        [InlineData("<table></table>", "needs at least one row")]
        [InlineData("<table><tr></tr></table>", "needs at least one row")]
        public void Parse_RejectsWhatIsNotInTheSubset(string html, string message)
        {
            var ex = Assert.Throws<ArgumentException>(() => HtmlFragment.Parse(html));
            Assert.Contains(message, ex.Message);
        }

        [Fact]
        public void Parse_AcceptsTablesAndNormalizesBrAndNbsp()
        {
            XElement root = HtmlFragment.Parse("<table><thead><tr><th>a</th></tr></thead><tr><td>b<br>c&nbsp;d</td></tr></table>");
            Assert.Equal(2, HtmlFragment.Rows(root.Elements().Single()).Count());
            Assert.Contains(" ", root.Value);
        }

        [Fact]
        public void FromText_OneParagraphPerLine_AndMarkupIsJustText()
        {
            XElement root = HtmlFragment.FromText("one\r\n<b>two</b> & three\n\nfour");
            Assert.Equal(new[] { "one", "<b>two</b> & three", "", "four" }, root.Elements().Select(e => e.Value).ToArray());
            Body(WordXml.Build(root)); // well-formed, the markup was escaped
        }

        // The tools build the XML before they change anything; anything Parse accepts must build, or a delete could be followed
        // by a failure (it was: a stray <li>, an empty table).
        [Theory]
        [InlineData("<p>a</p>")]
        [InlineData("<p></p><h1></h1>")]
        [InlineData("<ul><li></li></ul>")]
        [InlineData("<ol><li>a<ul><li>b</li></ul></li><li>c</li></ol>")]
        [InlineData("<table><tr><td></td></tr></table>")]
        [InlineData("<table><tr><td>a</td></tr><tr></tr></table>")]
        [InlineData("<p>a<br/><b><i><u>x</u></i></b></p>")]
        public void EverythingParseAccepts_Builds(string html)
        {
            WordXmlBuild b = FromHtml(html);
            Assert.NotNull(Body(b));
        }

        // ---- paragraphs and runs ----

        [Fact]
        public void ParagraphWithoutLetters_FollowsThePreviousParagraph()
        {
            var ps = Body(FromHtml("<p>12%</p><p>שלום</p><p>12%</p><p>hello</p><p>34%</p>")).Elements(W + "p").ToList();
            bool Bidi(int i) => ps[i].Element(W + "pPr")?.Element(W + "bidi") != null;
            Assert.False(Bidi(0));   // first of the write: the document's default
            Assert.True(Bidi(1));
            Assert.True(Bidi(2));    // after Hebrew
            Assert.False(Bidi(3));
            Assert.False(Bidi(4));   // after English
        }

        [Fact]
        public void NumberOnlyTableCell_FollowsItsTable()
        {
            XElement tbl = Body(FromHtml("<table><tr><td>שלום</td><td>12</td></tr></table>")).Element(W + "tbl");
            Assert.All(tbl.Descendants(W + "p"), p => Assert.NotNull(p.Element(W + "pPr")?.Element(W + "bidi")));
        }

        [Fact]
        public void HebrewParagraph_IsBidi_AndOnlyLatinSpansAreLeftToRight()
        {
            XElement p = Body(FromHtml("<p>iPhone הוא טלפון (Q3 12%)</p>")).Elements(W + "p").Single();
            Assert.NotNull(p.Element(W + "pPr")?.Element(W + "bidi"));
            var runs = p.Elements(W + "r").ToList();
            Assert.Equal("iPhone", RunText(runs[0]));
            Assert.Null(runs[0].Element(W + "rPr")?.Element(W + "rtl"));
            Assert.NotNull(runs[1].Element(W + "rPr")?.Element(W + "rtl"));
            Assert.StartsWith(" הוא", RunText(runs[1]));
            Assert.Equal("Q3 12%", RunText(runs.Single(r => RunText(r).StartsWith("Q3"))));
            Assert.Equal("iPhone הוא טלפון (Q3 12%)", string.Concat(runs.Select(RunText)));
        }

        [Fact]
        public void EnglishParagraph_HasNoBidiAndOneRun()
        {
            XElement p = Body(FromHtml("<p>Plain English line (with parens).</p>")).Elements(W + "p").Single();
            Assert.Null(p.Element(W + "pPr"));
            Assert.Single(p.Elements(W + "r"));
        }

        [Fact]
        public void ParagraphWithoutLetters_SaysNothingAndTakesTheDocumentsDefault()
        {
            XElement p = Body(FromHtml("<p>123 - 456 (7)</p>")).Elements(W + "p").Single();
            Assert.Null(p.Element(W + "pPr"));
        }

        [Fact]
        public void LatinFirstButMostlyHebrew_IsStillRightToLeft()
        {
            XElement p = Body(FromHtml("<p>Q3 סיכום מכירות: הכנסות עלו ב-12%.</p>")).Elements(W + "p").Single();
            Assert.NotNull(p.Element(W + "pPr")?.Element(W + "bidi"));
        }

        [Fact]
        public void Formatting_BoldItalicUnderline_IncludesComplexScriptTwins_InSchemaOrder()
        {
            XElement p = Body(FromHtml("<p><b>שלום</b> <i>x</i> <u>y</u></p>")).Elements(W + "p").Single();
            XElement bold = p.Elements(W + "r").First(r => RunText(r).Contains("שלום"));
            Assert.Equal(new[] { "b", "bCs", "rtl" }, bold.Element(W + "rPr").Elements().Select(e => e.Name.LocalName).ToArray());
            Assert.NotNull(p.Elements(W + "r").First(r => RunText(r) == "x").Element(W + "rPr").Element(W + "iCs"));
            Assert.Equal("single", p.Elements(W + "r").First(r => RunText(r) == "y").Element(W + "rPr").Element(W + "u").Attribute(W + "val").Value);
        }

        [Fact]
        public void LineBreak_IsABreakRunNotAParagraph()
        {
            XElement body = Body(FromHtml("<p>a<br/>b</p>"));
            Assert.Single(body.Elements(W + "p"));
            Assert.Single(body.Descendants(W + "br"));
        }

        [Fact]
        public void Headings_UseTheDocumentStyles()
        {
            XElement body = Body(FromHtml("<h1>A</h1><h3>B</h3>"));
            Assert.Equal(new[] { "Heading1", "Heading3" },
                body.Elements(W + "p").Select(p => p.Element(W + "pPr").Element(W + "pStyle").Attribute(W + "val").Value).ToArray());
            Assert.Contains("styleId=\"Heading1\"", FromHtml("<h1>A</h1>").XmlForEmptyParagraph);
        }

        [Fact]
        public void SpecialCharacters_StayWellFormedAndKeepTheirText()
        {
            WordXmlBuild b = WordXml.Build(HtmlFragment.FromText("a & b < c > \"d\" 'e'\tf\u0001g"));
            string text = string.Concat(Body(b).Descendants(W + "t").Select(t => t.Value));
            Assert.Equal("a & b < c > \"d\" 'e'fg", text);
            Assert.Single(Body(b).Descendants(W + "tab"));
        }

        [Fact]
        public void TwoVariants_OnlyTheOneForAnExistingParagraphEndsWithAnEmptyParagraph()
        {
            WordXmlBuild b = FromHtml("<p>a</p>");
            Assert.Equal(2, XDocument.Parse(b.XmlForExistingParagraph).Descendants(W + "body").Single().Elements(W + "p").Count());
            Assert.Single(XDocument.Parse(b.XmlForEmptyParagraph).Descendants(W + "body").Single().Elements(W + "p"));
        }

        // ---- lists ----

        [Fact]
        public void NestedMixedList_EachListElementIsItsOwnWordList()
        {
            WordXmlBuild b = FromHtml("<ol><li>A<ul><li>a1<ol><li>deep</li></ol></li><li>a2</li></ul></li><li>B</li></ol>");
            var ps = Body(b).Elements(W + "p").ToList();
            Func<XElement, string> info = p =>
                RunText(p.Element(W + "r")) + ":" + p.Descendants(W + "ilvl").Single().Attribute(W + "val").Value + "/" + p.Descendants(W + "numId").Single().Attribute(W + "val").Value;
            Assert.Equal(new[] { "A:0/1", "a1:1/2", "deep:2/3", "a2:1/2", "B:0/1" }, ps.Select(info).ToArray());
            Assert.All(ps, p => Assert.Equal("ListParagraph", p.Element(W + "pPr").Element(W + "pStyle").Attribute(W + "val").Value));
            Assert.Equal(3, Numbering(b).Elements(W + "num").Count());
            Assert.All(Numbering(b).Elements(W + "abstractNum"), a => Assert.Equal(9, a.Elements(W + "lvl").Count()));
            Assert.True(b.FirstBlockIsList);
            Assert.True(b.FirstListOrdered);
            Assert.Equal("0:1,1:2,2:3,3:2,4:1", string.Join(",", b.FirstListItems.Select(i => i.Offset + ":" + i.Depth))); // every item, with its depth
        }

        [Fact]
        public void ListLevelFormats_FollowTheAddInsOwnTemplates()
        {
            XElement ol = Numbering(FromHtml("<ol><li>x</li></ol>")).Element(W + "abstractNum");
            Assert.Equal(new[] { "decimal", "lowerLetter", "lowerRoman", "decimal" }, ol.Elements(W + "lvl").Take(4).Select(l => l.Element(W + "numFmt").Attribute(W + "val").Value).ToArray());
            XElement ul = Numbering(FromHtml("<ul><li>x</li></ul>")).Element(W + "abstractNum");
            Assert.All(ul.Elements(W + "lvl"), l => Assert.Equal("bullet", l.Element(W + "numFmt").Attribute(W + "val").Value));
            Assert.Equal("o", ul.Elements(W + "lvl").ElementAt(1).Element(W + "lvlText").Attribute(W + "val").Value);
        }

        [Fact]
        public void NoNumberingPart_WhenThereAreNoLists()
        {
            Assert.Null(Numbering(FromHtml("<p>a</p>")));
            Assert.DoesNotContain("numbering.xml", FromHtml("<p>a</p>").XmlForEmptyParagraph);
        }

        [Fact]
        public void ListNestingBeyondNineLevels_IsRejected()
        {
            string html = string.Concat(Enumerable.Repeat("<ul><li>x", 10)) + string.Concat(Enumerable.Repeat("</li></ul>", 10));
            Assert.Throws<ArgumentException>(() => HtmlFragment.Parse(html));
        }

        [Fact]
        public void FirstBlockNotAList_HasNoListContinuationInfo()
        {
            WordXmlBuild b = FromHtml("<p>x</p><ul><li>a</li></ul>");
            Assert.False(b.FirstBlockIsList);
            Assert.Empty(b.FirstListItems);
        }

        // ---- tables ----

        [Fact]
        public void Table_HasBordersEqualColumnsHeaderBoldAndNoStyle()
        {
            WordXmlBuild b = FromHtml("<table><tr><th>a</th><th>b</th></tr><tr><td>c</td></tr></table>");
            XElement tbl = Body(b).Element(W + "tbl");
            Assert.Equal(2, tbl.Element(W + "tblGrid").Elements(W + "gridCol").Count());
            Assert.Null(tbl.Element(W + "tblPr").Element(W + "tblStyle"));
            Assert.Equal(6, tbl.Element(W + "tblPr").Element(W + "tblBorders").Elements().Count());
            Assert.Equal(2, tbl.Elements(W + "tr").Count());
            Assert.All(tbl.Elements(W + "tr"), r => Assert.Equal(2, r.Elements(W + "tc").Count())); // the short row is padded
            Assert.NotNull(tbl.Elements(W + "tr").First().Descendants(W + "b").FirstOrDefault());
            Assert.Empty(tbl.Elements(W + "tr").Last().Descendants(W + "b"));
            Assert.True(b.EndsWithTable);
        }

        [Fact]
        public void HebrewTable_RunsRightToLeft_WithBidiCells()
        {
            XElement tbl = Body(FromHtml("<table><tr><td>שלום iPhone</td><td>הוא</td></tr></table>")).Element(W + "tbl");
            Assert.NotNull(tbl.Element(W + "tblPr").Element(W + "bidiVisual"));
            Assert.All(tbl.Descendants(W + "p"), p => Assert.NotNull(p.Element(W + "pPr")?.Element(W + "bidi")));
        }

        [Fact]
        public void EnglishTable_IsLeftToRight()
        {
            XElement tbl = Body(FromHtml("<table><tr><td>a</td></tr></table>")).Element(W + "tbl");
            Assert.Null(tbl.Element(W + "tblPr").Element(W + "bidiVisual"));
        }

        [Fact]
        public void EmptyTable_IsAnError()
        {
            Assert.Throws<ArgumentException>(() => FromHtml("<table></table>"));
        }
    }
}
