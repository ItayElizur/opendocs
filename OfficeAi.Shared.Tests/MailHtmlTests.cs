using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class MailHtmlTests
    {
        [Fact] public void Empty() { Assert.Equal("", MailHtml.ToHtml("")); Assert.Equal("", MailHtml.ToHtml(null)); }

        [Fact] public void ParagraphsAndLineBreaks() =>
            Assert.Equal("<p dir=\"auto\">a<br>b</p><p dir=\"auto\">c</p>", MailHtml.ToHtml("a\nb\n\nc"));

        [Fact] public void FlatBullets() =>
            Assert.Equal("<p dir=\"auto\">Hi</p><ul><li dir=\"auto\">one</li><li dir=\"auto\">two</li><li dir=\"auto\">three</li></ul>", MailHtml.ToHtml("Hi\n\n- one\n* two\n• three"));

        [Fact] public void ListDirectlyAfterText() =>
            Assert.Equal("<p dir=\"auto\">Hi</p><ul><li dir=\"auto\">one</li></ul>", MailHtml.ToHtml("Hi\n- one"));

        [Fact] public void NumberedList() =>
            Assert.Equal("<ol><li dir=\"auto\">a</li><li dir=\"auto\">b</li></ol>", MailHtml.ToHtml("1. a\n2) b"));

        [Fact] public void NumberedListKeepsItsStart() =>
            Assert.Equal("<ol start=\"3\"><li dir=\"auto\">a</li></ol>", MailHtml.ToHtml("3. a"));

        [Fact] public void NestedLists() =>
            Assert.Equal("<ul><li dir=\"auto\">a<ul><li dir=\"auto\">a1</li><li dir=\"auto\">a2</li></ul></li><li dir=\"auto\">b</li></ul>", MailHtml.ToHtml("- a\n  - a1\n  - a2\n- b"));

        [Fact] public void NestedOrderedInBullets() =>
            Assert.Equal("<ul><li dir=\"auto\">a<ol><li dir=\"auto\">x</li><li dir=\"auto\">y</li></ol></li></ul>", MailHtml.ToHtml("- a\n    1. x\n    2. y"));

        [Fact] public void DeepNestingClosesInOneStep() =>
            Assert.Equal("<ul><li dir=\"auto\">a<ul><li dir=\"auto\">b<ul><li dir=\"auto\">c</li></ul></li></ul></li><li dir=\"auto\">d</li></ul>", MailHtml.ToHtml("- a\n  - b\n    - c\n- d"));

        [Fact] public void SwitchingListTypeAtSameLevelStartsANewList() =>
            Assert.Equal("<ul><li dir=\"auto\">a</li></ul><ol><li dir=\"auto\">b</li></ol>", MailHtml.ToHtml("- a\n1. b"));

        [Fact] public void BlankLineEndsTheList() =>
            Assert.Equal("<ul><li dir=\"auto\">a</li></ul><ul><li dir=\"auto\">b</li></ul>", MailHtml.ToHtml("- a\n\n- b"));

        [Fact] public void TextAfterListStartsAParagraph() =>
            Assert.Equal("<ul><li dir=\"auto\">a</li></ul><p dir=\"auto\">Thanks</p>", MailHtml.ToHtml("- a\nThanks"));

        [Fact] public void EscapesHtml() =>
            Assert.Equal("<p dir=\"auto\">&lt;b&gt;x&lt;/b&gt; &amp; y</p><ul><li dir=\"auto\">&lt;i&gt;</li></ul>", MailHtml.ToHtml("<b>x</b> & y\n\n- <i>"));

        [Fact] public void DashWithoutSpaceIsNotABullet() =>
            Assert.Equal("<p dir=\"auto\">-----Original meeting-----<br>-5 degrees</p>", MailHtml.ToHtml("-----Original meeting-----\n-5 degrees"));

        [Fact] public void Hebrew() =>
            Assert.Equal("<p dir=\"auto\">שלום</p><ul><li dir=\"auto\">אחד</li><li dir=\"auto\">two שניים</li></ul>", MailHtml.ToHtml("שלום\n\n- אחד\n- two שניים"));

        [Fact] public void WindowsLineEndings() =>
            Assert.Equal("<ul><li dir=\"auto\">a</li><li dir=\"auto\">b</li></ul>", MailHtml.ToHtml("- a\r\n- b\r\n"));
        [Fact] public void HebrewEnglishBoundaryKeepsSingleSpaces() =>
            Assert.Equal("<p dir=\"auto\">שלום hello עולם</p>", MailHtml.ToHtml("שלום hello עולם"));

        [Fact] public void PunctuationAtTheBoundaryIsUntouched() =>
            Assert.Equal("<p dir=\"auto\">שלום (hello), world: עולם.</p>", MailHtml.ToHtml("שלום (hello), world: עולם."));

        [Fact] public void RunsOfSpacesInTheSourceSurvive() =>
            Assert.Equal("<p dir=\"auto\">a &nbsp; b</p>", MailHtml.ToHtml("a   b"));

        [Fact] public void EachListItemGetsItsOwnDirection() =>
            Assert.Equal("<ul><li dir=\"auto\">שלום</li><li dir=\"auto\">hello</li></ul>", MailHtml.ToHtml("- שלום"+"\n"+"n- hello"));
    }
}
