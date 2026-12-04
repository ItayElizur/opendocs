using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class MailHtmlTests
    {
        [Fact] public void Empty() { Assert.Equal("", MailHtml.ToHtml("")); Assert.Equal("", MailHtml.ToHtml(null)); }

        [Fact] public void ParagraphsAndLineBreaks() =>
            Assert.Equal("<p dir=\"ltr\">a<br>b</p><p dir=\"ltr\">c</p>", MailHtml.ToHtml("a\nb\n\nc"));

        [Fact] public void FlatBullets() =>
            Assert.Equal("<p dir=\"ltr\">Hi</p><ul dir=\"ltr\"><li dir=\"ltr\">one</li><li dir=\"ltr\">two</li><li dir=\"ltr\">three</li></ul>", MailHtml.ToHtml("Hi\n\n- one\n* two\n• three"));

        [Fact] public void ListDirectlyAfterText() =>
            Assert.Equal("<p dir=\"ltr\">Hi</p><ul dir=\"ltr\"><li dir=\"ltr\">one</li></ul>", MailHtml.ToHtml("Hi\n- one"));

        [Fact] public void NumberedList() =>
            Assert.Equal("<ol dir=\"ltr\"><li dir=\"ltr\">a</li><li dir=\"ltr\">b</li></ol>", MailHtml.ToHtml("1. a\n2) b"));

        [Fact] public void NumberedListKeepsItsStart() =>
            Assert.Equal("<ol dir=\"ltr\" start=\"3\"><li dir=\"ltr\">a</li></ol>", MailHtml.ToHtml("3. a"));

        [Fact] public void NestedLists() =>
            Assert.Equal("<ul dir=\"ltr\"><li dir=\"ltr\">a<ul dir=\"ltr\"><li dir=\"ltr\">a1</li><li dir=\"ltr\">a2</li></ul></li><li dir=\"ltr\">b</li></ul>", MailHtml.ToHtml("- a\n  - a1\n  - a2\n- b"));

        [Fact] public void NestedOrderedInBullets() =>
            Assert.Equal("<ul dir=\"ltr\"><li dir=\"ltr\">a<ol dir=\"ltr\"><li dir=\"ltr\">x</li><li dir=\"ltr\">y</li></ol></li></ul>", MailHtml.ToHtml("- a\n    1. x\n    2. y"));

        [Fact] public void DeepNestingClosesInOneStep() =>
            Assert.Equal("<ul dir=\"ltr\"><li dir=\"ltr\">a<ul dir=\"ltr\"><li dir=\"ltr\">b<ul dir=\"ltr\"><li dir=\"ltr\">c</li></ul></li></ul></li><li dir=\"ltr\">d</li></ul>", MailHtml.ToHtml("- a\n  - b\n    - c\n- d"));

        [Fact] public void SwitchingListTypeAtSameLevelStartsANewList() =>
            Assert.Equal("<ul dir=\"ltr\"><li dir=\"ltr\">a</li></ul><ol dir=\"ltr\"><li dir=\"ltr\">b</li></ol>", MailHtml.ToHtml("- a\n1. b"));

        [Fact] public void BlankLineEndsTheList() =>
            Assert.Equal("<ul dir=\"ltr\"><li dir=\"ltr\">a</li></ul><ul dir=\"ltr\"><li dir=\"ltr\">b</li></ul>", MailHtml.ToHtml("- a\n\n- b"));

        [Fact] public void TextAfterListStartsAParagraph() =>
            Assert.Equal("<ul dir=\"ltr\"><li dir=\"ltr\">a</li></ul><p dir=\"ltr\">Thanks</p>", MailHtml.ToHtml("- a\nThanks"));

        [Fact] public void EscapesHtml() =>
            Assert.Equal("<p dir=\"ltr\">&lt;b&gt;x&lt;/b&gt; &amp; y</p><ul dir=\"ltr\"><li dir=\"ltr\">&lt;i&gt;</li></ul>", MailHtml.ToHtml("<b>x</b> & y\n\n- <i>"));

        [Fact] public void DashWithoutSpaceIsNotABullet() =>
            Assert.Equal("<p dir=\"ltr\">-----Original meeting-----<br>-5 degrees</p>", MailHtml.ToHtml("-----Original meeting-----\n-5 degrees"));

        [Fact] public void Hebrew() =>
            Assert.Equal("<p dir=\"rtl\">שלום</p><ul dir=\"rtl\"><li dir=\"rtl\">אחד</li><li dir=\"ltr\">two שניים</li></ul>", MailHtml.ToHtml("שלום\n\n- אחד\n- two שניים"));

        [Fact] public void WindowsLineEndings() =>
            Assert.Equal("<ul dir=\"ltr\"><li dir=\"ltr\">a</li><li dir=\"ltr\">b</li></ul>", MailHtml.ToHtml("- a\r\n- b\r\n"));
        [Fact] public void HebrewEnglishBoundaryKeepsSingleSpaces() =>
            Assert.Equal("<p dir=\"rtl\">שלום hello עולם</p>", MailHtml.ToHtml("שלום hello עולם"));

        [Fact] public void PunctuationAtTheBoundaryIsUntouched() =>
            Assert.Equal("<p dir=\"rtl\">שלום (hello), world: עולם.</p>", MailHtml.ToHtml("שלום (hello), world: עולם."));


        [Fact] public void EachListItemGetsItsOwnDirection() =>
            Assert.Equal("<ul dir=\"rtl\"><li dir=\"rtl\">שלום</li><li dir=\"ltr\">hello</li></ul>", MailHtml.ToHtml("- שלום\n- hello"));

        [Fact] public void UsersHebrewPrefixHyphenEnglishIsRtl() =>
            Assert.Equal("<p dir=\"rtl\">ושאני הולך ל-new york העיר</p>", MailHtml.ToHtml("ושאני הולך ל-new york העיר"));

        [Fact] public void UsersHebrewDashEnglishDashHebrewIsRtl() =>
            Assert.Equal("<p dir=\"rtl\">שלום עולם - Baby - להתראות</p>", MailHtml.ToHtml("שלום עולם - Baby - להתראות"));

        [Fact] public void UsersHebrewThenEnglishSentenceIsRtlAndEnglishIsLtr() =>
            Assert.Equal("<p dir=\"rtl\">במבה is awesome.</p><p dir=\"ltr\">Bamba is awesome.</p>", MailHtml.ToHtml("במבה is awesome.\n\nBamba is awesome."));

        [Fact] public void HebrewListGetsRtlOnListAndItems() =>
            Assert.Equal("<ol dir=\"rtl\"><li dir=\"rtl\">ללכת ל-Paris</li><li dir=\"ltr\">Buy milk</li></ol>", MailHtml.ToHtml("1. ללכת ל-Paris\n2. Buy milk"));

        [Fact] public void BlockWithNoStrongCharInheritsPreviousDirection() =>
            Assert.Equal("<p dir=\"rtl\">שלום</p><p dir=\"rtl\">123 - 456</p>", MailHtml.ToHtml("שלום\n\n123 - 456"));

        [Theory]
        [InlineData("שלום עולם", true)]
        [InlineData("hello world", false)]
        [InlineData("שלום hello", true)]
        [InlineData("hello שלום", false)]
        [InlineData("12. - (שלום)", true)]
        [InlineData("12. - (hello)", false)]
        [InlineData("مرحبا hello", true)]
        [InlineData("שׁshin", true)]
        [InlineData("ﺍalef", true)]
        [InlineData("", null)]
        [InlineData("123 -- ()", null)]
        [InlineData(null, null)]
        public void FirstStrong(string text, bool? rtl) => Assert.Equal(rtl, MailHtml.FirstStrongIsRtl(text));

        [Theory]
        [InlineData("hello שלום", true)]
        [InlineData("hello مرحبا", true)]
        [InlineData("hello world 12", false)]
        [InlineData("", false)]
        [InlineData(null, false)]
        public void ContainsRtl(string text, bool expected) => Assert.Equal(expected, MailHtml.ContainsRtl(text));
    }
}
