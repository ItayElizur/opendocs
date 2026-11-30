using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class MailHtmlTests
    {
        [Fact] public void Empty() { Assert.Equal("", MailHtml.ToHtml("")); Assert.Equal("", MailHtml.ToHtml(null)); }

        [Fact] public void ParagraphsAndLineBreaks() =>
            Assert.Equal("<p>a<br>b</p><p>c</p>", MailHtml.ToHtml("a\nb\n\nc"));

        [Fact] public void FlatBullets() =>
            Assert.Equal("<p>Hi</p><ul><li>one</li><li>two</li><li>three</li></ul>", MailHtml.ToHtml("Hi\n\n- one\n* two\n• three"));

        [Fact] public void ListDirectlyAfterText() =>
            Assert.Equal("<p>Hi</p><ul><li>one</li></ul>", MailHtml.ToHtml("Hi\n- one"));

        [Fact] public void NumberedList() =>
            Assert.Equal("<ol><li>a</li><li>b</li></ol>", MailHtml.ToHtml("1. a\n2) b"));

        [Fact] public void NumberedListKeepsItsStart() =>
            Assert.Equal("<ol start=\"3\"><li>a</li></ol>", MailHtml.ToHtml("3. a"));

        [Fact] public void NestedLists() =>
            Assert.Equal("<ul><li>a<ul><li>a1</li><li>a2</li></ul></li><li>b</li></ul>", MailHtml.ToHtml("- a\n  - a1\n  - a2\n- b"));

        [Fact] public void NestedOrderedInBullets() =>
            Assert.Equal("<ul><li>a<ol><li>x</li><li>y</li></ol></li></ul>", MailHtml.ToHtml("- a\n    1. x\n    2. y"));

        [Fact] public void DeepNestingClosesInOneStep() =>
            Assert.Equal("<ul><li>a<ul><li>b<ul><li>c</li></ul></li></ul></li><li>d</li></ul>", MailHtml.ToHtml("- a\n  - b\n    - c\n- d"));

        [Fact] public void SwitchingListTypeAtSameLevelStartsANewList() =>
            Assert.Equal("<ul><li>a</li></ul><ol><li>b</li></ol>", MailHtml.ToHtml("- a\n1. b"));

        [Fact] public void BlankLineEndsTheList() =>
            Assert.Equal("<ul><li>a</li></ul><ul><li>b</li></ul>", MailHtml.ToHtml("- a\n\n- b"));

        [Fact] public void TextAfterListStartsAParagraph() =>
            Assert.Equal("<ul><li>a</li></ul><p>Thanks</p>", MailHtml.ToHtml("- a\nThanks"));

        [Fact] public void EscapesHtml() =>
            Assert.Equal("<p>&lt;b&gt;x&lt;/b&gt; &amp; y</p><ul><li>&lt;i&gt;</li></ul>", MailHtml.ToHtml("<b>x</b> & y\n\n- <i>"));

        [Fact] public void DashWithoutSpaceIsNotABullet() =>
            Assert.Equal("<p>-----Original meeting-----<br>-5 degrees</p>", MailHtml.ToHtml("-----Original meeting-----\n-5 degrees"));

        [Fact] public void Hebrew() =>
            Assert.Equal("<p>שלום</p><ul><li>אחד</li><li>two שניים</li></ul>", MailHtml.ToHtml("שלום\n\n- אחד\n- two שניים"));

        [Fact] public void WindowsLineEndings() =>
            Assert.Equal("<ul><li>a</li><li>b</li></ul>", MailHtml.ToHtml("- a\r\n- b\r\n"));
    }
}
