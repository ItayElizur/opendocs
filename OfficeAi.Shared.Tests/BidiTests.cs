using System;
using System.Linq;
using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    public class BidiTests
    {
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
        public void FirstStrong(string text, bool? rtl) => Assert.Equal(rtl, Bidi.FirstStrongIsRtl(text));

        [Theory]
        [InlineData("hello שלום", true)]
        [InlineData("hello مرحبا", true)]
        [InlineData("hello world 12", false)]
        [InlineData("", false)]
        [InlineData(null, false)]
        public void ContainsRtl(string text, bool expected) => Assert.Equal(expected, Bidi.ContainsRtl(text));

    // ---- DetectDirection ----

    [Theory]
    [InlineData("שלום עולם", TextDirection.Rtl)]
    [InlineData("Hello world", TextDirection.Ltr)]
    [InlineData("aב", TextDirection.Rtl)]                   // Latin first, tie goes to Hebrew
    [InlineData("שלום world and more words", TextDirection.Rtl)]
    [InlineData("123 - שלום", TextDirection.Rtl)]
    [InlineData("(Q3) report ועוד", TextDirection.Ltr)]      // English sentence with a Hebrew word
    [InlineData("iPhone הוא טלפון חדש", TextDirection.Rtl)]    // Hebrew sentence led by a name
    [InlineData("Q3 סיכום מכירות: עלו ב-12%.", TextDirection.Rtl)]
    [InlineData("123 - 456 !", TextDirection.Neutral)]
    [InlineData("", TextDirection.Neutral)]
    [InlineData(null, TextDirection.Neutral)]
    public void DetectDirection_HebrewFirstOrHebrewMajority(string text, TextDirection expected)
    {
        Assert.Equal(expected, Bidi.DetectDirection(text));
    }

    // ---- RtlNeutralOffsets ----

    [Theory]
    [InlineData("iPhone הוא טלפון", new[] { 6, 10 })]                          // spaces beside Hebrew
    [InlineData("שלום (Q3 12%).", new[] { 4, 5, 12, 13 })]                     // not the space inside "Q3 12%"
    [InlineData("שלום, John Smith (CEO) אמר", new[] { 4, 5, 22 })]             // not "(", not the ")" that Hebrew follows
    [InlineData("(Q3 12%) ואז: 5", new[] { 0, 7, 8, 12, 13 })]            // "(" starts the paragraph, so its ")" is marked too
    [InlineData("(Q3 12%) report", new int[0])]                                // no Hebrew: nothing
    [InlineData("שלום", new int[0])]                                           // no neutrals
    [InlineData("", new int[0])]
    public void RtlNeutralOffsets_MarksTheNeutralsAHebrewKeyboardWould(string text, int[] expected)
    {
        Assert.Equal(expected, Bidi.RtlNeutralOffsets(text).ToArray());
    }

        // ---- RtlSpans ----

        [Theory]
        [InlineData("iPhone הוא טלפון", "6:10")]                       // the Hebrew words and the spaces beside them: one span
        [InlineData("שלום (Q3 12%).", "0:6;12:2")]                     // "שלום (", then ")." (the Latin run stays out)
        [InlineData("(Q3 12%) ואז: 5", "0:1;7:7")]
        [InlineData("שלום, עולם.", "")]                               // no Latin letter or digit: nothing to mark
        [InlineData("hello (world).", "")]                            // no Hebrew
        public void RtlSpans_JoinHebrewWithItsMarkedNeutrals(string text, string expected)
        {
            string actual = string.Join(";", Bidi.RtlSpans(text).Select(s => s.Start + ":" + s.Length));
            Assert.Equal(expected, actual);
        }

        // ---- RtlRunFlags (the run rule Word's own HTML import follows) ----

        private static string Flags(string text) => new string(Bidi.RtlRunFlags(text).Select(f => f ? '1' : '0').ToArray());

        [Fact]
        public void RtlRunFlags_MatchesWordOnEveryFixtureRow()
        {
            Assert.True(BidiRunFixture.Rows.Length >= 180);
            foreach (string row in BidiRunFixture.Rows)
            {
                string[] parts = row.Split('\t');
                Assert.True(parts[1] == Flags(parts[0]), parts[0] + "\n  word: " + parts[1] + "\n  ours: " + Flags(parts[0]));
            }
        }

        [Fact]
        public void RtlRunFlags_LatinSpansAreLeftToRightEverythingElseIsRightToLeft()
        {
            string t = "iPhone הוא (Q3 12%) ואז: 5 - 6";
            string f = Flags(t);
            Assert.Equal("000000", f.Substring(0, 6));                    // iPhone
            Assert.Equal('1', f[6]);                                       // the space after it
            Assert.Equal('0', f[t.IndexOf("Q3", StringComparison.Ordinal)]);
            Assert.Equal('0', f[t.IndexOf("12%", StringComparison.Ordinal) + 2]);   // the % stays with its digits
            Assert.Equal('1', f[t.IndexOf("5", StringComparison.Ordinal)]);          // digits after Hebrew are right-to-left
            Assert.Equal('1', f[t.IndexOf("6", StringComparison.Ordinal)]);
        }

        [Fact]
        public void RtlRunFlags_NullAndEmptyGiveNoFlags()
        {
            Assert.Empty(Bidi.RtlRunFlags(null));
            Assert.Empty(Bidi.RtlRunFlags(""));
        }
    }
}
