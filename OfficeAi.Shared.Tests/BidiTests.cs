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

        // ---- RtlSpans ----

        [Theory]
        [InlineData("iPhone הוא טלפון", "6:10")]                       // the Hebrew words and the spaces beside them: one span
        [InlineData("שלום (Q3 12%).", "0:6;12:2")]                     // "שלום (", then ")." (the Latin run stays out)
        [InlineData("(Q3 12%) ואז: 5", "0:1;7:8")]                     // the "5" after Hebrew is right to left too (RtlRunFlags)
        [InlineData("iPhone הוא\r", "6:4")]                             // the paragraph mark is not part of a span
        [InlineData("שלום, עולם.", "")]                               // no Latin letter or digit: nothing to mark
        [InlineData("hello (world).", "")]                            // no Hebrew
        public void RtlSpans_AreTheRightToLeftRuns(string text, string expected)
        {
            string actual = string.Join(";", Bidi.RtlSpans(text).Select(s => s.Start + ":" + s.Length));
            Assert.Equal(expected, actual);
        }

        [Theory]
        [InlineData("F-16 \"נץ\"", "0:4")]                              // the hyphen stays inside the Latin run
        [InlineData("iPhone הוא טלפון", "0:6")]
        [InlineData("שלום, עולם.", "")]                              // nothing Latin
        [InlineData("hello (world).", "")]                            // no Hebrew: nothing to mark
        public void LatinSpans_AreTheLeftToRightRuns(string text, string expected)
        {
            string actual = string.Join(";", Bidi.LatinSpans(text).Select(s => s.Start + ":" + s.Length));
            Assert.Equal(expected, actual);
        }

        [Theory]
        [InlineData("Forward (הבא)", "9:3")]
        [InlineData("iPhone 15-Pro הוא (v2.1-beta) נץ", "14:3;30:2")]
        [InlineData("שלום עולם ok", "0:9")]                           // the space between two Hebrew words belongs to the run
        [InlineData("hello (world).", "")]
        public void RtlLetterRuns_AreTheHebrewRuns(string text, string expected)
        {
            string actual = string.Join(";", Bidi.RtlLetterRuns(text).Select(s => s.Start + ":" + s.Length));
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

        // ---- Resolve: a paragraph with no letters follows the one before it ----

        [Theory]
        [InlineData("12%", TextDirection.Rtl, TextDirection.Rtl)]       // numbers after Hebrew stay right to left
        [InlineData("12%", TextDirection.Ltr, TextDirection.Ltr)]
        [InlineData("12%", TextDirection.Neutral, TextDirection.Neutral)] // the first paragraph keeps the document's own
        [InlineData("hello", TextDirection.Rtl, TextDirection.Ltr)]     // own letters win
        [InlineData("שלום", TextDirection.Ltr, TextDirection.Rtl)]
        [InlineData("", TextDirection.Rtl, TextDirection.Rtl)]
        public void Resolve_FollowsThePreviousParagraphOnlyWithoutLetters(string text, TextDirection previous, TextDirection expected) =>
            Assert.Equal(expected, Bidi.Resolve(text, previous));

        [Theory]
        [InlineData("שלום", true)]
        [InlineData("iPhone הוא טלפון", true)] // the same call as the paragraph direction (more Hebrew letters than Latin)
        [InlineData("hello שלום world again", false)]
        [InlineData("12%", false)]
        public void ReadsComplexScript_IsTheDirectionRule(string text, bool expected) => Assert.Equal(expected, Bidi.ReadsComplexScript(text));

        [Theory]
        [InlineData("שלום", 1037)]
        [InlineData("iPhone הוא", 1037)]
        [InlineData("مرحبا", 1025)]
        [InlineData("Q3 مرحبا شكرا", 1025)]
        [InlineData("ܫܠܡܐ", 1114)]           // Syriac
        [InlineData("ހިނދު", 1125)]          // Thaana
        [InlineData("hello 123", 0)]
        [InlineData("", 0)]
        [InlineData(null, 0)]
        public void RtlLanguageId_ByTheFirstRightToLeftLetter(string text, int expected) => Assert.Equal(expected, Bidi.RtlLanguageId(text));

        [Fact]
        public void RtlRunFlags_NullAndEmptyGiveNoFlags()
        {
            Assert.Empty(Bidi.RtlRunFlags(null));
            Assert.Empty(Bidi.RtlRunFlags(""));
        }
    }
}
