using System.Collections.Generic;
using System.Linq;
using OfficeAi.Shared;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    // The pure parts of the Outlook item window's tools: set_current_fields' recipient step, read_main_chat's digest,
    // and the body position map edit_current_body edits through.
    public class ItemEditHelpersTests
    {
        private static RecipientEntry R(string name, string address, string kind) => new RecipientEntry { Name = name, Address = address, Kind = kind };

        private static KeyValuePair<string, string> A(string text, string kind) => new KeyValuePair<string, string>(text, kind);

        private static readonly List<RecipientEntry> Meeting = new List<RecipientEntry>
        {
            R("Me", "me@x.com", "organizer"),
            R("Dana Levi", "dana@x.com", "required"),
            R("Avi Cohen", "avi@x.com", "required"),
            R("Noa", "noa@x.com", "required"),
        };

        [Fact]
        public void Add_NewPersonIsAddedUnderTheirKind()
        {
            var p = RecipientEdits.Plan(Meeting, new[] { A("Yael <yael@x.com>", "optional") }, null);
            Assert.Equal(new[] { A("Yael <yael@x.com>", "optional") }, p.Add);
            Assert.Empty(p.Remove);
            Assert.Empty(p.ChangeKind);
        }

        [Fact]
        public void Add_SomeoneAlreadyThereUnderAnotherKind_MovesOnlyThem()
        {
            var p = RecipientEdits.Plan(Meeting, new[] { A("dana levi", "optional") }, null);
            Assert.Equal(new[] { new KeyValuePair<int, string>(1, "optional") }, p.ChangeKind);
            Assert.Empty(p.Add);
            Assert.Empty(p.Remove);
        }

        [Fact]
        public void Add_SomeoneAlreadyThereUnderTheSameKind_ChangesNothing()
        {
            var p = RecipientEdits.Plan(Meeting, new[] { A("avi@x.com", "required") }, null);
            Assert.Empty(p.Add);
            Assert.Empty(p.ChangeKind);
        }

        [Fact]
        public void Remove_ByNameOrAddress_HighestIndexFirst()
        {
            var p = RecipientEdits.Plan(Meeting, null, new[] { "dana@x.com", "Noa" });
            Assert.Equal(new[] { 3, 1 }, p.Remove);
            Assert.Empty(p.NotFound);
        }

        [Fact]
        public void Remove_SomeoneNotOnTheItem_IsReportedNotGuessed()
        {
            var p = RecipientEdits.Plan(Meeting, null, new[] { "Dan" });
            Assert.Empty(p.Remove);
            Assert.Equal(new[] { "Dan" }, p.NotFound);
        }

        [Fact]
        public void TheOrganizerIsNeverRemovedOrMoved()
        {
            var p = RecipientEdits.Plan(Meeting, new[] { A("me@x.com", "optional") }, new[] { "Me" });
            Assert.Empty(p.Remove);
            Assert.Empty(p.ChangeKind);
            Assert.Equal(new[] { "Me" }, p.NotFound);
            Assert.Equal(new[] { A("me@x.com", "optional") }, p.Add); // not on the list as an attendee, so it is an add
        }

        [Fact]
        public void Duplicates_InOneCall_AddOnce_LastKindWins()
        {
            var p = RecipientEdits.Plan(new List<RecipientEntry>(), new[] { A("a@x.com", "to"), A("A@X.com", "to"), A("Ann <a@x.com>", "cc") }, null);
            Assert.Equal(new[] { A("a@x.com", "cc") }, p.Add);
        }

        [Fact]
        public void RemovedThenAddedUnderAnotherKind_IsARemoveAndAnAdd()
        {
            var p = RecipientEdits.Plan(Meeting, new[] { A("noa@x.com", "optional") }, new[] { "Noa" });
            Assert.Equal(new[] { 3 }, p.Remove);
            Assert.Equal(new[] { A("noa@x.com", "optional") }, p.Add);
        }

        private static List<ChatRecord> Chat(int n, int chars = 5) =>
            Enumerable.Range(1, n).Select(i => new ChatRecord { Role = i % 2 == 1 ? "user" : "assistant", Text = chars > 5 ? new string('x', chars) : "m" + i + "." }).ToList();

        [Fact]
        public void Digest_Empty()
        {
            Assert.Contains("empty", MainChatDigest.Format(new List<ChatRecord>()));
        }

        [Fact]
        public void Digest_KeepsOnlyTheLast20()
        {
            string s = MainChatDigest.Format(Chat(25));
            Assert.StartsWith("The last 20 of 25 messages", s);
            Assert.Equal(20, s.Split('\n').Count(l => l.StartsWith("user: ") || l.StartsWith("assistant: ")));
            Assert.Contains("assistant: m6.", s); // message 6 is the first kept
            Assert.DoesNotContain("m5.", s);
        }

        [Fact]
        public void Digest_CutsEachMessageTo2000Characters()
        {
            string s = MainChatDigest.Format(Chat(1, 5000));
            Assert.Contains(new string('x', 2000) + " ...[cut]", s);
            Assert.DoesNotContain(new string('x', 2001), s);
        }

        [Fact]
        public void Positions_CellMarkIsOnePosition()
        {
            // "ab" in a cell, then "c" after the table
            Assert.Equal(new[] { 0, 1, 2, 2, 3 }, TextAnchors.DocumentPositions("ab\r\ac"));
        }

        [Fact]
        public void Clean_KeepBreaks_TurnsParagraphMarksIntoNewlines()
        {
            var c = TextAnchors.Clean("Hi Dana,\rThanks\vBest\r\a", true);
            Assert.Equal("Hi Dana,\nThanks\nBest\n", c.Text);
            Assert.Single(TextAnchors.FindAll(c.Text, "Dana,\nThanks", 5));
        }

        // Two table cells, then a paragraph with a PAGE field (code text first, then the result the reader sees).
        // Each end-of-cell mark "\r\a" is two characters but one document position.
        private const string Body = "Cell A\r\aCell B\r\aSee page \u0013 PAGE \u00143\u0015 end\r";

        [Fact]
        public void Locate_AfterTableCells_PositionsSkipTheCellMarks()
        {
            var r = TextAnchors.Locate(Body, "Cell B", null);
            Assert.Equal(LocateStatus.Found, r.Status);
            Assert.Equal(Body.IndexOf("Cell B") - 1, r.Start);
            Assert.Equal(r.Start + 6, r.End);
        }

        [Fact]
        public void Locate_AcrossACellBoundary_StartsAndEndsOnTheRightCharacters()
        {
            var r = TextAnchors.Locate(Body, "A\nCell B", null);
            Assert.Equal(LocateStatus.Found, r.Status);
            Assert.Equal(Body.IndexOf("A\r"), r.Start);
            Assert.Equal(Body.IndexOf("Cell B") + 6 - 1, r.End);
        }

        [Fact]
        public void Locate_PassageAroundAField_CoversTheCodeTextToo()
        {
            // The reader sees "page 3 end"; in the document that range holds the field code as well.
            var r = TextAnchors.Locate(Body, "page 3 end", null);
            Assert.Equal(LocateStatus.Found, r.Status);
            Assert.Equal(Body.IndexOf("page ") - 2, r.Start);
            Assert.Equal(Body.IndexOf(" end") + 4 - 2, r.End);
        }

        [Fact]
        public void Locate_Several_IsAmbiguousUntilMatchPicksOne()
        {
            string raw = "one two one\r";
            var many = TextAnchors.Locate(raw, "one", null);
            Assert.Equal(LocateStatus.Ambiguous, many.Status);
            Assert.Equal(2, many.Snippets.Count);
            Assert.Contains("[[one]]", many.Snippets[1]);
            var second = TextAnchors.Locate(raw, "one", 2);
            Assert.Equal(8, second.Start);
            Assert.Equal(11, second.End);
            Assert.Equal(LocateStatus.MatchOutOfRange, TextAnchors.Locate(raw, "one", 3).Status);
        }

        // A reply: the user's own text, then the quoted original starting at document position 11 ("From:" below).
        private const string Reply = "Thanks\r\rFrom: Dana\rSent: today\r";

        [Fact]
        public void RawIndexAt_CutsTheUsersTextOffAtTheQuote()
        {
            int[] pos = TextAnchors.DocumentPositions(Reply);
            int cut = TextAnchors.RawIndexAt(pos, Reply.IndexOf("From:"));
            Assert.Equal("Thanks\r\r", Reply.Substring(0, cut));
            Assert.Equal(Reply.Length, TextAnchors.RawIndexAt(pos, 999));
        }

        [Fact]
        public void CleanIndexAt_FindsTheQuoteInTheCleanedText_EvenAfterATableCell()
        {
            const string raw = "a\r\ab\rFrom: x\r"; // "\r\a" is one position, so "From:" is at document position 4
            var clean = TextAnchors.Clean(raw, true);
            int[] pos = TextAnchors.DocumentPositions(raw);
            Assert.Equal("From: x\n", clean.Text.Substring(TextAnchors.CleanIndexAt(clean, pos, 4)));
        }

        [Fact]
        public void Locate_InTheUsersTextOnly_DoesNotSeeTheQuote()
        {
            int[] pos = TextAnchors.DocumentPositions(Reply);
            string mine = Reply.Substring(0, TextAnchors.RawIndexAt(pos, Reply.IndexOf("From:")));
            Assert.Equal(LocateStatus.NotFound, TextAnchors.Locate(mine, "Dana", null).Status);
            Assert.Equal(LocateStatus.Found, TextAnchors.Locate(Reply, "Dana", null).Status);
        }

        // BodyInsert.Plan over a fake body: position i is character i, no tables.
        private static InsertPlan PlanIn(string body, string at, string quoteMarker = null, string sigMarker = null) =>
            BodyInsert.Plan(at, quoteMarker == null ? -1 : body.IndexOf(quoteMarker), sigMarker == null ? -1 : body.IndexOf(sigMarker),
                BodyInsert.SignatureStart(body, quoteMarker == null ? -1 : body.IndexOf(quoteMarker)), body.Length, (a, b) => body.Substring(a, b - a));

        [Fact]
        public void Plan_End_WithAnEmptyLineAboveTheQuote_GoesIntoThatLine()
        {
            const string body = "\r\rFrom: Dana\rSent: today\r"; // the user's empty line, an empty spacer, then the quote
            var p = PlanIn(body, "end", "From:");
            Assert.Equal(1, p.Position);
            Assert.Equal("", p.Prefix);
            Assert.Equal("", p.Suffix);
        }

        [Fact]
        public void Plan_End_AfterTheUsersText_StartsANewLine()
        {
            const string body = "Thanks\r\rFrom: Dana\r";
            var p = PlanIn(body, "end", "From:");
            Assert.Equal(7, p.Position); // the empty line above the quote
            Assert.Equal("", p.Prefix);
            const string typed = "Thanks\rFrom: Dana\r"; // no empty line: the text joins "Thanks", so it starts on a new line
            var q = PlanIn(typed, "end", "From:");
            Assert.Equal(6, q.Position);
            Assert.Equal("\r", q.Prefix);
        }

        [Fact]
        public void Plan_End_WhenTheQuoteIsAtTheVeryTop_EndsItsOwnLineSoItDoesNotRunIntoTheQuote()
        {
            var p = PlanIn("From: Dana\rSent: today\r", "end", "From:");
            Assert.Equal(0, p.Position);
            Assert.Equal("", p.Prefix);
            Assert.Equal("\r", p.Suffix);
        }

        [Fact]
        public void Plan_End_WhenTheBoundaryStartsMidParagraph_StartsAndEndsItsOwnLines()
        {
            var p = PlanIn("Thanks From: Dana\r", "end", "From:");
            Assert.Equal(7, p.Position);
            Assert.Equal("\r", p.Prefix);
            Assert.Equal("\r", p.Suffix);
        }

        [Fact]
        public void Plan_End_UsesTheEarlierOfTheQuoteAndASignature()
        {
            const string body = "Hi\r\r-- Itay\r\rFrom: Dana\r";
            Assert.Equal(body.IndexOf("-- Itay") - 1, PlanIn(body, "end", "From:", "-- Itay").Position);
            Assert.Equal(body.IndexOf("-- Itay") - 1, PlanIn(body, "end", sigMarker: "-- Itay").Position);
            Assert.Equal(body.IndexOf("From:") - 1, PlanIn(body, "end", "From:").Position);
        }

        private const string Sig = BodyInsert.SignatureText;

        [Fact]
        public void Plan_End_StaysAboveTheOpenDocsSignature()
        {
            string body = "Hi\r\r" + Sig + "\r";
            var p = PlanIn(body, "end");
            Assert.Equal(3, p.Position); // the empty line above the signature
            Assert.Equal("", p.Prefix);
            Assert.Equal("", p.Suffix);
        }

        [Fact]
        public void Plan_End_WithTheOpenDocsSignatureAndAQuote_UsesTheSignature()
        {
            string body = "Hi\r\r" + Sig + "\r\rFrom: Dana\r";
            Assert.Equal(3, PlanIn(body, "end", "From:").Position);
        }

        [Fact]
        public void Plan_End_WithTheOpenDocsSignatureAndAnOutlookSignature_UsesTheEarlier()
        {
            string body = "Hi\r\r" + Sig + "\r\r-- Itay\r";
            Assert.Equal(3, PlanIn(body, "end", sigMarker: "-- Itay").Position);
            string other = "Hi\r\r-- Itay\r\r" + Sig + "\r";
            Assert.Equal(3, PlanIn(other, "end", sigMarker: "-- Itay").Position);
        }

        [Fact]
        public void SignatureStart_IsTheLastCopyAboveTheQuote_OrNone()
        {
            Assert.Equal(-1, BodyInsert.SignatureStart("Hi\r", -1));
            string typedTwice = "Hi\r" + Sig + "\rmore\r" + Sig + "\r";
            Assert.Equal(typedTwice.LastIndexOf(Sig), BodyInsert.SignatureStart(typedTwice, -1));
            string quoted = "Hi\r\r" + Sig + "\r\rFrom: Dana\r" + Sig + "\r";
            Assert.Equal(quoted.IndexOf(Sig), BodyInsert.SignatureStart(quoted, quoted.IndexOf("From:")));
        }

        [Fact]
        public void Plan_End_WhenTheOpenDocsSignatureIsGone_UsesTheQuoteAndOutlookSignatureAsBefore()
        {
            const string withQuote = "Hi\r\rFrom: Dana\r"; // the user deleted the signature (or an older draft has none)
            Assert.Equal(3, PlanIn(withQuote, "end", "From:").Position);
            const string withOutlookSig = "Hi\r\r-- Itay\r\rFrom: Dana\r";
            Assert.Equal(3, PlanIn(withOutlookSig, "end", "From:", "-- Itay").Position);
            Assert.Equal(5, PlanIn("Hello\r", "end").Position);
            Assert.Equal(0, PlanIn("Hi\r\r" + Sig + "\r", "start").Position);
        }

        [Fact]
        public void Plan_End_OfANewEmail_IsTheEndOfTheBody()
        {
            Assert.Equal(5, PlanIn("Hello\r", "end").Position);
            Assert.Equal("\r", PlanIn("Hello\r", "end").Prefix);
            Assert.Equal(0, PlanIn("\r", "end").Position);
            Assert.Equal("", PlanIn("\r", "end").Prefix);
        }

        [Fact]
        public void Plan_Start_PutsTextOnItsOwnLineOnlyWhenTheFirstLineHasText()
        {
            Assert.Equal("", PlanIn("\r\rFrom: x\r", "start", "From:").Suffix);
            Assert.Equal("\r", PlanIn("Thanks\r\rFrom: x\r", "start", "From:").Suffix);
            Assert.Equal(0, PlanIn("Thanks\r", "start").Position);
        }

        [Fact]
        public void Locate_Missing_IsNotFound()
        {
            Assert.Equal(LocateStatus.NotFound, TextAnchors.Locate(Body, "Cell C", null).Status);
        }

        [Fact]
        public void Locate_PassageAtTheTop_IsFoundEvenWhenLaterTextHasUncountedCharacters()
        {
            // The quoted thread further down can hold characters Range.Text counts differently from document positions.
            // That shifts what follows, never what is above it.
            var r = TextAnchors.Locate("Hi\rthanks\r\u0001\u0001quoted \a\a\r", "Hi\nthanks", null);
            Assert.Equal(LocateStatus.Found, r.Status);
            Assert.Equal(0, r.Start);
            Assert.Equal(9, r.End);
        }
    }
}
