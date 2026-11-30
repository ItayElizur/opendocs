using System;

namespace OfficeAi.Shared
{
    // Where, and with which paragraph breaks, edit_current_body adds text to a mail body.
    public sealed class InsertPlan
    {
        public int Position;
        public string Prefix = "";
        public string Suffix = "";
    }

    public static class BodyInsert
    {
        // at is "start" or "end". quote and sig are the document positions where Outlook's hidden bookmarks for the
        // quoted original (_MailOriginal) and an added signature (_MailAutoSig) start, or -1; storyEnd is the body's End;
        // read(a, b) returns the document text between two positions.
        //
        // start: the top of the body, on its own line when the first line is not empty.
        // end:   the end of the user's own paragraphs: inside the paragraph just above the earlier of the two boundaries,
        //        or the end of the body when there are none. The text starts on a new line if that paragraph has text, and
        //        ends its own line when no paragraph sits above the boundary (otherwise it would run into the quote).
        public static InsertPlan Plan(string at, int quote, int sig, int storyEnd, Func<int, int, string> read)
        {
            var plan = new InsertPlan();
            if (at == "start")
            {
                if (read(0, 1) != "\r") plan.Suffix = "\r";
                return plan;
            }

            int limit = quote >= 0 && sig >= 0 ? Math.Min(quote, sig) : Math.Max(quote, sig);
            bool stepped = limit > 0 && read(limit - 1, limit) == "\r";
            plan.Position = limit < 0 ? storyEnd - 1 : stepped ? limit - 1 : limit;
            if (plan.Position > 0 && read(plan.Position - 1, plan.Position) != "\r") plan.Prefix = "\r";
            if (limit >= 0 && !stepped) plan.Suffix = "\r";
            return plan;
        }
    }
}
