namespace OfficeAi.Shared
{
    // Which arguments of Outlook's edit_current_body may go together. Pure, so it is tested without Outlook.
    public static class EditBodyArgs
    {
        // find with exactly one of replace_with, html or format; or insert/html with at (start, end, cursor); format only with find.
        // Returns the error to give the model, or null when the combination is fine.
        public static string Check(bool hasFind, bool hasReplaceWith, bool hasInsert, bool hasHtml, bool hasFormat, string at)
        {
            if (hasFind)
            {
                if (hasInsert) return "Pass either find (to change a passage) or insert/html with at (to add content), not both.";
                if ((hasReplaceWith ? 1 : 0) + (hasHtml ? 1 : 0) + (hasFormat ? 1 : 0) != 1)
                    return "With find pass exactly one of replace_with (new text; an empty string deletes the passage), html (rich replacement: lists, tables, bold/italic/underline) or format (restyle the passage in place).";
                return null;
            }
            if (hasInsert == hasHtml) return "Pass either find (to change a passage), or insert or html with at (to add content).";
            if (hasFormat) return "format restyles a passage: pass find with it.";
            if (at != "start" && at != "end" && at != "cursor") return "at must be start, end or cursor.";
            return null;
        }
    }
}
