using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace OfficeAi.Shared
{
    /// <summary>An email as the Outlook host reads it for save_skill. Recipients are deliberately not part of it.</summary>
    public sealed class SkillEmail
    {
        public string Subject;
        public string Body;
        public List<string> AttachmentNames = new List<string>();
    }

    /// <summary>
    /// save_skill with an email: the copy is one text file, templates/email.md, holding the subject and the plain-text body only.
    /// No recipients, no attachments. What the text would still carry (addresses written in it, an earlier message quoted
    /// below) is listed and needs the user's yes (confirmedEmailContents), like the document copy. COM-free; see SkillEmailTemplate.cs.md.
    /// </summary>
    public static class SkillEmailTemplate
    {
        public const string FilePath = "templates/email.md";
        private static readonly Regex Address = new Regex(@"[A-Za-z0-9._%+\-]+@[A-Za-z0-9\-]+(\.[A-Za-z0-9\-]+)+", RegexOptions.Compiled);
        // Outlook's reply/forward headers (English, plus the original-message divider); other languages are not detected.
        private static readonly Regex Quoted = new Regex(@"^\s*(-{3,}\s*Original Message\s*-{3,}|From:\s.+|Sent:\s.+|On .+ wrote:)\s*$", RegexOptions.Compiled | RegexOptions.Multiline | RegexOptions.IgnoreCase);

        /// <summary>What the copy would still hold that the user should know about. Empty = nothing to confirm.</summary>
        public static List<string> Scan(SkillEmail mail)
        {
            var found = new List<string>();
            string text = (mail.Subject ?? "") + "\n" + (mail.Body ?? "");
            List<string> addresses = Address.Matches(text).Cast<Match>().Select(m => m.Value).Distinct(StringComparer.OrdinalIgnoreCase).ToList();
            if (addresses.Count > 0) found.Add("email addresses written in the text: " + string.Join(", ", addresses.Take(10)) + (addresses.Count > 10 ? ", ..." : ""));
            if (Quoted.IsMatch(mail.Body ?? "")) found.Add("an earlier message quoted below the text (From:/Sent:/Original Message lines), which has other people's names and words");
            return found;
        }

        public static string Build(SkillEmail mail)
        {
            return "Subject: " + (mail.Subject ?? "").Replace("\r\n", " ").Replace("\r", " ").Replace("\n", " ") + "\n\n" + (mail.Body ?? "").Replace("\r\n", "\n").TrimEnd() + "\n";
        }

        /// <summary>The text of templates/email.md, or a SkillPackageException (too large; things to confirm and no confirmation).</summary>
        public static string Prepare(SkillEmail mail, bool confirmed)
        {
            string text = Build(mail);
            int bytes = Encoding.UTF8.GetByteCount(text);
            if (bytes > SkillCatalog.MaxFileBytes)
                throw SkillPackage.Bad("file_too_large", "The email text is " + bytes / 1024 + " KB; a skill file can be at most " + SkillCatalog.MaxFileBytes / 1024 + " KB. Save a shorter example instead.");
            List<string> found = Scan(mail);
            if (found.Count > 0 && !confirmed)
                throw SkillPackage.Bad("confirm_email_contents",
                    "Not saved yet. The copy holds only the subject and the text of the email (no recipients, no attachments), but the text has: " +
                    string.Join("; ", found) + ". Show the user this list and ask whether to keep it. If they agree, call save_skill again with the same arguments and confirmedEmailContents true; otherwise ask them to edit the text.");
            return text;
        }
    }
}
