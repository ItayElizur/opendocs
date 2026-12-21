using OfficeAi.Shared;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAiAddIn
{
    public static partial class OutlookTools
    {
        // save_skill with an email (SkillEmailTemplate.cs): subject, plain-text Body and attachment file names only; Recipients,
        // sender and attachment content are never read. NOT VERIFIED AGAINST LIVE OUTLOOK: builds clean, never run.
        internal static SkillEmail EmailForSkill(object item)
        {
            var mail = item as Outlook.MailItem;
            if (mail == null) throw new SkillPackageException("not_found", "That does not resolve to an email (a meeting invitation or other item cannot be copied).");
            var e = new SkillEmail { Subject = mail.Subject ?? "", Body = mail.Body ?? "" };
            foreach (Outlook.Attachment a in mail.Attachments) e.AttachmentNames.Add(a.FileName ?? a.DisplayName ?? "");
            return e;
        }

        internal static SkillEmail EmailForSkill(string messageId) { return EmailForSkill(ItemById(messageId, null)); }
    }
}
