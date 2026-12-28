using System;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using OfficeAi.Shared;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAiAddIn
{
    public static partial class OutlookTools
    {
        // save_skill with an email (SkillEmailTemplate.cs): the message saved as .msg with its attachments removed, plus each
        // attachment of a recognized type as a file of its own. The SaveAs / OpenSharedItem / strip calls were run by hand in Outlook 16; the add-in path itself was not.
        // See OutlookTools.Skill.cs.md.
        internal static SkillEmailCopy EmailForSkill(string messageId, string folder)
        {
            var mail = ItemById(messageId, null) as Outlook.MailItem;
            if (mail == null) throw new SkillPackageException("not_found", "That does not resolve to an email (a meeting invitation or other item cannot be copied).");
            var copy = new SkillEmailCopy { Subject = mail.Subject ?? "", From = mail.SenderName ?? "", To = mail.To ?? "", Cc = mail.CC ?? "", MsgPath = Path.Combine(folder, "email.msg") };

            Outlook.Attachments atts = mail.Attachments;
            int count = atts == null ? 0 : atts.Count;
            for (int i = 1; i <= count; i++)
            {
                Outlook.Attachment att = atts[i];
                string name = !string.IsNullOrEmpty(att.FileName) ? att.FileName : (!string.IsNullOrEmpty(att.DisplayName) ? att.DisplayName : "attachment-" + i);
                if (att.Type == Outlook.OlAttachmentType.olEmbeddeditem && !name.EndsWith(".msg", StringComparison.OrdinalIgnoreCase)) name += ".msg";
                var a = new SkillEmailAttachment { Name = name };
                copy.Attachments.Add(a);
                if (att.Type == Outlook.OlAttachmentType.olByReference || att.Type == Outlook.OlAttachmentType.olOLE) { a.Skipped = "a link or OLE object with no file"; continue; }
                a.Skipped = SkillEmailTemplate.Classify(name, att.Size);
                if (a.Skipped != null) continue;
                string temp = Path.Combine(folder, "att-" + i + Path.GetExtension(name).ToLowerInvariant());
                try { att.SaveAsFile(temp); a.SourcePath = temp; }
                catch (Exception ex) { DebugLog.WriteException("save_skill attachment", ex); a.Skipped = "could not be saved"; }
            }

            mail.SaveAs(copy.MsgPath, Outlook.OlSaveAsType.olMSGUnicode);
            if (count > 0) RemoveAttachmentsFromFile(copy.MsgPath, folder);
            return copy;
        }

        // The saved .msg carries its attachments; the skill keeps them as separate files, so they come out of the .msg.
        // The file is opened as a stand-alone item (OpenSharedItem), changed in memory and saved under a new name: nothing in the mailbox changes.
        private static void RemoveAttachmentsFromFile(string msgPath, string folder)
        {
            string stripped = Path.Combine(folder, "email-stripped.msg");
            var m = Ns.OpenSharedItem(msgPath) as Outlook.MailItem;
            if (m == null) throw new SkillPackageException("bad_file", "Outlook could not reopen the saved email.");
            try
            {
                for (int i = m.Attachments.Count; i >= 1; i--) m.Attachments[i].Delete();
                m.SaveAs(stripped, Outlook.OlSaveAsType.olMSGUnicode);
            }
            finally
            {
                m.Close(Outlook.OlInspectorClose.olDiscard);
                Marshal.ReleaseComObject(m);
            }
            File.Delete(msgPath);
            File.Move(stripped, msgPath);
        }

        private const int MsgPartMax = 20000;

        // read_skill_file on a skill's .msg: subject, people, dates, attachment names, the plain-text body and, for an HTML mail, its HTML
        // (from <body>), so the model can rebuild the draft with the same look: plain text loses links, fonts and layout.
        internal static string DescribeMessageFile(string fullPath)
        {
            var m = Ns.OpenSharedItem(fullPath) as Outlook.MailItem;
            if (m == null) throw new SkillPackageException("bad_file", "That file is not an email Outlook can open.");
            try
            {
                var sb = new StringBuilder();
                sb.AppendLine("Subject: " + m.Subject);
                sb.AppendLine("From: " + m.SenderName);
                sb.AppendLine("To: " + m.To);
                if (!string.IsNullOrEmpty(m.CC)) sb.AppendLine("Cc: " + m.CC);
                sb.AppendLine("Date: " + m.SentOn.ToString("yyyy-MM-dd HH:mm"));
                sb.AppendLine();
                string body = m.Body ?? "";
                sb.Append(body.Length > MsgPartMax ? body.Substring(0, MsgPartMax) + "\n[cut at " + MsgPartMax + " characters]" : body);
                if (m.BodyFormat == Outlook.OlBodyFormat.olFormatHTML && !string.IsNullOrEmpty(m.HTMLBody))
                {
                    string html = m.HTMLBody;
                    int at = html.IndexOf("<body", StringComparison.OrdinalIgnoreCase);
                    if (at > 0) html = html.Substring(at);
                    sb.AppendLine().AppendLine().AppendLine("HTML of the same email (pass it as the html argument of edit_current_body or draft_email to keep its links, fonts and layout; the text above is only for reading):");
                    sb.Append(html.Length > MsgPartMax ? html.Substring(0, MsgPartMax) + "\n[cut at " + MsgPartMax + " characters]" : html);
                }
                return sb.ToString();
            }
            finally
            {
                m.Close(Outlook.OlInspectorClose.olDiscard);
                Marshal.ReleaseComObject(m);
            }
        }
    }
}
