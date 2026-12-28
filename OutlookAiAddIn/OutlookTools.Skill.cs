using System;
using System.IO;
using System.Linq;
using System.Net;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text;
using OfficeAi.Shared;
using Outlook = Microsoft.Office.Interop.Outlook;
using Word = Microsoft.Office.Interop.Word;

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
                if (att.Type == Outlook.OlAttachmentType.olByReference || att.Type == Outlook.OlAttachmentType.olOLE) { a.Skipped = "a link or OLE object with no file"; Marshal.ReleaseComObject(att); continue; }
                a.Skipped = SkillEmailTemplate.Classify(name, att.Size);
                if (a.Skipped != null) { Marshal.ReleaseComObject(att); continue; }
                string temp = Path.Combine(folder, "att-" + i + Path.GetExtension(name).ToLowerInvariant());
                try { att.SaveAsFile(temp); a.SourcePath = temp; }
                catch (Exception ex) { DebugLog.WriteException("save_skill attachment", ex); a.Skipped = "could not be saved"; }
                Marshal.ReleaseComObject(att);
            }

            mail.SaveAs(copy.MsgPath, Outlook.OlSaveAsType.olMSGUnicode);
            if (count > 0) copy.MsgPath = RemoveAttachmentsFromFile(copy.MsgPath, folder);
            return copy;
        }

        // The saved .msg carries its attachments; the skill keeps them as separate files, so they come out of the .msg.
        // The file is opened as a stand-alone item (OpenSharedItem), changed in memory and saved under a new name: nothing in the mailbox changes.
        // Returns the path of the stripped copy. Outlook keeps the opened .msg locked for as long as any COM object of it lives (found live:
        // "being used by another process" when the file was replaced), so every object is released and the finalizers run, and the first
        // file is only deleted if that works: the stripped copy is what is stored, so a leftover file is harmless (the temp folder is removed
        // afterwards, and a failure there is only logged).
        private static string RemoveAttachmentsFromFile(string msgPath, string folder)
        {
            string stripped = Path.Combine(folder, "email-stripped.msg");
            var m = Ns.OpenSharedItem(msgPath) as Outlook.MailItem;
            if (m == null) throw new SkillPackageException("bad_file", "Outlook could not reopen the saved email.");
            try
            {
                Outlook.Attachments atts = m.Attachments;
                for (int i = atts.Count; i >= 1; i--)
                {
                    Outlook.Attachment a = atts[i];
                    a.Delete();
                    Marshal.ReleaseComObject(a);
                }
                m.SaveAs(stripped, Outlook.OlSaveAsType.olMSGUnicode);
                Marshal.ReleaseComObject(atts);
            }
            finally
            {
                m.Close(Outlook.OlInspectorClose.olDiscard);
                Marshal.FinalReleaseComObject(m);
            }
            GC.Collect();
            GC.WaitForPendingFinalizers();
            try { File.Delete(msgPath); } catch (Exception ex) { DebugLog.WriteException("save_skill temp msg", ex); }
            return stripped;
        }

        private const int MsgPartMax = 20000;

        // read_skill_file on a skill's .msg: subject, people, dates and the plain-text body, to read. The look (links, colors, fonts) is
        // not in this text: to put the email into a draft the model calls insert_skill_email.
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
                sb.AppendLine().AppendLine().Append("(This is the text only. To put this email into a draft with its links, colors and fonts, call insert_skill_email; edit_current_body's html cannot carry them.)");
                return sb.ToString();
            }
            finally
            {
                m.Close(Outlook.OlInspectorClose.olDiscard);
                Marshal.FinalReleaseComObject(m);
            }
        }

        // insert_skill_email: the saved mail's own HTML goes into a draft through Word's file import, so fonts, colors and links
        // survive (edit_current_body's html is a small tag set with no attributes and cannot). target is the open draft of an
        // email window, or null in the main window, where a new draft is opened. Checked by hand in Outlook 16 on a throwaway
        // compose window (colors, links, signature kept, Ctrl+Z undoes it); the add-in path itself was not run.
        internal static ToolResult InsertSkillEmail(object target, JsonElement input)
        {
            const string tool = "insert_skill_email";
            string full;
            ToolResult bad;
            if (!SkillCatalog.ResolveFile(SkillCatalog.For("OutlookAiAddIn"), input, tool, null, out full, out bad)) return bad;
            if (!full.EndsWith(".msg", StringComparison.OrdinalIgnoreCase)) return new ToolResult { Output = "Only a .msg file of a skill can be inserted.", IsError = true, Summary = tool };

            string html, subject;
            var src = Ns.OpenSharedItem(full) as Outlook.MailItem;
            if (src == null) return new ToolResult { Output = "That file is not an email Outlook can open.", IsError = true, Summary = tool };
            try
            {
                subject = src.Subject ?? "";
                html = src.BodyFormat == Outlook.OlBodyFormat.olFormatHTML && !string.IsNullOrEmpty(src.HTMLBody)
                    ? src.HTMLBody
                    : "<html><body><p>" + WebUtility.HtmlEncode(src.Body ?? "").Replace("\r\n", "<br>").Replace("\n", "<br>") + "</p></body></html>";
            }
            finally
            {
                src.Close(Outlook.OlInspectorClose.olDiscard);
                Marshal.ReleaseComObject(src);
            }

            Outlook.MailItem mail;
            bool created = target == null;
            if (created)
            {
                mail = (Outlook.MailItem)Globals.ThisAddIn.Application.CreateItem(Outlook.OlItemType.olMailItem);
                mail.Display(false);
            }
            else
            {
                mail = target as Outlook.MailItem;
                if (mail == null) return new ToolResult { Output = "This window is not an email.", IsError = true, Summary = tool };
                if (mail.Sent) return new ToolResult { Output = "This is a message that was already sent or received, not a draft; nothing was changed.", IsError = true, Summary = tool };
            }

            string tmp = Path.Combine(Path.GetTempPath(), "opendocs-skill-email-" + Guid.NewGuid().ToString("N") + ".htm");
            try
            {
                File.WriteAllText(tmp, html, new UTF8Encoding(true)); // with a BOM, so Word reads Hebrew as UTF-8
                Word.Document doc = BodyDocument(mail);
                object missing = Type.Missing, no = false;
                Word.UndoRecord undo = null;
                try { undo = doc.Application.UndoRecord; undo.StartCustomRecord("OpenDocs"); }
                catch (Exception ex) { DebugLog.WriteException("insert_skill_email undo record", ex); undo = null; }
                try { doc.Range(0, 0).InsertFile(tmp, ref missing, ref no, ref no, ref no); }
                finally { if (undo != null) try { undo.EndCustomRecord(); } catch (Exception ex) { DebugLog.WriteException("insert_skill_email end record", ex); } }
            }
            finally { try { File.Delete(tmp); } catch (Exception ex) { DebugLog.WriteException("insert_skill_email temp", ex); } }

            if (string.IsNullOrWhiteSpace(mail.Subject) && subject != "") mail.Subject = subject;

            // attach: true also adds the files the skill saved with that email as real attachments of the draft.
            var attached = new System.Collections.Generic.List<string>();
            if (Bool(input, "attach", false))
            {
                string skillName = Str(input, "skill", null);
                var skills = SkillCatalog.For("OutlookAiAddIn");
                Skill sk = skills.FirstOrDefault(s => s.Name == skillName);
                foreach (string rel in sk == null ? new System.Collections.Generic.List<string>() : sk.Files.Where(f => f.StartsWith(SkillEmailTemplate.AttachmentFolder, StringComparison.OrdinalIgnoreCase)).ToList())
                {
                    JsonElement one = JsonDocument.Parse(JsonSerializer.Serialize(new { skill = skillName, path = rel })).RootElement;
                    string afull;
                    ToolResult abad;
                    if (!SkillCatalog.ResolveFile(skills, one, tool, null, out afull, out abad)) continue;
                    mail.Attachments.Add(afull);
                    attached.Add(Path.GetFileName(afull));
                }
            }
            return new ToolResult
            {
                Output = (created ? "Opened a new draft with the saved email in it, as it was formatted." : "Inserted the saved email at the top of this draft, as it was formatted; the signature and anything quoted stay below. The user can undo it with Ctrl+Z in the body.")
                    + " Its subject was \"" + subject + "\"" + (created || string.IsNullOrWhiteSpace(mail.Subject) ? "" : " (the draft's own subject is kept)") + "."
                    + (attached.Count > 0 ? " Attached: " + string.Join(", ", attached) + "." : Bool(input, "attach", false) ? " The skill has no saved attachments to attach." : ""),
                Mutated = true,
                Summary = tool,
            };
        }
    }
}
