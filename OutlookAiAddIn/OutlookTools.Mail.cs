using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.Json;
using OfficeAi.Shared;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAiAddIn
{
    public static partial class OutlookTools
    {
        private const string PrHasAttach = "http://schemas.microsoft.com/mapi/proptag/0x0E1B000B";

        // Fast bulk read via Folder.GetTable - an in-memory rowset, no per-item
        // COM object. Named-property columns plus the has-attachments proptag.
        private static ToolResult ListEmails(JsonElement input)
        {
            string folderName = Str(input, "folder", "inbox");
            int limit = Math.Max(1, Int(input, "limit", 20));
            bool unreadOnly = Bool(input, "unread_only", false);

            Outlook.Folder folder = ResolveFolder(folderName);
            Outlook.Table table = unreadOnly
                ? folder.GetTable("[UnRead] = true", Outlook.OlTableContents.olUserItems)
                : folder.GetTable(Type.Missing, Outlook.OlTableContents.olUserItems);

            table.Columns.RemoveAll();
            table.Columns.Add("EntryID");
            table.Columns.Add("Subject");
            table.Columns.Add("ReceivedTime");
            table.Columns.Add("SenderName");
            table.Columns.Add("UnRead");
            table.Columns.Add("MessageClass");
            table.Columns.Add(PrHasAttach);
            table.Sort("ReceivedTime", true);

            var sb = new StringBuilder();
            int n = 0;
            while (!table.EndOfTable && n < limit)
            {
                Outlook.Row row = table.GetNextRow();
                string cls = Convert.ToString(row["MessageClass"], CultureInfo.InvariantCulture) ?? "";
                if (!cls.StartsWith("IPM.Note", StringComparison.OrdinalIgnoreCase) &&
                    !cls.StartsWith("IPM.Schedule.Meeting", StringComparison.OrdinalIgnoreCase)) continue; // invitations, responses, cancellations

                n++;
                string received = "";
                try { received = Iso(Convert.ToDateTime(row["ReceivedTime"], CultureInfo.InvariantCulture)); } catch { }
                bool unread = false;
                try { unread = Convert.ToBoolean(row["UnRead"]); } catch { }
                bool hasAtt = false;
                try { hasAtt = Convert.ToBoolean(row[PrHasAttach]); } catch { }

                sb.AppendLine("- message_id: " + Convert.ToString(row["EntryID"], CultureInfo.InvariantCulture));
                sb.AppendLine("  subject: " + (Convert.ToString(row["Subject"], CultureInfo.InvariantCulture) ?? ""));
                sb.AppendLine("  from: " + (Convert.ToString(row["SenderName"], CultureInfo.InvariantCulture) ?? ""));
                sb.AppendLine("  type: " + (IsMeetingRequest(cls) ? MeetingTypeNote : "email"));
                sb.AppendLine("  received: " + received + "  unread: " + unread + "  has_attachments: " + hasAtt);
            }

            if (n == 0) return new ToolResult { Output = "No messages in " + folder.Name + (unreadOnly ? " (unread only)" : "") + " (searched only this folder). Nothing was found: do not describe any message.", Summary = "search_emails" };
            return new ToolResult { Output = "Folder: " + folder.Name + "\n" + sb + SearchResultNote.Suffix(n, limit, false), Summary = "search_emails" };
        }

        private static ToolResult GetEmail(JsonElement input)
        {
            string id = ReqStr(input, "message_id");
            string folderName = Str(input, "folder", null);
            string storeId = folderName != null ? ResolveFolder(folderName).StoreID : null;

            dynamic mail = MailOrMeeting(id, storeId);
            if (mail == null) return new ToolResult { Output = "That message_id does not resolve to a mail item.", IsError = true, Summary = "get_email" };

            var to = new List<string>();
            var cc = new List<string>();
            foreach (Outlook.Recipient r in mail.Recipients)
            {
                string label = r.Name;
                string addr = SmtpOf(r.AddressEntry);
                string entry = string.IsNullOrEmpty(addr) ? label : label + " <" + addr + ">";
                if (r.Type == (int)Outlook.OlMailRecipientType.olCC) cc.Add(entry);
                else if (r.Type == (int)Outlook.OlMailRecipientType.olTo) to.Add(entry);
            }

            var sb = new StringBuilder();
            sb.AppendLine("subject: " + (mail.Subject ?? ""));
            string fromAddr = "";
            try { fromAddr = SmtpOf(mail.Sender); } catch { }
            if (string.IsNullOrEmpty(fromAddr)) fromAddr = mail.SenderEmailAddress ?? "";
            sb.AppendLine("from: " + (mail.SenderName ?? "") + " <" + fromAddr + ">");
            sb.AppendLine("to: " + string.Join("; ", to));
            if (cc.Count > 0) sb.AppendLine("cc: " + string.Join("; ", cc));
            try { sb.AppendLine("received: " + Iso(mail.ReceivedTime)); } catch { }
            sb.AppendLine("conversation_id: " + (mail.ConversationID ?? ""));
            sb.AppendLine("conversation_topic: " + (mail.ConversationTopic ?? ""));
            sb.AppendLine("importance: " + mail.Importance);
            sb.AppendLine("unread: " + mail.UnRead);

            // A meeting invitation: add the event's when / where / who from its calendar item, so one call tells the
            // whole story (the body below is the invitation text).
            if (mail is Outlook.MeetingItem && IsMeetingRequest((string)mail.MessageClass))
            {
                try
                {
                    Outlook.AppointmentItem appt = mail.GetAssociatedAppointment(false);
                    if (appt != null)
                    {
                        sb.AppendLine("type: meeting");
                        AppendEventDetails(sb, appt);
                    }
                }
                catch (Exception ex) { DebugLog.WriteException("GetEmail associated appointment", ex); }
            }

            int attCount = mail.Attachments != null ? mail.Attachments.Count : 0;
            if (attCount > 0)
            {
                sb.AppendLine("attachments:");
                for (int i = 1; i <= attCount; i++)
                {
                    Outlook.Attachment a = mail.Attachments[i];
                    sb.AppendLine("  - index: " + a.Index + "  name: " + (a.FileName ?? a.DisplayName ?? "") +
                                  "  type: " + AttachmentTypeName(a.Type) + "  size: " + a.Size);
                }
            }

            sb.AppendLine();
            sb.AppendLine("body:");
            sb.Append(Truncate(mail.Body ?? "", 40000));
            return new ToolResult { Output = sb.ToString(), Summary = "get_email" };
        }

        // A meeting invitation in the Inbox is a MeetingItem; it has the same UnRead / Importance / Display / Save
        // members as a MailItem, so open_email, mark_email_read and flag_email_important take either.
        // Only a meeting request is labelled "meeting" (and can be answered with respond_meeting); responses and
        // cancellations are listed like ordinary mail.
        private static bool IsMeetingRequest(string messageClass)
        {
            return messageClass != null && messageClass.StartsWith("IPM.Schedule.Meeting.Request", StringComparison.OrdinalIgnoreCase);
        }

        private static dynamic MailOrMeeting(string id, string storeId)
        {
            object item = ItemById(id, storeId);
            return item is Outlook.MailItem || item is Outlook.MeetingItem ? item : null;
        }

        private static ToolResult OpenEmail(JsonElement input)
        {
            string id = ReqStr(input, "message_id");
            dynamic mail = MailOrMeeting(id, StoreOf(input));
            if (mail == null) return new ToolResult { Output = "message_id does not resolve to a mail item.", IsError = true, Summary = "open_email" };

            // Display() marks the item read as a side effect, but this tool is
            // classified read-only (AlwaysAllowedTools) - restore the original
            // UnRead state immediately after. See OutlookTools.Mail.cs.md for
            // why that's preferred over reclassifying the tool instead.
            bool wasUnread = mail.UnRead;
            mail.Display(false);
            if (wasUnread)
            {
                mail.UnRead = true;
                mail.Save();
            }
            return new ToolResult { Output = "Opened \"" + (mail.Subject ?? "") + "\" in Outlook.", Summary = "open_email" };
        }

        internal static string AttachmentTypeName(Outlook.OlAttachmentType t)
        {
            switch (t)
            {
                case Outlook.OlAttachmentType.olByValue: return "byValue";
                case Outlook.OlAttachmentType.olByReference: return "reference";
                case Outlook.OlAttachmentType.olEmbeddeditem: return "embeddedItem";
                case Outlook.OlAttachmentType.olOLE: return "ole";
                default: return t.ToString();
            }
        }

        private static ToolResult MarkEmail(string mbxKey, JsonElement input, bool unread)
        {
            string id = ReqStr(input, "message_id");
            dynamic mail = MailOrMeeting(id, StoreOf(input));
            if (mail == null) return new ToolResult { Output = "message_id does not resolve to a mail item.", IsError = true, Summary = "mark_email" };
            string[] props = { "UnRead" };
            object[] before = ReadProps(mail, props);
            mail.UnRead = unread;
            mail.Save();
            string toolName = "mark_email_read";
            string undoLabel = unread ? "mark_email_read (as unread)" : "mark_email_read";
            RecordSnapshot(mbxKey, undoLabel, mail, mail.Subject ?? "", props, before);
            return new ToolResult { Output = (unread ? "Marked unread: " : "Marked read: ") + (mail.Subject ?? ""), Mutated = true, Summary = toolName };
        }

        private static ToolResult FlagEmailImportant(string mbxKey, JsonElement input)
        {
            string id = ReqStr(input, "message_id");
            bool important = Bool(input, "important", true);
            dynamic mail = MailOrMeeting(id, StoreOf(input));
            if (mail == null) return new ToolResult { Output = "message_id does not resolve to a mail item.", IsError = true, Summary = "flag_email_important" };
            string[] props = { "Importance" };
            object[] before = ReadProps(mail, props);
            mail.Importance = important ? Outlook.OlImportance.olImportanceHigh : Outlook.OlImportance.olImportanceNormal;
            mail.Save();
            RecordSnapshot(mbxKey, "flag_email_important", mail, mail.Subject ?? "", props, before);
            return new ToolResult { Output = (important ? "High importance: " : "Normal importance: ") + (mail.Subject ?? ""), Mutated = true, Summary = "flag_email_important" };
        }

        private static ToolResult MoveEmail(string mbxKey, JsonElement input)
        {
            string id = ReqStr(input, "message_id");
            string dest = ReqStr(input, "destination");
            Outlook.Folder target = ResolveFolder(dest);

            object item = ItemById(id, StoreOf(input));
            dynamic d = item;
            string oldSubject = "";
            try { oldSubject = d.Subject; } catch { }

            // Captured BEFORE the move - the folder undo moves it back to, and
            // the id earlier undo entries know this item by.
            Outlook.Folder sourceFolder = null;
            try { sourceFolder = (Outlook.Folder)d.Parent; } catch { }
            string oldId = id;
            try { oldId = d.EntryID; } catch { }

            dynamic moved = d.Move(target);
            string newId = "";
            try { newId = moved.EntryID; } catch { }

            if (sourceFolder != null && newId.Length > 0)
                RecordMove(mbxKey, "move_email", "message_id", oldSubject, oldId, newId, sourceFolder, target);
            else
                RecordIrreversible(mbxKey, "move_email of \"" + oldSubject + "\", original folder unknown");

            return new ToolResult
            {
                Output = "Moved \"" + oldSubject + "\" to " + target.Name + ".\nmessage_id: " + newId + "\nold_message_id: " + id,
                Mutated = true,
                Summary = "move_email",
            };
        }

        // True when folder is `root` or one of its subfolders; false when folder is unknown (a top-level folder's Parent is the store, not a Folder).
        private static bool IsInFolderTree(Outlook.Folder folder, Outlook.Folder root)
        {
            try
            {
                object cur = folder;
                for (int i = 0; i < 32 && cur is Outlook.Folder f; i++)
                {
                    if (f.EntryID == root.EntryID) return true;
                    cur = f.Parent;
                }
            }
            catch { }
            return false;
        }

        // Null when the item is already in Deleted Items; shared by DeleteEmail and the card's preview.
        private static string PermanentLocationRefusal(string subject, Outlook.Folder sourceFolder, Outlook.Folder deleted)
        {
            return IsInFolderTree(sourceFolder, deleted) ? null
                : "Blocked: \"" + subject + "\" is not in Deleted Items, so it cannot be deleted permanently. Call delete_email without permanent to move it to Deleted Items first, then use the message_id from that result for the permanent delete (the move changes the id). Ask the user before deleting it permanently.";
        }

        private static ToolResult DeleteEmail(string mbxKey, JsonElement input)
        {
            string id = ReqStr(input, "message_id");
            bool permanent = Bool(input, "permanent", false);

            object item = ItemById(id, StoreOf(input));
            dynamic d = item;
            string subject = "";
            try { subject = d.Subject; } catch { }
            Outlook.Folder sourceFolder = null;
            try { sourceFolder = (Outlook.Folder)d.Parent; } catch { }
            string oldId = id;
            try { oldId = d.EntryID; } catch { }

            Outlook.Folder deleted = sourceFolder != null
                ? (Outlook.Folder)sourceFolder.Store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderDeletedItems)
                : (Outlook.Folder)Ns.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderDeletedItems);
            if (permanent)
            {
                // A hard delete is always a second call, after the move result shows the subject. See OutlookTools.cs.md.
                string refusal = PermanentLocationRefusal(subject, sourceFolder, deleted);
                if (refusal != null)
                    return new ToolResult { Output = refusal, IsError = true, Summary = "delete_email" };
                try { d.Delete(); }
                catch (Exception ex)
                {
                    DebugLog.WriteException("DeleteEmail permanent", ex);
                    return new ToolResult { Output = "Could not permanently delete \"" + subject + "\" - it is still in Deleted Items.", IsError = true, Summary = "delete_email" };
                }
                RecordIrreversible(mbxKey, "permanent delete_email of \"" + subject + "\"");
                return new ToolResult { Output = "Permanently deleted \"" + subject + "\" (removed from Deleted Items; may still be server-recoverable).", Mutated = true, Summary = "delete_email" };
            }
            dynamic moved = d.Move(deleted);
            string newId = "";
            try { newId = moved.EntryID; } catch { }
            if (sourceFolder != null && newId.Length > 0)
                RecordMove(mbxKey, "delete_email", "message_id", subject, oldId, newId, sourceFolder, deleted);
            else
                RecordIrreversible(mbxKey, "delete_email of \"" + subject + "\", original folder unknown");
            return new ToolResult { Output = "Moved \"" + subject + "\" to Deleted Items.\nmessage_id: " + newId, Mutated = true, Summary = "delete_email" };
        }

        internal static string StoreOf(JsonElement input)
        {
            string folderName = Str(input, "folder", null);
            return folderName != null ? ResolveFolder(folderName).StoreID : null;
        }
    }
}
