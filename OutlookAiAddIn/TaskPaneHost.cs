using System;
using System.Collections.Generic;
using System.Text.Json;
using System.Threading.Tasks;
using OfficeAi.Shared;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAiAddIn
{
    public partial class TaskPaneHost : PaneHostBase
    {
        private string _chatId;

        // Same "never dereference COM in the constructor" rule the other hosts
        // document: do NOT touch Application.Session here - it hits the same
        // VSTO-connect timing hazard. PrimarySmtpAddress() runs lazily on the
        // first GetChatId(), by which point the session is settled.
        public TaskPaneHost() : base("OutlookAiAddIn")
        {
        }

        protected override Task<ToolResult> ExecuteTool(string name, JsonElement input)
        {
            return OutlookTools.ExecuteAsync(GetChatId(), name, input);
        }

        // save_skill with emailId (the email's message_id). Only the main window: an email window is never in a mode that can save.
        protected override SkillEmailCopy ReadEmailForSkill(string messageId, string folder)
        {
            return OutlookTools.EmailForSkill(messageId, folder);
        }

        // read_skill_file on a .msg of a skill.
        protected override string DescribeMessageFile(string fullPath)
        {
            return OutlookTools.DescribeMessageFile(fullPath);
        }

        protected override string GetChatId()
        {
            // Per-mailbox: one rolling chat keyed by the primary SMTP address.
            // No file-path / provisional-id / Migrate lifecycle - a mailbox has
            // a stable identity from the first call, so the id is final once set.
            return _chatId ?? (_chatId = MailboxChatId());
        }

        // The main window's chat id, also read by an item window's read_main_chat.
        internal static string MailboxChatId()
        {
            return "mbx-" + ChatStore.ChatIdForKey(PrimarySmtpAddress() ?? "");
        }

        protected override void SetEditingMode(EditingMode mode)
        {
            OutlookTools.SetMode(GetChatId(), mode);
        }

        protected override int GetOfficeUiLanguageId()
        {
            return Globals.ThisAddIn.GetOfficeUiLanguageId();
        }

        protected override Task<string> GetPromptContextAsync()
        {
            return MailboxPromptContextAsync();
        }

        // What the model's prompt says about this mailbox: who the user is, then the work week (the same Exchange
        // lookup find_meeting_slots uses, cached once it succeeds; a failed lookup tells the model to ask rather than
        // assume).
        internal static async Task<string> MailboxPromptContextAsync()
        {
            string identity = UserIdentity();
            OutlookEws.WorkWeekInfo? week = await OutlookTools.ResolveWorkWeekAsync();
            string workWeek = week.HasValue
                ? WorkWeekPrompt.Describe(week.Value.Days, week.Value.StartHour, week.Value.EndHour)
                : WorkWeekPrompt.Unknown();
            return identity == null ? workWeek : identity + "\n\n" + workWeek;
        }

        // The user's display name and every account's address, primary first, so the model knows its own user's
        // address without reading a message sent to them.
        private static string UserIdentity()
        {
            try
            {
                Outlook.NameSpace ns = Globals.ThisAddIn.Application.Session;
                var addresses = new List<string> { PrimarySmtpAddress() };
                foreach (Outlook.Account account in ns.Accounts)
                {
                    try { addresses.Add(account.SmtpAddress); } catch { }
                }
                return UserIdentityPrompt.Describe(ns.CurrentUser?.Name, addresses);
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("UserIdentity", ex);
                return null;
            }
        }

        private static string _smtp;

        private static string PrimarySmtpAddress()
        {
            if (_smtp != null) return _smtp;
            try
            {
                Outlook.NameSpace ns = Globals.ThisAddIn.Application.Session;
                Outlook.AddressEntry ae = ns.CurrentUser.AddressEntry;

                if (ae != null && ae.Type == "EX")
                {
                    Outlook.ExchangeUser eu = ae.GetExchangeUser();
                    if (eu != null && !string.IsNullOrEmpty(eu.PrimarySmtpAddress))
                        return _smtp = eu.PrimarySmtpAddress;
                }
                if (ae != null)
                {
                    try
                    {
                        object v = ae.PropertyAccessor.GetProperty(
                            "http://schemas.microsoft.com/mapi/proptag/0x39FE001E"); // PR_SMTP_ADDRESS
                        string s = v as string;
                        if (!string.IsNullOrEmpty(s)) return _smtp = s;
                    }
                    catch { }
                    if (!string.IsNullOrEmpty(ae.Address) && ae.Address.Contains("@"))
                        return _smtp = ae.Address;
                }
                if (ns.Accounts != null && ns.Accounts.Count > 0)
                {
                    string acc = ns.Accounts[1].SmtpAddress;
                    if (!string.IsNullOrEmpty(acc)) return _smtp = acc;
                }
                return _smtp = ns.CurrentUser.Name;
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("PrimarySmtpAddress", ex);
                return null;
            }
        }

        // Wired from ThisAddIn.cs's per-Explorer SelectionChange sink. Builds the
        // 'selection-changed' bridge payload for the Explorer's currently-
        // selected mail item(s) / conversation - see bootstrap.ts's 'mail'
        // SelectionContext variant.
        public void OnSelectionChanged(Outlook.Selection selection)
        {
            var ids = new List<string>();
            string subject = "";
            string senderName = "";
            string conversationTopic = null;
            string folderName = "";

            try
            {
                Outlook.Explorer active = Globals.ThisAddIn.Application.ActiveExplorer();
                if (active != null && active.CurrentFolder != null) folderName = active.CurrentFolder.Name;
                if (active != null && PostCalendarContext(active, selection)) return;
            }
            catch { }

            try
            {
                int count = selection != null ? selection.Count : 0;
                if (count > 50) count = 50;
                for (int i = 1; i <= count; i++)
                {
                    object item = selection[i];
                    Outlook.MailItem mail = item as Outlook.MailItem;
                    Outlook.MeetingItem meeting = item as Outlook.MeetingItem;
                    if (mail != null)
                    {
                        ids.Add(mail.EntryID);
                        if (ids.Count == 1)
                        {
                            subject = mail.Subject ?? "";
                            senderName = mail.SenderName ?? "";
                            conversationTopic = mail.ConversationTopic;
                        }
                    }
                    else if (meeting != null)
                    {
                        ids.Add(meeting.EntryID);
                        if (ids.Count == 1)
                        {
                            subject = meeting.Subject ?? "";
                            senderName = meeting.SenderName ?? "";
                            conversationTopic = meeting.ConversationTopic;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("OnSelectionChanged", ex);
            }

            string signature = ids.Count > 0 ? "outlook:" + string.Join(",", ids) : "outlook:none";
            PostSelection(new
            {
                kind = "selection-changed",
                app = "outlook",
                hasSelection = ids.Count > 0,
                count = ids.Count,
                entryIds = ids.ToArray(),
                subject,
                senderName,
                folderName,
                conversationTopic,
            }, signature);
        }

        // In a calendar view the context is the selected appointment, else the dates on screen and the visible
        // calendars (issue #87; see TaskPaneHost.cs.md). Returns false when the Explorer is not in a calendar view.
        private bool PostCalendarContext(Outlook.Explorer active, Outlook.Selection selection)
        {
            Outlook.CalendarView view = active.CurrentView as Outlook.CalendarView;
            if (view == null) return false;

            try
            {
                for (int i = 1; selection != null && i <= selection.Count; i++)
                {
                    Outlook.AppointmentItem appt = selection[i] as Outlook.AppointmentItem;
                    if (appt == null) continue;
                    PostSelection(new
                    {
                        kind = "selection-changed",
                        app = "outlook",
                        hasSelection = true,
                        itemKind = "calendarEvent",
                        entryId = appt.EntryID,
                        subject = appt.Subject ?? "",
                        location = appt.Location ?? "",
                        start = appt.Start.ToString("yyyy-MM-dd HH:mm"),
                        end = appt.End.ToString("yyyy-MM-dd HH:mm"),
                        allDay = appt.AllDayEvent,
                    }, "outlook:calendar-event:" + appt.EntryID);
                    return true;
                }

                var days = new List<DateTime>();
                var shown = view.DisplayedDates as System.Collections.IEnumerable;
                if (shown != null) foreach (object d in shown) if (d is DateTime) days.Add((DateTime)d);
                var span = CalendarContext.Span(days);

                // The calendars ticked in the navigation pane; the folder itself when that cannot be read.
                var names = new List<string>();
                try
                {
                    Outlook.CalendarModule mod = active.NavigationPane.Modules.GetNavigationModule(Outlook.OlNavigationModuleType.olModuleCalendar) as Outlook.CalendarModule;
                    if (mod != null)
                        foreach (Outlook.NavigationGroup g in mod.NavigationGroups)
                            foreach (Outlook.NavigationFolder nf in g.NavigationFolders)
                                if (nf.IsSelected) names.Add(nf.DisplayName);
                }
                catch (Exception ex) { DebugLog.WriteException("calendar names", ex); }
                if (names.Count == 0 && active.CurrentFolder != null) names.Add(active.CurrentFolder.Name);

                string first = span.HasValue ? span.Value.First : "";
                string last = span.HasValue ? span.Value.Last : "";
                // The highlighted day: in the month view, which week "this week" means.
                string selectedDate = "";
                try { selectedDate = view.SelectedStartTime.ToString("yyyy-MM-dd"); }
                catch (Exception ex) { DebugLog.WriteException("calendar selected date", ex); }
                PostSelection(new
                {
                    kind = "selection-changed",
                    app = "outlook",
                    hasSelection = true,
                    itemKind = "calendarView",
                    viewMode = view.CalendarViewMode.ToString().Replace("olCalendarView", ""),
                    firstDate = first,
                    lastDate = last,
                    selectedDate,
                    calendars = names.ToArray(),
                }, "outlook:calendar-view:" + first + ":" + last + ":" + selectedDate + ":" + string.Join("|", names));
                return true;
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("PostCalendarContext", ex);
            }
            // Nothing was posted: let the normal path post its own context, so the pane does not keep a stale one.
            return false;
        }
    }
}
