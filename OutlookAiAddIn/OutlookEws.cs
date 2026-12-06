using System;
using System.Collections.Generic;
using System.Net;
using System.Threading.Tasks;
using Ews = Microsoft.Exchange.WebServices.Data;
using OfficeAi.Shared;

namespace OutlookAiAddIn
{
    // The non-COM calls in the Outlook add-in - the raw EWS wire layer.
    // Tool-facing orchestration (which account/endpoint to use, turning a
    // result into a ToolResult) lives in OutlookTools.Ews.cs, not here; this
    // file only wraps the EWS Managed API. Auth is UseDefaultCredentials
    // (Windows Integrated Auth), on-prem Exchange only. No `using
    // Microsoft.Office.Interop.Outlook` here - see OutlookEws.cs.md for why
    // and for the fuller rationale behind this file's two operations.
    internal static class OutlookEws
    {
        // Resolved once per process. Written on the UI thread after the first
        // successful discovery (the agent loop runs tool calls sequentially, so
        // there is never a concurrent writer).
        internal static Uri CachedUrl { get; set; }

        // Autodiscover fallback for when Account.AutoDiscoverXml was empty or unparseable.
        public static Task<Uri> DiscoverUrlAsync(string smtp)
        {
            return ExchangeContacts.DiscoverUrlAsync(smtp);
        }

        public static Task<IReadOnlyList<ContactMatch>> ResolveNamesAsync(Uri url, string query)
        {
            return ExchangeContacts.ResolveNamesAsync(url, query); // shared with Word/Excel/PowerPoint
        }

        internal struct GroupExpansion
        {
            public IReadOnlyList<ContactMatch> Members;
            public bool Complete; // false when the server says it returned only part of the list
        }

        // ExpandGroup (EWS ExpandDL): ONE level of a distribution group's members; a member that is itself a group comes
        // back flagged IsGroup and is not expanded. Off the UI thread. Does not work for dynamic distribution groups.
        public static Task<GroupExpansion> ExpandGroupAsync(Uri url, string groupAddress)
        {
            return Task.Run(() =>
            {
                Ews.ExpandGroupResults res = ExchangeContacts.NewService(url).ExpandGroup(new Ews.EmailAddress(groupAddress));
                var members = new List<ContactMatch>();
                foreach (Ews.EmailAddress m in res.Members)
                {
                    if (string.IsNullOrEmpty(m.Address) && string.IsNullOrEmpty(m.Name)) continue;
                    members.Add(new ContactMatch
                    {
                        DisplayName = m.Name,
                        Email = !string.IsNullOrEmpty(m.Address) && m.Address.Contains("@") ? m.Address : null,
                        IsGroup = m.MailboxType == Ews.MailboxType.PublicGroup,
                    });
                }
                return new GroupExpansion { Members = members, Complete = res.IncludesAllMembers };
            });
        }

        internal struct WorkWeekInfo
        {
            public HashSet<DayOfWeek> Days;
            public double StartHour;
            public double EndHour;
        }

        // GetUserAvailability's WorkingHours is EWS's documented, server-side
        // source for a mailbox's configured work days/hours. No COM
        // equivalent exists for this (confirmed via reflection) - see
        // OutlookEws.cs.md.
        public static Task<WorkWeekInfo?> GetWorkingHoursAsync(Uri url, string smtp)
        {
            return Task.Run(() => GetWorkingHours(url, smtp));
        }

        private static WorkWeekInfo? GetWorkingHours(Uri url, string smtp)
        {
            Ews.ExchangeService svc = ExchangeContacts.NewService(url);
            var window = new Ews.TimeWindow(DateTime.Today, DateTime.Today.AddDays(7));
            Ews.GetUserAvailabilityResults results;
            try
            {
                results = svc.GetUserAvailability(
                    new[] { new Ews.AttendeeInfo(smtp) },
                    window,
                    Ews.AvailabilityData.FreeBusy);
            }
            catch (Ews.ServiceResponseException)
            {
                return null;
            }

            foreach (Ews.AttendeeAvailability a in results.AttendeesAvailability)
            {
                if (a.WorkingHours == null) continue;
                var days = new HashSet<DayOfWeek>();
                foreach (Ews.DayOfTheWeek d in a.WorkingHours.DaysOfTheWeek)
                {
                    switch (d)
                    {
                        case Ews.DayOfTheWeek.Sunday: days.Add(DayOfWeek.Sunday); break;
                        case Ews.DayOfTheWeek.Monday: days.Add(DayOfWeek.Monday); break;
                        case Ews.DayOfTheWeek.Tuesday: days.Add(DayOfWeek.Tuesday); break;
                        case Ews.DayOfTheWeek.Wednesday: days.Add(DayOfWeek.Wednesday); break;
                        case Ews.DayOfTheWeek.Thursday: days.Add(DayOfWeek.Thursday); break;
                        case Ews.DayOfTheWeek.Friday: days.Add(DayOfWeek.Friday); break;
                        case Ews.DayOfTheWeek.Saturday: days.Add(DayOfWeek.Saturday); break;
                        // Day/Weekday/WeekendDay are input-only aggregate
                        // values per the enum's own shape (confirmed via
                        // reflection) - never expected back from the server,
                        // so deliberately not expanded here.
                    }
                }
                if (days.Count == 0) continue;
                return new WorkWeekInfo
                {
                    Days = days,
                    // Kept as fractional hours, not truncated to an int: a
                    // mailbox configured for e.g. 08:30-17:30 would otherwise
                    // silently become 08:00-17:00 (offering a slot before the
                    // real start, and dropping the valid 17:00-17:30 slot).
                    StartHour = a.WorkingHours.StartTime.TotalHours,
                    EndHour = a.WorkingHours.EndTime.TotalHours,
                };
            }
            return null;
        }

        // list_events' shared-calendar path: EWS CalendarView expands recurring
        // appointments server-side within [start, end), off the UI thread.
        // Replaces a COM path that froze Outlook (confirmed live) - see
        // OutlookEws.cs.md.
        public static Task<IReadOnlyList<SharedCalendarEventRow>> GetSharedCalendarEventsAsync(Uri url, string mailboxSmtp, DateTime start, DateTime end, int limit)
        {
            return Task.Run(() => GetSharedCalendarEvents(url, mailboxSmtp, start, end, limit));
        }

        private static IReadOnlyList<SharedCalendarEventRow> GetSharedCalendarEvents(Uri url, string mailboxSmtp, DateTime start, DateTime end, int limit)
        {
            Ews.ExchangeService svc = ExchangeContacts.NewService(url);
            var folderId = new Ews.FolderId(Ews.WellKnownFolderName.Calendar, new Ews.Mailbox(mailboxSmtp));
            var view = new Ews.CalendarView(start, end, Math.Max(1, limit));
            view.PropertySet = new Ews.PropertySet(
                Ews.BasePropertySet.IdOnly,
                Ews.ItemSchema.Subject,
                Ews.AppointmentSchema.Start,
                Ews.AppointmentSchema.End,
                Ews.AppointmentSchema.Location,
                Ews.AppointmentSchema.Organizer,
                Ews.AppointmentSchema.IsAllDayEvent,
                Ews.AppointmentSchema.AppointmentType,
                Ews.AppointmentSchema.MyResponseType,
                Ews.AppointmentSchema.IsMeeting,
                Ews.AppointmentSchema.IsCancelled);

            Ews.FindItemsResults<Ews.Appointment> found = svc.FindAppointments(folderId, view);

            var results = new List<SharedCalendarEventRow>();
            // A ConvertId timeout means the connection is broken for the rest of
            // this call too - stop calling ConvertId entirely rather than let
            // every remaining item pay its own full timeout. See OutlookEws.cs.md
            // for the cost that avoids. A non-timeout failure is per-item only.
            bool convertIdBroken = false;
            foreach (Ews.Appointment appt in found.Items)
            {
                string entryId = null;
                if (!convertIdBroken)
                {
                    try
                    {
                        entryId = ConvertToEntryId(svc, appt, mailboxSmtp);
                    }
                    catch (Exception ex) when (IsTimeout(ex))
                    {
                        DebugLog.WriteException("GetSharedCalendarEvents ConvertId timeout - aborting further ConvertId calls", ex);
                        convertIdBroken = true;
                        entryId = null;
                    }
                }
                Ews.AppointmentType apptType = TryGetAppointmentType(appt);
                results.Add(new SharedCalendarEventRow
                {
                    EntryId = entryId,
                    Subject = appt.Subject,
                    // Normalized to Unspecified (from EWS's Local) so the shape
                    // printed by "o" formatting (no timezone offset) matches the
                    // COM own-calendar path's DateTime.Kind exactly.
                    Start = DateTime.SpecifyKind(appt.Start, DateTimeKind.Unspecified),
                    End = DateTime.SpecifyKind(appt.End, DateTimeKind.Unspecified),
                    Location = appt.Location,
                    Organizer = TryGetOrganizerLabel(appt),
                    AllDay = TryGetBool(appt, Ews.AppointmentSchema.IsAllDayEvent, false),
                    Recurring = apptType == Ews.AppointmentType.RecurringMaster ||
                                apptType == Ews.AppointmentType.Occurrence ||
                                apptType == Ews.AppointmentType.Exception,
                    ResponseStatus = TryGetResponseType(appt).ToString(),
                    MeetingStatus = TryGetBool(appt, Ews.AppointmentSchema.IsCancelled, false) ? "Cancelled"
                                    : (TryGetBool(appt, Ews.AppointmentSchema.IsMeeting, false) ? "Meeting" : "NonMeeting"),
                });
            }
            return results;
        }

        // Some PropertySet-requested properties aren't reliably populated by every
        // Exchange server for every item type from CalendarView (confirmed live -
        // see OutlookEws.cs.md). These TryGet* helpers wrap EWS's documented
        // safe-read (TryGetProperty) so a missing property degrades to a sensible
        // default instead of crashing list_events.
        private static bool TryGetBool(Ews.Appointment appt, Ews.PropertyDefinition prop, bool fallback)
        {
            object value;
            if (appt.TryGetProperty(prop, out value) && value is bool) return (bool)value;
            return fallback;
        }

        private static Ews.MeetingResponseType TryGetResponseType(Ews.Appointment appt)
        {
            object value;
            if (appt.TryGetProperty(Ews.AppointmentSchema.MyResponseType, out value) && value is Ews.MeetingResponseType)
                return (Ews.MeetingResponseType)value;
            return Ews.MeetingResponseType.Unknown;
        }

        private static Ews.AppointmentType TryGetAppointmentType(Ews.Appointment appt)
        {
            object value;
            if (appt.TryGetProperty(Ews.AppointmentSchema.AppointmentType, out value) && value is Ews.AppointmentType)
                return (Ews.AppointmentType)value;
            return Ews.AppointmentType.Single;
        }

        private static string TryGetOrganizerLabel(Ews.Appointment appt)
        {
            object value;
            if (appt.TryGetProperty(Ews.AppointmentSchema.Organizer, out value) && value is Ews.EmailAddress)
            {
                Ews.EmailAddress organizer = (Ews.EmailAddress)value;
                return organizer.Name ?? organizer.Address ?? "";
            }
            return "";
        }

        // Converts this item's EWS id to the classic Outlook/MAPI EntryID format
        // so it stays resolvable via the existing Ns.GetItemFromID path every
        // read/write tool uses. Non-timeout failure degrades to an empty
        // event_id rather than dropping the event; a timeout is deliberately
        // NOT caught here - it must propagate to the caller's loop. See
        // OutlookEws.cs.md for the full reasoning.
        private static string ConvertToEntryId(Ews.ExchangeService svc, Ews.Appointment appt, string mailboxSmtp)
        {
            try
            {
                // HexEntryId, not EntryId: EntryId returns a base64-encoded
                // PR_ENTRYID, but Outlook.AppointmentItem.EntryID / Namespace.
                // GetItemFromID (which every ItemById/get_event/event-edit call in
                // this add-in goes through) expect the hex-encoded form - EWS's
                // own docs call HexEntryId "the format used by Microsoft Outlook".
                var converted = svc.ConvertId(new Ews.AlternateId(Ews.IdFormat.EwsId, appt.Id.UniqueId, mailboxSmtp), Ews.IdFormat.HexEntryId);
                return ((Ews.AlternateId)converted).UniqueId;
            }
            catch (Exception ex) when (!IsTimeout(ex))
            {
                DebugLog.WriteException("GetSharedCalendarEvents ConvertId", ex);
                return null;
            }
        }

        public static bool IsTimeout(Exception ex)
        {
            return ExchangeContacts.IsTimeout(ex);
        }
    }
}
