using System;
using System.Collections.Generic;
using System.Text.Json;
using OfficeAi.Shared;
using Outlook = Microsoft.Office.Interop.Outlook;
using Word = Microsoft.Office.Interop.Word;

namespace OutlookAiAddIn
{
    public static partial class OutlookTools
    {
        // Draft-and-display only. These NEVER call .Send() - a native Outlook
        // compose/appointment window is opened for the user to review and send.
        private const string Signature = "\n\n" + BodyInsert.SignatureText;

        private static string SeedSignature(string body)
        {
            // Always signed, also when the model wrote no text of its own.
            if (string.IsNullOrEmpty(body)) return BodyInsert.SignatureText;
            return body + Signature;
        }

        // New message: model text, then the user's default new-message signature, then the OpenDocs line (last, #98).
        private static string NewMailHtml(string body)
        {
            return MailSignature.Combine(MailHtml.ToHtml(body), UserSignatureHtml(false), MailHtml.ToHtml(BodyInsert.SignatureText));
        }

        // A new message whose window carries Outlook's own default signature, for any account type (an Exchange profile
        // keeps its signature settings where UserSignatureHtml does not look; #155). Outlook adds the signature to the open
        // window's editor a moment after Display, and MailItem.HTMLBody does not show it (writing the body would wipe it), so
        // this works in the window's Word editor, as the draft tools do: the model's text goes on top, the OpenDocs line
        // after the signature. False (nothing changed) when no signature appeared in 1.5 seconds or anything fails; the
        // caller then writes the body from the signature file.
        // On IMAP the signature was there at 0 ms. A profile with no signature waits this long for nothing, so it is short;
        // the log line says how long a signature took.
        private const int SignatureWaitMs = 1500;

        private static bool InsertAroundNativeSignature(Outlook.MailItem m, string body)
        {
            try
            {
                m.Display(false);
                Word.Document doc = BodyDocument(m);
                int waited = 0;
                while (!HasSignature(doc) && waited < SignatureWaitMs)
                {
                    System.Windows.Forms.Application.DoEvents();
                    System.Threading.Thread.Sleep(100);
                    waited += 100;
                }
                bool found = HasSignature(doc);
                DebugLog.Write("InsertAroundNativeSignature: " + (found ? "signature in the window after " + waited + " ms" : "no signature after " + waited + " ms, using the signature file"));
                if (!found) return false;
                doc.Range(doc.Content.End - 1, doc.Content.End - 1).InsertAfter("\r" + BodyInsert.SignatureText);
                string file = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "opendocs-" + Guid.NewGuid().ToString("N") + ".htm");
                System.IO.File.WriteAllText(file, "<html><head><meta charset=\"utf-8\"></head><body>" + MailHtml.ToHtml(body) + "</body></html>", new System.Text.UTF8Encoding(true));
                // Every argument given: with only the file name the call inserted nothing (checked on a live Outlook).
                try { doc.Range(0, 0).InsertFile(file, "", false, false, false); }
                finally { try { System.IO.File.Delete(file); } catch { } }
                return true;
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("InsertAroundNativeSignature", ex);
                return false;
            }
        }

        // Outlook's signature bookmark, or any text at all in a message that is still empty.
        private static bool HasSignature(Word.Document doc) => BookmarkStart(doc, "_MailAutoSig") >= 0 || doc.Content.Text.Trim().Length > 0;

        // Reply or forward of a mail: the model's text goes on top. Outlook has already put its own signature into the body
        // (above the quoted original), and the OpenDocs line goes right after it, last (#98); with no such signature the line
        // follows the model text.
        private static string PrependHtml(string body, string existingHtml)
        {
            string existing = existingHtml ?? "";
            string placed = MailSignature.InsertBeforeQuote(existing, MailHtml.ToHtml(BodyInsert.SignatureText));
            if (placed != null) return MailHtml.ToHtml(body) + "<br>" + placed;
            return MailHtml.ToHtml(SeedSignature(body)) + "<br>" + existing;
        }

        // Sets the body of a message the add-in composes. A signature picture given as a file path becomes an embedded (cid)
        // attachment, so the recipient gets the picture and not a link to a file on this computer, and Outlook shows it inline.
        private static void SetHtmlBody(Outlook.MailItem m, string html)
        {
            var images = new List<KeyValuePair<string, string>>();
            string rewritten = MailSignature.EmbedImages(html, images);
            try
            {
                foreach (KeyValuePair<string, string> image in images)
                {
                    Outlook.Attachment att = m.Attachments.Add(image.Value, Outlook.OlAttachmentType.olByValue, Type.Missing, Type.Missing);
                    att.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x3712001F", image.Key); // PR_ATTACH_CONTENT_ID
                    att.PropertyAccessor.SetProperty("http://schemas.microsoft.com/mapi/proptag/0x7FFE000B", true);       // PR_ATTACHMENT_HIDDEN: inline, not in the list
                }
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("SetHtmlBody images", ex);
                rewritten = html; // the picture stays a link, as it was
            }
            m.HTMLBody = rewritten;
        }

        private static readonly Dictionary<string, Outlook.OlRecurrenceType> RecurrenceTypeMap = new Dictionary<string, Outlook.OlRecurrenceType>
        {
            { "daily", Outlook.OlRecurrenceType.olRecursDaily },
            { "weekly", Outlook.OlRecurrenceType.olRecursWeekly },
            { "monthly", Outlook.OlRecurrenceType.olRecursMonthly },
            { "monthlyNth", Outlook.OlRecurrenceType.olRecursMonthNth },
            { "yearly", Outlook.OlRecurrenceType.olRecursYearly },
            { "yearlyNth", Outlook.OlRecurrenceType.olRecursYearNth },
        };

        private static readonly Dictionary<string, Outlook.OlDaysOfWeek> DayFlagMap = new Dictionary<string, Outlook.OlDaysOfWeek>
        {
            { "sunday", Outlook.OlDaysOfWeek.olSunday },
            { "monday", Outlook.OlDaysOfWeek.olMonday },
            { "tuesday", Outlook.OlDaysOfWeek.olTuesday },
            { "wednesday", Outlook.OlDaysOfWeek.olWednesday },
            { "thursday", Outlook.OlDaysOfWeek.olThursday },
            { "friday", Outlook.OlDaysOfWeek.olFriday },
            { "saturday", Outlook.OlDaysOfWeek.olSaturday },
        };

        // Applies a validated RecurrenceSpec (OfficeAi.Shared) to an
        // AppointmentItem, converting to the Outlook enums/flags
        // OfficeAi.Shared can't reference directly. Called after attendees
        // are set but before .Save()/.Send(). See OutlookTools.Compose.cs.md
        // for the call-order caveat still worth verifying live.
        private static void ApplyRecurrence(Outlook.AppointmentItem a, RecurrenceSpec spec)
        {
            Outlook.RecurrencePattern pattern = a.GetRecurrencePattern();
            pattern.RecurrenceType = RecurrenceTypeMap[spec.Type];
            pattern.Interval = spec.Interval;

            // Only write the fields the chosen recurrence type actually uses -
            // Parse() doesn't reject irrelevant extras (e.g. day_of_month with
            // type "weekly"), so skip anything Outlook may not expect for the
            // active RecurrenceType.
            bool usesDaysOfWeek = spec.Type == "weekly" || spec.Type == "monthlyNth" || spec.Type == "yearlyNth";
            bool usesDayOfMonth = spec.Type == "monthly" || spec.Type == "yearly";
            bool usesInstance = spec.Type == "monthlyNth" || spec.Type == "yearlyNth";
            bool usesMonthOfYear = spec.Type == "yearly" || spec.Type == "yearlyNth";

            if (usesDaysOfWeek && spec.DaysOfWeek != null)
            {
                Outlook.OlDaysOfWeek mask = 0;
                foreach (string d in spec.DaysOfWeek) mask |= DayFlagMap[d];
                pattern.DayOfWeekMask = mask;
            }
            if (usesDayOfMonth && spec.DayOfMonth.HasValue) pattern.DayOfMonth = spec.DayOfMonth.Value;
            if (usesInstance && spec.Instance.HasValue) pattern.Instance = spec.Instance.Value;
            if (usesMonthOfYear && spec.MonthOfYear.HasValue) pattern.MonthOfYear = spec.MonthOfYear.Value;

            if (spec.Count.HasValue) pattern.Occurrences = spec.Count.Value;
            else if (spec.Until.HasValue) pattern.PatternEndDate = spec.Until.Value;
            else pattern.NoEndDate = true;
        }

        // Reads and validates the optional "recurrence" object from
        // draft_event/send_event's input. Returns null (with error left
        // null) when the field is omitted entirely; returns a populated
        // RecurrenceSpec on success; returns null with error set to a
        // model-facing IsError message on any validation failure.
        private static RecurrenceSpec ReadRecurrence(JsonElement input, DateTime start, out string error)
        {
            error = null;
            JsonElement rec;
            if (input.ValueKind != JsonValueKind.Object || !input.TryGetProperty("recurrence", out rec) || rec.ValueKind == JsonValueKind.Null)
                return null;
            if (rec.ValueKind != JsonValueKind.Object)
            {
                error = "recurrence must be an object, e.g. {\"type\": \"weekly\"}.";
                return null;
            }

            string type = Str(rec, "type", null);
            int interval = Int(rec, "interval", 1);
            string[] days = StrArray(rec, "days_of_week");
            if (days != null && days.Length == 0) days = null;
            int? dayOfMonth = OptInt(rec, "day_of_month");
            int? instance = OptInt(rec, "instance");
            int? monthOfYear = OptInt(rec, "month_of_year");
            int? count = OptInt(rec, "count");
            DateTime? until = DateArg(rec, "until");

            if (until.HasValue && until.Value.Date < start.Date)
            {
                error = "recurrence.until (" + Iso(until.Value) + ") must be on or after start (" + Iso(start) + ").";
                return null;
            }

            // Fill in defaults from the event's own start date for whatever
            // the chosen type needs but the caller omitted; never overrides a
            // value the caller did provide. See OutlookTools.Compose.cs.md
            // for why (including the empty-array handling above).
            string startDay = start.DayOfWeek.ToString().ToLowerInvariant();
            switch (type)
            {
                case "weekly":
                    if (days == null) days = new[] { startDay };
                    break;
                case "monthly":
                    if (!dayOfMonth.HasValue) dayOfMonth = start.Day;
                    break;
                case "monthlyNth":
                    if (days == null) days = new[] { startDay };
                    if (!instance.HasValue) instance = RecurrenceValidator.NthWeekdayOfMonth(start.Day, DateTime.DaysInMonth(start.Year, start.Month));
                    break;
                case "yearly":
                    if (!dayOfMonth.HasValue) dayOfMonth = start.Day;
                    if (!monthOfYear.HasValue) monthOfYear = start.Month;
                    break;
                case "yearlyNth":
                    if (days == null) days = new[] { startDay };
                    if (!instance.HasValue) instance = RecurrenceValidator.NthWeekdayOfMonth(start.Day, DateTime.DaysInMonth(start.Year, start.Month));
                    if (!monthOfYear.HasValue) monthOfYear = start.Month;
                    break;
                    // "daily" needs none of these; an unrecognized type falls
                    // through unchanged to RecurrenceValidator.Parse's own
                    // "not valid" error.
            }

            return RecurrenceValidator.Parse(type, interval, days, dayOfMonth, instance, monthOfYear, count, until, out error);
        }

        // One compose path for draft_email (opens a window, the user reviews and
        // sends) and send_email (sends immediately, Full autonomy only).
        // action picks a new email, reply, reply-all or forward. Reply and
        // forward target either an email (message_id) or a calendar meeting
        // (event_id), which goes through the meeting's invitation message -
        // see FindInviteMessage.
        private static ToolResult ComposeEmail(string mbxKey, JsonElement input, bool send)
        {
            string tool = send ? "send_email" : "draft_email";
            string action = Str(input, "action", "new");
            string to = Str(input, "to", "");
            string body = Str(input, "body", "");

            if (action == "new")
            {
                // A message_id/event_id with no action would otherwise start a brand-new email and ignore the target.
                if (MeetingArgs.TargetNeedsAction(action, Str(input, "message_id", null), Str(input, "event_id", null)))
                    return new ToolResult { Output = "message_id/event_id given with action new (or no action): pass action reply, reply_all or forward.", IsError = true, Summary = tool };
                // to is required when sending: there's no compose window for a
                // human to fill it in. See OutlookTools.Compose.cs.md for what
                // an unset recipient risks.
                if (send) to = ReqStr(input, "to");
                string subject = Str(input, "subject", "");
                Outlook.MailItem m = (Outlook.MailItem)App.CreateItem(Outlook.OlItemType.olMailItem);
                if (!string.IsNullOrEmpty(to)) m.To = to;
                m.Subject = subject;
                if (send || !InsertAroundNativeSignature(m, body)) SetHtmlBody(m, NewMailHtml(body));
                return FinishCompose(mbxKey, tool, send, "email", to, subject, () => m.Display(false), () => m.Send());
            }

            if (action != "reply" && action != "reply_all" && action != "forward")
                return new ToolResult { Output = "action must be one of: new, reply, reply_all, forward.", IsError = true, Summary = tool };

            string messageId = Str(input, "message_id", null);
            string eventId = Str(input, "event_id", null);
            if (string.IsNullOrEmpty(messageId)) messageId = null; // an empty placeholder is the same as absent
            if (string.IsNullOrEmpty(eventId)) eventId = null;
            if ((messageId == null) == (eventId == null))
                return new ToolResult { Output = "Pass exactly one of message_id (an email) or event_id (a calendar meeting).", IsError = true, Summary = tool };
            if (send && action == "forward") to = ReqStr(input, "to");

            Outlook.MailItem orig = null;
            Outlook.MeetingItem invite = null;
            string origSubject;
            if (messageId != null)
            {
                object item = ItemById(messageId, StoreOf(input));
                orig = item as Outlook.MailItem;
                // An invitation found by search_emails is a MeetingItem: reply to / forward the invitation itself.
                invite = item as Outlook.MeetingItem;
                if (orig == null && invite == null) return new ToolResult { Output = "message_id does not resolve to a mail item.", IsError = true, Summary = tool };
                origSubject = (orig != null ? orig.Subject : invite.Subject) ?? "";
            }
            else
            {
                object item = ItemById(eventId, Str(input, "store_id", null));
                invite = item as Outlook.MeetingItem; // an invitation id given as event_id: no calendar item needed
                if (invite != null)
                {
                    origSubject = invite.Subject ?? "";
                }
                else
                {
                    Outlook.AppointmentItem appt = ResolveMeetingAppointment(item);
                    if (appt == null) return new ToolResult { Output = "event_id does not resolve to a calendar event.", IsError = true, Summary = tool };
                    invite = FindInviteMessage(appt);
                    // No invitation email (deleted, archived, or you organize the event): build the message from the
                    // event itself, as the UI does from the event window.
                    if (invite == null) return ComposeFromEvent(mbxKey, tool, send, action, appt, to, body);
                    origSubject = appt.Subject ?? "";
                }
            }

            if (action == "forward")
            {
                if (orig != null)
                {
                    Outlook.MailItem fwd = orig.Forward();
                    if (!string.IsNullOrEmpty(to)) fwd.To = to;
                    fwd.HTMLBody = PrependHtml(body, fwd.HTMLBody);
                    return FinishCompose(mbxKey, tool, send, "forward", to, origSubject, () => fwd.Display(false), () => fwd.Send());
                }

                // A meeting forward is a MeetingItem, not a MailItem: recipients
                // go through Recipients, and the cast avoids the Forward/Send/
                // Close method-vs-event name clashes on the MeetingItem type.
                Outlook._MeetingItem mfwd = (Outlook._MeetingItem)((Outlook._MeetingItem)invite).Forward();
                var unresolved = new List<string>();
                foreach (string part in to.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    string addr = part.Trim();
                    int lt = addr.LastIndexOf('<');
                    if (lt >= 0 && addr.EndsWith(">")) addr = addr.Substring(lt + 1, addr.Length - lt - 2).Trim();
                    if (addr.Length == 0) continue;
                    Outlook.Recipient r = mfwd.Recipients.Add(addr);
                    try { r.Resolve(); } catch { }
                    if (!r.Resolved) unresolved.Add(addr);
                }
                if (send && unresolved.Count > 0)
                {
                    mfwd.Close(Outlook.OlInspectorClose.olDiscard);
                    return new ToolResult { Output = "Not sent - couldn't resolve: " + string.Join(", ", unresolved) + ".", IsError = true, Summary = tool };
                }
                try { mfwd.Body = MailSignature.CombineText(body, UserSignatureText(true), BodyInsert.SignatureText) + "\n\n" + mfwd.Body; }
                catch (Exception ex) { DebugLog.WriteException("ComposeEmail meeting forward body", ex); }
                ToolResult fr = FinishCompose(mbxKey, tool, send, "forward", to, origSubject, () => mfwd.Display(false), () => mfwd.Send());
                if (!send) fr.Output += FormatUnresolvedAttendeesNote(unresolved);
                return fr;
            }

            bool all = action == "reply_all";
            Outlook.MailItem reply = orig != null
                ? (all ? orig.ReplyAll() : orig.Reply())
                : (all ? invite.ReplyAll() : invite.Reply());
            reply.HTMLBody = PrependHtml(body, reply.HTMLBody);
            return FinishCompose(mbxKey, tool, send, all ? "reply-all" : "reply", reply.To, origSubject, () => reply.Display(false), () => reply.Send());
        }

        // Reply / reply-all / forward from a calendar event when its invitation email is gone. Forward uses the event's own
        // iCalendar forward; a reply is a new message to the organizer (and, for reply-all, the other attendees) that
        // quotes the event. Replying to an event you organize has no one to answer, so that stays an error.
        private static ToolResult ComposeFromEvent(string mbxKey, string tool, bool send, string action, Outlook.AppointmentItem appt, string to, string body)
        {
            string subject = appt.Subject ?? "";
            if (action == "forward")
            {
                Outlook.MailItem fwd = appt.ForwardAsVcal();
                if (!string.IsNullOrEmpty(to)) fwd.To = to;
                fwd.HTMLBody = PrependHtml(body, fwd.HTMLBody);
                if (send && !fwd.Recipients.ResolveAll())
                {
                    fwd.Close(Outlook.OlInspectorClose.olDiscard);
                    return new ToolResult { Output = "Not sent - couldn't resolve the recipient(s): " + to + ".", IsError = true, Summary = tool };
                }
                return FinishCompose(mbxKey, tool, send, "forward", to, subject, () => fwd.Display(false), () => fwd.Send());
            }

            if (!IsReceivedMeeting(appt)) return new ToolResult { Output = NoInviteError(appt), IsError = true, Summary = tool };

            bool all = action == "reply_all";
            Outlook.MailItem m = (Outlook.MailItem)App.CreateItem(Outlook.OlItemType.olMailItem);
            var addresses = new List<string>();
            try { string org = SmtpOf(appt.GetOrganizer()); if (!string.IsNullOrEmpty(org)) addresses.Add(org); } catch { }
            if (all)
            {
                string me = "";
                try { me = SmtpOf(Ns.CurrentUser.AddressEntry); } catch { }
                foreach (Outlook.Recipient r in appt.Recipients)
                {
                    if (r.Type == (int)Outlook.OlMeetingRecipientType.olResource) continue; // rooms and equipment are not people to write to
                    string a = "";
                    try { a = SmtpOf(r.AddressEntry); } catch { }
                    if (!string.IsNullOrEmpty(a) && !string.Equals(a, me, StringComparison.OrdinalIgnoreCase) && !addresses.Contains(a)) addresses.Add(a);
                }
            }
            if (addresses.Count == 0)
            {
                m.Close(Outlook.OlInspectorClose.olDiscard);
                return new ToolResult { Output = "Couldn't work out who to reply to for \"" + subject + "\" (organizer: " + (appt.Organizer ?? "unknown") + ").", IsError = true, Summary = tool };
            }
            m.To = string.Join("; ", addresses);
            m.Subject = "RE: " + subject;
            string when = ""; try { when = Iso(appt.Start) + " - " + Iso(appt.End); } catch { }
            SetHtmlBody(m, MailSignature.Combine(MailHtml.ToHtml(body), UserSignatureHtml(true), MailHtml.ToHtml(BodyInsert.SignatureText)) + "<br>" +
                     MailHtml.ToHtml("-----Original meeting-----\nSubject: " + subject + "\nWhen: " + when +
                     "\nWhere: " + (appt.Location ?? "") + "\nOrganizer: " + (appt.Organizer ?? "")));
            if (send && !m.Recipients.ResolveAll())
            {
                m.Close(Outlook.OlInspectorClose.olDiscard);
                return new ToolResult { Output = "Not sent - couldn't resolve: " + m.To + ".", IsError = true, Summary = tool };
            }
            return FinishCompose(mbxKey, tool, send, all ? "reply-all" : "reply", m.To, subject, () => m.Display(false), () => m.Send());
        }

        private static ToolResult FinishCompose(string mbxKey, string tool, bool send, string kind, string recipients, string subject, Action display, Action sendIt)
        {
            if (!send)
            {
                display();
                return new ToolResult
                {
                    Output = "Opened " + (kind == "email" ? "a draft" : "a " + kind + " draft") + " in Outlook for the user to review and send.",
                    Summary = tool,
                };
            }
            sendIt();
            RecordIrreversible(mbxKey, tool + " (" + kind + ") to " + recipients);
            return new ToolResult { Output = "Sent " + kind + " to " + recipients + ": \"" + subject + "\".", Mutated = true, Summary = tool };
        }

        private sealed class NewEvent
        {
            public Outlook.AppointmentItem Appt;
            public RecurrenceSpec Recurrence;
            public string Required, Optional;
            public bool IsMeeting;
            public List<string> Unresolved = new List<string>();
        }

        // Builds a new appointment from the arguments: shared by draft_event
        // (action new) and send_event (action new). When it will be sent,
        // start/end are required - there's no review window to catch
        // Outlook's own appointment defaults before a real, immediately-live
        // calendar entry is created. See OutlookTools.Compose.cs.md.
        private static ToolResult? BuildNewEvent(JsonElement input, bool send, string tool, out NewEvent ev)
        {
            ev = null;
            DateTime? start = DateArg(input, "start");
            DateTime? end = DateArg(input, "end");
            if (send)
            {
                if (!start.HasValue) return new ToolResult { Output = "start is required.", IsError = true, Summary = tool };
                if (!end.HasValue) return new ToolResult { Output = "end is required.", IsError = true, Summary = tool };
            }

            JsonElement recField;
            bool hasRecurrenceField = input.ValueKind == JsonValueKind.Object && input.TryGetProperty("recurrence", out recField) && recField.ValueKind != JsonValueKind.Null;

            RecurrenceSpec recurrence = null;
            if (hasRecurrenceField)
            {
                if (!start.HasValue)
                    return new ToolResult { Output = "start is required when recurrence is specified, so defaults (day of week, day of month, etc.) can be derived from it.", IsError = true, Summary = tool };
                string recurrenceError;
                recurrence = ReadRecurrence(input, start.Value, out recurrenceError);
                if (recurrenceError != null) return new ToolResult { Output = recurrenceError, IsError = true, Summary = tool };
            }

            Outlook.AppointmentItem a = (Outlook.AppointmentItem)App.CreateItem(Outlook.OlItemType.olAppointmentItem);
            a.Subject = Str(input, "subject", "");
            a.Location = Str(input, "location", "");
            a.Body = MailSignature.CombineText(Str(input, "body", ""), UserSignatureText(false), BodyInsert.SignatureText);
            if (start.HasValue) a.Start = start.Value;
            if (end.HasValue) a.End = end.Value;

            string req = Str(input, "required_attendees", "");
            string opt = Str(input, "optional_attendees", "");
            bool isMeeting = !string.IsNullOrEmpty(req) || !string.IsNullOrEmpty(opt);
            var unresolved = new List<string>();
            if (isMeeting)
            {
                a.MeetingStatus = Outlook.OlMeetingStatus.olMeeting;
                AddAttendees(a, req, Outlook.OlMeetingRecipientType.olRequired, unresolved);
                AddAttendees(a, opt, Outlook.OlMeetingRecipientType.olOptional, unresolved);
            }
            if (recurrence != null) ApplyRecurrence(a, recurrence);

            ev = new NewEvent { Appt = a, Recurrence = recurrence, Required = req, Optional = opt, IsMeeting = isMeeting, Unresolved = unresolved };
            return null;
        }

        private static ToolResult DraftEvent(JsonElement input)
        {
            NewEvent ev;
            ToolResult? invalid = BuildNewEvent(input, false, "draft_event", out ev);
            if (invalid != null) return invalid.Value;
            ev.Appt.Display(false);
            return new ToolResult
            {
                Output = "Opened an appointment draft in Outlook for the user to review and send." + (ev.Recurrence != null ? " Set to repeat " + ev.Recurrence.Type + ". Note: Outlook won't visually show the recurrence pattern in this review window until you save it once (a known Outlook limitation for brand-new unsaved items) - it applies correctly once saved or sent." : "") + FormatUnresolvedAttendeesNote(ev.Unresolved),
                Summary = "draft_event",
            };
        }

        private static void AddAttendees(Outlook.AppointmentItem a, string csv, Outlook.OlMeetingRecipientType type, List<string> unresolved)
        {
            if (string.IsNullOrEmpty(csv)) return;
            foreach (string part in csv.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
            {
                string addr = part.Trim();
                int lt = addr.LastIndexOf('<');
                if (lt >= 0 && addr.EndsWith(">")) addr = addr.Substring(lt + 1, addr.Length - lt - 2).Trim();
                if (addr.Length == 0) continue;
                Outlook.Recipient r = a.Recipients.Add(addr);
                r.Type = (int)type;
                // Resolve each Recipient individually right here, NOT via the
                // collection-level Recipients.ResolveAll() callers used to
                // rely on - that never reliably resolved anything (confirmed
                // live via COM). See OutlookTools.Compose.cs.md.
                try { r.Resolve(); } catch { }
                // A genuinely unresolvable address still fails silently
                // otherwise - report it back so the caller can flag it as a
                // possible typo (matches find_meeting_slots' own pattern).
                if (!r.Resolved) unresolved.Add(addr);
            }
        }

        // Shared by the new/edit event handlers'
        // result text - see AddAttendees above.
        private static string FormatUnresolvedAttendeesNote(List<string> unresolved)
        {
            return unresolved.Count > 0 ? " Could not resolve: " + string.Join(", ", unresolved) + " - check for typos." : "";
        }

        // Send-and-dispatch, Full-autonomy-only counterparts to the
        // draft/reply/forward/event tools above. Same bodies, but .Send()/
        // .Save() instead of .Display(false) - no native window, no review
        // step. Gated in OutlookTools.cs's ExecuteAsync (SendTierTools),
        // never reachable below Full Autonomy.
        // Non-meeting appointments only .Save() - Outlook has nobody to send
        // them to. A meeting (attendees present) must .Send() instead:
        // .Save() alone would leave it sitting unset on the organizer's
        // calendar with invitees never notified. Both members confirmed via
        // reflection against the referenced Outlook PIA (_AppointmentItem
        // exposes both Send() and Save()) before writing this branch.
        private static ToolResult CreateEvent(string mbxKey, JsonElement input)
        {
            NewEvent ev;
            ToolResult? invalid = BuildNewEvent(input, true, "send_event", out ev);
            if (invalid != null) return invalid.Value;
            Outlook.AppointmentItem a = ev.Appt;
            bool isMeeting = ev.IsMeeting;
            string req = ev.Required, opt = ev.Optional;
            RecurrenceSpec recurrence = ev.Recurrence;
            var unresolvedAttendees = ev.Unresolved;

            if (isMeeting)
            {
                a.Send();
                RecordIrreversible(mbxKey, "send_event (new) invite for \"" + (a.Subject ?? "") + "\"");
                // This confirmation line is the only place the user sees who
                // an irreversible, unreviewed invite went to - do not let an
                // empty req (optional_attendees-only) produce a malformed
                // "to ; alice@example.com." leading separator.
                string attendeeList = string.IsNullOrEmpty(req) ? opt : string.IsNullOrEmpty(opt) ? req : req + "; " + opt;
                return new ToolResult
                {
                    Output = "Created and sent invite: \"" + (a.Subject ?? "") + "\" to " + attendeeList + "." + (recurrence != null ? " Repeats " + recurrence.Type + "." : "") + FormatUnresolvedAttendeesNote(unresolvedAttendees),
                    Mutated = true,
                    Summary = "send_event",
                };
            }

            a.Save();
            RecordCreated(mbxKey, "send_event (new)", "event_id", a, a.Subject ?? "");
            return new ToolResult
            {
                Output = "Created event: \"" + (a.Subject ?? "") + "\"." + (recurrence != null ? " Repeats " + recurrence.Type + "." : ""),
                Mutated = true,
                Summary = "send_event",
            };
        }
    }
}
