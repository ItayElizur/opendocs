using System;
using System.Collections.Generic;
using System.Net;
using System.Text.Json;
using System.Threading.Tasks;
using Microsoft.Win32;
using OfficeAi.Shared;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAiAddIn
{
    // Tool-level orchestration for everything in this add-in that needs
    // Exchange/EWS reachable, separate from the pure-COM tools elsewhere.
    // Low-level EWS wire calls live in OutlookEws.cs; this file resolves
    // which account/endpoint to use and turns a raw EWS result into a
    // ToolResult. On-prem Exchange only - see OutlookTools.Ews.cs.md for
    // the error-vs-fallback posture this file follows throughout.
    public static partial class OutlookTools
    {
        // Resolves a name/email fragment through EWS ResolveName (server-side
        // ANR over Contacts then the GAL), off the UI thread - the object
        // model can't do a multi-result directory search. See
        // OutlookTools.Ews.cs.md for why (includes the prior implementation's
        // failure mode).
        private static async Task<ToolResult> SearchContactsAsync(JsonElement input)
        {
            string query = ReqStr(input, "query");
            int limit = Math.Max(1, Int(input, "limit", 10));

            Uri url;
            try
            {
                url = await ResolveEwsUrlAsync();
            }
            catch (InvalidOperationException ex)
            {
                return Err(ex.Message, "search_contacts");
            }

            // ResolveName, off the UI thread.
            IReadOnlyList<ContactMatch> matches;
            try
            {
                matches = await OutlookEws.ResolveNamesAsync(url, query);
            }
            catch (Exception ex)
            {
                return EwsError(ex, "search_contacts", "contact search");
            }

            // Format (pure, back on the UI thread).
            return new ToolResult
            {
                Output = ContactSearchFormat.Format(matches, query, limit),
                Summary = "search_contacts",
            };
        }

        // The one error text for a failed EWS call, shared by search_contacts and get_group_members. `what` reads as
        // "contact search" / "group lookup".
        private static ToolResult EwsError(Exception ex, string tool, string what)
        {
            string cap = char.ToUpperInvariant(what[0]) + what.Substring(1);
            DebugLog.WriteException(tool + " EWS", ex);
            if (OutlookEws.IsTimeout(ex))
                return Err("The Exchange " + what + " timed out after 15s. Try again, or check your network / VPN connection.", tool);
            if (ex is Microsoft.Exchange.WebServices.Data.ServiceRequestException)
                return Err("Exchange rejected the " + what + ": " + ex.Message +
                           " (Windows authentication to Exchange may have failed - are you on the domain network?)", tool);
            var web = ex as WebException;
            if (web != null)
                return Err(web.Status == WebExceptionStatus.ProtocolError
                    ? "Windows authentication to Exchange failed (are you connected to the domain network / VPN?)."
                    : "Could not reach the Exchange server (" + web.Status + ").", tool);
            return Err(cap + " failed: " + ex.Message, tool);
        }

        // get_group_members: finds the distribution group the name or address means (ResolveName, keeping only groups),
        // then expands it one level with EWS ExpandGroup, off the UI thread. A name that matches several groups is not
        // guessed: the candidates are listed so the model can ask or retry with an address.
        private static async Task<ToolResult> GetGroupMembersAsync(JsonElement input)
        {
            string group = ReqStr(input, "group");
            int limit = Math.Max(1, Int(input, "limit", 50));

            try
            {
                Uri url = await ResolveEwsUrlAsync();
                var groups = new List<ContactMatch>();
                foreach (ContactMatch m in ContactSearchFormat.Dedupe(await OutlookEws.ResolveNamesAsync(url, group), int.MaxValue))
                    if (m.IsGroup && !string.IsNullOrEmpty(m.Email)) groups.Add(m);

                if (groups.Count == 0)
                    return Err("No distribution group matched \"" + group + "\". Use search_contacts to find the group's exact name or address (its line ends with [group]). " +
                               "Personal contact groups and dynamic distribution groups cannot be expanded.", "get_group_members");

                ContactMatch pick = groups[0];
                if (groups.Count > 1)
                {
                    List<ContactMatch> exact = groups.FindAll(g =>
                        string.Equals(g.Email, group.Trim(), StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(g.DisplayName, group.Trim(), StringComparison.OrdinalIgnoreCase));
                    if (exact.Count != 1)
                        return Err("\"" + group + "\" matches several groups; call again with one group's address:\n" +
                                   ContactSearchFormat.Format(groups, group, 20), "get_group_members");
                    pick = exact[0];
                }

                OutlookEws.GroupExpansion exp = await OutlookEws.ExpandGroupAsync(url, pick.Email);
                string label = string.IsNullOrEmpty(pick.DisplayName) ? pick.Email : pick.DisplayName + " <" + pick.Email + ">";
                return new ToolResult { Output = GroupFormat.Members(label, exp.Members, limit, exp.Complete), Summary = "get_group_members" };
            }
            catch (InvalidOperationException ex)
            {
                return Err(ex.Message, "get_group_members");
            }
            catch (Exception ex)
            {
                return EwsError(ex, "get_group_members", "group lookup");
            }
        }

        // Cached once per process (mirrors OutlookEws.CachedUrl's lifetime).
        // _workWeekResolved latches true only on a SUCCESSFUL lookup - see
        // OutlookTools.Ews.cs.md for why a transient failure must not
        // permanently disable it for the rest of the Outlook session.
        private static OutlookEws.WorkWeekInfo? _cachedWorkWeek;
        private static bool _workWeekResolved;

        internal static readonly HashSet<DayOfWeek> FallbackWorkDays = new HashSet<DayOfWeek>
        {
            DayOfWeek.Sunday, DayOfWeek.Monday, DayOfWeek.Tuesday, DayOfWeek.Wednesday, DayOfWeek.Thursday,
        };

        // Best-effort: the real work week/hours come from EWS's
        // GetUserAvailability (no COM equivalent exists). Any failure
        // returns null so find_meeting_slots falls back to a COM-only
        // default instead of failing - unlike search_contacts, EWS here is
        // an enhancement, not the only way to do the job. See
        // OutlookTools.Ews.cs.md.
        internal static async Task<OutlookEws.WorkWeekInfo?> ResolveWorkWeekAsync()
        {
            if (_workWeekResolved) return _cachedWorkWeek;
            try
            {
                Uri url = await ResolveEwsUrlAsync(); // throws on any failure - caught below, not propagated
                string smtp = FindExchangeAccountInfo().smtp;
                OutlookEws.WorkWeekInfo? result = await OutlookEws.GetWorkingHoursAsync(url, smtp);
                if (result.HasValue)
                {
                    // Only a successful lookup is cached/latched - see the
                    // fields' own comment above.
                    _cachedWorkWeek = result;
                    _workWeekResolved = true;
                    return result;
                }
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("ResolveWorkWeekAsync", ex);
            }
            return LocalWorkWeek();
        }

        // Outlook's own Calendar options, kept in the registry: the only source for a profile with no Exchange account
        // (Gmail, IMAP, POP), and a fallback when EWS is unreachable. Read each time, not cached: it is cheap and the
        // user may change it. See OutlookTools.Ews.cs.md.
        private static OutlookEws.WorkWeekInfo? LocalWorkWeek()
        {
            try
            {
                using (RegistryKey key = Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Office\16.0\Outlook\Options\Calendar"))
                {
                    if (!(key?.GetValue("WorkDay") is int mask && key.GetValue("CalDefStart") is int start && key.GetValue("CalDefEnd") is int end)) return null;
                    List<DayOfWeek> days = WorkWeekPrompt.DaysFromOutlookMask(mask);
                    if (days.Count == 0 || start < 0 || end <= start || end > 24 * 60) return null;
                    return new OutlookEws.WorkWeekInfo { Days = new HashSet<DayOfWeek>(days), StartHour = start / 60.0, EndHour = end / 60.0 };
                }
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("LocalWorkWeek", ex);
                return null;
            }
        }

        // Shared by every EWS-dependent tool: resolves the endpoint once
        // (OutlookEws.CachedUrl short-circuits every later call, process-
        // wide). Always throws InvalidOperationException on failure - see
        // OutlookTools.Ews.cs.md for how the two callers use that
        // differently.
        private static async Task<Uri> ResolveEwsUrlAsync()
        {
            Uri url = OutlookEws.CachedUrl;
            if (url != null) return url;

            var info = FindExchangeAccountInfo(); // throws InvalidOperationException itself if no Exchange account
            string parsed = EwsAutodiscoverXml.ParseEwsUrl(info.autodiscoverXml);
            if (!string.IsNullOrEmpty(parsed))
            {
                try { url = new Uri(parsed); }
                catch (UriFormatException) { url = null; }
            }

            if (url == null)
            {
                if (string.IsNullOrEmpty(info.smtp))
                    throw new InvalidOperationException("Could not determine the Exchange EWS endpoint: no autodiscover data and no SMTP address to probe.");
                try
                {
                    url = await OutlookEws.DiscoverUrlAsync(info.smtp);
                }
                catch (Exception ex)
                {
                    DebugLog.WriteException("ResolveEwsUrlAsync AutodiscoverUrl", ex);
                    throw new InvalidOperationException("Could not reach Exchange autodiscover to find the EWS endpoint (" + ex.Message + ").", ex);
                }
            }

            OutlookEws.CachedUrl = url; // back on the UI thread after the await
            return url;
        }

        // COM, UI thread. Picks the Exchange account to discover the EWS endpoint
        // and SMTP from: the one matching the signed-in user when there is a
        // match, else the first Exchange account in the profile. Shared by every
        // EWS-dependent tool above.
        private static (string smtp, string autodiscoverXml) FindExchangeAccountInfo()
        {
            Outlook.NameSpace ns = Ns;

            string currentSmtp = null;
            try { currentSmtp = SmtpOf(ns.CurrentUser.AddressEntry); }
            catch (Exception ex) { DebugLog.WriteException("FindExchangeAccountInfo CurrentUser SMTP", ex); }

            Outlook.Account chosen = null;
            Outlook.Accounts accounts = ns.Accounts;
            for (int i = 1; i <= accounts.Count; i++)
            {
                Outlook.Account a = accounts[i];
                if (a.AccountType != Outlook.OlAccountType.olExchange) continue;
                if (chosen == null) chosen = a;
                if (!string.IsNullOrEmpty(currentSmtp) &&
                    string.Equals(a.SmtpAddress, currentSmtp, StringComparison.OrdinalIgnoreCase))
                {
                    chosen = a;
                    break;
                }
            }

            if (chosen == null)
                throw new InvalidOperationException(
                    "This needs an on-prem Exchange mailbox in this Outlook profile. " +
                    "No Exchange account was found (Gmail / IMAP / POP profiles are not supported).");

            string smtp = !string.IsNullOrEmpty(chosen.SmtpAddress) ? chosen.SmtpAddress : currentSmtp;

            string xml = null;
            try { xml = chosen.AutoDiscoverXml; }
            catch (Exception ex) { DebugLog.WriteException("FindExchangeAccountInfo Account.AutoDiscoverXml", ex); }

            return (smtp, xml);
        }

        private static ToolResult Err(string message, string summary)
        {
            return new ToolResult { Output = message, IsError = true, Summary = summary };
        }
    }
}
