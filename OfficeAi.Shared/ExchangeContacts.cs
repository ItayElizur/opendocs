using System;
using System.Collections.Generic;
using System.DirectoryServices.AccountManagement;
using System.Net;
using System.Text.Json;
using System.Threading.Tasks;
using Ews = Microsoft.Exchange.WebServices.Data;

namespace OfficeAi.Shared
{
    // search_contacts over EWS ResolveName, shared by every add-in: Outlook calls ResolveNamesAsync with the endpoint it
    // already knows; Word/Excel/PowerPoint call RunToolAsync, which finds the endpoint from the signed-in Windows user's
    // own address (AD) and Autodiscover. Windows Integrated Auth only, on-prem Exchange; no stored credentials. Not
    // Interop.Outlook (its Contact/Folder/... names collide with EWS's). See OutlookEws.cs.md for the ResolveName rationale.
    public static class ExchangeContacts
    {
        private const int TimeoutMs = 15000;

        static ExchangeContacts()
        {
            // Same TLS 1.2 note as OutlookEws: EWS Managed API 2.2 on .NET Framework can leave it off.
            try { ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12; }
            catch { }
        }

        private static Uri _cachedUrl; // per process; Outlook never sets it, it passes its own url

        private static Ews.ExchangeService NewService(Uri url)
        {
            return new Ews.ExchangeService(Ews.ExchangeVersion.Exchange2010_SP2)
            {
                UseDefaultCredentials = true, // do NOT also set Credentials
                Timeout = TimeoutMs,
                Url = url,
            };
        }

        public static Task<IReadOnlyList<ContactMatch>> ResolveNamesAsync(Uri url, string query)
        {
            return Task.Run(() => ResolveNames(url, query));
        }

        // The tool for apps with no mail account of their own. Never throws; failures come back as an error result.
        public static async Task<ToolResult> RunToolAsync(JsonElement input)
        {
            const string tool = "search_contacts";
            string query = input.ValueKind == JsonValueKind.Object && input.TryGetProperty("query", out JsonElement q) &&
                           q.ValueKind == JsonValueKind.String ? q.GetString() : null;
            if (string.IsNullOrWhiteSpace(query))
                return new ToolResult { Output = "query is required.", IsError = true, Summary = tool };
            int limit = 10;
            if (input.TryGetProperty("limit", out JsonElement l) && l.ValueKind == JsonValueKind.Number && l.TryGetInt32(out int n))
                limit = Math.Max(1, n);

            try
            {
                Uri url = _cachedUrl ?? (_cachedUrl = await Task.Run(DiscoverUrl));
                IReadOnlyList<ContactMatch> matches = await ResolveNamesAsync(url, query);
                return new ToolResult { Output = ContactSearchFormat.Format(matches, query, limit), Summary = tool };
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("search_contacts", ex);
                return new ToolResult { Output = Explain(ex), IsError = true, Summary = tool };
            }
        }

        // Off the UI thread. UserPrincipal reads the user's own AD entry; off a domain it throws, which Explain reports.
        private static Uri DiscoverUrl()
        {
            string smtp;
            using (UserPrincipal me = UserPrincipal.Current)
                smtp = !string.IsNullOrEmpty(me.EmailAddress) ? me.EmailAddress : me.UserPrincipalName;
            if (string.IsNullOrEmpty(smtp) || !smtp.Contains("@"))
                throw new InvalidOperationException("Could not find your email address from your Windows account (are you signed in to a domain?).");

            var svc = new Ews.ExchangeService(Ews.ExchangeVersion.Exchange2010_SP2) { UseDefaultCredentials = true, Timeout = TimeoutMs };
            svc.AutodiscoverUrl(smtp, u => u != null && u.StartsWith("https://", StringComparison.OrdinalIgnoreCase));
            return svc.Url;
        }

        private static string Explain(Exception ex)
        {
            if (IsTimeout(ex)) return "The Exchange contact search timed out after 15s. Try again, or check your network / VPN connection.";
            if (ex is InvalidOperationException) return ex.Message;
            if (ex is WebException web && web.Status == WebExceptionStatus.ProtocolError)
                return "Windows authentication to Exchange failed (are you connected to the domain network / VPN?).";
            if (ex is Ews.ServiceRequestException || ex is Ews.ServiceValidationException)
                return "Could not reach Exchange for the contact search: " + ex.Message + " (Windows authentication may have failed - are you on the domain network?)";
            return "Contact search failed: " + ex.Message;
        }

        // Queries Contacts and the Directory (GAL) separately and merges both,
        // rather than the single-call ResolveNameSearchLocation.
        // ContactsThenDirectory this used to use - that short-circuits the GAL
        // ANR on any Contacts hit. See OutlookEws.cs.md for how this was
        // confirmed. ContactSearchFormat.Format (the caller) already dedupes.
        private static IReadOnlyList<ContactMatch> ResolveNames(Uri url, string query)
        {
            var results = new List<ContactMatch>();
            Ews.ExchangeService svc = NewService(url);
            AppendResolutions(svc, query, Ews.ResolveNameSearchLocation.ContactsOnly, results);
            AppendResolutions(svc, query, Ews.ResolveNameSearchLocation.DirectoryOnly, results);
            return results;
        }

        private static void AppendResolutions(Ews.ExchangeService svc, string query, Ews.ResolveNameSearchLocation location, List<ContactMatch> results)
        {
            Ews.NameResolutionCollection col;
            try
            {
                col = svc.ResolveName(query, location, true);
            }
            catch (Ews.ServiceResponseException)
            {
                // ErrorNameResolutionNoResults / NoMailbox surface here on some
                // servers rather than as an empty collection - treat as "no matches"
                // at this search location (the other location may still match).
                return;
            }

            foreach (Ews.NameResolution nr in col)
            {
                string email = SmtpFrom(nr);
                if (string.IsNullOrEmpty(email)) continue; // mirror mcp-outlook: drop entries with no address

                results.Add(new ContactMatch
                {
                    FullName = FullNameFrom(nr),
                    DisplayName = DisplayNameFrom(nr, email),
                    Email = email,
                });
            }
        }

        private static string SmtpFrom(Ews.NameResolution nr)
        {
            Ews.EmailAddress mb = nr.Mailbox;
            if (mb != null && !string.IsNullOrEmpty(mb.Address) && mb.Address.Contains("@") &&
                (string.IsNullOrEmpty(mb.RoutingType) || mb.RoutingType.Equals("SMTP", StringComparison.OrdinalIgnoreCase)))
            {
                return mb.Address;
            }

            // GAL hits often carry an X500/legacyExchangeDN Address (RoutingType
            // "EX", no "@"); fall back to the resolved contact's own addresses.
            Ews.Contact contact = nr.Contact;
            if (contact != null && contact.EmailAddresses != null)
            {
                foreach (Ews.EmailAddressKey key in new[]
                {
                    Ews.EmailAddressKey.EmailAddress1,
                    Ews.EmailAddressKey.EmailAddress2,
                    Ews.EmailAddressKey.EmailAddress3,
                })
                {
                    Ews.EmailAddress ea;
                    if (contact.EmailAddresses.TryGetValue(key, out ea) &&
                        ea != null && !string.IsNullOrEmpty(ea.Address) && ea.Address.Contains("@"))
                    {
                        return ea.Address;
                    }
                }
            }

            return null;
        }

        // The directory's own display name - may be org-formatted (e.g.
        // "Dept/Unit/Title") and look nothing like the person's actual name.
        // Kept separate from FullNameFrom below so a caller can show both when
        // they disagree. See OutlookEws.cs.md for the live incident that
        // motivated splitting these.
        private static string DisplayNameFrom(Ews.NameResolution nr, string emailFallback)
        {
            Ews.Contact contact = nr.Contact;
            if (contact != null && !string.IsNullOrEmpty(contact.DisplayName)) return contact.DisplayName;
            if (nr.Mailbox != null && !string.IsNullOrEmpty(nr.Mailbox.Name)) return nr.Mailbox.Name;
            return emailFallback;
        }

        // The directory's GivenName/Surname (AD's givenName/sn attributes) - the
        // actual person's name, independent of however DisplayName happens to be
        // formatted. Empty for a shared/role mailbox with no such fields (e.g.
        // "IT Helpdesk"), in which case ContactSearchFormat falls back to
        // DisplayName alone.
        private static string FullNameFrom(Ews.NameResolution nr)
        {
            Ews.Contact contact = nr.Contact;
            if (contact == null) return "";
            string given = contact.GivenName ?? "";
            string surname = contact.Surname ?? "";
            return (given + " " + surname).Trim();
        }

        // Timeouts surface as a bare TimeoutException, a WebException(Timeout), or either wrapped in a
        // ServiceRequestException. Walk the whole inner chain.
        public static bool IsTimeout(Exception ex)
        {
            for (Exception e = ex; e != null; e = e.InnerException)
            {
                if (e is TimeoutException) return true;
                var web = e as WebException;
                if (web != null && web.Status == WebExceptionStatus.Timeout) return true;
            }
            return false;
        }
    }
}
