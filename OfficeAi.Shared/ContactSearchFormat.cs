using System;
using System.Collections.Generic;
using System.Text;

namespace OfficeAi.Shared
{
    // One search_contacts match. FullName and DisplayName are tracked
    // separately because they can disagree - a directory DisplayName is often
    // org-formatted (e.g. "Dept/Unit/Title") while FullName is what a name
    // query actually matches against. See ContactSearchFormat.cs.md.
    public struct ContactMatch
    {
        public string FullName;
        public string DisplayName;
        public string Email;
        public string BusinessPhone;
        public string MobilePhone;
        public string HomePhone;
        // A distribution group (EWS MailboxType PublicGroup / an Exchange distribution list), not a person.
        public bool IsGroup;
    }

    // Pure formatting + dedupe for search_contacts' output, factored out of the
    // Outlook add-in so it stays unit-testable without the Outlook PIA or a live
    // Exchange server.
    public static class ContactSearchFormat
    {
        // The same person seen twice (Contacts, then the GAL) collapses to one entry, keeping the first and filling its
        // empty phone fields from the later one. limit caps how many distinct people are kept.
        public static List<ContactMatch> Dedupe(IReadOnlyList<ContactMatch> matches, int limit)
        {
            var seen = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var kept = new List<ContactMatch>();

            foreach (ContactMatch m in matches)
            {
                string email = m.Email ?? "";
                // Dedupe by address (case/space-insensitive) when there is one,
                // else by whatever name is available.
                string key = email.Length > 0 ? email.Trim().ToLowerInvariant() : (m.FullName ?? m.DisplayName ?? "");
                if (key.Length == 0) continue;

                // Same person seen again (Contacts, then GAL): keep the first
                // entry but fill its empty phone fields from the later one.
                int at;
                if (seen.TryGetValue(key, out at))
                {
                    ContactMatch k = kept[at];
                    if (string.IsNullOrEmpty(k.BusinessPhone)) k.BusinessPhone = m.BusinessPhone;
                    if (string.IsNullOrEmpty(k.MobilePhone)) k.MobilePhone = m.MobilePhone;
                    if (string.IsNullOrEmpty(k.HomePhone)) k.HomePhone = m.HomePhone;
                    kept[at] = k;
                    continue;
                }
                if (kept.Count >= limit) continue;

                seen[key] = kept.Count;
                kept.Add(m);
            }
            return kept;
        }

        public static string Format(IReadOnlyList<ContactMatch> matches, string query, int limit)
        {
            List<ContactMatch> kept = Dedupe(matches, limit);

            if (kept.Count == 0)
                return "No contacts matched \"" + query + "\".";

            var sb = new StringBuilder();
            foreach (ContactMatch m in kept)
                sb.AppendLine(FormatLine(m));
            return sb.ToString();
        }

        // One result line; shared by the group tools (GroupFormat).
        public static string FormatLine(ContactMatch m)
        {
            string full = m.FullName ?? "";
            string display = m.DisplayName ?? "";
            string email = m.Email ?? "";
            // FullName leads when available (what the query matches against);
            // DisplayName is a parenthetical hint shown only when it adds
            // information. See ContactSearchFormat.cs.md.
            string primary = full.Length > 0 ? full : (display.Length > 0 ? display : email);
            bool showDisplaySeparately = full.Length > 0 && display.Length > 0 &&
                !string.Equals(full, display, StringComparison.OrdinalIgnoreCase);

            string line = "- " + primary;
            if (showDisplaySeparately) line += " (" + display + ")";
            if (email.Length > 0 && primary != email) line += " <" + email + ">";
            if (m.IsGroup) line += " [group]";
            // Phones only when the resolution carried them (no extra EWS call).
            string phones = "";
            if (!string.IsNullOrEmpty(m.BusinessPhone)) phones += ", work " + m.BusinessPhone;
            if (!string.IsNullOrEmpty(m.MobilePhone)) phones += ", mobile " + m.MobilePhone;
            if (!string.IsNullOrEmpty(m.HomePhone)) phones += ", home " + m.HomePhone;
            if (phones.Length > 0) line += " [" + phones.Substring(2) + "]";
            return line;
        }
    }
}
