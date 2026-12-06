using System.Collections.Generic;
using System.Text;

namespace OfficeAi.Shared
{
    // Pure output text for get_group_members and get_member_groups, kept COM- and EWS-free so it is unit-testable.
    // Lines come from ContactSearchFormat so a group's members read exactly like search_contacts results.
    public static class GroupFormat
    {
        // members: what the server returned for the group. complete: false when the server said the list is partial.
        public static string Members(string group, IReadOnlyList<ContactMatch> members, int limit, bool complete)
        {
            // Dedupe by address; a member with no address is kept as is, since two of them with the same name are two people.
            var withEmail = new List<ContactMatch>();
            var noEmail = new List<ContactMatch>();
            foreach (ContactMatch m in members)
            {
                if (!string.IsNullOrEmpty(m.Email)) withEmail.Add(m);
                else if (!string.IsNullOrEmpty(m.FullName) || !string.IsNullOrEmpty(m.DisplayName)) noEmail.Add(m);
            }
            List<ContactMatch> all = ContactSearchFormat.Dedupe(withEmail, int.MaxValue);
            all.AddRange(noEmail);
            if (all.Count == 0) return "The group \"" + group + "\" has no members" + (complete ? "." : " the server would list.");
            return Body("The group \"" + group + "\" has " + all.Count + (all.Count == 1 ? " member" : " members") + (complete ? "" : " (the server returned only part of the list)"),
                all, all.Count, limit, "Members that are themselves groups are marked [group]; call get_group_members again with that group's address to expand it.");
        }

        // groups: the entries read (at most limit); total: how many the member belongs to, which may be larger.
        public static string MemberOf(string member, IReadOnlyList<ContactMatch> groups, int total, int limit)
        {
            List<ContactMatch> all = ContactSearchFormat.Dedupe(groups, int.MaxValue);
            if (total == 0 || all.Count == 0) return member + " is not a direct member of any group.";
            return Body(member + " is a direct member of " + total + (total == 1 ? " group" : " groups"), all, total, limit, null);
        }

        // total: how many exist, which can exceed what was handed in (get_member_groups stops reading at its limit).
        private static string Body(string header, List<ContactMatch> all, int total, int limit, string footer)
        {
            int shown = System.Math.Min(all.Count, limit);
            var sb = new StringBuilder();
            sb.Append(header);
            if (total > shown) sb.Append(" - showing the first " + shown + ". Raise limit to see more");
            sb.AppendLine(":");
            for (int i = 0; i < shown; i++) sb.AppendLine(ContactSearchFormat.FormatLine(all[i]));
            if (footer != null) sb.AppendLine(footer);
            return sb.ToString();
        }

        // Which of the groups a name matched is meant: the only one, or the one whose address or display name equals the
        // input. False when none, or when several fit equally; the caller then lists the candidates instead of guessing.
        public static bool TryPick(IReadOnlyList<ContactMatch> groups, string input, out ContactMatch pick)
        {
            pick = default(ContactMatch);
            if (groups.Count == 1) { pick = groups[0]; return true; }
            string want = (input ?? "").Trim();
            int found = 0;
            foreach (ContactMatch g in groups)
            {
                if (!string.Equals(g.Email, want, System.StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(g.DisplayName, want, System.StringComparison.OrdinalIgnoreCase)) continue;
                pick = g;
                found++;
            }
            return found == 1;
        }
    }
}
