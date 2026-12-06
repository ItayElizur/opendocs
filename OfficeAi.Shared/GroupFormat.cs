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
            List<ContactMatch> all = ContactSearchFormat.Dedupe(members, int.MaxValue);
            if (all.Count == 0) return "The group \"" + group + "\" has no members" + (complete ? "." : " the server would list.");
            return Body("The group \"" + group + "\" has " + all.Count + (all.Count == 1 ? " member" : " members") + (complete ? "" : " (the server returned only part of the list)"),
                all, limit, "Members that are themselves groups are marked [group]; call get_group_members again with that group's address to expand it.");
        }

        // groups: the entries read (at most limit); total: how many the member belongs to, which may be larger.
        public static string MemberOf(string member, IReadOnlyList<ContactMatch> groups, int total, int limit)
        {
            List<ContactMatch> all = ContactSearchFormat.Dedupe(groups, int.MaxValue);
            if (total == 0 || all.Count == 0) return member + " is not a direct member of any group.";
            return Body(member + " is a direct member of " + total + (total == 1 ? " group" : " groups"), all, limit, null);
        }

        private static string Body(string header, List<ContactMatch> all, int limit, string footer)
        {
            var sb = new StringBuilder();
            sb.Append(header);
            if (all.Count > limit) sb.Append(" - showing the first " + limit + ". Raise limit to see more");
            sb.AppendLine(":");
            for (int i = 0; i < all.Count && i < limit; i++) sb.AppendLine(ContactSearchFormat.FormatLine(all[i]));
            if (footer != null) sb.AppendLine(footer);
            return sb.ToString();
        }
    }
}
