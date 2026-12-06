using System;
using System.Collections.Generic;
using System.Text.Json;
using OfficeAi.Shared;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAiAddIn
{
    public static partial class OutlookTools
    {
        // get_member_groups: the distribution groups a person (or a group) belongs to. EWS has no operation for this, so
        // it is Outlook's own address-book call, ExchangeUser/ExchangeDistributionList.GetMemberOfList. COM on the UI
        // thread, so at most `limit` entries are read; the real total is still reported. Direct memberships only.
        private static ToolResult GetMemberGroups(JsonElement input)
        {
            string who = ReqStr(input, "member").Trim();
            int limit = Math.Max(1, Int(input, "limit", 50));

            Outlook.Recipient r = Ns.CreateRecipient(who);
            if (!r.Resolve())
                return Err("Could not resolve \"" + who + "\" to one address-book entry. Use search_contacts to find the exact address.", "get_member_groups");

            Outlook.AddressEntry ae = r.AddressEntry;
            Outlook.AddressEntries groups;
            Outlook.ExchangeUser user = ae.GetExchangeUser();
            if (user != null)
            {
                groups = user.GetMemberOfList();
            }
            else
            {
                Outlook.ExchangeDistributionList dl = ae.GetExchangeDistributionList();
                if (dl == null)
                    return Err("\"" + who + "\" is not an Exchange address-book entry (an outside address belongs to no Exchange groups).", "get_member_groups");
                groups = dl.GetMemberOfList();
            }

            int total = groups == null ? 0 : groups.Count;
            var read = new List<ContactMatch>();
            for (int i = 1; i <= total && read.Count < limit; i++)
            {
                Outlook.AddressEntry g = groups[i];
                // Name only: a group's own address would cost another address-book call per group, and for a group the
                // Address is an X500 path no tool can use. get_group_members takes the name.
                read.Add(new ContactMatch { DisplayName = g.Name, IsGroup = true });
            }

            string label = string.IsNullOrEmpty(ae.Name) ? who : ae.Name;
            return new ToolResult { Output = GroupFormat.MemberOf(label, read, total, limit), Summary = "get_member_groups" };
        }
    }
}
