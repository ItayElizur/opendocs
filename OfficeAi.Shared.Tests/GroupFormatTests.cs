using System.Collections.Generic;
using Xunit;
using OfficeAi.Shared;

public class GroupFormatTests
{
    private static ContactMatch P(string name, string email, bool group = false) =>
        new ContactMatch { FullName = name, Email = email, IsGroup = group };

    [Fact]
    public void Members_ListsThemAndMarksNestedGroups()
    {
        string o = GroupFormat.Members("Sales", new List<ContactMatch> { P("Dana Levi", "dana@x.com"), P("Sales EMEA", "emea@x.com", true) }, 50, true);
        Assert.Contains("has 2 members:", o);
        Assert.Contains("- Dana Levi <dana@x.com>", o);
        Assert.Contains("- Sales EMEA <emea@x.com> [group]", o);
        Assert.Contains("get_group_members again", o);
    }

    [Fact]
    public void Members_SamePersonTwice_CountsOnce()
    {
        string o = GroupFormat.Members("Sales", new List<ContactMatch> { P("Dana", "Dana@x.com"), P("Dana", "dana@x.com") }, 50, true);
        Assert.Contains("has 1 member:", o);
    }

    [Fact]
    public void Members_TwoPeopleWithTheSameNameAndNoAddress_AreBothKept()
    {
        string o = GroupFormat.Members("Sales", new List<ContactMatch> { P("David Cohen", null), P("David Cohen", null) }, 50, true);
        Assert.Contains("has 2 members:", o);
    }

    [Fact]
    public void Members_OverTheLimit_SaysSo()
    {
        var many = new List<ContactMatch> { P("A", "a@x.com"), P("B", "b@x.com"), P("C", "c@x.com") };
        string o = GroupFormat.Members("Sales", many, 2, true);
        Assert.Contains("has 3 members - showing the first 2.", o);
        Assert.DoesNotContain("c@x.com", o);
    }

    [Fact]
    public void Members_PartialList_SaysTheServerReturnedPart()
    {
        Assert.Contains("only part of the list", GroupFormat.Members("Sales", new List<ContactMatch> { P("A", "a@x.com") }, 50, false));
    }

    [Fact]
    public void Members_Empty_SaysNoMembers()
    {
        Assert.Equal("The group \"Sales\" has no members.", GroupFormat.Members("Sales", new List<ContactMatch>(), 50, true));
    }

    [Fact]
    public void MemberOf_ReportsTheRealTotalWhenTruncated()
    {
        var read = new List<ContactMatch> { P("Team A", "a@x.com", true), P("Team B", "b@x.com", true) };
        string o = GroupFormat.MemberOf("dana@x.com", read, 120, 2);
        Assert.Contains("member of 120 groups - showing the first 2.", o);
        Assert.Contains("- Team A <a@x.com> [group]", o);
    }

    [Fact]
    public void MemberOf_None_SaysSo()
    {
        Assert.Equal("dana@x.com is not a direct member of any group.", GroupFormat.MemberOf("dana@x.com", new List<ContactMatch>(), 0, 50));
    }

    private static ContactMatch G(string name, string email) => new ContactMatch { DisplayName = name, Email = email, IsGroup = true };

    [Fact]
    public void TryPick_OnlyOne_IsPicked()
    {
        Assert.True(GroupFormat.TryPick(new List<ContactMatch> { G("Sales EMEA", "emea@x.com") }, "sales", out ContactMatch p));
        Assert.Equal("emea@x.com", p.Email);
    }

    [Fact]
    public void TryPick_SeveralButOneEqualsTheInput_PicksIt()
    {
        var g = new List<ContactMatch> { G("Sales", "sales@x.com"), G("Sales EMEA", "emea@x.com") };
        Assert.True(GroupFormat.TryPick(g, " sales ", out ContactMatch byName));
        Assert.Equal("sales@x.com", byName.Email);
        Assert.True(GroupFormat.TryPick(g, "EMEA@x.com", out ContactMatch byAddress));
        Assert.Equal("Sales EMEA", byAddress.DisplayName);
    }

    [Fact]
    public void TryPick_SeveralAndNoneEqualsTheInput_IsNotGuessed()
    {
        var g = new List<ContactMatch> { G("Sales EMEA", "emea@x.com"), G("Sales US", "us@x.com") };
        Assert.False(GroupFormat.TryPick(g, "sales", out ContactMatch _));
    }

    [Fact]
    public void TryPick_TwoGroupsWithTheSameName_IsNotGuessed()
    {
        var g = new List<ContactMatch> { G("Sales", "a@x.com"), G("Sales", "b@x.com") };
        Assert.False(GroupFormat.TryPick(g, "Sales", out ContactMatch _));
    }
}
