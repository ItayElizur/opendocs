using System.Linq;
using Xunit;
using OfficeAi.Shared;

public class SkillEmailTemplateTests
{
    private static SkillEmail Mail(string subject, string body) { return new SkillEmail { Subject = subject, Body = body }; }

    [Fact]
    public void PlainTextHasNothingToConfirm()
    {
        Assert.Empty(SkillEmailTemplate.Scan(Mail("Weekly update", "Hi,\r\nHere is the update.\r\nThanks")));
        Assert.Equal("Subject: Weekly update\n\nHi,\nHere is the update.\nThanks\n", SkillEmailTemplate.Prepare(Mail("Weekly update", "Hi,\r\nHere is the update.\r\nThanks"), false));
    }

    [Fact]
    public void AddressesAndQuotedMessagesMustBeConfirmed()
    {
        var m = Mail("Re: plan", "Sure.\r\nCall me or write to dana@example.com\r\n\r\nFrom: Sam Lee\r\nSent: Monday\r\nold text");
        Assert.Equal(2, SkillEmailTemplate.Scan(m).Count);
        var ex = Assert.Throws<SkillPackageException>(() => SkillEmailTemplate.Prepare(m, false));
        Assert.Contains("dana@example.com", ex.Message);
        Assert.Contains("confirmedEmailContents", ex.Message);
        Assert.Contains("dana@example.com", SkillEmailTemplate.Prepare(m, true));
    }

    [Fact]
    public void TooLargeIsRefusedEvenWhenConfirmed()
    {
        var ex = Assert.Throws<SkillPackageException>(() => SkillEmailTemplate.Prepare(Mail("big", new string('x', SkillCatalog.MaxFileBytes + 1)), true));
        Assert.Contains("256 KB", ex.Message);
    }

    [Fact]
    public void SubjectNewlinesCannotBreakTheHeader()
    {
        Assert.StartsWith("Subject: a b\n\n", SkillEmailTemplate.Build(Mail("a\r\nb", "x")));
    }
}
