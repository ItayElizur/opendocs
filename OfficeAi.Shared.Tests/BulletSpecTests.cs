using System;
using Xunit;
using OfficeAi.Shared;

public class BulletSpecTests
{
    [Fact]
    public void Nothing_IsUnchanged() => Assert.Equal(BulletKind.Unchanged, BulletSpec.Parse(null, null, null, null).Kind);

    [Theory]
    [InlineData(true, BulletKind.Bullet)]
    [InlineData(false, BulletKind.None)]
    public void LegacyBulleted_Maps(bool b, BulletKind k) => Assert.Equal(k, BulletSpec.Parse(null, b, null, null).Kind);

    [Fact]
    public void BulletStyle_WinsOverBulleted() => Assert.Equal(BulletKind.Numbered, BulletSpec.Parse("numbered", false, null, null).Kind);

    [Fact]
    public void Numbered_DefaultsToArabicFromOne()
    {
        var s = BulletSpec.Parse("numbered", null, null, null);
        Assert.Equal(NumberStyle.Arabic, s.Style);
        Assert.Equal(1, s.StartAt);
    }

    [Theory]
    [InlineData("alphaLower", NumberStyle.AlphaLower)]
    [InlineData("alphaUpper", NumberStyle.AlphaUpper)]
    [InlineData("romanLower", NumberStyle.RomanLower)]
    [InlineData("romanUpper", NumberStyle.RomanUpper)]
    public void NumberStyle_Maps(string name, NumberStyle expected)
    {
        var s = BulletSpec.Parse("numbered", null, name, 4);
        Assert.Equal(expected, s.Style);
        Assert.Equal(4, s.StartAt);
    }

    [Fact] public void BadBulletStyle_Throws() => Assert.Throws<ArgumentException>(() => BulletSpec.Parse("dots", null, null, null));
    [Fact] public void BadNumberStyle_Throws() => Assert.Throws<ArgumentException>(() => BulletSpec.Parse("numbered", null, "greek", null));
    [Theory]
    [InlineData(0)]
    [InlineData(-3)]
    public void StartAtBelowOne_Throws(int n) => Assert.Throws<ArgumentException>(() => BulletSpec.Parse("numbered", null, null, n));
    [Fact] public void NumberStyleWithoutNumbered_Throws() => Assert.Throws<ArgumentException>(() => BulletSpec.Parse("bullet", null, "arabic", null));
    [Fact] public void StartAtWithLegacyBulleted_Throws() => Assert.Throws<ArgumentException>(() => BulletSpec.Parse(null, true, null, 2));
}
