using System;
using Xunit;
using OfficeAi.Shared;

public class SafeRegexTests
{
    private static readonly TimeSpan Short = TimeSpan.FromMilliseconds(100);
    private static readonly string Pathological = new string('a', 45) + "!";

    [Fact]
    public void NestedRepeatTimesOutWithAReadableError()
    {
        var re = SafeRegex.Create("(a+)+$", false, Short);
        var ex = Assert.Throws<ArgumentException>(() => SafeRegex.IsMatch(re, Pathological));
        Assert.Contains("took longer", ex.Message);
    }

    [Fact]
    public void MatchesAreEvaluatedInsideTheGuard()
    {
        var re = SafeRegex.Create("(a+)+$", false, Short);
        Assert.Throws<ArgumentException>(() => SafeRegex.Matches(re, Pathological));
    }

    [Fact]
    public void ReplaceTimesOutToo()
    {
        var re = SafeRegex.Create("(a+)+$", false, Short);
        Assert.Throws<ArgumentException>(() => SafeRegex.Replace(re, Pathological, "x"));
    }

    [Fact]
    public void BadPatternSaysSo()
    {
        var ex = Assert.Throws<ArgumentException>(() => SafeRegex.Create("(", false));
        Assert.StartsWith("Invalid regular expression", ex.Message);
    }

    [Fact]
    public void NormalPatternsStillWork()
    {
        var re = SafeRegex.Create(@"(\d+)", true);
        Assert.True(SafeRegex.IsMatch(re, "order 12"));
        Assert.Equal(2, SafeRegex.Matches(re, "1 and 22").Count);
        Assert.Equal("a<12>b", SafeRegex.Replace(re, "a12b", "<$1>"));
    }

    [Fact]
    public void IgnoreCaseFlagIsHonoured()
    {
        Assert.True(SafeRegex.IsMatch(SafeRegex.Create("abc", true), "xABCx"));
        Assert.False(SafeRegex.IsMatch(SafeRegex.Create("abc", false), "xABCx"));
    }
}
