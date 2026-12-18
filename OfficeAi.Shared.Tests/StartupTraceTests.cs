using System.IO;
using OfficeAi.Shared;
using Xunit;

public class StartupTraceTests
{
    [Fact]
    public void Flush_WritesMarksOnce_AndIgnoresRepeatedLabels()
    {
        string label = "t-" + System.Guid.NewGuid().ToString("N");
        StartupTrace.Mark(label);
        StartupTrace.Mark(label);
        StartupTrace.Flush("TestApp");
        StartupTrace.Mark(label);
        StartupTrace.Flush("TestApp");
        string log = File.ReadAllText(DebugLog.LogPath);
        Assert.Equal(1, System.Text.RegularExpressions.Regex.Matches(log, "TestApp: \\+\\d+ ms " + label).Count);
    }
}
