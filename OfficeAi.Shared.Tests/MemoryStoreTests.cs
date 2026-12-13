using System;
using System.IO;
using System.Text;
using System.Text.Json;
using OfficeAi.Shared;
using Xunit;

public class MemoryStoreTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "opendocs-memory-" + Guid.NewGuid().ToString("N"), "Memory");
    private static readonly DateTime Day = new DateTime(2026, 12, 13);

    public void Dispose()
    {
        try { Directory.Delete(Path.GetDirectoryName(_root), true); } catch (IOException) { }
    }

    private ToolResult Run(string tool, string json, bool enabled = true)
    {
        using (var doc = JsonDocument.Parse(json)) return MemoryStore.Execute(_root, enabled, "Outlook", tool, doc.RootElement.Clone());
    }

    [Fact]
    public void MissingFolder_ListsTheFourTopicsEmpty_AndReadsNothing()
    {
        var topics = MemoryStore.List(_root);
        Assert.Equal(new[] { "people", "preferences", "work", "other" }, topics.ConvertAll(t => t.Key).ToArray());
        Assert.All(topics, t => Assert.Equal(0, t.Value));
        Assert.StartsWith("No memories", MemoryStore.Read(_root, "people").Output);
        Assert.Equal("No memories saved.", MemoryStore.Read(_root, "").Output);
    }

    [Fact]
    public void Save_PersistsAcrossCalls_WithMetadata_AndReadAllShowsIt()
    {
        var r = Run("save_memory", "{\"topic\":\"people\",\"fact\":\"Dana is the user's manager\"}");
        Assert.False(r.IsError);
        Assert.Contains("- Dana is the user's manager <!-- saved ", File.ReadAllText(Path.Combine(_root, "people.md")));
        Assert.Equal("1. Dana is the user's manager", Run("read_memory", "{\"topic\":\"people\"}").Output);
        Assert.Equal("## people\n1. Dana is the user's manager", Run("read_memory", "{}").Output);
        Assert.Equal(1, MemoryStore.List(_root)[0].Value);
    }

    [Fact]
    public void Save_SameFactTwice_IsNotDuplicated()
    {
        MemoryStore.Add(_root, "work", "Q4 launch", "Word", Day);
        Assert.StartsWith("Already saved", MemoryStore.Add(_root, "work", "q4  LAUNCH", "Word", Day).Output);
        Assert.Equal(1, MemoryStore.List(_root)[2].Value);
    }

    [Fact]
    public void HandWrittenLines_AreKeptByteForByte_AndHandBulletsCount()
    {
        string path = Path.Combine(_root, "people.md");
        Directory.CreateDirectory(_root);
        File.WriteAllText(path, "# People\r\nmy notes\r\n- Avi (hand written) <!-- mine -->\r\n", new UTF8Encoding(false));
        Assert.Equal("1. Avi (hand written)", MemoryStore.Read(_root, "people").Output);
        MemoryStore.Add(_root, "people", "Noa", "Word", Day);
        Assert.Equal("# People\r\nmy notes\r\n- Avi (hand written) <!-- mine -->\r\n- Noa <!-- saved 2026-12-13, Word -->\r\n", File.ReadAllText(path));
        Assert.False(MemoryStore.Forget(_root, "people", 1, "Avi (hand written)").IsError);
        Assert.Equal("# People\r\nmy notes\r\n- Noa <!-- saved 2026-12-13, Word -->\r\n", File.ReadAllText(path));
    }

    [Fact]
    public void Forget_NeedsNumberAndCurrentText_AfterAHandEditNothingIsRemoved()
    {
        MemoryStore.Add(_root, "preferences", "Prefers short emails", "Word", Day);
        string path = Path.Combine(_root, "preferences.md");
        File.WriteAllText(path, "- Prefers long emails\n");
        var r = MemoryStore.Forget(_root, "preferences", 1, "Prefers short emails");
        Assert.True(r.IsError);
        Assert.Equal("- Prefers long emails\n", File.ReadAllText(path));
        Assert.True(MemoryStore.Forget(_root, "preferences", 2, "x").IsError);
        Assert.False(MemoryStore.Forget(_root, "preferences", 1, "Prefers long emails").IsError);
        Assert.Equal("", File.ReadAllText(path));
    }

    [Theory]
    [InlineData("..")]
    [InlineData("../people")]
    [InlineData("a/b")]
    [InlineData("a\\b")]
    [InlineData("C:\\x")]
    [InlineData("con")]
    [InlineData("nul")]
    [InlineData("People")]
    [InlineData("")]
    [InlineData("people.md")]
    public void BadTopicNames_AreRefusedEverywhere(string topic)
    {
        if (topic != "") Assert.True(MemoryStore.Read(_root, topic).IsError); // an empty topic means "read everything"
        Assert.True(MemoryStore.Add(_root, topic, "x", "Word", Day).IsError);
        Assert.True(MemoryStore.Forget(_root, topic, 1, "x").IsError);
        Assert.False(Directory.Exists(_root));
    }

    [Fact]
    public void Save_OnlyToTheFixedTopics()
    {
        Assert.True(MemoryStore.Add(_root, "recipes", "x", "Word", Day).IsError);
    }

    [Fact]
    public void Limits_LongFactAndTooManyEntriesAreRefused_NewlinesAreCollapsed()
    {
        Assert.True(MemoryStore.Add(_root, "other", new string('a', MemoryStore.MaxFactChars + 1), "Word", Day).IsError);
        MemoryStore.Add(_root, "other", "line one\r\n- line two <!-- x -->", "Word", Day);
        Assert.Equal("1. line one - line two x", MemoryStore.Read(_root, "other").Output);
        for (int i = 1; i < MemoryStore.MaxEntries; i++) Assert.False(MemoryStore.Add(_root, "other", "fact " + i, "Word", Day).IsError);
        Assert.True(MemoryStore.Add(_root, "other", "one too many", "Word", Day).IsError);
    }

    [Fact]
    public void UnreadableOrOversizedFile_IsReportedAndNeverOverwritten()
    {
        Directory.CreateDirectory(_root);
        string bad = Path.Combine(_root, "people.md");
        byte[] invalid = { 0x2D, 0x20, 0xFF, 0xFE, 0xFD, 0x0A };
        File.WriteAllBytes(bad, invalid);
        Assert.True(MemoryStore.Read(_root, "people").IsError);
        Assert.True(MemoryStore.Add(_root, "people", "x", "Word", Day).IsError);
        Assert.True(MemoryStore.Forget(_root, "people", 1, "x").IsError);
        Assert.Equal(invalid, File.ReadAllBytes(bad));
        Assert.Equal(0, MemoryStore.List(_root)[0].Value); // listing still works

        string big = Path.Combine(_root, "work.md");
        File.WriteAllText(big, "- first\n" + new string('x', MemoryStore.MaxFileBytes));
        Assert.Contains("first", MemoryStore.Read(_root, "work").Output);
        Assert.True(MemoryStore.Add(_root, "work", "y", "Word", Day).IsError);
        Assert.Equal(8 + MemoryStore.MaxFileBytes, new FileInfo(big).Length);
    }

    [Fact]
    public void FailedSwap_LeavesNoTempFile()
    {
        // A folder named people.md makes the final move fail after the temp file was written.
        Directory.CreateDirectory(Path.Combine(_root, "people.md"));
        Assert.True(Run("save_memory", "{\"topic\":\"people\",\"fact\":\"x\"}").IsError);
        Assert.Empty(Directory.GetFiles(_root, "*.tmp"));
    }

    [Fact]
    public void ReadAll_KeepsTheNewestEntriesWithinTheCap_AndSaysWhatIsLeftOut()
    {
        for (int i = 1; i <= 150; i++) MemoryStore.Add(_root, "work", "project number " + i + " " + new string('x', 60), "Word", Day);
        MemoryStore.Add(_root, "people", "Dana is the user's manager", "Word", Day);
        string all = MemoryStore.Read(_root, "").Output;
        Assert.True(all.Length <= MemoryStore.MaxRecallChars + 400, "length " + all.Length);
        Assert.Contains("150. project number 150", all);   // newest kept, with its real number
        Assert.DoesNotContain("project number 1 x", all);   // oldest left out
        Assert.Contains("older entries not shown; read_memory with topic \"work\" shows them all", all);
        Assert.Contains("1. Dana is the user's manager", all); // a small topic is never cut
        Assert.Contains("project number 1 ", MemoryStore.Read(_root, "work").Output); // the topic read has everything
    }

    [Fact]
    public void Hebrew_RoundTrips()
    {
        MemoryStore.Add(_root, "people", "דנה היא המנהלת שלי", "Word", Day);
        Assert.Equal("1. דנה היא המנהלת שלי", MemoryStore.Read(_root, "people").Output);
        Assert.Contains("## people\n1. דנה היא המנהלת שלי", MemoryStore.Read(_root, null).Output);
    }

    [Fact]
    public void ExtraValidMdFiles_AreListed_ButOnlyValidNames()
    {
        Directory.CreateDirectory(_root);
        File.WriteAllText(Path.Combine(_root, "family.md"), "- Mom\n");
        File.WriteAllText(Path.Combine(_root, "Bad Name.md"), "- no\n");
        var names = MemoryStore.List(_root).ConvertAll(t => t.Key);
        Assert.Contains("family", names);
        Assert.DoesNotContain("Bad Name", names);
        Assert.Equal("1. Mom", MemoryStore.Read(_root, "family").Output);
    }

    [Fact]
    public void Disabled_RefusesEveryTool_AndPageJsonIsEmpty()
    {
        foreach (string tool in new[] { "read_memory", "save_memory", "forget_memory" })
        {
            var r = Run(tool, "{\"topic\":\"people\",\"fact\":\"x\",\"query\":\"x\",\"number\":1,\"text\":\"x\"}", enabled: false);
            Assert.True(r.IsError);
        }
        Assert.False(Directory.Exists(_root));
        Assert.Equal("{\"enabled\":false,\"topics\":[]}", MemoryStore.PageJson(_root, false));
        Assert.StartsWith("{\"enabled\":true,\"topics\":[{\"name\":\"people\",\"count\":0}", MemoryStore.PageJson(_root, true));
    }
}
