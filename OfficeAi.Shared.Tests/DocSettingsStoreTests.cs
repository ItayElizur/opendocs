using System;
using System.IO;
using Xunit;
using OfficeAi.Shared;

public class DocSettingsStoreTests : IDisposable
{
    private readonly string _testFolder = "OfficeAiTests_" + Guid.NewGuid().ToString("N");

    public void Dispose()
    {
        string root = DataPaths.For(_testFolder);
        if (Directory.Exists(root)) Directory.Delete(root, true);
    }

    [Fact]
    public void Load_ReturnsEmptyForMissingFile()
    {
        DocSettings result = DocSettingsStore.Load(_testFolder);
        Assert.Equal("", result.SystemMessage);
    }

    [Fact]
    public void SaveThenLoad_RoundTrips()
    {
        DocSettingsStore.Save(_testFolder, new DocSettings { SystemMessage = "Use formal tone." });
        DocSettings result = DocSettingsStore.Load(_testFolder);
        Assert.Equal("Use formal tone.", result.SystemMessage);
    }

    [Fact]
    public void SaveThenLoad_HandlesHebrewAndSpecialCharacters()
    {
        string message = "כתוב בעברית, ותשתמש ב\"מרכאות\" ותווים מיוחדים: <>&";
        DocSettingsStore.Save(_testFolder, new DocSettings { SystemMessage = message });
        DocSettings result = DocSettingsStore.Load(_testFolder);
        Assert.Equal(message, result.SystemMessage);
    }

    [Fact]
    public void Save_TruncatesOverCapMessages()
    {
        string tooLong = new string('x', DocSettingsStore.MaxSystemMessageChars + 500);
        DocSettingsStore.Save(_testFolder, new DocSettings { SystemMessage = tooLong });
        DocSettings result = DocSettingsStore.Load(_testFolder);
        Assert.Equal(DocSettingsStore.MaxSystemMessageChars, result.SystemMessage.Length);
    }

    [Fact]
    public void Load_ReturnsEmptyForCorruptFile()
    {
        // Write garbage directly, bypassing Save(), to simulate a truncated/
        // corrupt file (e.g. from a crash mid-write, the exact case atomic
        // write via a temp file + move is meant to prevent going forward).
        string dir = Path.Combine(DataPaths.For(_testFolder), "DocSettings");
        Directory.CreateDirectory(dir);
        File.WriteAllText(Path.Combine(dir, "app.json"), "{ not valid json ");

        DocSettings result = DocSettingsStore.Load(_testFolder);
        Assert.Equal("", result.SystemMessage);
    }

    [Fact]
    public void Save_OverwritesPreviousValue()
    {
        DocSettingsStore.Save(_testFolder, new DocSettings { SystemMessage = "first" });
        DocSettingsStore.Save(_testFolder, new DocSettings { SystemMessage = "second" });
        DocSettings result = DocSettingsStore.Load(_testFolder);
        Assert.Equal("second", result.SystemMessage);
    }

}
