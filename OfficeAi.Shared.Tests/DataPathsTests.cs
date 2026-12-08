using System;
using System.IO;
using OfficeAi.Shared;
using Xunit;

// Runs Migrate against a temp folder standing in for %LOCALAPPDATA%, so the real data on this machine is never moved.
public class DataPathsTests : IDisposable
{
    private readonly string _local = Path.Combine(Path.GetTempPath(), "DataPathsTests-" + Guid.NewGuid().ToString("N"));

    public void Dispose()
    {
        if (Directory.Exists(_local)) Directory.Delete(_local, true);
    }

    private string P(params string[] parts) => Path.Combine(_local, Path.Combine(parts));

    private void Touch(string file, string text = "x")
    {
        Directory.CreateDirectory(Path.GetDirectoryName(file));
        File.WriteAllText(file, text);
    }

    [Fact]
    public void Dir_IsOpenDocsAppName()
    {
        Assert.Equal(P("OpenDocs", "Word"), DataPaths.Dir(_local, "WordAiAddIn"));
        Assert.Equal(P("OpenDocs", "Word"), DataPaths.Dir(_local, "Word"));
    }

    [Fact]
    public void Migrate_MovesEverythingAndRemovesTheEmptyOldFolders()
    {
        Touch(P(".opendocs", "WordAiAddIn", "Skills", "report", "SKILL.md"));
        Touch(P("WordAiAddIn", "ChatHistory", "c1.jsonl"));
        Touch(P("WordAiAddIn", "DocSettings", "d.json"));
        Touch(P("WordAiAddIn", "WebView2", "EBWebView", "Local State"));
        Touch(P("WordAiAddIn", "secrets.bin"));
        string dir = DataPaths.Dir(_local, "WordAiAddIn");

        DataPaths.Migrate(_local, "WordAiAddIn", dir);

        Assert.True(File.Exists(P("OpenDocs", "Word", "Skills", "report", "SKILL.md")));
        Assert.True(File.Exists(P("OpenDocs", "Word", "ChatHistory", "c1.jsonl")));
        Assert.True(File.Exists(P("OpenDocs", "Word", "DocSettings", "d.json")));
        Assert.True(File.Exists(P("OpenDocs", "Word", "WebView2", "EBWebView", "Local State")));
        Assert.True(File.Exists(P("OpenDocs", "Word", "secrets.bin")));
        Assert.False(Directory.Exists(P("WordAiAddIn")));
        Assert.False(Directory.Exists(P(".opendocs")));
    }

    [Fact]
    public void Migrate_NeverOverwritesWhatIsAlreadyInTheNewFolder()
    {
        Touch(P("WordAiAddIn", "ChatHistory", "old.jsonl"));
        Touch(P("WordAiAddIn", "secrets.bin"), "old");
        Touch(P("OpenDocs", "Word", "ChatHistory", "new.jsonl"));
        Touch(P("OpenDocs", "Word", "secrets.bin"), "new");

        DataPaths.Migrate(_local, "WordAiAddIn", DataPaths.Dir(_local, "WordAiAddIn"));

        Assert.False(File.Exists(P("OpenDocs", "Word", "ChatHistory", "old.jsonl")));
        Assert.True(File.Exists(P("WordAiAddIn", "ChatHistory", "old.jsonl")));
        Assert.Equal("new", File.ReadAllText(P("OpenDocs", "Word", "secrets.bin")));
        Assert.Equal("old", File.ReadAllText(P("WordAiAddIn", "secrets.bin")));
    }

    [Fact]
    public void Migrate_LeavesAnOldPerUserProgramInstallAlone()
    {
        // install.ps1 -CurrentUser used to put the program in %LOCALAPPDATA%\OpenDocs; its WordAiAddIn folder is not data.
        Touch(P("OpenDocs", "WordAiAddIn", "WordAiAddIn.dll"));
        Touch(P("WordAiAddIn", "ChatHistory", "c1.jsonl"));

        DataPaths.Migrate(_local, "WordAiAddIn", DataPaths.Dir(_local, "WordAiAddIn"));

        Assert.True(File.Exists(P("OpenDocs", "WordAiAddIn", "WordAiAddIn.dll")));
        Assert.True(File.Exists(P("OpenDocs", "Word", "ChatHistory", "c1.jsonl")));
    }

    [Fact]
    public void Migrate_OutlookAttachments()
    {
        Touch(P("OutlookAiAddIn", "Attachments", "a.pdf"));
        DataPaths.Migrate(_local, "OutlookAiAddIn", DataPaths.Dir(_local, "OutlookAiAddIn"));
        Assert.True(File.Exists(P("OpenDocs", "Outlook", "Attachments", "a.pdf")));
    }
}
