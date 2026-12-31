using System;
using System.IO;
using OfficeAi.Shared;
using Xunit;

public class DataPathsTests
{
    [Fact]
    public void For_IsOpenDocsAppNameInLocalAppData()
    {
        string expected = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OpenDocs", "Word");
        Assert.Equal(expected, DataPaths.For("WordAiAddIn"));
        Assert.Equal(expected, DataPaths.For("Word"));
    }

    [Fact]
    public void Memory_IsOneFolderForAllApps()
    {
        Assert.Equal(Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OpenDocs", "Memory"), DataPaths.Memory());
    }
}
