using System;
using System.IO;
using System.Linq;
using Xunit;
using OfficeAi.Shared;

public class ShippedSkillsTests
{
    private static string SkillsDir()
    {
        string d = AppContext.BaseDirectory;
        while (d != null && !Directory.Exists(Path.Combine(d, "deploy", "skills"))) d = Path.GetDirectoryName(d);
        Assert.NotNull(d);
        return Path.Combine(d, "deploy", "skills");
    }

    [Fact]
    public void EveryShippedSkill_CanBeReadForTheDetailPage()
    {
        var dirs = Directory.GetDirectories(SkillsDir()).SelectMany(Directory.GetDirectories).ToList();
        Assert.NotEmpty(dirs);
        foreach (string dir in dirs)
        {
            var s = SkillPackage.ReadLocal(dir);
            Assert.Equal(Path.GetFileName(dir), s.name);
            Assert.False(string.IsNullOrWhiteSpace(s.body));
        }
    }
}
