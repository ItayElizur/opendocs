using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using Xunit;
using OfficeAi.Shared;

// Runs Fixtures/skill-frontmatter through SkillCatalog.Parse. The skill server runs the same folder through its
// TypeScript port, so a skill the server accepts is one the add-in loads (see that folder's README.md).
public class SkillFrontmatterFixtureTests
{
    private static string FixtureDir()
    {
        string dir = System.AppContext.BaseDirectory;
        while (dir != null && !File.Exists(Path.Combine(dir, "CLAUDE.md"))) dir = Path.GetDirectoryName(dir);
        Assert.True(dir != null, "repo root (CLAUDE.md) not found above " + System.AppContext.BaseDirectory);
        return Path.Combine(dir, "OfficeAi.Shared.Tests", "Fixtures", "skill-frontmatter");
    }

    public static IEnumerable<object[]> Cases()
    {
        using (var doc = JsonDocument.Parse(File.ReadAllText(Path.Combine(FixtureDir(), "expected.json"))))
            return doc.RootElement.EnumerateObject().Select(p => new object[] { p.Name }).ToList();
    }

    [Fact]
    public void EveryFixtureHasAnExpectation()
    {
        string dir = FixtureDir();
        var files = Directory.GetFiles(dir, "*.md").Select(Path.GetFileName).Where(f => f != "README.md").OrderBy(f => f).ToList();
        var listed = Cases().Select(c => (string)c[0]).OrderBy(f => f).ToList();
        Assert.Equal(files, listed);
    }

    [Theory]
    [MemberData(nameof(Cases))]
    public void ParsesAsExpected(string file)
    {
        string dir = FixtureDir();
        // Bytes, not File.ReadAllText: ReadAllText would drop the BOM that bom-crlf.md exists to test.
        string text = new UTF8Encoding(false).GetString(File.ReadAllBytes(Path.Combine(dir, file)));
        using (var doc = JsonDocument.Parse(File.ReadAllText(Path.Combine(dir, "expected.json"))))
        {
            JsonElement want = doc.RootElement.GetProperty(file);
            JsonElement d;
            string folder = want.TryGetProperty("dir", out d) ? d.GetString() : Path.GetFileNameWithoutExtension(file);

            string error;
            Skill s = SkillCatalog.Parse(text, @"C:\skills\" + folder, new List<string>(), "user", out error);

            JsonElement e;
            if (want.TryGetProperty("error", out e))
            {
                Assert.Null(s);
                Assert.Equal(e.GetString(), error);
                return;
            }
            Assert.True(s != null, error);
            Assert.Equal(want.GetProperty("name").GetString(), s.Name);
            Assert.Equal(want.GetProperty("description").GetString(), s.Description);
            Assert.Equal(want.GetProperty("argumentHint").GetString(), s.ArgumentHint);
            Assert.Equal(want.GetProperty("modelInvocable").GetBoolean(), s.ModelInvocable);
            Assert.Equal(want.GetProperty("userInvocable").GetBoolean(), s.UserInvocable);
            Assert.Equal(want.GetProperty("body").GetString(), s.Body);
        }
    }
}
