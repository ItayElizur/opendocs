using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Xunit;
using OfficeAi.Shared;

public class SkillSaveTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "SkillSaveTests-" + Guid.NewGuid().ToString("N"));
    public void Dispose() { if (Directory.Exists(_root)) Directory.Delete(_root, true); }

    private static string Md(string name, string body = "1. Read.") => "---\nname: " + name + "\ndescription: Writes the report.\n---\n\n" + body + "\n";
    private SkillSaveRequest Req(string name, string md = null, params (string, string)[] files)
    {
        var r = new SkillSaveRequest { Name = name, SkillMd = md ?? Md(name) };
        foreach (var f in files) r.Files[f.Item1] = f.Item2;
        return r;
    }
    private string Dir(string name) => Path.Combine(_root, name);
    private static SkillPackageException Refused(Action a) => Assert.Throws<SkillPackageException>(a);

    [Fact]
    public void Creates_a_new_skill_the_catalog_can_read()
    {
        string text = SkillSave.Save(_root, Req("weekly-recap", null, ("references/style.md", "Be brief.")), new string[0]);
        Assert.Contains("Created", text);
        Assert.Equal("Be brief.", File.ReadAllText(Path.Combine(Dir("weekly-recap"), "references", "style.md")));
        string error;
        Assert.NotNull(SkillCatalog.Parse(File.ReadAllText(Path.Combine(Dir("weekly-recap"), "SKILL.md")), Dir("weekly-recap"), null, "user", out error));
        Assert.Empty(Directory.GetDirectories(_root).Where(d => Path.GetFileName(d).StartsWith(".tmp-")));
    }

    [Fact]
    public void An_update_writes_only_what_is_listed_and_keeps_the_previous_copy()
    {
        SkillSave.Save(_root, Req("recap", null, ("a.md", "A1"), ("b.md", "B1")), new string[0]);
        var up = new SkillSaveRequest { Name = "recap" };
        up.Files["a.md"] = "A2";
        up.Remove.Add("b.md");
        SkillSave.Save(_root, up, new string[0]);
        Assert.Equal("A2", File.ReadAllText(Path.Combine(Dir("recap"), "a.md")));
        Assert.False(File.Exists(Path.Combine(Dir("recap"), "b.md")));
        Assert.Contains("1.", File.ReadAllText(Path.Combine(Dir("recap"), "SKILL.md"))); // untouched
        string old = Directory.GetDirectories(Path.Combine(Dir("recap"), SkillSave.HistoryDir)).Single();
        Assert.Equal("A1", File.ReadAllText(Path.Combine(old, "a.md")));
        Assert.Equal("B1", File.ReadAllText(Path.Combine(old, "b.md")));
    }

    [Fact]
    public void Keeps_only_the_last_five_versions_and_never_copies_the_history_into_itself()
    {
        SkillSave.Save(_root, Req("recap"), new string[0]);
        var t = new DateTime(2026, 1, 1, 10, 0, 0);
        for (int i = 0; i < 7; i++) SkillSave.Save(_root, Req("recap", Md("recap", "v" + i)), new string[0], () => t.AddMinutes(i));
        string[] kept = Directory.GetDirectories(Path.Combine(Dir("recap"), SkillSave.HistoryDir)).Select(Path.GetFileName).OrderBy(x => x).ToArray();
        Assert.Equal(5, kept.Length);
        Assert.Equal("20260101-100200-000", kept[0]); // the two oldest were dropped
        Assert.False(Directory.Exists(Path.Combine(Dir("recap"), SkillSave.HistoryDir, kept[4], SkillSave.HistoryDir)));
    }

    [Fact]
    public void Refuses_a_marketplace_skill_and_an_IT_name()
    {
        Directory.CreateDirectory(Dir("from-market"));
        File.WriteAllText(Path.Combine(Dir("from-market"), "SKILL.md"), Md("from-market"));
        File.WriteAllText(Path.Combine(Dir("from-market"), SkillPackage.SourceMarker), "{}");
        Assert.Equal("marketplace_skill", Refused(() => SkillSave.Save(_root, Req("from-market"), new string[0])).Code);
        Assert.Equal("it_skill", Refused(() => SkillSave.Save(_root, Req("company-style"), new[] { "company-style" })).Code);
    }

    [Theory]
    [InlineData("../evil.md")]
    [InlineData("a/../../evil.md")]
    [InlineData("C:/evil.md")]
    [InlineData(".history/x.md")]
    [InlineData("SKILL.md")]
    [InlineData("nul.md")]
    [InlineData("refs/COM1.txt")]
    [InlineData("run.exe")]
    [InlineData("deck.pptx")]
    public void Refuses_unsafe_or_non_text_paths_and_writes_nothing(string path)
    {
        Assert.Throws<SkillPackageException>(() => SkillSave.Save(_root, Req("recap", null, (path, "x")), new string[0]));
        Assert.False(Directory.Exists(Dir("recap")));
    }

    [Fact]
    public void Refuses_a_bad_name_a_mismatched_frontmatter_name_and_a_missing_SKILL_md_on_create()
    {
        Assert.Equal("bad_name", Refused(() => SkillSave.Save(_root, Req("Bad Name"), new string[0])).Code);
        Assert.Equal("bad_name", Refused(() => SkillSave.Save(_root, Req("nul"), new string[0])).Code);
        Assert.Equal("bad_skill_md", Refused(() => SkillSave.Save(_root, Req("one", Md("two")), new string[0])).Code);
        Assert.Equal("bad_skill_md", Refused(() => SkillSave.Save(_root, Req("one", "no frontmatter description"), new string[0])).Code);
        Assert.Equal("no_skill_md", Refused(() => SkillSave.Save(_root, new SkillSaveRequest { Name = "one" }, new string[0])).Code);
    }

    [Fact]
    public void Refuses_a_file_over_the_marketplace_limit()
    {
        Assert.Equal("file_too_large", Refused(() => SkillSave.Save(_root, Req("big", null, ("a.md", new string('x', SkillCatalog.MaxFileBytes + 1))), new string[0])).Code);
    }

    [Fact]
    public void Stores_a_document_copy_under_templates_and_refuses_a_large_or_unknown_one()
    {
        string doc = Path.Combine(_root, "src.docx");
        Directory.CreateDirectory(_root);
        File.WriteAllBytes(doc, new byte[] { 1, 2, 3 });
        var r = Req("with-doc");
        r.DocumentPath = doc; r.DocumentName = "Q1 plan.docx";
        SkillSave.Save(_root, r, new string[0]);
        Assert.Equal(new byte[] { 1, 2, 3 }, File.ReadAllBytes(Path.Combine(Dir("with-doc"), "templates", "Q1 plan.docx")));

        File.WriteAllBytes(doc, new byte[SkillCatalog.MaxFileBytes + 1]);
        var big = Req("big-doc"); big.DocumentPath = doc; big.DocumentName = "a.docx";
        Assert.Equal("file_too_large", Refused(() => SkillSave.Save(_root, big, new string[0])).Code);
        var odd = Req("odd-doc"); odd.DocumentPath = doc; odd.DocumentName = "a.docm";
        Assert.Equal("bad_file", Refused(() => SkillSave.Save(_root, odd, new string[0])).Code);
        Assert.False(Directory.Exists(Dir("big-doc")));
    }

    [Fact]
    public void Removing_a_file_that_is_not_there_is_refused_before_anything_changes()
    {
        SkillSave.Save(_root, Req("recap", null, ("a.md", "A1")), new string[0]);
        var up = new SkillSaveRequest { Name = "recap" };
        up.Files["a.md"] = "A2";
        up.Remove.Add("missing.md");
        Assert.Equal("not_found", Refused(() => SkillSave.Save(_root, up, new string[0])).Code);
        Assert.Equal("A1", File.ReadAllText(Path.Combine(Dir("recap"), "a.md")));
        Assert.False(Directory.Exists(Path.Combine(Dir("recap"), SkillSave.HistoryDir)));
    }

    [Fact]
    public void The_create_skill_skills_in_the_package_load()
    {
        string dir = AppContext.BaseDirectory;
        while (dir != null && !Directory.Exists(Path.Combine(dir, "deploy", "skills"))) dir = Path.GetDirectoryName(dir);
        Assert.NotNull(dir);
        foreach (string app in new[] { "Word", "Excel", "PowerPoint" })
        {
            var skills = SkillCatalog.Load(Path.Combine(dir, "deploy", "skills", app), Path.Combine(_root, "none"));
            Assert.Contains(skills, sk => sk.Name == "create-skill" && sk.UserInvocable);
        }
    }
}
