using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using Xunit;
using OfficeAi.Shared;

public class SkillPackageTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "SkillPackageTests-" + Guid.NewGuid().ToString("N"));
    private readonly List<string> _junctions = new List<string>();
    private string Word => Path.Combine(_root, "WordAiAddIn", "Skills");
    private string Outlook => Path.Combine(_root, "OutlookAiAddIn", "Skills");

    public void Dispose()
    {
        foreach (var link in _junctions) if (Directory.Exists(link)) Directory.Delete(link);
        if (Directory.Exists(_root)) Directory.Delete(_root, true);
    }

    private static string Md(string name) => "---\nname: " + name + "\ndescription: Writes the report.\n---\n\n1. Read.\n";

    // A zip with any entry names (ZipArchive does not refuse unsafe ones) and, per entry, an optional Unix mode.
    private static byte[] Zip(params (string Name, string Text, int Mode)[] entries)
    {
        using (var ms = new MemoryStream())
        {
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
                foreach (var (name, text, mode) in entries)
                {
                    ZipArchiveEntry e = zip.CreateEntry(name);
                    if (mode != 0) e.ExternalAttributes = mode << 16;
                    if (text != null) using (var w = new StreamWriter(e.Open(), new UTF8Encoding(false))) w.Write(text);
                }
            return ms.ToArray();
        }
    }
    private static byte[] Skill(string name, params (string, string, int)[] more) => Zip(new[] { ("SKILL.md", Md(name), 0) }.Concat(more).ToArray());

    private void Install(byte[] zip, string name, string id, bool replace = false, params string[] roots) =>
        SkillPackage.Install(zip, SkillPackage.Sha256Hex(zip), name, id, "https://s.local", roots.Length > 0 ? roots : new[] { Word }, replace);

    private static string Code(Action a) => Assert.Throws<SkillPackageException>(a).Code;

    private void Junction(string link, string target)
    {
        _junctions.Add(link);
        var p = Process.Start(new ProcessStartInfo("cmd.exe", "/c mklink /J \"" + link + "\" \"" + target + "\"") { CreateNoWindow = true, UseShellExecute = false });
        p.WaitForExit();
        Assert.True(Directory.Exists(link), "junction created");
    }

    [Fact]
    public void Install_WritesEveryApp_AndTheSkillLoadsWithItsMarkerHidden()
    {
        Install(Skill("weekly", ("refs/a.md", "A", 0)), "weekly", "k7f2m9qx4d", false, Word, Outlook);

        foreach (string root in new[] { Word, Outlook })
        {
            Assert.Equal("A", File.ReadAllText(Path.Combine(root, "weekly", "refs", "a.md")));
            var skills = SkillCatalog.Load(Path.Combine(_root, "none"), root);
            Assert.Equal(new[] { "weekly" }, skills.Select(s => s.Name));
            Assert.Equal(new[] { "refs/a.md" }, skills[0].Files); // the marker is a dot-file: never shown to the model
            Assert.Empty(Directory.GetDirectories(root, ".*")); // no temp folder left behind
        }
        var listed = SkillPackage.ScanUserRoot("Word", Word).Single();
        Assert.Equal(("weekly", "marketplace", "k7f2m9qx4d", "https://s.local"), (listed.Name, listed.Source, listed.Id, listed.Server));
    }

    [Fact]
    public void Install_RefusesAChecksumOrNameMismatch_AndWritesNothing()
    {
        byte[] zip = Skill("weekly");
        Assert.Equal("sha_mismatch", Code(() => SkillPackage.Install(zip, new string('0', 64), "weekly", "id1", "s", new[] { Word }, false)));
        Assert.Equal("name_mismatch", Code(() => Install(zip, "other", "id1")));
        Assert.False(Directory.Exists(Word));
    }

    [Fact]
    public void Install_RefusesUnsafeOrUnloadableZips()
    {
        var cases = new List<(string Code, byte[] Zip)>
        {
            ("unsafe_path", Skill("x", ("../evil.md", "x", 0))),
            ("unsafe_path", Skill("x", ("/abs.md", "x", 0))),
            ("unsafe_path", Skill("x", ("C:/x.md", "x", 0))),
            ("unsafe_path", Skill("x", ("refs\\..\\..\\x.md", "x", 0))),
            ("unsafe_path", Skill("x", ("a:b.md", "x", 0))),
            // Windows drops a trailing dot or space: these would be written over the SKILL.md that was checked.
            ("unsafe_path", Skill("x", ("SKILL.md.", Md("other"), 0))),
            ("unsafe_path", Skill("x", ("SKILL.md ", Md("other"), 0))),
            ("unsafe_path", Skill("x", ("refs./a.md", "x", 0))),
            ("symlink", Skill("x", ("link", "/etc/passwd", 0xA1FF))),
            ("duplicate_path", Skill("x", ("refs/a.md", "a", 0), ("refs/A.md", "A", 0))),
            ("file_too_large", Skill("x", ("big.md", new string('x', 256 * 1024 + 1), 0))),
            ("no_skill_md", Zip(("README.md", "x", 0))),
            ("bad_skill_md", Zip(("SKILL.md", "---\nname: x\n---\n", 0))),
        };
        foreach (var c in cases) Assert.Equal(c.Code, Code(() => Install(c.Zip, "x", "id1")));
        Assert.Equal("bad_zip", Code(() => Install(Encoding.UTF8.GetBytes("not a zip"), "x", "id1")));
        Assert.False(Directory.Exists(Path.Combine(Word, "x")));
    }

    [Fact]
    public void Install_DropsDotEntriesAndMacFolders()
    {
        Install(Skill("x", (".DS_Store", "x", 0), ("__MACOSX/._SKILL.md", "x", 0), ("refs/.hidden", "x", 0)), "x", "id1");
        Assert.Equal(new[] { "SKILL.md" }, Directory.GetFiles(Path.Combine(Word, "x"), "*", SearchOption.AllDirectories)
            .Select(Path.GetFileName).Where(f => f != SkillPackage.SourceMarker));
    }

    [Fact]
    public void Install_NeverOverwritesTheUsersOwnSkill_UnlessAskedTo()
    {
        Directory.CreateDirectory(Path.Combine(Word, "glossary"));
        File.WriteAllText(Path.Combine(Word, "glossary", "SKILL.md"), Md("glossary"));

        Assert.Equal("exists", Code(() => Install(Skill("glossary", ("mine.md", "server", 0)), "glossary", "id1")));
        Assert.Equal(Md("glossary"), File.ReadAllText(Path.Combine(Word, "glossary", "SKILL.md")));
        Assert.Equal("own", SkillPackage.ScanUserRoot("Word", Word).Single().Source);

        Install(Skill("glossary", ("mine.md", "server", 0)), "glossary", "id1", replace: true);
        Assert.Equal("server", File.ReadAllText(Path.Combine(Word, "glossary", "mine.md")));
        Assert.Equal("marketplace", SkillPackage.ScanUserRoot("Word", Word).Single().Source);
    }

    [Fact]
    public void Install_TheSameIdAgainNeedsNoReplace_ADifferentIdDoes()
    {
        Install(Skill("x"), "x", "id1");
        Install(Skill("x", ("new.md", "n", 0)), "x", "id1");
        Assert.True(File.Exists(Path.Combine(Word, "x", "new.md")));
        Assert.Equal("exists", Code(() => Install(Skill("x"), "x", "id2")));
    }

    [Fact]
    public void Install_IsAllOrNothingAcrossApps()
    {
        Directory.CreateDirectory(Path.Combine(Outlook, "x"));
        File.WriteAllText(Path.Combine(Outlook, "x", "SKILL.md"), Md("x"));
        Assert.Equal("exists", Code(() => Install(Skill("x"), "x", "id1", false, Word, Outlook)));
        Assert.False(Directory.Exists(Path.Combine(Word, "x"))); // Word was not written before Outlook refused
    }

    [Fact]
    public void Install_AFailedSwapKeepsTheOldSkill()
    {
        Install(Skill("x", ("old.md", "old", 0)), "x", "id1");
        // An open handle inside the installed folder makes moving it away fail, as an antivirus scan or an editor can.
        using (new FileStream(Path.Combine(Word, "x", "old.md"), FileMode.Open, FileAccess.Read, FileShare.None))
            Assert.ThrowsAny<IOException>(() => Install(Skill("x", ("new.md", "new", 0)), "x", "id1"));
        Assert.Equal("old", File.ReadAllText(Path.Combine(Word, "x", "old.md")));
        Assert.False(File.Exists(Path.Combine(Word, "x", "new.md")));
        Assert.Empty(Directory.GetDirectories(Word, ".*"));
    }

    [Fact]
    public void Uninstall_RemovesOnlyWhatThePaneInstalled()
    {
        Install(Skill("x"), "x", "id1");
        Directory.CreateDirectory(Path.Combine(Word, "mine"));
        File.WriteAllText(Path.Combine(Word, "mine", "SKILL.md"), Md("mine"));

        SkillPackage.Uninstall(new[] { Word }, "x");
        Assert.False(Directory.Exists(Path.Combine(Word, "x")));
        Assert.Equal("not_marketplace", Code(() => SkillPackage.Uninstall(new[] { Word }, "mine")));
        Assert.True(File.Exists(Path.Combine(Word, "mine", "SKILL.md")));
        Assert.Equal("not_installed", Code(() => SkillPackage.Uninstall(new[] { Word }, "x")));
        Assert.Equal("bad_name", Code(() => SkillPackage.Uninstall(new[] { Word }, "..\\mine")));
        Assert.Equal("bad_name", Code(() => SkillPackage.Uninstall(new[] { Word }, "x\n")));
    }

    [Fact]
    public void RemoveOwn_RecyclesOnlyTheUsersOwnFolder()
    {
        Install(Skill("x"), "x", "id1");
        Directory.CreateDirectory(Path.Combine(Word, "mine"));
        File.WriteAllText(Path.Combine(Word, "mine", "SKILL.md"), Md("mine"));
        var recycled = new List<string>();

        Assert.Equal("not_own", Code(() => SkillPackage.RemoveOwn(Word, "x", recycled.Add)));
        Assert.Equal("not_installed", Code(() => SkillPackage.RemoveOwn(Word, "gone", recycled.Add)));
        Assert.Equal("bad_name", Code(() => SkillPackage.RemoveOwn(Word, "..\\x", recycled.Add)));
        Junction(Path.Combine(Word, "linked"), Path.Combine(Word, "mine"));
        Assert.Equal("not_installed", Code(() => SkillPackage.RemoveOwn(Word, "linked", recycled.Add)));
        Assert.Empty(recycled);

        SkillPackage.RemoveOwn(Word, "mine", recycled.Add);
        Assert.Equal(new[] { Path.Combine(Word, "mine") }, recycled);
    }

    [Fact]
    public void Uninstall_IsAllOrNothingAcrossApps()
    {
        Install(Skill("x"), "x", "id1");
        Directory.CreateDirectory(Path.Combine(Outlook, "x"));
        File.WriteAllText(Path.Combine(Outlook, "x", "SKILL.md"), Md("x")); // Outlook's x is the user's own

        Assert.Equal("not_marketplace", Code(() => SkillPackage.Uninstall(new[] { Word, Outlook }, "x")));
        Assert.True(Directory.Exists(Path.Combine(Word, "x"))); // Word's was not deleted before Outlook refused

        Install(Skill("x"), "x", "id1", true, Outlook);
        SkillPackage.Uninstall(new[] { Word, Outlook }, "x");
        Assert.False(Directory.Exists(Path.Combine(Word, "x")));
        Assert.False(Directory.Exists(Path.Combine(Outlook, "x")));
    }

    [Fact]
    public void Uninstall_NeverFollowsALinkOutOfTheSkill()
    {
        Install(Skill("x"), "x", "id1");
        string outside = Path.Combine(_root, "Documents");
        Directory.CreateDirectory(outside);
        File.WriteAllText(Path.Combine(outside, "precious.docx"), "keep me");
        Junction(Path.Combine(Word, "x", "refs"), outside);

        SkillPackage.Uninstall(new[] { Word }, "x");

        Assert.False(Directory.Exists(Path.Combine(Word, "x")));
        Assert.Equal("keep me", File.ReadAllText(Path.Combine(outside, "precious.docx")));
    }

    [Fact]
    public void ScanUserRoot_TellsOwnPublishedAndMarketplaceApart_AndSkipsDotFolders()
    {
        Install(Skill("from-server"), "from-server", "id1");
        foreach (string n in new[] { "mine", "published", ".tmp-abc" })
        {
            Directory.CreateDirectory(Path.Combine(Word, n));
            File.WriteAllText(Path.Combine(Word, n, "SKILL.md"), Md(n.TrimStart('.')));
        }
        File.WriteAllText(Path.Combine(Word, "published", SkillPackage.PublishedMarker), "{\"id\":\"pub1\",\"server\":\"https://s.local\"}");

        var items = SkillPackage.ScanUserRoot("Word", Word).ToDictionary(i => i.Name);
        Assert.Equal(new[] { "from-server", "mine", "published" }, items.Keys.OrderBy(k => k));
        Assert.Equal(("marketplace", "id1"), (items["from-server"].Source, items["from-server"].Id));
        Assert.Equal(("own", null), (items["mine"].Source, items["mine"].PublishedId));
        Assert.Equal(("own", "pub1"), (items["published"].Source, items["published"].PublishedId));
    }

    // ---- Upload ----

    private string OwnSkill(string folder, string md, params (string Path, string Text)[] more)
    {
        string dir = Path.Combine(Word, folder);
        Directory.CreateDirectory(dir);
        File.WriteAllText(Path.Combine(dir, "SKILL.md"), md);
        foreach (var (path, text) in more)
        {
            string full = Path.Combine(dir, path.Replace('/', Path.DirectorySeparatorChar));
            Directory.CreateDirectory(Path.GetDirectoryName(full));
            File.WriteAllText(full, text);
        }
        return dir;
    }

    private static string[] Entries(byte[] zip)
    {
        using (var a = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read)) return a.Entries.Select(e => e.FullName).ToArray();
    }

    [Fact]
    public void PackFolder_PacksWhatSkillCatalogWouldLoad_SkillMdFirst()
    {
        string dir = OwnSkill("weekly", Md("weekly"), ("refs/b.md", "B"), ("a.md", "A"), (".git/config", "x"));
        PackedSkill p = SkillPackage.PackFolder(dir);
        Assert.Equal(("weekly", "Writes the report."), (p.Name, p.Description));
        Assert.Equal(new[] { "SKILL.md", "a.md", "refs/b.md" }, Entries(p.Zip));
        Assert.Equal(new[] { "a.md", "refs/b.md" }, p.Files.Select(f => f.Path));
        Assert.Null(p.PublishedId);
        // What the pane uploads installs again.
        Install(p.Zip, "weekly", "k7f2m9qx4d", false, Outlook);
    }

    [Fact]
    public void PackFolder_RefusesNoSkillMd_NoNameLine_AndMarketplaceInstalls()
    {
        string empty = Path.Combine(Word, "empty");
        Directory.CreateDirectory(empty);
        Assert.Equal("no_skill_md", Code(() => SkillPackage.PackFolder(empty)));
        // A big ordinary folder (Documents) says there is no SKILL.md, not that it is too big.
        for (int i = 0; i < 201; i++) File.WriteAllText(Path.Combine(empty, "f" + i + ".txt"), "x");
        Assert.Equal("no_skill_md", Code(() => SkillPackage.PackFolder(empty)));
        // The folder name would do for SkillCatalog, but the zip has no folder: the server needs name: in SKILL.md.
        string unnamed = OwnSkill("unnamed", "---\ndescription: d\n---\n");
        var ex = Assert.Throws<SkillPackageException>(() => SkillPackage.PackFolder(unnamed));
        Assert.Equal(("bad_skill_md", "SKILL.md needs a name: line."), (ex.Code, ex.Message));
        Install(Skill("from-server"), "from-server", "id1");
        Assert.Equal("from_marketplace", Code(() => SkillPackage.PackFolder(Path.Combine(Word, "from-server"))));
    }

    [Fact]
    public void PackFolder_NeverFollowsALink()
    {
        string outside = Path.Combine(_root, "outside");
        Directory.CreateDirectory(outside);
        File.WriteAllText(Path.Combine(outside, "secret.txt"), "s");
        string dir = OwnSkill("weekly", Md("weekly"));
        Junction(Path.Combine(dir, "linked"), outside);
        Assert.Equal(new[] { "SKILL.md" }, Entries(SkillPackage.PackFolder(dir).Zip));
    }

    [Fact]
    public void MarkPublished_ShowsTheFolderAsPublished_AndPackFolderReportsIt()
    {
        string dir = OwnSkill("weekly", Md("weekly"));
        SkillPackage.MarkPublished(dir, "pub1", "https://s.local");
        Assert.Equal("pub1", SkillPackage.PackFolder(dir).PublishedId);
        Assert.Equal("pub1", SkillPackage.ScanUserRoot("Word", Word).Single().PublishedId);
    }

    [Fact]
    public void CheckUploadZip_AcceptsSkillMdAtTheTopOrInOneFolder()
    {
        Assert.Equal(new[] { "SKILL.md", "refs/a.md" }, Entries(SkillPackage.CheckUploadZip(Skill("weekly", ("refs/a.md", "A", 0))).Zip));
        byte[] foldered = Zip(("weekly/SKILL.md", Md("weekly"), 0), ("weekly/refs/a.md", "A", 0));
        PackedSkill p = SkillPackage.CheckUploadZip(foldered);
        Assert.Equal("weekly", p.Name);
        Assert.Equal(new[] { "SKILL.md", "refs/a.md" }, Entries(p.Zip));
        Assert.Equal("no_skill_md", Code(() => SkillPackage.CheckUploadZip(Zip(("a/SKILL.md", Md("a"), 0), ("b/x.md", "x", 0)))));
        Assert.Equal("unsafe_path", Code(() => SkillPackage.CheckUploadZip(Zip(("SKILL.md", Md("a"), 0), ("../x.md", "x", 0)))));
    }

    private string MakeSkill(string root, string name, string body = "Do the thing.")
    {
        string dir = Path.Combine(root, name);
        Directory.CreateDirectory(Path.Combine(dir, "ref"));
        File.WriteAllText(Path.Combine(dir, "SKILL.md"), "---\nname: " + name + "\ndescription: Does a thing\n---\n" + body);
        File.WriteAllText(Path.Combine(dir, "ref", "a.md"), "x");
        return dir;
    }

    [Fact]
    public void FindDir_PrefersIt_ThenTheUsersFolder_AndRefusesBadOrMissingNames()
    {
        string own = MakeSkill(Word, "alpha");
        string it = MakeSkill(Path.Combine(_root, "it"), "alpha");
        Assert.Equal(it, SkillPackage.FindDir(Word, it, "alpha"));
        Assert.Equal(own, SkillPackage.FindDir(Word, null, "alpha"));
        Assert.Equal("not_installed", Assert.Throws<SkillPackageException>(() => SkillPackage.FindDir(Word, null, "beta")).Code);
        Assert.Equal("bad_name", Assert.Throws<SkillPackageException>(() => SkillPackage.FindDir(Word, null, "..\\x")).Code);
    }

    [Fact]
    public void ReadLocal_ReturnsInstructionsAndFiles_AndRefusesAFolderWithoutSkillMd()
    {
        var s = SkillPackage.ReadLocal(MakeSkill(Word, "alpha", "Step one."));
        Assert.Equal("alpha", s.name);
        Assert.Equal("Does a thing", s.description);
        Assert.Contains("Step one.", s.body);
        Assert.Contains(s.files, f => f.path == "ref/a.md" && f.size == 1);
        string json = System.Text.Json.JsonSerializer.Serialize(s); // what the pane receives
        Assert.Contains("\"description\":\"Does a thing\"", json);
        Assert.Contains("\"path\":\"ref/a.md\"", json);
        Directory.CreateDirectory(Path.Combine(Word, "empty"));
        Assert.Equal("not_installed", Assert.Throws<SkillPackageException>(() => SkillPackage.ReadLocal(Path.Combine(Word, "empty"))).Code);
    }
}
