using System;
using System.IO;
using System.Text.Json;
using OfficeAi.Shared;
using Xunit;

public class SkillImagesTests : IDisposable
{
    private readonly string _root = Path.Combine(Path.GetTempPath(), "od-img-" + Guid.NewGuid().ToString("N"));
    public SkillImagesTests() { Directory.CreateDirectory(_root); }
    public void Dispose() { try { Directory.Delete(_root, true); } catch { } }

    private string File_(string name, int size) { string p = Path.Combine(_root, name); using (var f = File.Create(p)) f.SetLength(size); return p; }
    private static JsonElement Json(string s) => JsonDocument.Parse(s).RootElement;
    private static string J(string path) => path.Replace("\\", "\\\\");

    [Fact]
    public void AnImageGoesUnderTemplatesImages()
    {
        string p = File_("Logo.PNG", 100);
        var r = SkillImages.Read(Json("[{\"path\":\"" + J(p) + "\"}]"));
        Assert.Equal(p, r["templates/images/Logo.PNG"]);
    }

    [Fact]
    public void ANameCanBeGivenAndIsMadeSafe()
    {
        string p = File_("a.jpg", 100);
        var r = SkillImages.Read(Json("[{\"path\":\"" + J(p) + "\",\"name\":\"..\\\\x\\\\logo.jpeg\"}]"));
        Assert.Contains("templates/images/logo.jpeg", r.Keys);
    }

    [Theory]
    [InlineData("a.bmp")]
    [InlineData("a.exe")]
    [InlineData("a")]
    public void OtherTypesAreRefused(string name)
    {
        string p = File_(name, 10);
        var ex = Assert.Throws<SkillPackageException>(() => SkillImages.Read(Json("[{\"path\":\"" + J(p) + "\"}]")));
        Assert.Contains("not an image type", ex.Message);
    }

    [Fact]
    public void ANonImageFileCannotBeSmuggledInUnderAnImageName()
    {
        string p = File_("secrets.txt", 10);
        var ex = Assert.Throws<SkillPackageException>(() => SkillImages.Read(Json("[{\"path\":\"" + J(p) + "\",\"name\":\"logo.png\"}]")));
        Assert.Contains("secrets.txt", ex.Message);
        Assert.Contains("not an image type", ex.Message);
    }

    [Fact]
    public void AMissingFileANetworkPathAndTwoOfTheSameNameAreRefused()
    {
        Assert.Throws<SkillPackageException>(() => SkillImages.Read(Json("[{\"path\":\"C:\\\\nope\\\\x.png\"}]")));
        Assert.Throws<SkillPackageException>(() => SkillImages.Read(Json("[{\"path\":\"\\\\\\\\server\\\\share\\\\x.png\"}]")));
        string p = File_("d.png", 10);
        Assert.Throws<SkillPackageException>(() => SkillImages.Read(Json("[{\"path\":\"" + J(p) + "\"},{\"path\":\"" + J(p) + "\"}]")));
    }

    [Fact]
    public void FiveMegabytesIsTheLimitAndSkillSaveStoresTheFile()
    {
        string big = File_("big.png", (int)SkillSave.MaxImageBytes + 1);
        Assert.Contains("at most 5 MB", Assert.Throws<SkillPackageException>(() => SkillImages.Read(Json("[{\"path\":\"" + J(big) + "\"}]"))).Message);
        string ok = File_("ok.png", 300 * 1024); // over the 256 KB of other files
        string skills = Path.Combine(_root, "skills");
        var req = new SkillSaveRequest { Name = "logo", SkillMd = "---\nname: logo\ndescription: Uses a logo.\n---\nUse templates/images/ok.png.", CopiedFiles = SkillImages.Read(Json("[{\"path\":\"" + J(ok) + "\"}]")) };
        SkillSave.Save(skills, req, null);
        Assert.True(File.Exists(Path.Combine(skills, "logo", "templates", "images", "ok.png")));
    }

    [Fact]
    public void AnEmailAttachmentImageIsKeptUpToFiveMegabytes()
    {
        Assert.Null(SkillEmailTemplate.Classify("logo.png", 3 * 1024 * 1024));
        Assert.NotNull(SkillEmailTemplate.Classify("logo.png", 6 * 1024 * 1024));
        Assert.NotNull(SkillEmailTemplate.Classify("doc.pdf", 300 * 1024));
    }
}
