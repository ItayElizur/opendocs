using System.Collections.Generic;
using System.IO;
using System.Linq;
using Xunit;
using OfficeAi.Shared;

public class ModePolicyTests
{
    private static readonly string[] All = { "readOnly", "commentOnly", "trackChanges", "fullAutonomy" };
    private static readonly string[] Apps = { "Word", "Excel", "PowerPoint", "Outlook" };

    [Fact]
    public void Parse_EachAppGetsOnlyItsOwnList()
    {
        var p = ModePolicy.Parse("{ \"disabledModes\": { \"outlook\": [\"fullAutonomy\"], \"Word\": [\"TRACKCHANGES\", \"fullAutonomy\"] } }");
        Assert.Equal(new[] { "fullAutonomy" }, p.Disabled["Outlook"]);
        Assert.Equal(new[] { "trackChanges", "fullAutonomy" }, p.Disabled["Word"]);
        Assert.Empty(p.Disabled["Excel"]);
        Assert.Empty(p.Disabled["PowerPoint"]);
    }

    [Fact]
    public void Parse_Approvals_PerAppAndTool_WithWildcard()
    {
        var p = ModePolicy.Parse("{ \"requireApproval\": { \"excel\": { \"*\": [\"trackChanges\"], \"save\": [] }, \"Outlook\": { \"delete_email\": [\"commentOnly\", \"TrackChanges\"] } } }");
        Assert.Equal(new[] { "trackChanges" }, p.Approvals["Excel"]["*"]);
        Assert.Empty(p.Approvals["Excel"]["save"]);
        Assert.Equal(new[] { "commentOnly", "trackChanges" }, p.Approvals["Outlook"]["delete_email"]);
        Assert.Empty(p.Approvals["Word"]);
        foreach (var app in Apps) Assert.Empty(p.Disabled[app]);
    }

    [Theory]
    [InlineData("{ \"disabledModes\": {} }")]
    [InlineData("{ \"disabledModes\": { \"Word\": [] }, \"requireApproval\": { \"Word\": {} } }")]
    [InlineData("{ \"_comment\": \"x\" }")]
    public void Parse_NothingListed_NoRules(string json)
    {
        var p = ModePolicy.Parse(json);
        foreach (var app in Apps) { Assert.Empty(p.Disabled[app]); Assert.Empty(p.Approvals[app]); }
    }

    [Fact]
    public void Parse_AllowsCommentsAndTrailingCommas()
    {
        Assert.Equal(new[] { "fullAutonomy" }, ModePolicy.Parse("{ // admin note\n \"disabledModes\": { \"Excel\": [\"fullAutonomy\",], }, }").Disabled["Excel"]);
    }

    [Theory]
    [InlineData("{ \"disabledModes\": { \"Outlook\": [\"fullAutonmy\"] } }")] // mode typo
    [InlineData("{ \"disabledModes\": { \"Outlok\": [\"fullAutonomy\"] } }")] // app typo
    [InlineData("{ \"disabledModes\": { \"Word\": [1] } }")]
    [InlineData("{ \"disabledModes\": { \"Word\": \"fullAutonomy\" } }")]
    [InlineData("{ \"disabledModes\": [\"fullAutonomy\"] }")] // the old all-apps shape
    [InlineData("{ \"requireApproval\": { \"Excel\": { \"*\": [\"trackChanges\", \"fullAutonmy\"] } } }")] // mode typo
    [InlineData("{ \"requireApproval\": { \"Exel\": { \"*\": [\"trackChanges\"] } } }")] // app typo
    [InlineData("{ \"requireApproval\": { \"Excel\": [\"trackChanges\"] } }")]
    [InlineData("[\"fullAutonomy\"]")]
    [InlineData("{ not json")]
    public void Parse_BrokenPolicy_FailsClosedForEveryApp(string json)
    {
        var p = ModePolicy.Parse(json);
        foreach (var app in Apps) Assert.Equal(All, p.Disabled[app]);
    }

    [Fact]
    public void Load_MissingFile_NoRules()
    {
        var p = ModePolicy.Load(Path.Combine(Path.GetTempPath(), "no-such-dir-opendocs", "policy.json"));
        foreach (var app in Apps) { Assert.Empty(p.Disabled[app]); Assert.Empty(p.Approvals[app]); }
    }

    // The copy the installer ships must parse with no mode switched off - a typo there would lock every mode for
    // everyone - and must hold the default approvals: Excel, PowerPoint and Outlook ask before every change in their
    // third tier ("Edits/Actions with approval"), Outlook also before a delete in Draft only, and Full autonomy never asks.
    [Fact]
    public void ShippedPolicy_DisablesNothing_AndHasTheDefaultApprovals()
    {
        var p = ModePolicy.Load(Path.Combine(RepoRoot(), "deploy", "policy.json"));
        foreach (var app in Apps)
        {
            Assert.Empty(p.Disabled[app]);
            foreach (var modes in p.Approvals[app].Values) Assert.DoesNotContain("fullAutonomy", modes);
        }
        Assert.Equal(new[] { "save_skill" }, p.Approvals["Word"].Keys.ToArray()); // Word asks only before saving a skill
        Assert.Equal(new[] { "trackChanges" }, p.Approvals["Word"]["save_skill"]);
        Assert.Equal(new[] { "trackChanges" }, p.Approvals["Excel"]["*"]);
        Assert.Equal(new[] { "trackChanges" }, p.Approvals["PowerPoint"]["*"]);
        Assert.Equal(new[] { "trackChanges" }, p.Approvals["Outlook"]["*"]);
        Assert.Equal(new[] { "commentOnly", "trackChanges" }, p.Approvals["Outlook"]["delete_email"]);
        Assert.Null(p.SkillServer); // shipped without a marketplace: no Marketplace screen until IT sets one
        Assert.Null(p.AiDefaults); // shipped without AI defaults: users start with the add-in's own
    }

    [Fact]
    public void AiDefaults_ReadsTheConnection_TrimsTheSlash_EmptyCountsAsLeftOut()
    {
        var d = ModePolicy.Parse("{ \"aiDefaults\": { \"provider\": \"Custom\", \"baseUrl\": \" https://llm.contoso.local/v1/ \", \"model\": \"qwen3\", \"apiKey\": \"\" } }").AiDefaults;
        Assert.Equal("custom", d.Provider);
        Assert.Equal("https://llm.contoso.local/v1", d.BaseUrl);
        Assert.Equal("qwen3", d.Model);
        Assert.Null(d.ApiKey);
        var only = ModePolicy.Parse("{ \"aiDefaults\": { \"provider\": \"anthropic\" } }").AiDefaults;
        Assert.Equal("anthropic", only.Provider);
        Assert.Null(only.BaseUrl);
        Assert.Equal("{\"provider\":\"custom\",\"baseUrl\":\"https://llm.contoso.local/v1\",\"model\":\"qwen3\",\"apiKey\":null,\"viewImages\":null,\"locked\":false,\"models\":[]}", ModePolicy.AiDefaultsJson(d));
        Assert.Equal("null", ModePolicy.AiDefaultsJson(null));
        Assert.Null(d.ViewImages);
        Assert.True(ModePolicy.Parse("{ \"aiDefaults\": { \"provider\": \"custom\", \"viewImages\": true } }").AiDefaults.ViewImages);
        Assert.False(ModePolicy.Parse("{ \"aiDefaults\": { \"provider\": \"openai\", \"viewImages\": false } }").AiDefaults.ViewImages);
        Assert.Null(ModePolicy.Parse("{ \"aiDefaults\": { \"provider\": \"custom\", \"viewImages\": \"yes\" } }").AiDefaults.ViewImages); // not a JSON true or false: the page's default
    }

    [Fact]
    public void AiDefaults_Locked_KeepsTheModelList_AndABrokenOneStaysLocked()
    {
        var d = ModePolicy.Parse("{ \"aiDefaults\": { \"provider\": \"custom\", \"baseUrl\": \"https://llm.contoso.local/v1\", \"locked\": true, \"models\": [\"a\", \" b \", \"a\"] } }").AiDefaults;
        Assert.True(d.Locked);
        Assert.Equal(new[] { "a", "b" }, d.Models);

        foreach (var bad in new[] { "\"provider\": \"nope\", \"locked\": true", "\"provider\": \"custom\", \"locked\": \"yes\", \"models\": \"a\"" })
        {
            var broken = ModePolicy.Parse("{ \"aiDefaults\": { " + bad + " } }").AiDefaults;
            Assert.True(broken.Locked);
            Assert.Null(broken.BaseUrl);
            Assert.Null(broken.ApiKey);
        }
    }

    // The provider ids exist in C# (what policy.json may name) and in TypeScript (what the page knows); they must agree.
    [Fact]
    public void AiProviders_MatchTheTypeScriptAiProviderId()
    {
        string types = File.ReadAllText(Path.Combine(OfficeAi.Shared.Tests.TierListsAgreeTests.Repo(), "shared", "web-src", "ai-provider", "types.ts"));
        var m = System.Text.RegularExpressions.Regex.Match(types, @"export type AiProviderId\s*=([^\r\n]*)");
        Assert.True(m.Success, "AiProviderId not found in types.ts");
        var ts = System.Text.RegularExpressions.Regex.Matches(m.Groups[1].Value, "'([^']+)'").Cast<System.Text.RegularExpressions.Match>().Select(x => x.Groups[1].Value);
        Assert.Equal(ts.OrderBy(x => x), ModePolicy.AiProviders.OrderBy(x => x));
    }

    [Theory]
    [InlineData("null")]
    [InlineData("\"custom\"")]
    [InlineData("{ }")]
    [InlineData("{ \"provider\": \"mistral\" }")]
    [InlineData("{ \"provider\": \"\" }")]
    [InlineData("{ \"provider\": \"custom\", \"baseUrl\": \"llm.local/v1\" }")]
    [InlineData("{ \"provider\": \"custom\", \"baseUrl\": \"file:///C:/x\" }")]
    // Only custom uses a baseUrl; openai would silently go to api.openai.com instead of the gateway.
    [InlineData("{ \"provider\": \"openai\", \"baseUrl\": \"https://gateway.internal/v1\" }")]
    [InlineData("{ \"provider\": \"anthropic\", \"baseUrl\": \"https://gateway.internal\" }")]
    public void AiDefaults_ABadValueOnlyDropsTheDefaults(string value)
    {
        var p = ModePolicy.Parse("{ \"disabledModes\": { \"Word\": [\"fullAutonomy\"] }, \"aiDefaults\": " + value + " }");
        Assert.Null(p.AiDefaults);
        Assert.Equal(new[] { "fullAutonomy" }, p.Disabled["Word"]);
        Assert.Empty(p.Disabled["Excel"]);
    }

    [Fact]
    public void SkillServer_ReadsUrlAndUpload_TrimsTheSlash_DefaultsUploadOn()
    {
        var s = ModePolicy.Parse("{ \"skillServer\": { \"url\": \" https://skills.contoso.local/api/ \", \"allowUpload\": false } }").SkillServer;
        Assert.Equal("https://skills.contoso.local/api", s.Url);
        Assert.False(s.AllowUpload);
        Assert.True(ModePolicy.Parse("{ \"skillServer\": { \"url\": \"https://s.local\" } }").SkillServer.AllowUpload);
        Assert.Equal("http://localhost:8080", ModePolicy.Parse("{ \"skillServer\": { \"url\": \"http://localhost:8080\" } }").SkillServer.Url);
    }

    [Theory]
    [InlineData("null")]
    [InlineData("\"\"")]
    [InlineData("{ \"url\": null }")]
    [InlineData("{ \"url\": \"\" }")]
    [InlineData("{ \"url\": \"   \" }")]
    [InlineData("\"https://s.local\"")]
    [InlineData("{ }")]
    [InlineData("{ \"url\": 5 }")]
    [InlineData("{ \"url\": \"skills.local\" }")]
    [InlineData("{ \"url\": \"http://skills.local\" }")]
    [InlineData("{ \"url\": \"ftp://skills.local\" }")]
    [InlineData("{ \"url\": \"javascript:alert(1)\" }")]
    [InlineData("{ \"url\": \"https://s.local/?x=1\" }")]
    [InlineData("{ \"url\": \"https://s.local/#x\" }")]
    public void SkillServer_ABadValueOnlyDropsTheMarketplace(string value)
    {
        var p = ModePolicy.Parse("{ \"disabledModes\": { \"Word\": [\"fullAutonomy\"] }, \"skillServer\": " + value + " }");
        Assert.Null(p.SkillServer);
        // Not a safety rule: the rest of the policy still holds, and no app has every mode switched off.
        Assert.Equal(new[] { "fullAutonomy" }, p.Disabled["Word"]);
        Assert.Empty(p.Disabled["Excel"]);
    }

    [Theory]
    [InlineData("\"false\"")]
    [InlineData("\"true\"")]
    [InlineData("0")]
    [InlineData("null")]
    public void SkillServer_AnUploadSwitchThatIsNotABooleanTurnsUploadOff(string value)
    {
        var s = ModePolicy.Parse("{ \"skillServer\": { \"url\": \"https://s.local\", \"allowUpload\": " + value + " } }").SkillServer;
        Assert.NotNull(s);
        Assert.False(s.AllowUpload);
    }

    [Fact]
    public void SkillServerJson_IsWhatThePageReads()
    {
        Assert.Equal("null", ModePolicy.SkillServerJson(null));
        Assert.Equal("{\"url\":\"https://s.local\",\"allowUpload\":true}",
            ModePolicy.SkillServerJson(new ModePolicy.SkillServerPolicy { Url = "https://s.local", AllowUpload = true }));
    }

    // A tool name is the administrator's to get right: one the app does not have is kept as written (the page ignores
    // it) and does not switch anything off.
    [Fact]
    public void Parse_UnknownToolName_IsKeptAndSwitchesNothingOff()
    {
        var p = ModePolicy.Parse("{ \"requireApproval\": { \"Excel\": { \"Write Cells\": [\"trackChanges\"] } } }");
        Assert.Equal(new[] { "trackChanges" }, p.Approvals["Excel"]["Write Cells"]);
        foreach (var app in Apps) Assert.Empty(p.Disabled[app]);
    }

    [Fact]
    public void Blocks_OnlyADisabledOrUnreportedModeWhenThePolicyDisablesSomething()
    {
        var none = new HashSet<string>();
        var noFull = new HashSet<string> { "fullAutonomy" };
        Assert.False(ModePolicy.Blocks(none, null));
        Assert.False(ModePolicy.Blocks(none, EditingMode.FullAutonomy));
        Assert.True(ModePolicy.Blocks(noFull, EditingMode.FullAutonomy));
        Assert.True(ModePolicy.Blocks(noFull, null));
        Assert.False(ModePolicy.Blocks(noFull, EditingMode.TrackChanges));
    }

    [Fact]
    public void WireName_MatchesEnumOrder()
    {
        Assert.Equal("readOnly", ModePolicy.WireName(EditingMode.ReadOnly));
        Assert.Equal("fullAutonomy", ModePolicy.WireName(EditingMode.FullAutonomy));
    }

    internal static string RepoRoot()
    {
        string dir = System.AppContext.BaseDirectory;
        while (dir != null && !File.Exists(Path.Combine(dir, "CLAUDE.md"))) dir = Path.GetDirectoryName(dir);
        Assert.True(dir != null, "repo root (CLAUDE.md) not found above the test folder");
        return dir;
    }

    [Theory]
    [InlineData("{ }", true)]
    [InlineData("{ \"memory\": true }", true)]
    [InlineData("{ \"memory\": false }", false)]
    [InlineData("{ \"memory\": \"no\" }", false)]
    public void Memory_IsOnUnlessFalseOrBad_AndNeverSwitchesModesOff(string json, bool on)
    {
        var p = ModePolicy.Parse(json);
        Assert.Equal(on, p.Memory);
        Assert.Empty(p.Disabled["Word"]);
    }
}
