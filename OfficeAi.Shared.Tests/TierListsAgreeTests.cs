using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Xunit;

namespace OfficeAi.Shared.Tests
{
    // The editing-mode tool lists exist twice: in C# (what the executor enforces) and in each add-in's entry.ts (what
    // the model is shown). CLAUDE.md warns they drift silently; these tests read both source files and compare.
    public class TierListsAgreeTests
    {
        internal static string Repo()
        {
            string dir = AppContext.BaseDirectory;
            while (dir != null && !File.Exists(Path.Combine(dir, "CLAUDE.md"))) dir = Path.GetDirectoryName(dir);
            Assert.True(dir != null, "repo root (CLAUDE.md) not found above the test folder");
            return dir;
        }

        private static string Read(string relative)
        {
            string text = File.ReadAllText(Path.Combine(Repo(), relative));
            return Regex.Replace(text, @"//[^\r\n]*", ""); // drop line comments so quoted words in them are not picked up
        }

        private static HashSet<string> CSharpSet(string relative, string field)
        {
            Match m = Regex.Match(Read(relative), field + @"\s*=\s*new\s+(?:System\.Collections\.Generic\.)?HashSet<string>\s*\{(.*?)\};", RegexOptions.Singleline);
            Assert.True(m.Success, field + " not found in " + relative);
            return new HashSet<string>(Regex.Matches(m.Groups[1].Value, "\"([^\"]+)\"").Cast<Match>().Select(x => x.Groups[1].Value));
        }

        private static HashSet<string> TsArray(string relative, string startMarker)
        {
            string text = Read(relative);
            int start = text.IndexOf(startMarker, StringComparison.Ordinal);
            Assert.True(start >= 0, startMarker + " not found in " + relative);
            int open = text.IndexOf('[', start);
            int close = text.IndexOf(']', open);
            return new HashSet<string>(Regex.Matches(text.Substring(open, close - open), "'([^']+)'").Cast<Match>().Select(x => x.Groups[1].Value));
        }

        private static void Same(HashSet<string> csharp, HashSet<string> ts, string what)
        {
            Assert.True(csharp.Count > 0 && ts.Count > 0, what + ": one side is empty");
            Assert.True(csharp.SetEquals(ts),
                what + ": only in C# [" + string.Join(", ", csharp.Except(ts)) + "] only in entry.ts [" + string.Join(", ", ts.Except(csharp)) + "]");
        }

        [Fact]
        public void Word_ReadOnlyTools()
        {
            Same(CSharpSet("WordAiAddIn/WordTools.cs", "AlwaysAllowedTools"),
                 TsArray("WordAiAddIn/web-src/entry.ts", "readOnlyTools:"), "Word read-only tools");
        }

        [Fact]
        public void Excel_ReadOnlyTools()
        {
            Same(CSharpSet("ExcelAiAddIn/ExcelTools.cs", "AlwaysAllowedTools"),
                 TsArray("ExcelAiAddIn/web-src/tools.ts", "const READ_ONLY_TOOL_NAMES ="), "Excel read-only tools");
        }

        [Fact]
        public void PowerPoint_ReadOnlyTools()
        {
            string ts = Read("PowerPointAiAddIn/web-src/tools.ts");
            int from = ts.IndexOf("const READER_TOOLS = [", StringComparison.Ordinal);
            int to = ts.IndexOf("const MUTATION_TOOLS = [", StringComparison.Ordinal);
            Assert.True(from >= 0 && to > from, "READER_TOOLS / MUTATION_TOOLS markers not found");
            var names = new HashSet<string>(Regex.Matches(ts.Substring(from, to - from), @"^    name: '([^']+)'", RegexOptions.Multiline)
                .Cast<Match>().Select(x => x.Groups[1].Value));
            // entry.ts adds the shared read-only tools to the reader tools.
            names.UnionWith(TsArray("PowerPointAiAddIn/web-src/entry.ts", "readOnlyTools:"));
            Same(CSharpSet("PowerPointAiAddIn/PowerPointTools.cs", "AlwaysAllowedTools"), names, "PowerPoint read-only tools");
        }

        [Fact]
        public void Outlook_AllTiers()
        {
            const string cs = "OutlookAiAddIn/OutlookTools.cs";
            const string ts = "OutlookAiAddIn/web-src/entry.ts";
            Same(CSharpSet(cs, "AlwaysAllowedTools"), TsArray(ts, "readOnlyTools:"), "Outlook read-only tools");
            Same(CSharpSet(cs, "DraftTierTools"), TsArray(ts, "commentOnlyExtraTools:"), "Outlook draft tier");
            Same(CSharpSet(cs, "ApprovalTierTools"), TsArray(ts, "trackChangesExtraTools:"), "Outlook approval tier");

            // The send tools are advertised only in Full autonomy, so no lower list may mention them.
            var lower = TsArray(ts, "readOnlyTools:").Union(TsArray(ts, "commentOnlyExtraTools:")).Union(TsArray(ts, "trackChangesExtraTools:"));
            Assert.Empty(CSharpSet(cs, "SendTierTools").Intersect(lower));
        }

        // The item window (a draft, or an appointment or meeting) has its own two lists, gated in ItemPaneHost.cs.
        [Fact]
        public void Outlook_ItemWindowTiers()
        {
            const string cs = "OutlookAiAddIn/ItemPaneHost.cs";
            const string ts = "OutlookAiAddIn/web-src/entry.ts";
            Same(CSharpSet(cs, "ItemReadTools"), TsArray(ts, "const itemReadOnlyTools ="), "Outlook item window read-only tools");
            Same(CSharpSet(cs, "ItemEditTools"), TsArray(ts, "const itemEditExtraTools ="), "Outlook item window edit tools");

            // Only reads pass on to the mailbox tools: an item window's lists hold no main-window action.
            const string main = "OutlookAiAddIn/OutlookTools.cs";
            var actions = CSharpSet(main, "DraftTierTools").Union(CSharpSet(main, "ApprovalTierTools")).Union(CSharpSet(main, "SendTierTools"));
            // insert_skill_email, insert_image and add_attachment are the names in both: in the main window it opens a draft (a draft-tier action), in an item window it only edits the open draft.
            Assert.Empty(actions.Except(new[] { "insert_skill_email", "insert_image", "add_attachment" }).Intersect(CSharpSet(cs, "ItemReadTools").Union(CSharpSet(cs, "ItemEditTools"))));
        }

        // Every tool of the tier that asks (Actions with approval) must have its own Approve card in confirm.ts, so the
        // card shows the item rather than the plain "Allow this action?" card. (The send tools are Full autonomy only,
        // which never asks.)
        [Fact]
        public void Outlook_EveryApprovalTierToolHasACardRule()
        {
            const string cs = "OutlookAiAddIn/OutlookTools.cs";
            var withRule = new HashSet<string>(Regex.Matches(Read("OutlookAiAddIn/web-src/confirm.ts"), @"\{ name: '([a-z_]+)'")
                .Cast<Match>().Select(x => x.Groups[1].Value));
            Assert.Empty(CSharpSet(cs, "ApprovalTierTools").Except(withRule));
        }

        // Every tool the shipped policy.json names must exist in that app, or the page would fail closed for everyone.
        [Fact]
        public void ShippedPolicy_NamesOnlyRealTools()
        {
            var policy = ModePolicy.Load(Path.Combine(Repo(), "deploy", "policy.json"));
            foreach (var app in policy.Approvals)
            {
                string tools = Read(app.Key + "AiAddIn/web-src/tools.ts") + Read("shared/web-src/app-shell/sharedTools.ts");
                foreach (var tool in app.Value.Keys.Where(t => t != "*"))
                    Assert.True(Regex.IsMatch(tools, @"name: '" + tool + "'"), app.Key + ": policy.json names unknown tool " + tool);
            }
        }
    }
}
