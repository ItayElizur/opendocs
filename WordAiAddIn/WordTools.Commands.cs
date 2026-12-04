using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using OfficeAi.Shared;
using Word = Microsoft.Office.Interop.Word;

namespace WordAiAddIn
{
    // Real COM tool execution against the live Word document, called from the
    // WebView2-hosted AgentLoop via the JSON WebMessage bridge.
    public static partial class WordTools
    {
        // Mirrors WORD_COMMAND_SCHEMAS's `required` arrays in web-src/tools.ts exactly
        // (minus "kind", validated separately) - edit both together. The TS schema is
        // documentation the model reads, not an enforced validator, so this precheck is
        // what turns a missing field into a specific error instead of a raw COM/NRE.
        private static readonly Dictionary<string, string[]> RequiredFields = new Dictionary<string, string[]>
        {
            ["set_bold"] = new[] { "startIndex", "endIndex", "value" },
            ["set_italic"] = new[] { "startIndex", "endIndex", "value" },
            ["set_heading"] = new[] { "index", "level" },
            ["find_replace"] = new[] { "find", "replace" },
            ["updateTextStyle"] = new[] { "target", "style", "fields" },
            ["updateParagraphStyle"] = new[] { "target", "style", "fields" },
            ["deleteBlocks"] = new[] { "target" },
            ["moveBlocks"] = new[] { "blockIndexes", "afterBlockIndex" },
            ["createParagraphBullets"] = new[] { "target" },
            ["set_bullet"] = new[] { "target" },   // alias - see the switch case
            ["deleteParagraphBullets"] = new[] { "target" },
            ["setListLevel"] = new[] { "target" },
            ["updateImageProperties"] = new[] { "imageIndex", "properties", "fields" },
            ["insertToc"] = new[] { "afterBlockIndex" },
            ["copyBlocks"] = new[] { "target", "afterBlockIndex" },
            ["copyFormat"] = new[] { "sourceBlockIndex", "target" },
        };

        // Fields where an explicit JSON null is a caller error rather than a value -
        // e.g. set_bold's "value": null previously reached GetBoolean() and threw an
        // opaque exception. Deliberately narrow: only add a field after confirming null
        // has no legitimate meaning for it (Excel's set_cell "value": null clears the cell).
        private static readonly Dictionary<string, string[]> NonNullFields = new Dictionary<string, string[]>
        {
            ["set_bold"] = new[] { "value" },
            ["set_italic"] = new[] { "value" },
            ["set_heading"] = new[] { "level" },
        };

        // Single source for the "what can I send?" answer in the
        // unknown-kind error. Mirrors ApplyCommands' switch - edit both
        // together (set_bullet is an accepted alias, listed so the model
        // discovers it).
        private static readonly string[] KnownCommandKinds =
        {
            "set_bold", "set_italic", "set_heading", "set_bullet", "find_replace",
            "updateTextStyle", "updateParagraphStyle", "deleteBlocks", "moveBlocks",
            "createParagraphBullets", "deleteParagraphBullets", "setListLevel", "updateImageProperties", "insertToc",
            "copyBlocks", "copyFormat",
        };

        // Each result line is prefixed with the command's 0-based position in the
        // batch; a summary header states how many succeeded/failed. No rollback -
        // the model needs to know WHICH command failed, not just that one did. See WordTools.Commands.cs.md.
        private static ToolResult ApplyCommands(JsonElement input)
        {
            var lines = new System.Text.StringBuilder();
            bool anyMutated = false;
            int failedCount = 0;
            int commandIndex = 0;
            int totalCount = 0;
            foreach (JsonElement cmd in input.GetProperty("commands").EnumerateArray())
            {
                totalCount++;
                string kind = null;
                try
                {
                    JsonElement kindEl;
                    if (!cmd.TryGetProperty("kind", out kindEl) || kindEl.ValueKind != JsonValueKind.String)
                        throw new ArgumentException("Command is missing a string \"kind\" field.");
                    kind = kindEl.GetString();
                    ToolArgs.ValidateRequired(kind, cmd, RequiredFields, "Command", NonNullFields);
                    switch (kind)
                    {
                        case "set_bold":
                            SetRunProperty(cmd, (range, value) => range.Bold = value ? 1 : 0);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        case "set_italic":
                            SetRunProperty(cmd, (range, value) => range.Italic = value ? 1 : 0);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        case "set_heading":
                            SetHeading(cmd);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        case "find_replace":
                            int replacements = FindReplace(cmd, out int skippedMatches);
                            lines.AppendLine($"[{commandIndex}] {kind}: {replacements} replacement(s)" +
                                (skippedMatches > 0 ? $", {skippedMatches} match(es) skipped (inside a field or other special content)" : ""));
                            if (replacements > 0) anyMutated = true;
                            break;
                        case "updateTextStyle":
                            UpdateTextStyle(cmd);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        case "updateParagraphStyle":
                            UpdateParagraphStyle(cmd);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        case "deleteBlocks":
                            DeleteBlocksCmd(cmd);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        case "moveBlocks":
                            MoveBlocksCmd(cmd);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        case "createParagraphBullets":
                        {
                            string report = CreateParagraphBullets(cmd);
                            lines.AppendLine($"[{commandIndex}] {report}");
                            if (report.StartsWith("createParagraphBullets: 0 applied")) { /* nothing changed */ } else anyMutated = true;
                            break;
                        }
                        case "deleteParagraphBullets":
                        {
                            string report = DeleteParagraphBullets(cmd);
                            lines.AppendLine($"[{commandIndex}] {report}");
                            if (report.StartsWith("deleteParagraphBullets: 0 removed")) { /* nothing changed */ } else anyMutated = true;
                            break;
                        }
                        case "setListLevel":
                        {
                            string report = SetListLevel(cmd);
                            lines.AppendLine($"[{commandIndex}] {report}");
                            if (!report.StartsWith("setListLevel: 0 moved")) anyMutated = true;
                            break;
                        }
                        // Accepted alias for createParagraphBullets/deleteParagraphBullets -
                        // models often guess this snake_case name by analogy with
                        // set_bold/set_italic/set_heading. See WordTools.Commands.cs.md.
                        case "set_bullet":
                        {
                            bool on = !cmd.TryGetProperty("value", out var bulletVal) || bulletVal.ValueKind != JsonValueKind.False;
                            string report = on ? CreateParagraphBullets(cmd) : DeleteParagraphBullets(cmd);
                            lines.AppendLine($"[{commandIndex}] set_bullet -> {report}");
                            bool noop = report.StartsWith("createParagraphBullets: 0 applied")
                                     || report.StartsWith("deleteParagraphBullets: 0 removed");
                            if (!noop) anyMutated = true;
                            break;
                        }
                        case "updateImageProperties":
                            UpdateImageProperties(cmd);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        case "insertToc":
                            InsertTocCmd(cmd);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        case "copyBlocks":
                            CopyBlocksCmd(cmd);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        case "copyFormat":
                            CopyFormatCmd(cmd);
                            lines.AppendLine($"[{commandIndex}] {kind}: ok"); anyMutated = true; break;
                        default:
                            // Lists valid kinds - a bare "unknown command kind" is a dead
                            // end the model can't recover from.
                            lines.AppendLine($"[{commandIndex}] {kind}: unknown command kind. Valid kinds: " +
                                             string.Join(", ", KnownCommandKinds) + ".");
                            failedCount++; break;
                    }
                }
                catch (Exception ex)
                {
                    lines.AppendLine($"[{commandIndex}] " + (kind ?? "(unknown kind)") + ": ERROR - " + ex.Message);
                    failedCount++;
                }
                commandIndex++;
            }
            string summary = $"Applied {totalCount - failedCount} of {totalCount} command(s)" + (failedCount > 0 ? $" ({failedCount} failed)." : ".");
            return new ToolResult { Output = summary + "\n" + lines, Mutated = anyMutated, IsError = failedCount > 0, Summary = "apply_commands" };
        }

        private static void SetRunProperty(JsonElement cmd, Action<Word.Range, bool> apply)
        {
            int startIndex = cmd.GetProperty("startIndex").GetInt32();
            int endIndex = cmd.GetProperty("endIndex").GetInt32();
            bool value = cmd.GetProperty("value").GetBoolean();
            Word.Document doc = ActiveDoc;
            Word.Paragraphs paragraphs = doc.Paragraphs;
            endIndex = Math.Min(endIndex, paragraphs.Count - 1);
            Word.Range range = doc.Range(paragraphs[startIndex + 1].Range.Start, paragraphs[endIndex + 1].Range.End);
            apply(range, value);
        }

        private static void SetHeading(JsonElement cmd)
        {
            int index = cmd.GetProperty("index").GetInt32();
            int level = cmd.GetProperty("level").GetInt32();
            Word.Paragraph p = ActiveDoc.Paragraphs[index + 1];
            p.Range.set_Style(level == 0 ? "Normal" : "Heading " + level);
        }

        private static int FindReplace(JsonElement cmd, out int skipped)
        {
            skipped = 0;
            string find = cmd.GetProperty("find").GetString();
            string replace = cmd.GetProperty("replace").GetString();
            bool matchCase = cmd.TryGetProperty("matchCase", out var mc) && mc.GetBoolean();
            if (cmd.TryGetProperty("regex", out var rx) && rx.ValueKind == JsonValueKind.True) return RegexReplace(find, replace, matchCase, out skipped);
            Word.Find findObj = ActiveDoc.Content.Find;
            findObj.ClearFormatting();
            findObj.Text = find;
            findObj.Replacement.ClearFormatting();
            findObj.Replacement.Text = replace;
            findObj.MatchCase = matchCase;
            // wdReplaceAll only reports whether ANYTHING matched, not how many - loop
            // wdReplaceOne instead (same one-at-a-time advance Word's "Replace All"
            // does internally) so the count is accurate.
            int count = 0;
            while (findObj.Execute(Replace: Word.WdReplace.wdReplaceOne))
            {
                count++;
                if (count > 10000) break; // safety net, not expected to ever trigger
            }
            return count;
        }

        // .NET regex replace (Word's own Find has wildcards, not regular expressions): per paragraph, matches from the end so the
        // earlier offsets stay valid, each replaced in place so the new text takes the formatting of the text it replaces.
        // `replacement` may use $1-style backreferences. A match whose range text differs from the matched text (a field or
        // other special content shifts the offsets) is skipped and counted, not guessed at.
        private static int RegexReplace(string pattern, string replacement, bool matchCase, out int skipped)
        {
            System.Text.RegularExpressions.Regex re;
            try
            {
                re = new System.Text.RegularExpressions.Regex(pattern, matchCase
                    ? System.Text.RegularExpressions.RegexOptions.None
                    : System.Text.RegularExpressions.RegexOptions.IgnoreCase);
            }
            catch (ArgumentException ex)
            {
                throw new ArgumentException("find_replace: invalid regular expression: " + ex.Message);
            }
            Word.Document doc = ActiveDoc;
            int count = 0;
            skipped = 0;
            Word.Paragraph p = doc.Paragraphs.First;
            while (p != null)
            {
                int start = p.Range.Start;
                string text = p.Range.Text.TrimEnd('\r', '\a');
                var matches = re.Matches(text).Cast<System.Text.RegularExpressions.Match>().Where(m => m.Length > 0).Reverse().ToList();
                foreach (var m in matches)
                {
                    Word.Range r = doc.Range(start + m.Index, start + m.Index + m.Length);
                    if (r.Text != m.Value) { skipped++; continue; }
                    r.Text = m.Result(replacement);
                    count++;
                    if (count > 10000) return count; // safety net, as in the plain path
                }
                p = p.Next();
            }
            return count;
        }

        // Returns each matched paragraph's 0-based index AND its already-resolved
        // Paragraph object, so callers don't re-pay Word's slow positional-indexing
        // cost (paragraphs[i + 1]) a second time per match.
        private static List<(int Index, Word.Paragraph Paragraph)> ResolveTargetParagraphs(JsonElement target)
        {
            string nodeType = target.TryGetProperty("nodeType", out var nt) && nt.ValueKind == JsonValueKind.String ? nt.GetString() : null;
            int? headingLevel = target.TryGetProperty("headingLevel", out var hl) && hl.ValueKind == JsonValueKind.Number ? hl.GetInt32() : (int?)null;
            string containsText = target.TryGetProperty("containsText", out var ct) && ct.ValueKind == JsonValueKind.String ? ct.GetString() : null;
            bool matchCase = target.TryGetProperty("matchCase", out var mc) && mc.ValueKind == JsonValueKind.True;
            HashSet<int> blockIndexes = null;
            if (target.TryGetProperty("blockIndexes", out var bi) && bi.ValueKind == JsonValueKind.Array)
            {
                blockIndexes = new HashSet<int>();
                foreach (JsonElement e in bi.EnumerateArray()) blockIndexes.Add(e.GetInt32());
            }
            string scope = target.TryGetProperty("scope", out var sc) && sc.ValueKind == JsonValueKind.String ? sc.GetString() : "document";

            if (nodeType == null && containsText == null && blockIndexes == null)
            {
                throw new ArgumentException("Target must specify at least one of nodeType, containsText, or blockIndexes.");
            }

            Word.Paragraphs paragraphs = ActiveDoc.Paragraphs;
            int selStart = -1, selEnd = -1;
            if (scope == "selection")
            {
                Word.Selection sel = Globals.ThisAddIn.Application.Selection;
                if (sel.Type != Word.WdSelectionType.wdNoSelection)
                {
                    selStart = sel.Range.Start;
                    selEnd = sel.Range.End;
                }
            }

            // Walks forward via the enumerator, not positional paragraphs[i + 1]
            // indexing - Word's COM Paragraphs re-walks from the start on every
            // positional access, making a full scan roughly O(n^2) (root cause of a
            // real find_text/get_headings freeze). See WordTools.Commands.cs.md.
            var result = new List<(int, Word.Paragraph)>();
            int i = 0;
            foreach (Word.Paragraph p in paragraphs)
            {
                // Wrapped in try/finally so `i` still advances exactly once per
                // paragraph on every early-`continue` path (continue inside a try
                // still runs its finally first).
                try
                {
                    if (scope == "selection")
                    {
                        if (selStart == -1) continue;
                        if (p.Range.Start > selEnd || p.Range.End < selStart) continue;
                    }

                    if (blockIndexes != null && !blockIndexes.Contains(i)) continue;

                    string styleName = p.Range.get_Style().NameLocal;
                    bool isHeading = styleName.StartsWith("Heading", StringComparison.OrdinalIgnoreCase);
                    bool isListItem = p.Range.ListFormat.ListType != Word.WdListType.wdListNoNumbering;

                    if (nodeType == "heading" && !isHeading) continue;
                    if (nodeType == "paragraph" && (isHeading || isListItem)) continue;
                    if (nodeType == "listItem" && !isListItem) continue;

                    if (nodeType == "heading" && headingLevel.HasValue)
                    {
                        string levelDigits = new string(styleName.Where(char.IsDigit).ToArray());
                        if (!int.TryParse(levelDigits, out int actualLevel) || actualLevel != headingLevel.Value) continue;
                    }

                    if (containsText != null)
                    {
                        string text = p.Range.Text ?? "";
                        bool found = matchCase
                            ? text.Contains(containsText)
                            : text.IndexOf(containsText, StringComparison.OrdinalIgnoreCase) >= 0;
                        if (!found) continue;
                    }

                    result.Add((i, p));
                }
                finally
                {
                    i++;
                }
            }
            return result;
        }

    }
}

