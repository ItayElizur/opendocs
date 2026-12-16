using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;

namespace OfficeAi.Shared
{
    // The assistant's long-term memory: Markdown files in one folder (DataPaths.Memory()) that the user can read and edit.
    // One topic per file (people.md ...), one fact per "- " bullet, optionally ending in "<!-- saved date, app -->".
    // COM-free so it is unit-tested. Any other line (headings, notes, hand-written bullets) is kept as it is. See MemoryStore.cs.md.
    public static class MemoryStore
    {
        public static readonly string[] Topics = { "people", "preferences", "work", "other" };
        public const int MaxFactChars = 1000;
        public const int MaxFileBytes = 64 * 1024;
        public const int MaxEntries = 200;
        /// <summary>Most characters read_memory returns when no topic is given (about 2,000 tokens).</summary>
        public const int MaxRecallChars = 8000;

        public const string ReadTool = "read_memory", SaveTool = "save_memory", ForgetTool = "forget_memory";

        private static readonly Regex TopicName = new Regex("^[a-z0-9][a-z0-9-]{0,40}$", RegexOptions.CultureInvariant);
        private static readonly Regex Device = new Regex("^(con|prn|aux|nul|com[0-9]|lpt[0-9])$", RegexOptions.CultureInvariant);
        private static readonly Regex Metadata = new Regex(@"\s*<!--.*?-->\s*$", RegexOptions.CultureInvariant);
        private static readonly UTF8Encoding Strict = new UTF8Encoding(false, true);

        public static bool IsTool(string name)
        {
            return name == ReadTool || name == SaveTool || name == ForgetTool;
        }

        public static bool IsValidTopic(string topic)
        {
            return topic != null && TopicName.IsMatch(topic) && !Device.IsMatch(topic);
        }

        /// <summary>Runs one memory tool. `enabled` is the administrator's policy.json switch.</summary>
        public static ToolResult Execute(string root, bool enabled, string app, string name, JsonElement input)
        {
            if (!enabled) return Fail(name, "Long-term memory is turned off by your administrator.");
            try
            {
                switch (name)
                {
                    case ReadTool: return Read(root, Str(input, "topic"));
                    case SaveTool: return Add(root, Str(input, "topic"), Str(input, "fact"), app, DateTime.Now);
                    case ForgetTool: return Forget(root, Str(input, "topic"), NumberOf(input), Str(input, "text"));
                    default: return Fail(name, "Unknown memory tool.");
                }
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("memory " + name, ex);
                return Fail(name, "Memory could not be used: " + ex.Message);
            }
        }

        /// <summary>Topics with their entry counts: the four fixed ones, then any other valid .md file the user added. Never throws.</summary>
        public static List<KeyValuePair<string, int>> List(string root)
        {
            var names = new List<string>(Topics);
            try
            {
                if (Directory.Exists(root))
                    foreach (string f in Directory.GetFiles(root, "*.md").OrderBy(f => f, StringComparer.OrdinalIgnoreCase))
                    {
                        string n = Path.GetFileNameWithoutExtension(f);
                        if (IsValidTopic(n) && !names.Contains(n)) names.Add(n);
                    }
            }
            catch (Exception ex) { DebugLog.WriteException("memory list", ex); }
            return names.Select(n => new KeyValuePair<string, int>(n, Load(root, n).Entries.Count)).ToList();
        }

        /// <summary>The page's window.__opendocsMemory: { enabled, topics: [{ name, count }] }.</summary>
        public static string PageJson(string root, bool enabled)
        {
            var topics = new List<object>();
            if (enabled) foreach (var t in List(root)) topics.Add(new { name = t.Key, count = t.Value });
            return JsonSerializer.Serialize(new { enabled, topics });
        }

        /// <summary>One topic, or (no topic) every topic. Matching a question to a memory is left to the model, which handles any language;
        /// the whole memory is small, so there is no search to rank or stem. See MemoryStore.cs.md.</summary>
        public static ToolResult Read(string root, string topic)
        {
            if (string.IsNullOrWhiteSpace(topic)) return ReadAll(root);
            string bad = TopicError(topic);
            if (bad != null) return Fail(ReadTool, bad);
            Topic t = Load(root, topic);
            if (t.Error != null) return Fail(ReadTool, t.Error);
            if (t.Entries.Count == 0) return Ok(ReadTool, "No memories in " + topic + ".");
            return Ok(ReadTool, string.Join("\n", t.Entries.Select((e, i) => (i + 1) + ". " + e.Text)) + (t.Truncated ? "\n(The file is longer than " + MaxFileBytes / 1024 + " KB; the rest is not shown.)" : ""));
        }

        // Every topic with entries, newest entries first within each topic's share of MaxRecallChars. Numbers are the file's own,
        // so forget_memory works on them; a cut topic says how many older entries were left out and how to read them.
        private static ToolResult ReadAll(string root)
        {
            var filled = List(root).Where(t => t.Value > 0).ToList();
            if (filled.Count == 0) return Ok(ReadTool, "No memories saved.");
            int share = MaxRecallChars / filled.Count;
            var sb = new StringBuilder();
            foreach (var t in filled)
            {
                var entries = Load(root, t.Key).Entries;
                var lines = new List<string>();
                int used = 0;
                for (int i = entries.Count - 1; i >= 0; i--)
                {
                    string line = (i + 1) + ". " + entries[i].Text;
                    if (lines.Count > 0 && used + line.Length + 1 > share) break;
                    lines.Insert(0, line);
                    used += line.Length + 1;
                }
                sb.Append("## ").Append(t.Key).Append('\n').Append(string.Join("\n", lines)).Append('\n');
                int hidden = entries.Count - lines.Count;
                if (hidden > 0) sb.Append("(" + hidden + " older entries not shown; read_memory with topic \"" + t.Key + "\" shows them all.)\n");
            }
            return Ok(ReadTool, sb.ToString().TrimEnd());
        }

        public static ToolResult Add(string root, string topic, string fact, string app, DateTime date)
        {
            string bad = TopicError(topic);
            if (bad == null && Array.IndexOf(Topics, topic) < 0) bad = "Save to one of: " + string.Join(", ", Topics) + ".";
            if (bad != null) return Fail(SaveTool, bad);
            // One line, and nothing that could close or open the metadata comment.
            fact = Regex.Replace((fact ?? "").Replace("<!--", "").Replace("-->", ""), @"\s+", " ").Trim();
            if (fact.Length == 0) return Fail(SaveTool, "fact is required.");
            if (fact.Length > MaxFactChars) return Fail(SaveTool, "The fact is longer than " + MaxFactChars + " characters. Save a shorter one.");

            return Locked(SaveTool, () =>
            {
                Topic t = Load(root, topic);
                if (t.Error != null || t.Truncated) return Fail(SaveTool, t.Error ?? topic + ".md is larger than " + MaxFileBytes / 1024 + " KB, so nothing was saved. Ask the user to tidy the file.");
                if (t.Entries.Any(e => string.Equals(e.Text, fact, StringComparison.OrdinalIgnoreCase))) return Ok(SaveTool, "Already saved in " + topic + ": " + fact);
                if (t.Entries.Count >= MaxEntries) return Fail(SaveTool, topic + " already has " + MaxEntries + " entries. Ask the user to clean it up (forget some) first.");
                string eol = t.Text.Contains("\r\n") ? "\r\n" : "\n";
                string text = t.Text.Length > 0 && !t.Text.EndsWith("\n") ? t.Text + eol : t.Text;
                text += "- " + fact + " <!-- saved " + date.ToString("yyyy-MM-dd") + ", " + (app ?? "") + " -->" + eol;
                Write(t.Path, text);
                return Ok(SaveTool, "Saved to " + topic + ": " + fact);
            });
        }

        public static ToolResult Forget(string root, string topic, int number, string text)
        {
            string bad = TopicError(topic);
            if (bad != null) return Fail(ForgetTool, bad);
            return Locked(ForgetTool, () =>
            {
                Topic t = Load(root, topic);
                if (t.Error != null || t.Truncated) return Fail(ForgetTool, t.Error ?? topic + ".md is larger than " + MaxFileBytes / 1024 + " KB, so nothing was changed.");
                if (number < 1 || number > t.Entries.Count) return Fail(ForgetTool, topic + " has no entry " + number + ". Read it again.");
                Entry e = t.Entries[number - 1];
                // The user may have edited the file since it was read: only remove the line the model actually saw.
                if (!string.Equals(e.Text, Collapse(text), StringComparison.Ordinal))
                    return Fail(ForgetTool, "Entry " + number + " of " + topic + " is now: " + e.Text + " . It has changed since you read it, so nothing was removed. Read it again.");
                var lines = t.Text.Split('\n').ToList();
                lines.RemoveAt(e.Line);
                Write(t.Path, string.Join("\n", lines));
                return Ok(ForgetTool, "Forgot from " + topic + ": " + e.Text);
            });
        }

        private sealed class Entry { public int Line; public string Text; }

        private sealed class Topic
        {
            public string Path, Text = "", Error;
            public bool Truncated;
            public List<Entry> Entries = new List<Entry>();
        }

        // Never throws: a missing file is empty, an unreadable or non-UTF-8 one has Error set (and writes refuse it).
        private static Topic Load(string root, string topic)
        {
            var t = new Topic { Path = Path.Combine(root, topic + ".md") };
            try
            {
                if (!File.Exists(t.Path)) return t;
                byte[] bytes;
                using (var fs = new FileStream(t.Path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                {
                    bytes = new byte[Math.Min(fs.Length, MaxFileBytes + 1)];
                    int n = 0, got;
                    while (n < bytes.Length && (got = fs.Read(bytes, n, bytes.Length - n)) > 0) n += got;
                    Array.Resize(ref bytes, n);
                }
                t.Truncated = bytes.Length > MaxFileBytes;
                // A cut-off file can end mid-character, so only a whole file is decoded strictly.
                t.Text = t.Truncated ? new UTF8Encoding(false, false).GetString(bytes, 0, MaxFileBytes) : Strict.GetString(bytes);
                string[] lines = t.Text.Split('\n');
                for (int i = 0; i < lines.Length; i++)
                {
                    string l = lines[i].TrimEnd('\r').TrimStart('﻿').TrimStart();
                    if (l.StartsWith("- ")) t.Entries.Add(new Entry { Line = i, Text = Collapse(Metadata.Replace(l.Substring(2), "")) });
                }
            }
            catch (Exception ex)
            {
                DebugLog.WriteException("memory load " + topic, ex);
                t.Text = "";
                t.Entries.Clear();
                t.Error = topic + ".md could not be read (" + ex.Message + "). It was left as it is.";
            }
            return t;
        }

        private static string Collapse(string s)
        {
            return Regex.Replace(s ?? "", @"\s+", " ").Trim();
        }

        // Temp file, then replace, so a crash never leaves half a file.
        private static void Write(string path, string text)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            string tmp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.WriteAllBytes(tmp, new UTF8Encoding(false).GetBytes(text));
                if (File.Exists(path)) File.Replace(tmp, path, null);
                else File.Move(tmp, path);
            }
            catch
            {
                try { File.Delete(tmp); } catch { }
                throw;
            }
        }

        // Four Office processes share the folder, so each read-modify-write holds a machine-wide named mutex.
        private static ToolResult Locked(string tool, Func<ToolResult> work)
        {
            using (var mutex = new Mutex(false, @"Local\OpenDocsMemory"))
            {
                bool held;
                try { held = mutex.WaitOne(5000); }
                catch (AbandonedMutexException) { held = true; } // another Office process died holding it; the files are always whole
                if (!held) return Fail(tool, "Memory is busy in another Office window. Try again.");
                try { return work(); }
                finally { mutex.ReleaseMutex(); }
            }
        }

        // The topic is a bare file name of [a-z0-9-] only, so it cannot hold a separator, "..", or a drive.
        private static string TopicError(string topic)
        {
            return IsValidTopic(topic) ? null : "'" + topic + "' is not a valid topic. Use one of: " + string.Join(", ", Topics) + ".";
        }

        private static string Str(JsonElement input, string key)
        {
            JsonElement v;
            return input.ValueKind == JsonValueKind.Object && input.TryGetProperty(key, out v) && v.ValueKind == JsonValueKind.String ? v.GetString() : "";
        }

        private static int NumberOf(JsonElement input)
        {
            JsonElement v;
            int n;
            return input.ValueKind == JsonValueKind.Object && input.TryGetProperty("number", out v) && v.ValueKind == JsonValueKind.Number && v.TryGetInt32(out n) ? n : 0;
        }

        private static ToolResult Ok(string tool, string output)
        {
            return new ToolResult { Output = output, Summary = tool };
        }

        private static ToolResult Fail(string tool, string message)
        {
            return new ToolResult { Output = message, IsError = true, Summary = tool };
        }
    }
}
