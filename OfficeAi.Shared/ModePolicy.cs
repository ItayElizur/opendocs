using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;

namespace OfficeAi.Shared
{
    // Administrator policy from policy.json in the install folder (Program Files\OpenDocs\policy.json, next to the
    // per-app folders - only administrators can change it there), per app:
    //   disabledModes   - editing modes switched off (enforced here, in PaneHostBase, and hidden in the page);
    //   requireApproval - tool -> modes in which the user must Approve the call first ("*" = every tool that is not
    //                     read-only; Full autonomy never asks). Enforced by the page only; see ModePolicy.cs.md.
    // And for all apps: skillServer - the organization's skill marketplace ({ url, allowUpload });
    //   aiDefaults - the AI connection a user starts with ({ provider, baseUrl, model, apiKey, viewImages });
    //     with "locked": true the user cannot change the connection, only the model (from "models" when given);
    //   memory - false turns long-term memory off (MemoryStore).
    // A wrong app or mode name, or a broken file, switches every mode off in every app rather than silently leaving
    // one open. Tool names are not checked: a name the app does not have is ignored (the administrator's to get right).
    public static class ModePolicy
    {
        public const string FileName = "policy.json";

        // Wire names, the same strings the page sends in "set-mode".
        private static readonly string[] AllModes = { "readOnly", "commentOnly", "trackChanges", "fullAutonomy" };
        private static readonly string[] Apps = { "Word", "Excel", "PowerPoint", "Outlook" };

        public sealed class Rules
        {
            /// <summary>App -> disabled modes.</summary>
            public Dictionary<string, HashSet<string>> Disabled = new Dictionary<string, HashSet<string>>();
            /// <summary>App -> tool (or "*") -> modes that need an Approve.</summary>
            public Dictionary<string, Dictionary<string, HashSet<string>>> Approvals = new Dictionary<string, Dictionary<string, HashSet<string>>>();
            /// <summary>The organization's skill marketplace, or null: no Marketplace screen.</summary>
            public SkillServerPolicy SkillServer;
            /// <summary>False when policy.json says "memory": false: no memory tools, prompt section or settings button.</summary>
            public bool Memory = true;
            /// <summary>The AI connection a new user starts with, or null: the add-in's own defaults.</summary>
            public AiDefaultsPolicy AiDefaults;
        }

        // Must match AiProviderId in shared/web-src/ai-provider/types.ts.
        public static readonly string[] AiProviders = {"anthropic", "gemini", "deepseek", "openai", "custom" };

        public sealed class AiDefaultsPolicy
        {
            /// <summary>One of AiProviders.</summary>
            public string Provider;
            /// <summary>Absolute http(s) URL, only for the custom provider; otherwise null.</summary>
            public string BaseUrl;
            public string Model;
            public string ApiKey;
            /// <summary>Whether the model can view images; null leaves the page's default for the provider.</summary>
            public bool? ViewImages;
            /// <summary>The user cannot change the connection. Not secrecy: policy.json is readable by every user.</summary>
            public bool Locked;
            /// <summary>With Locked: the models the user may pick. Empty: whatever the server lists.</summary>
            public string[] Models = new string[0];
        }

        public sealed class SkillServerPolicy
        {
            /// <summary>Absolute https URL (or http://localhost), without a trailing slash.</summary>
            public string Url;
            public bool AllowUpload;
        }

        private static readonly Lazy<Rules> Policy = new Lazy<Rules>(() =>
            // BaseDirectory is the add-in's own folder (InstallRoot\WordAiAddIn\); the policy sits one level up, shared by all four apps.
            Load(Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "..", FileName)));

        /// <summary>Disabled modes (wire names) for an add-in, by its folder name ("WordAiAddIn") or app name ("Word").</summary>
        public static HashSet<string> DisabledFor(string addIn)
        {
            HashSet<string> set;
            return Policy.Value.Disabled.TryGetValue(AppOf(addIn), out set) ? set : new HashSet<string>(AllModes); // unknown add-in: fail closed
        }

        /// <summary>Tool (or "*") -> modes that need an Approve, for an add-in.</summary>
        public static Dictionary<string, HashSet<string>> ApprovalsFor(string addIn)
        {
            Dictionary<string, HashSet<string>> map;
            return Policy.Value.Approvals.TryGetValue(AppOf(addIn), out map) ? map : new Dictionary<string, HashSet<string>>();
        }

        /// <summary>The skill marketplace (the same for every app), or null when policy.json names none.</summary>
        public static SkillServerPolicy SkillServer()
        {
            return Policy.Value.SkillServer;
        }

        /// <summary>Whether long-term memory is on (the same for every app); only an explicit "memory": true or a missing key leaves it on.</summary>
        public static bool MemoryEnabled()
        {
            return Policy.Value.Memory;
        }

        /// <summary>The page's window.__opendocsSkillServer: {"url":...,"allowUpload":...} or null.</summary>
        public static string SkillServerJson(SkillServerPolicy server)
        {
            // An explicit object: System.Text.Json skips public fields, so SkillServerPolicy itself would serialize as {}.
            return server == null ? "null" : JsonSerializer.Serialize(new { url = server.Url, allowUpload = server.AllowUpload });
        }

        /// <summary>The AI connection a new user starts with (the same for every app), or null.</summary>
        public static AiDefaultsPolicy AiDefaults()
        {
            return Policy.Value.AiDefaults;
        }

        /// <summary>The page's window.__opendocsAiDefaults: {"provider","baseUrl","model","apiKey","viewImages","locked","models"} or null.</summary>
        public static string AiDefaultsJson(AiDefaultsPolicy d)
        {
            return d == null ? "null" : JsonSerializer.Serialize(new { provider = d.Provider, baseUrl = d.BaseUrl, model = d.Model, apiKey = d.ApiKey, viewImages = d.ViewImages, locked = d.Locked, models = d.Models });
        }

        internal static string AppOf(string addIn)
        {
            return addIn.EndsWith("AiAddIn", StringComparison.Ordinal) ? addIn.Substring(0, addIn.Length - "AiAddIn".Length) : addIn;
        }

        /// <summary>True when a tool call must be refused: the policy switches some mode off and the pane is in one of
        /// them, or has not reported a mode yet.</summary>
        public static bool Blocks(HashSet<string> disabled, EditingMode? mode)
        {
            return disabled.Count > 0 && (mode == null || disabled.Contains(WireName(mode.Value)));
        }

        public static string WireName(EditingMode mode)
        {
            return AllModes[(int)mode];
        }

        public static Rules Load(string path)
        {
            try
            {
                if (!File.Exists(path)) return Empty(false);
                return Parse(File.ReadAllText(path));
            }
            catch (Exception e)
            {
                DebugLog.Write("ModePolicy: could not read " + path + ": " + e.Message);
                return Empty(true);
            }
        }

        /// <summary>{ "disabledModes": { "Outlook": ["fullAutonomy"] }, "requireApproval": { "Excel": { "*": ["trackChanges"] } } }.
        /// App and mode names are case-insensitive; tool names are as the tools are named. An app left out has no rule.
        /// An unknown app or mode, a wrong shape or invalid JSON switches every mode off in every app; tool names are
        /// taken as written and one the app does not have is ignored by the page.</summary>
        public static Rules Parse(string json)
        {
            var result = Empty(false);
            try
            {
                using (var doc = JsonDocument.Parse(json, new JsonDocumentOptions { CommentHandling = JsonCommentHandling.Skip, AllowTrailingCommas = true }))
                {
                    var root = doc.RootElement;
                    if (root.ValueKind != JsonValueKind.Object) return Empty(true);

                    if (root.TryGetProperty("disabledModes", out var disabled))
                    {
                        if (disabled.ValueKind != JsonValueKind.Object) return Empty(true);
                        foreach (var entry in disabled.EnumerateObject())
                        {
                            string app = Match(Apps, entry.Name);
                            if (app == null || !AddModes(entry.Value, result.Disabled[app])) return Empty(true);
                        }
                    }

                    if (root.TryGetProperty("requireApproval", out var approvals))
                    {
                        if (approvals.ValueKind != JsonValueKind.Object) return Empty(true);
                        foreach (var entry in approvals.EnumerateObject())
                        {
                            string app = Match(Apps, entry.Name);
                            if (app == null || entry.Value.ValueKind != JsonValueKind.Object) return Empty(true);
                            foreach (var tool in entry.Value.EnumerateObject())
                            {
                                var modes = new HashSet<string>();
                                if (!AddModes(tool.Value, modes)) return Empty(true);
                                result.Approvals[app][tool.Name] = modes;
                            }
                        }
                    }

                    // Not a safety rule, so a mistake here only drops the Marketplace; it never switches modes off.
                    if (root.TryGetProperty("skillServer", out var server)) result.SkillServer = ReadSkillServer(server);
                    // Not a mode rule, so it never switches modes off; but a value that is not true or false turns memory off, since
                    // reading a typo as "on" would send the user's notes to the AI provider against the administrator's intent.
                    if (root.TryGetProperty("memory", out var memory)) result.Memory = memory.ValueKind == JsonValueKind.True;
                    // Not a safety rule either: a mistake here only drops the defaults.
                    if (root.TryGetProperty("aiDefaults", out var ai)) result.AiDefaults = ReadAiDefaults(ai);
                }
                return result;
            }
            catch (JsonException)
            {
                return Empty(true);
            }
        }

        // { "url": "https://...", "allowUpload": true }. A bad url gives null (no Marketplace); an allowUpload that is not
        // a JSON true or false turns upload off, since reading a typo as "allowed" would be the unsafe direction.
        private static SkillServerPolicy ReadSkillServer(JsonElement e)
        {
            if (e.ValueKind == JsonValueKind.Null) return null;
            JsonElement url;
            Uri uri;
            bool ok = e.ValueKind == JsonValueKind.Object && e.TryGetProperty("url", out url) && url.ValueKind == JsonValueKind.String &&
                Uri.TryCreate(url.GetString().Trim(), UriKind.Absolute, out uri) && string.IsNullOrEmpty(uri.Query) && string.IsNullOrEmpty(uri.Fragment) &&
                (uri.Scheme == Uri.UriSchemeHttps || (uri.Scheme == Uri.UriSchemeHttp && uri.IsLoopback));
            if (!ok)
            {
                DebugLog.Write("ModePolicy: skillServer ignored, it needs { \"url\": \"https://...\" } (http only for localhost)");
                return null;
            }
            JsonElement upload;
            bool allow = true;
            if (e.TryGetProperty("allowUpload", out upload))
            {
                allow = upload.ValueKind == JsonValueKind.True;
                if (upload.ValueKind != JsonValueKind.True && upload.ValueKind != JsonValueKind.False)
                    DebugLog.Write("ModePolicy: skillServer.allowUpload is not true or false, so upload is off");
            }
            return new SkillServerPolicy { Url = e.GetProperty("url").GetString().Trim().TrimEnd('/'), AllowUpload = allow };
        }

        // { "provider": "custom", "baseUrl": "https://...", "model": "...", "apiKey": "..." }: provider is required, the rest
        // optional ("" counts as left out). An unknown provider or a baseUrl that is not http(s) drops the whole section,
        // and so does a baseUrl with any provider but custom: the others always use their own public endpoint
        // (ai-provider/stream.ts), so an ignored gateway URL would send documents to the public service.
        private static AiDefaultsPolicy ReadAiDefaults(JsonElement e)
        {
            if (e.ValueKind == JsonValueKind.Null) return null;
            JsonElement flag, list;
            // Anything but false locks: reading a typo as "unlocked" would be the unsafe direction.
            bool locked = e.ValueKind == JsonValueKind.Object && e.TryGetProperty("locked", out flag) && flag.ValueKind != JsonValueKind.False;
            string[] models = new string[0];
            bool modelsOk = true;
            if (e.ValueKind == JsonValueKind.Object && e.TryGetProperty("models", out list) && list.ValueKind != JsonValueKind.Null)
            {
                modelsOk = list.ValueKind == JsonValueKind.Array && list.EnumerateArray().All(i => i.ValueKind == JsonValueKind.String && i.GetString().Trim().Length > 0);
                if (modelsOk) models = list.EnumerateArray().Select(i => i.GetString().Trim()).Distinct().ToArray();
            }
            string provider = e.ValueKind == JsonValueKind.Object ? Match(AiProviders, Text(e, "provider") ?? "") : null;
            string baseUrl = e.ValueKind == JsonValueKind.Object ? Text(e, "baseUrl") : null;
            Uri uri;
            if (provider == null || (locked && !modelsOk) || (baseUrl != null && (provider != "custom" || !(Uri.TryCreate(baseUrl, UriKind.Absolute, out uri) &&
                (uri.Scheme == Uri.UriSchemeHttps || uri.Scheme == Uri.UriSchemeHttp)))))
            {
                DebugLog.Write("ModePolicy: aiDefaults ignored, it needs a known \"provider\", and a \"baseUrl\" only with \"custom\" and only http(s)");
                // A broken locked section stays locked, with nothing to connect to, rather than handing the user the fields.
                return locked ? new AiDefaultsPolicy { Provider = "custom", Locked = true } : null;
            }
            return new AiDefaultsPolicy { Provider = provider, BaseUrl = baseUrl?.TrimEnd('/'), Model = Text(e, "model"), ApiKey = Text(e, "apiKey"), ViewImages = Flag(e, "viewImages"), Locked = locked, Models = models };
        }

        // A JSON true or false property; anything else is null.
        private static bool? Flag(JsonElement obj, string name)
        {
            JsonElement v;
            if (!obj.TryGetProperty(name, out v) || (v.ValueKind != JsonValueKind.True && v.ValueKind != JsonValueKind.False)) return null;
            return v.GetBoolean();
        }

        // A trimmed, non-empty string property, or null.
        private static string Text(JsonElement obj, string name)
        {
            JsonElement v;
            if (!obj.TryGetProperty(name, out v) || v.ValueKind != JsonValueKind.String) return null;
            string s = v.GetString().Trim();
            return s.Length == 0 ? null : s;
        }

        // Adds an array of mode names to `into`; false on anything that is not an array of known mode names.
        private static bool AddModes(JsonElement list, HashSet<string> into)
        {
            if (list.ValueKind != JsonValueKind.Array) return false;
            foreach (var item in list.EnumerateArray())
            {
                string mode = item.ValueKind == JsonValueKind.String ? Match(AllModes, item.GetString()) : null;
                if (mode == null) return false;
                into.Add(mode);
            }
            return true;
        }

        private static string Match(string[] names, string value)
        {
            return Array.Find(names, n => string.Equals(n, value.Trim(), StringComparison.OrdinalIgnoreCase));
        }

        // No rule in any app, or (allOff) every mode switched off in every app.
        private static Rules Empty(bool allOff)
        {
            var r = new Rules();
            foreach (var app in Apps)
            {
                r.Disabled[app] = allOff ? new HashSet<string>(AllModes) : new HashSet<string>();
                r.Approvals[app] = new Dictionary<string, HashSet<string>>();
            }
            return r;
        }
    }
}
