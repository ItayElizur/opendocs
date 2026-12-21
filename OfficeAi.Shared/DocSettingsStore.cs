using System;
using System.IO;
using System.Text.Json;

namespace OfficeAi.Shared
{
    public struct DocSettings
    {
        public string SystemMessage;
    }

    // Per-app settings (currently just the free-text system message, one file per app),
    // modeled on ChatStore but a single JSON document per file rather than an
    // append-only log - kept in its own DocSettings\ folder, sibling to
    // ChatHistory\, so the chat-log loader never sees a non-.jsonl file.
    public static class DocSettingsStore
    {
        // The system message is prepended to every turn's system prompt (via
        // AgentLoop's systemSuffix), so an unbounded value is a per-turn token
        // cost the user cannot see. Mirrored as a maxlength on the UI textarea.
        public const int MaxSystemMessageChars = 8192;

        private static string StoreDir(string appDataFolderName)
        {
            string dir = Path.Combine(DataPaths.For(appDataFolderName), "DocSettings");
            Directory.CreateDirectory(dir);
            return dir;
        }

        private static string SettingsPath(string appDataFolderName)
        {
            return Path.Combine(StoreDir(appDataFolderName), "app.json");
        }

        public static DocSettings Load(string appDataFolderName)
        {
            string path = SettingsPath(appDataFolderName);
            if (!File.Exists(path)) return new DocSettings { SystemMessage = "" };

            try
            {
                string json = File.ReadAllText(path);
                using (JsonDocument doc = JsonDocument.Parse(json))
                {
                    JsonElement root = doc.RootElement;
                    string message = root.TryGetProperty("systemMessage", out var m) && m.ValueKind == JsonValueKind.String
                        ? m.GetString()
                        : "";
                    return new DocSettings { SystemMessage = message ?? "" };
                }
            }
            catch (Exception)
            {
                // Malformed or unreadable file: return empty rather than
                // throwing - this runs during pane startup, and an exception
                // there is a dead add-in (matches ChatStore.LoadSinceLastDivider's
                // "skip a malformed line rather than losing the whole file" spirit).
                return new DocSettings { SystemMessage = "" };
            }
        }

        public static void Save(string appDataFolderName, DocSettings settings)
        {
            string message = settings.SystemMessage ?? "";
            if (message.Length > MaxSystemMessageChars) message = message.Substring(0, MaxSystemMessageChars);

            string path = SettingsPath(appDataFolderName);
            string json = JsonSerializer.Serialize(new { systemMessage = message });

            // Atomic write: write to a temp file in the same directory, then
            // move over the target, so a crash mid-write cannot leave a
            // truncated file that silently discards the user's guidelines.
            string tempPath = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            File.WriteAllText(tempPath, json);
            if (File.Exists(path)) File.Replace(tempPath, path, null);
            else File.Move(tempPath, path);
        }
    }
}
