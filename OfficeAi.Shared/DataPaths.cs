using System;
using System.Collections.Generic;
using System.IO;

namespace OfficeAi.Shared
{
    // Where a user's OpenDocs data lives: %LOCALAPPDATA%\OpenDocs\<App>\ (Skills, ChatHistory, DocSettings, secrets.bin,
    // WebView2, and Outlook's Attachments). The program itself is elsewhere (Program Files\OpenDocs or
    // %LOCALAPPDATA%\Programs\OpenDocs). The first use in a process moves the app's data from the older folders.
    // See DataPaths.cs.md.
    public static class DataPaths
    {
        private static readonly HashSet<string> Migrated = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private static readonly object MigrateLock = new object();

        private static string LocalAppData => Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);

        /// <summary>The app's data folder (addIn is "WordAiAddIn" or "Word"), with older data moved into it.</summary>
        public static string For(string addIn)
        {
            string dir = Dir(LocalAppData, addIn);
            lock (MigrateLock)
            {
                if (Migrated.Add(dir)) Migrate(LocalAppData, addIn, dir);
            }
            return dir;
        }

        public static string Dir(string localAppData, string addIn) => Path.Combine(localAppData, "OpenDocs", ModePolicy.AppOf(addIn));

        // Moves each old item that has no counterpart in the new folder yet. Never merges or overwrites: what is already
        // in the new folder wins. An item that can't be moved (in use) stays where it was, logged, and is not retried:
        // the app then creates its new folder. Nothing is deleted except empty old folders.
        public static void Migrate(string localAppData, string addIn, string dir)
        {
            string folder = ModePolicy.AppOf(addIn) + "AiAddIn";
            string old = Path.Combine(localAppData, folder);
            var moves = new List<KeyValuePair<string, string>>
            {
                Pair(Path.Combine(localAppData, ".opendocs", folder, "Skills"), Path.Combine(dir, "Skills")),
            };
            foreach (string name in new[] { "ChatHistory", "DocSettings", "WebView2", "Attachments", "secrets.bin" })
                moves.Add(Pair(Path.Combine(old, name), Path.Combine(dir, name)));

            foreach (var m in moves)
            {
                try
                {
                    bool isFile = File.Exists(m.Key);
                    if (!isFile && !Directory.Exists(m.Key)) continue;
                    if (File.Exists(m.Value) || Directory.Exists(m.Value)) { DebugLog.Write("DataPaths: kept " + m.Key + ", " + m.Value + " already exists"); continue; }
                    Directory.CreateDirectory(dir);
                    if (isFile) File.Move(m.Key, m.Value); else Directory.Move(m.Key, m.Value);
                    DebugLog.Write("DataPaths: moved " + m.Key + " to " + m.Value);
                }
                catch (Exception ex) { DebugLog.WriteException("DataPaths: move " + m.Key, ex); }
            }
            DeleteIfEmpty(old);
            DeleteIfEmpty(Path.Combine(localAppData, ".opendocs", folder));
            DeleteIfEmpty(Path.Combine(localAppData, ".opendocs"));
        }

        private static KeyValuePair<string, string> Pair(string from, string to) => new KeyValuePair<string, string>(from, to);

        private static void DeleteIfEmpty(string dir)
        {
            try { if (Directory.Exists(dir) && Directory.GetFileSystemEntries(dir).Length == 0) Directory.Delete(dir); }
            catch (Exception ex) { DebugLog.WriteException("DataPaths: remove empty " + dir, ex); }
        }
    }
}
