using System;
using System.IO;

namespace OfficeAi.Shared
{
    // Where a user's OpenDocs data lives: %LOCALAPPDATA%\OpenDocs\<App>\ (Skills, ChatHistory, DocSettings, secrets.bin,
    // WebView2, and Outlook's Attachments). The program itself is elsewhere (Program Files\OpenDocs or
    // %LOCALAPPDATA%\Programs\OpenDocs), so install, upgrade and uninstall never touch this folder.
    public static class DataPaths
    {
        /// <summary>The app's data folder; addIn is "WordAiAddIn" or "Word".</summary>
        public static string For(string addIn)
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OpenDocs", ModePolicy.AppOf(addIn));
        }

        /// <summary>The long-term memory folder, shared by all four apps (MemoryStore).</summary>
        public static string Memory()
        {
            return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OpenDocs", "Memory");
        }
    }
}
