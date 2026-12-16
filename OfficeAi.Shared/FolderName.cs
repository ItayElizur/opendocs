using System;
using System.Collections.Generic;

namespace OfficeAi.Shared
{
    /// <summary>Name rule for a new or renamed mail folder (pure, so it can be unit tested).</summary>
    public static class FolderName
    {
        // "\" or "/" names the mailbox root (the level beside Inbox) in create_folder / move_folder.
        public static bool IsRootAlias(string name)
        {
            string t = name == null ? null : name.Trim();
            return t == "\\" || t == "/";
        }

        private static readonly string[] TrashNames = { "Trash", "Bin", "Deleted Items", "Deleted Messages", "Deleted" };

        // True when any whole segment (split on \ and /) of any name is a trash name, or equals the account's own
        // Deleted Items name (localized). Pass the folder's name and each ancestor's name: a Gmail/IMAP trash
        // ("[Gmail]\Trash", "[Gmail]/Bin") is not the store's default Deleted Items folder.
        public static bool IsTrashPath(IEnumerable<string> names, string localizedDeletedName)
        {
            foreach (string name in names)
                foreach (string seg in (name ?? "").Split('\\', '/'))
                {
                    string t = seg.Trim();
                    if (t.Length == 0) continue;
                    if (string.Equals(t, localizedDeletedName == null ? null : localizedDeletedName.Trim(), StringComparison.OrdinalIgnoreCase)) return true;
                    foreach (string n in TrashNames) if (string.Equals(t, n, StringComparison.OrdinalIgnoreCase)) return true;
                }
            return false;
        }

        // Returns null when the name is usable, otherwise the message for the model.
        public static string Error(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || name.IndexOf('\\') >= 0)
                return "name must be non-empty and contain no backslash.";
            return null;
        }
    }
}
