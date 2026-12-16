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
        private static readonly string[] SystemNames =
        {
            "Inbox", "Sent", "Sent Items", "Sent Mail", "Drafts", "Outbox", "Deleted Items", "Deleted Messages", "Trash", "Bin", "Deleted",
            "Junk", "Junk Email", "Junk E-mail", "Spam", "All Mail", "Starred", "Important", "Archive", "Notes", "Calendar", "Contacts", "Tasks", "Journal",
        };

        private static bool IsBracketed(string s) { return s != null && s.Length > 2 && s[0] == '[' && s[s.Length - 1] == ']'; }

        private static bool In(string name, string[] names, string extra)
        {
            string t = (name ?? "").Trim();
            if (extra != null && string.Equals(t, extra.Trim(), StringComparison.OrdinalIgnoreCase)) return true;
            foreach (string n in names) if (string.Equals(t, n, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        // path = folder names from the mailbox root down, root excluded. Trash by POSITION: the first segment is a trash
        // name, or a bracketed IMAP/Gmail container ("[Gmail]") followed by a trash name. Anything below such a folder
        // counts too (prefix match); a user folder that is merely called Bin ("Finance\Bin") does not.
        public static bool IsTrashPath(IList<string> path, string localizedDeletedName)
        {
            int i = path.Count > 0 && IsBracketed(path[0]) ? 1 : 0;
            return i < path.Count && In(path[i], TrashNames, localizedDeletedName);
        }

        // A built-in folder itself (not its subfolders): a system name at the top level, or under a bracketed container,
        // or the bracketed container.
        public static bool IsSystemPath(IList<string> path)
        {
            if (path.Count == 1) return IsBracketed(path[0]) || In(path[0], SystemNames, null);
            return path.Count == 2 && IsBracketed(path[0]) && In(path[1], SystemNames, null);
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
