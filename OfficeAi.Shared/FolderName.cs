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

        // Returns null when the name is usable, otherwise the message for the model.
        public static string Error(string name)
        {
            if (string.IsNullOrWhiteSpace(name) || name.IndexOf('\\') >= 0)
                return "name must be non-empty and contain no backslash.";
            return null;
        }
    }
}
