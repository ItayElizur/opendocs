using System;
using System.Text;
using System.Text.Json;
using OfficeAi.Shared;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace OutlookAiAddIn
{
    public static partial class OutlookTools
    {
        private static ToolResult ListFolders(JsonElement input)
        {
            var sb = new StringBuilder();
            int total = 0;
            try
            {
                // Ns.Folders is every top-level store in the whole profile -
                // every shared/secondary mailbox, PST, Public Folders, and any
                // SharePoint list someone "Connected to Outlook", none of
                // which are "folders I use to organize my mail". Scope to the
                // user's own mailbox only.
                Outlook.Folder root = (Outlook.Folder)Ns.DefaultStore.GetRootFolder();
                WalkFolders(root.Folders, "", ref total, 800, 0, sb);
            }
            catch (Exception ex)
            {
                // A folder that's momentarily unreachable (transient Exchange
                // RPC failure) throws here and would otherwise wipe out
                // everything already collected from folders that were fine.
                DebugLog.WriteException("ListFolders", ex);
                if (total == 0) return new ToolResult { Output = "Could not list folders: " + ex.Message, IsError = true, Summary = "list_folders" };
                sb.AppendLine("! folder listing stopped early: " + ex.Message);
            }
            if (total == 0) return new ToolResult { Output = "No mail folders found.", Summary = "list_folders" };
            return new ToolResult { Output = sb.ToString(), Summary = "list_folders" };
        }

        private static ToolResult CreateFolder(string mbxKey, JsonElement input)
        {
            string name = ReqStr(input, "name").Trim();
            if (name.Length == 0 || name.IndexOf('\\') >= 0)
                return new ToolResult { Output = "name must be non-empty and contain no backslash.", IsError = true, Summary = "create_folder" };
            Outlook.Folder parent = ResolveFolder(Str(input, "parent", null));
            foreach (Outlook.Folder sib in parent.Folders)
                if (string.Equals(sib.Name, name, StringComparison.OrdinalIgnoreCase))
                    return new ToolResult { Output = "A folder named \"" + name + "\" already exists in " + parent.Name + ".", IsError = true, Summary = "create_folder" };
            Outlook.Folder made = (Outlook.Folder)parent.Folders.Add(name, Outlook.OlDefaultFolders.olFolderInbox);
            HistoryFor(mbxKey).Push(new CreateFolderEntry { ToolName = "create_folder", Subject = name, Parent = FolderRef.Of(parent), Made = FolderRef.Of(made) });
            return new ToolResult { Output = "Created folder \"" + name + "\" in " + parent.Name + ".\nfolder: " + name + "\nfolder_id: " + made.EntryID, Mutated = true, Summary = "create_folder" };
        }

        // Undo deletes the folder only if still empty; redo recreates it.
        private sealed class CreateFolderEntry : UndoEntry
        {
            public FolderRef Parent;
            public FolderRef Made;

            public override string Undo(ActionHistory<UndoEntry> history)
            {
                Outlook.Folder f = (Outlook.Folder)Ns.GetFolderFromID(Made.EntryId, Made.StoreId);
                if (f.Items.Count > 0 || f.Folders.Count > 0)
                    throw new UndoConflictException("the folder is no longer empty, so it was left in place.");
                f.Delete();
                return "Undid create_folder: deleted the empty folder \"" + Subject + "\".";
            }

            public override string Redo(ActionHistory<UndoEntry> history)
            {
                Outlook.Folder p = (Outlook.Folder)Ns.GetFolderFromID(Parent.EntryId, Parent.StoreId);
                foreach (Outlook.Folder sib in p.Folders)
                    if (string.Equals(sib.Name, Subject, StringComparison.OrdinalIgnoreCase))
                        throw new UndoConflictException("a folder with that name exists again.");
                Made = FolderRef.Of((Outlook.Folder)p.Folders.Add(Subject, Outlook.OlDefaultFolders.olFolderInbox));
                return "Redid create_folder: created \"" + Subject + "\" again.";
            }
        }

        private static void WalkFolders(Outlook.Folders folders, string path, ref int total, int cap, int depth, StringBuilder sb)
        {
            if (folders == null || depth > 8 || total >= cap) return;
            foreach (Outlook.Folder f in folders)
            {
                if (total >= cap) return;
                string name = "(unnamed folder)";
                try { name = f.Name; } catch { }
                string here = path.Length == 0 ? name : path + "\\" + name;
                bool isMail = false;
                try { isMail = f.DefaultItemType == Outlook.OlItemType.olMailItem; } catch { }
                if (isMail)
                {
                    total++;
                    int count = 0, unread = 0;
                    try { count = f.Items.Count; } catch { }
                    try { unread = f.UnReadItemCount; } catch { }
                    sb.AppendLine("- " + here + "  (items: " + count + ", unread: " + unread + ")");
                }
                try
                {
                    // ComRetry first: the exact RPC hiccups it retries for
                    // (RPC_S_CALL_FAILED etc.) are the "network problems
                    // connecting to Microsoft Exchange" class this whole fix
                    // is for, so most subfolder opens should just succeed on
                    // attempt 2/3 instead of being given up on immediately.
                    Outlook.Folders sub = null;
                    ComRetry.Run(() => { sub = f.Folders; }, "WalkFolders " + here);
                    WalkFolders(sub, here, ref total, cap, depth + 1, sb);
                }
                catch (Exception ex)
                {
                    // Whatever ComRetry couldn't resolve (exhausted retries,
                    // or a non-transient HResult it rethrows immediately)
                    // shouldn't abort siblings that are perfectly reachable.
                    DebugLog.WriteException("WalkFolders " + here, ex);
                    sb.AppendLine("  ! could not list subfolders of " + here + ": " + ex.Message);
                }
            }
        }
    }
}
