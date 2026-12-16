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

        private static ToolResult FolderFail(string msg) { return new ToolResult { Output = msg, IsError = true, Summary = "edit_folder" }; }

        private static bool HasSibling(Outlook.Folder parent, string name, string exceptEntryId)
        {
            foreach (Outlook.Folder sib in parent.Folders)
                if (string.Equals(sib.Name, name, StringComparison.OrdinalIgnoreCase) && sib.EntryID != exceptEntryId) return true;
            return false;
        }

        // action create: name + optional parent (default Inbox). rename: folder + name. move: folder + parent.
        private static ToolResult EditFolder(string mbxKey, JsonElement input)
        {
            string action = ReqStr(input, "action");
            string name = Str(input, "name", null);
            string fromName = null;
            Outlook.Folder f = null, oldParent = null, newParent = null;
            if (action == "create" || action == "rename")
            {
                name = (name ?? "").Trim();
                string bad = FolderName.Error(name);
                if (bad != null) return FolderFail(bad);
            }
            else if (action != "move") return FolderFail("action must be create, rename or move.");

            if (action == "create") newParent = ResolveFolder(Str(input, "parent", null));
            else
            {
                f = ResolveFolder(ReqStr(input, "folder"));
                oldParent = (Outlook.Folder)f.Parent;
                fromName = f.Name;
                if (action == "move")
                {
                    newParent = ResolveFolder(ReqStr(input, "parent"));
                    if (IsInFolderTree(newParent, f)) return FolderFail("Cannot move a folder into itself or its own subfolder.");
                    name = f.Name;
                }
                else newParent = oldParent;
            }
            if (HasSibling(newParent, name, f == null ? null : f.EntryID))
                return FolderFail("A folder named \"" + name + "\" already exists in " + newParent.Name + ".");

            if (action == "create") f = (Outlook.Folder)newParent.Folders.Add(name, Outlook.OlDefaultFolders.olFolderInbox);
            else if (action == "rename") f.Name = name;
            else f.MoveTo(newParent);

            HistoryFor(mbxKey).Push(new EditFolderEntry
            {
                ToolName = "edit_folder",
                Subject = name,
                Action = action,
                Cur = FolderRef.Of(f),
                OldName = fromName,
                OldParent = oldParent == null ? null : FolderRef.Of(oldParent),
                NewParent = FolderRef.Of(newParent),
            });
            return new ToolResult { Output = "Folder " + action + " done: \"" + name + "\" in " + newParent.Name + ".\nfolder: " + name + "\nfolder_id: " + f.EntryID, Mutated = true, Summary = "edit_folder" };
        }

        // Each action is a (name, parent) change, undone by changing it back
        // only if the folder still sits where the assistant left it. A created
        // folder is deleted (to Deleted Items) only while it is still empty.
        private sealed class EditFolderEntry : UndoEntry
        {
            public string Action;
            public FolderRef Cur;
            public string OldName;
            public FolderRef OldParent;
            public FolderRef NewParent;

            public override string Undo(ActionHistory<UndoEntry> history)
            {
                if (Action == "create")
                {
                    Outlook.Folder f = Get(Cur);
                    if (f.Items.Count > 0 || f.Folders.Count > 0)
                        throw new UndoConflictException("the folder is no longer empty, so it was left in place.");
                    f.Delete();
                    return "Undid edit_folder: moved the empty folder \"" + Subject + "\" to Deleted Items.";
                }
                Change(Subject, NewParent, OldName, OldParent);
                return "Undid edit_folder " + Action + ": the folder is \"" + OldName + "\" in " + OldParent.Name + " again.";
            }

            public override string Redo(ActionHistory<UndoEntry> history)
            {
                if (Action == "create")
                {
                    Outlook.Folder p = Get(NewParent);
                    if (HasSibling(p, Subject, null)) throw new UndoConflictException("a folder with that name exists again.");
                    Cur = FolderRef.Of((Outlook.Folder)p.Folders.Add(Subject, Outlook.OlDefaultFolders.olFolderInbox));
                    return "Redid edit_folder create: created \"" + Subject + "\" again.";
                }
                Change(OldName, OldParent, Subject, NewParent);
                return "Redid edit_folder " + Action + ": the folder is \"" + Subject + "\" in " + NewParent.Name + ".";
            }

            private static Outlook.Folder Get(FolderRef r) { return (Outlook.Folder)Ns.GetFolderFromID(r.EntryId, r.StoreId); }

            // Moves the folder from (fromName, fromParent) to (toName, toParent).
            private void Change(string fromName, FolderRef fromParent, string toName, FolderRef toParent)
            {
                Outlook.Folder f = Get(Cur);
                Outlook.Folder cur = (Outlook.Folder)f.Parent;
                if (f.Name != fromName || cur.EntryID != fromParent.EntryId)
                    throw new UndoConflictException("the folder was renamed or moved since.");
                Outlook.Folder dest = Get(toParent);
                if (HasSibling(dest, toName, f.EntryID))
                    throw new UndoConflictException("a folder named \"" + toName + "\" already exists in " + dest.Name + ".");
                if (Action == "rename") f.Name = toName; else f.MoveTo(dest);
                Cur = FolderRef.Of(f);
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
