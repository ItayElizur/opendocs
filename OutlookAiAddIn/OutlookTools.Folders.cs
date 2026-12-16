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
            sb.AppendLine("- \\  (the mailbox root, beside Inbox: use as parent in create_folder / move_folder)");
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

        private static ToolResult FolderFail(string tool, string msg) { return new ToolResult { Output = msg, IsError = true, Summary = tool }; }

        private static bool HasSibling(Outlook.Folder parent, string name, string exceptEntryId)
        {
            foreach (Outlook.Folder sib in parent.Folders)
                if (string.Equals(sib.Name, name, StringComparison.OrdinalIgnoreCase) && sib.EntryID != exceptEntryId) return true;
            return false;
        }

        private static readonly Outlook.OlDefaultFolders[] SpecialFolders =
        {
            Outlook.OlDefaultFolders.olFolderInbox, Outlook.OlDefaultFolders.olFolderSentMail, Outlook.OlDefaultFolders.olFolderDrafts,
            Outlook.OlDefaultFolders.olFolderDeletedItems, Outlook.OlDefaultFolders.olFolderOutbox, Outlook.OlDefaultFolders.olFolderJunk,
            Outlook.OlDefaultFolders.olFolderCalendar, Outlook.OlDefaultFolders.olFolderContacts, Outlook.OlDefaultFolders.olFolderTasks,
            Outlook.OlDefaultFolders.olFolderNotes, Outlook.OlDefaultFolders.olFolderJournal,
        };

        // Inbox, Sent, Drafts, Deleted Items etc.: Outlook will not rename/move/delete these, so refuse up front with a clear message.
        private static bool IsSpecialFolder(Outlook.Folder f)
        {
            foreach (Outlook.OlDefaultFolders d in SpecialFolders)
            {
                try { if (f.Store.GetDefaultFolder(d).EntryID == f.EntryID) return true; } catch { }
            }
            return false;
        }

        private static string SpecialRefusal(Outlook.Folder f) { return "\"" + f.Name + "\" is a built-in Outlook folder (Inbox, Sent, Drafts, Deleted Items, ..., or a Gmail/IMAP system folder such as [Gmail]\\Sent Mail) and cannot be renamed, moved or deleted."; }

        // Folder tools only: "\\" or "/" is the mailbox root (beside Inbox); everything else resolves as in ResolveFolder.
        private static Outlook.Folder ResolveParent(string name)
        {
            return FolderName.IsRootAlias(name) ? (Outlook.Folder)Ns.DefaultStore.GetRootFolder() : ResolveFolder(name);
        }

        // Folder names from the mailbox root down, root itself excluded ("Finance\\Bin" -> Finance, Bin).
        private static System.Collections.Generic.List<string> PathOf(Outlook.Folder f)
        {
            var names = new System.Collections.Generic.List<string>();
            Outlook.Folder cur = f;
            while (cur != null && names.Count < 30)
            {
                Outlook.Folder up = null;
                try { up = cur.Parent as Outlook.Folder; } catch { }
                if (up != null) names.Add(cur.Name); // the mailbox root has no folder as parent
                cur = up;
            }
            names.Reverse();
            return names;
        }

        // Deleting is gated at Actions with approval, so the Draft-tier tools must not end up in a trash folder: the
        // store's default Deleted Items tree, or (Gmail/IMAP, whose default Deleted Items is not "[Gmail]\\Trash") a
        // trash name by position (FolderName.IsTrashPath).
        private static bool InDeletedItems(Outlook.Folder f)
        {
            Outlook.Folder deleted = (Outlook.Folder)f.Store.GetDefaultFolder(Outlook.OlDefaultFolders.olFolderDeletedItems);
            return IsInFolderTree(f, deleted) || FolderName.IsTrashPath(PathOf(f), deleted.Name);
        }

        // A built-in folder: the store's default folders, or a system name by position (Gmail/IMAP "[Gmail]\\Sent Mail").
        private static bool IsSystemFolder(Outlook.Folder f) { return IsSpecialFolder(f) || FolderName.IsSystemPath(PathOf(f)); }

        private const string DeletedItemsRefusal = "Deleted Items is off limits for this tool: use delete_folder to delete a folder (needs Actions with approval).";

        private static ToolResult FolderDone(string tool, string verb, Outlook.Folder f, Outlook.Folder parent, string note)
        {
            return new ToolResult { Output = verb + " \"" + f.Name + "\" in " + parent.Name + "." + note + "\nfolder: " + f.Name + "\nfolder_id: " + f.EntryID, Mutated = true, Summary = tool };
        }

        private static void PushFolderEntry(string mbxKey, string tool, string action, Outlook.Folder f, string oldName, Outlook.Folder oldParent, Outlook.Folder newParent, FolderRef before = null)
        {
            FolderRef cur = before ?? FolderRef.Of(f); // a deleted folder is read BEFORE Delete(), while its object is surely valid
            HistoryFor(mbxKey).Push(new EditFolderEntry
            {
                ToolName = tool,
                Subject = cur.Name,
                Action = action,
                Cur = cur,
                OldName = oldName,
                OldParent = oldParent == null ? null : FolderRef.Of(oldParent),
                NewParent = FolderRef.Of(newParent),
            });
        }

        private static ToolResult CreateFolder(string mbxKey, JsonElement input)
        {
            string name = (Str(input, "name", null) ?? "").Trim();
            string bad = FolderName.Error(name);
            if (bad != null) return FolderFail("create_folder", bad);
            string parentArg = Str(input, "parent", null);
            Outlook.Folder parent = string.IsNullOrEmpty(parentArg) ? ResolveFolder(null) : ResolveParent(parentArg);
            if (InDeletedItems(parent)) return FolderFail("create_folder", DeletedItemsRefusal);
            if (HasSibling(parent, name, null)) return FolderFail("create_folder", "A folder named \"" + name + "\" already exists in " + parent.Name + ".");
            Outlook.Folder f = (Outlook.Folder)parent.Folders.Add(name, Outlook.OlDefaultFolders.olFolderInbox);
            PushFolderEntry(mbxKey, "create_folder", "create", f, null, null, parent);
            return FolderDone("create_folder", "Created folder", f, parent, "");
        }

        private static ToolResult RenameFolder(string mbxKey, JsonElement input)
        {
            Outlook.Folder f = ResolveFolder(ReqStr(input, "folder"));
            if (IsSystemFolder(f)) return FolderFail("rename_folder", SpecialRefusal(f));
            string name = (Str(input, "name", null) ?? "").Trim();
            string bad = FolderName.Error(name);
            if (bad != null) return FolderFail("rename_folder", bad);
            Outlook.Folder parent = (Outlook.Folder)f.Parent;
            if (HasSibling(parent, name, f.EntryID)) return FolderFail("rename_folder", "A folder named \"" + name + "\" already exists in " + parent.Name + ".");
            string old = f.Name;
            f.Name = name;
            PushFolderEntry(mbxKey, "rename_folder", "rename", f, old, parent, parent);
            return FolderDone("rename_folder", "Renamed \"" + old + "\" to", f, parent, "");
        }

        private static ToolResult MoveFolder(string mbxKey, JsonElement input)
        {
            Outlook.Folder f = ResolveFolder(ReqStr(input, "folder"));
            if (IsSystemFolder(f)) return FolderFail("move_folder", SpecialRefusal(f));
            Outlook.Folder dest = ResolveParent(ReqStr(input, "parent"));
            if (InDeletedItems(dest)) return FolderFail("move_folder", DeletedItemsRefusal);
            if (IsInFolderTree(dest, f)) return FolderFail("move_folder", "Cannot move a folder into itself or its own subfolder.");
            if (HasSibling(dest, f.Name, f.EntryID)) return FolderFail("move_folder", "A folder named \"" + f.Name + "\" already exists in " + dest.Name + ".");
            Outlook.Folder from = (Outlook.Folder)f.Parent;
            string name = f.Name;
            f.MoveTo(dest);
            PushFolderEntry(mbxKey, "move_folder", "move", f, name, from, dest);
            return FolderDone("move_folder", "Moved", f, dest, "");
        }

        // Soft delete: Folder.Delete moves the folder (with its contents) to Deleted Items.
        private static ToolResult DeleteFolder(string mbxKey, JsonElement input)
        {
            Outlook.Folder f = ResolveFolder(ReqStr(input, "folder"));
            if (IsSystemFolder(f)) return FolderFail("delete_folder", SpecialRefusal(f));
            if (InDeletedItems(f)) return FolderFail("delete_folder", "\"" + f.Name + "\" is, or is inside, a Deleted Items/Trash folder. Nothing was changed.");
            Outlook.Folder from = (Outlook.Folder)f.Parent;
            FolderRef before = FolderRef.Of(f);
            f.Delete();
            // Where it really went decides what undo may claim: an IMAP/Gmail account may trash elsewhere, or remove it for good.
            try
            {
                Outlook.Folder after = (Outlook.Folder)Ns.GetFolderFromID(before.EntryId, before.StoreId);
                Outlook.Folder landed = (Outlook.Folder)after.Parent;
                if (InDeletedItems(landed))
                {
                    PushFolderEntry(mbxKey, "delete_folder", "delete", after, before.Name, from, landed);
                    return new ToolResult { Output = "Moved folder \"" + before.Name + "\" to " + landed.Name + " (not permanently deleted); undo_last_action can restore it.", Mutated = true, Summary = "delete_folder" };
                }
            }
            catch (Exception ex) { DebugLog.WriteException("DeleteFolder landing", ex); }
            RecordIrreversible(mbxKey, "delete_folder of \"" + before.Name + "\", destination not confirmed");
            return new ToolResult { Output = "Deleted folder \"" + before.Name + "\". Could not confirm it is in a Deleted Items/Trash folder (an IMAP/Gmail account may remove it for good), so undo_last_action cannot restore it.", Mutated = true, Summary = "delete_folder" };
        }

        // Each action is a (name, parent) change, undone by changing it back
        // only if the folder still sits where the assistant left it. A created
        // folder is deleted (to Deleted Items) only while it is still empty.
        // A delete is a move to Deleted Items, so it undoes like a move.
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
                    return "Undid " + ToolName + ": moved the empty folder \"" + Subject + "\" to Deleted Items.";
                }
                Change(Subject, NewParent, OldName, OldParent);
                return "Undid " + ToolName + ": the folder is \"" + OldName + "\" in " + OldParent.Name + " again.";
            }

            public override string Redo(ActionHistory<UndoEntry> history)
            {
                if (Action == "create")
                {
                    Outlook.Folder p = Get(NewParent);
                    if (HasSibling(p, Subject, null)) throw new UndoConflictException("a folder with that name exists again.");
                    Cur = FolderRef.Of((Outlook.Folder)p.Folders.Add(Subject, Outlook.OlDefaultFolders.olFolderInbox));
                    return "Redid " + ToolName + ": created \"" + Subject + "\" again.";
                }
                Change(OldName, OldParent, Subject, NewParent);
                return "Redid " + ToolName + ": the folder is \"" + Subject + "\" in " + NewParent.Name + ".";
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
