using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.Json;
using OfficeAi.Shared;
using Outlook = Microsoft.Office.Interop.Outlook;
using Word = Microsoft.Office.Interop.Word;

namespace OutlookAiAddIn
{
    public static partial class OutlookTools
    {
        // insert_image and add_attachment (#241). target is the open draft of an email window, or null in the main window, where a
        // new draft is opened. NOT VERIFIED AGAINST LIVE OUTLOOK: the Word AddPicture-in-a-compose-window and Attachments.Add calls
        // were not run here; they follow insert_skill_email's draft handling and the Word header image steps tried by hand in Word 16.
        private static Outlook.MailItem DraftFor(object target, string tool, out bool created, out ToolResult bad)
        {
            bad = default(ToolResult);
            created = target == null;
            if (created)
            {
                var m = (Outlook.MailItem)Globals.ThisAddIn.Application.CreateItem(Outlook.OlItemType.olMailItem);
                m.Display(false);
                return m;
            }
            var mail = target as Outlook.MailItem;
            if (mail == null) bad = new ToolResult { Output = "This window is not an email.", IsError = true, Summary = tool };
            else if (mail.Sent) { bad = new ToolResult { Output = "This is a message that was already sent or received, not a draft; nothing was changed.", IsError = true, Summary = tool }; mail = null; }
            return mail;
        }

        internal static ToolResult InsertImage(object target, JsonElement input)
        {
            const string tool = "insert_image";
            string path = ToolArgs.RequiredString(input, "path").Trim();
            string error = PathGuard.LocalFileError(path);
            if (error != null) return new ToolResult { Output = tool + ": " + error, IsError = true, Summary = tool };
            if (!SkillSave.ImageExtensions.Contains(Path.GetExtension(path).ToLowerInvariant()))
                return new ToolResult { Output = tool + ": only " + string.Join(", ", SkillSave.ImageExtensions) + " files can be inserted.", IsError = true, Summary = tool };
            // Same rule as add_attachment: a path the model could name freely would let a prompt in an email put any picture of the machine into a draft.
            string outside = OutsideAllowedFolders(path, tool);
            if (outside != null) return new ToolResult { Output = outside, IsError = true, Summary = tool };
            string position = input.TryGetProperty("position", out var pe) && pe.ValueKind == JsonValueKind.String ? pe.GetString() : "end";
            string afterText = input.TryGetProperty("afterText", out var at0) && at0.ValueKind == JsonValueKind.String ? at0.GetString() : null;
            if (position != "start" && position != "end" && position != "after_text")
                return new ToolResult { Output = tool + ": position must be start, end or after_text.", IsError = true, Summary = tool };
            if (position == "after_text" && string.IsNullOrEmpty(afterText))
                return new ToolResult { Output = tool + ": position after_text needs afterText.", IsError = true, Summary = tool };
            if (position == "after_text" && target == null)
                return new ToolResult { Output = tool + ": after_text works in an open draft; a new draft is empty.", IsError = true, Summary = tool };
            string align = input.TryGetProperty("align", out var ae) && ae.ValueKind == JsonValueKind.String ? ae.GetString() : null;
            Word.WdParagraphAlignment alignment;
            switch (align)
            {
                case null: alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft; break;
                case "left": alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft; break;
                case "center": alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter; break;
                case "right": alignment = Word.WdParagraphAlignment.wdAlignParagraphRight; break;
                default: return new ToolResult { Output = tool + ": align must be left, center or right.", IsError = true, Summary = tool };
            }

            bool created;
            ToolResult bad;
            Outlook.MailItem mail = DraftFor(target, tool, out created, out bad);
            if (mail == null) return bad;

            Word.Document doc = BodyDocument(mail);
            // The user's own part of the body ends above the quoted original and the signature Outlook added (the rule insert_skill_email and edit_current_body use).
            int quote = BookmarkStart(doc, "_MailOriginal"), storyEnd;
            int docSig = BodyInsert.SignatureStart(ReadBody(doc, out storyEnd), quote);
            int userEnd = BodyInsert.Plan("end", quote, BookmarkStart(doc, "_MailAutoSig"), docSig, doc.Content.End, (a, b) => ReadRange(doc, a, b)).Position;
            Word.Range at;
            if (position == "start") at = doc.Range(0, 0);
            else if (position == "end") at = doc.Range(userEnd, userEnd);
            else
            {
                Word.Range find = doc.Range(0, userEnd);
                find.Find.ClearFormatting();
                if (!find.Find.Execute(afterText)) return new ToolResult { Output = tool + ": the text '" + afterText + "' was not found in the user's own text of the draft (the quoted original and signature are not searched).", IsError = true, Summary = tool };
                at = doc.Range(find.End, find.End);
            }

            Word.UndoRecord undo = null;
            try { undo = doc.Application.UndoRecord; undo.StartCustomRecord("OpenDocs"); }
            catch (Exception ex) { DebugLog.WriteException("insert_image undo record", ex); undo = null; }
            float w, h;
            try
            {
                Word.InlineShape shape = doc.InlineShapes.AddPicture(path, false, true, at);
                float? widthPoints = ToolArgs.OptionalFloat(input, "widthPoints");
                float? heightPoints = ToolArgs.OptionalFloat(input, "heightPoints");
                if (!widthPoints.HasValue && !heightPoints.HasValue && shape.Width > 400f) widthPoints = 400f; // a body is about 470 pt wide
                GeometryUtil.ResolveImageSize(shape.Width, shape.Height, widthPoints, heightPoints, out w, out h);
                shape.Width = w;
                shape.Height = h;
                if (input.TryGetProperty("altText", out var alt) && alt.ValueKind == JsonValueKind.String) shape.AlternativeText = alt.GetString();
                if (align != null) shape.Range.ParagraphFormat.Alignment = alignment;
            }
            finally { if (undo != null) try { undo.EndCustomRecord(); } catch (Exception ex) { DebugLog.WriteException("insert_image end record", ex); } }
            return new ToolResult
            {
                Output = (created ? "Opened a new draft with the image in it" : "Inserted the image into this draft") + " (" + w.ToString("0") + "x" + h.ToString("0") + " pt, " + position.Replace('_', ' ') + "). The user can undo it with Ctrl+Z in the body.",
                Mutated = true,
                Summary = tool,
            };
        }

        // null when the file is inside a skill folder or the folder get_attachment saves into; otherwise the refusal.
        private static string OutsideAllowedFolders(string path, string tool)
        {
            string full = Path.GetFullPath(path);
            var roots = SkillCatalog.For("OutlookAiAddIn").Select(s => s.Dir)
                .Concat(new[] { Path.Combine(DataPaths.For("OutlookAiAddIn"), "Attachments") })
                .Select(r => Path.GetFullPath(r).TrimEnd('\\') + "\\");
            return roots.Any(r => full.StartsWith(r, StringComparison.OrdinalIgnoreCase)) ? null
                : tool + ": only a file of a skill (its path from read_skill_file) or one saved by get_attachment can be used.";
        }

        // Any file type, but only a file the user's skills hold or one get_attachment saved: a path the model could name freely would let a
        // prompt in an email put any file of the machine into a draft that the user then sends.
        internal static ToolResult AddAttachment(object target, JsonElement input)
        {
            const string tool = "add_attachment";
            string path = ToolArgs.RequiredString(input, "path").Trim();
            string error = PathGuard.LocalFileError(path);
            if (error != null) return new ToolResult { Output = tool + ": " + error, IsError = true, Summary = tool };
            string full = Path.GetFullPath(path);
            string outside = OutsideAllowedFolders(full, tool);
            if (outside != null) return new ToolResult { Output = outside, IsError = true, Summary = tool };
            if ((File.GetAttributes(full) & FileAttributes.ReparsePoint) != 0)
                return new ToolResult { Output = tool + ": a linked file cannot be attached.", IsError = true, Summary = tool };

            bool created;
            ToolResult bad;
            Outlook.MailItem mail = DraftFor(target, tool, out created, out bad);
            if (mail == null) return bad;
            string name = Path.GetFileName(full);
            Outlook.Attachments existing = mail.Attachments;
            for (int i = 1; i <= existing.Count; i++)
            {
                Outlook.Attachment a = existing[i];
                bool same = string.Equals(a.FileName, name, StringComparison.OrdinalIgnoreCase);
                Marshal.ReleaseComObject(a);
                if (same) return new ToolResult { Output = "'" + name + "' is already attached to this draft.", Summary = tool };
            }
            mail.Attachments.Add(full);
            return new ToolResult { Output = (created ? "Opened a new draft with '" : "Attached '") + name + (created ? "' attached." : "' to this draft."), Mutated = true, Summary = tool };
        }
    }
}
