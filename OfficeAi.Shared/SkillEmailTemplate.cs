using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace OfficeAi.Shared
{
    /// <summary>One attachment of the email being saved. SourcePath is a temp file the host wrote; Skipped says why there is none.</summary>
    public sealed class SkillEmailAttachment
    {
        public string Name;
        public string SourcePath;
        public string Skipped;
    }

    /// <summary>An email as the Outlook host hands it to save_skill: the .msg it wrote (without its attachments) and what it holds.</summary>
    public sealed class SkillEmailCopy
    {
        public string MsgPath;
        public string Subject;
        public string From;
        public string To;
        public string Cc;
        public List<SkillEmailAttachment> Attachments = new List<SkillEmailAttachment>();
    }

    /// <summary>
    /// save_skill with an email: the skill gets templates/email.msg (the message as Outlook saves it, attachments removed) and each
    /// attachment of a recognized type (.msg .docx .xlsx .pptx .pdf, at most 256 KB) under templates/email-attachments/. The .msg
    /// holds sender and recipients, so nothing is saved until the user has seen who and what and agreed (confirmedEmailContents).
    /// COM-free; see SkillEmailTemplate.cs.md.
    /// </summary>
    public static class SkillEmailTemplate
    {
        public const string MsgFile = "templates/email.msg";
        public const string AttachmentFolder = "templates/email-attachments/";
        public const int MaxAttachments = 10;
        private static readonly string[] AttachmentExtensions = { ".msg", ".docx", ".xlsx", ".pptx", ".pdf", ".png", ".jpg", ".jpeg", ".gif" };

        /// <summary>Null when an attachment of this name and size is kept, else why it is not.</summary>
        public static string Classify(string fileName, long size)
        {
            string ext = Path.GetExtension(fileName ?? "").ToLowerInvariant();
            if (!AttachmentExtensions.Contains(ext)) return "not a type a skill can read (" + string.Join(", ", AttachmentExtensions) + ")";
            long limit = SkillSave.LimitFor(fileName);
            if (size > limit) return "larger than " + limit / 1024 + " KB";
            return null;
        }

        /// <summary>A file name safe to store: no path, no characters Windows refuses.</summary>
        public static string SafeName(string fileName)
        {
            string name = Path.GetFileName((fileName ?? "").Replace('\\', '/'));
            foreach (char c in Path.GetInvalidFileNameChars()) name = name.Replace(c, '_');
            name = name.Trim().TrimEnd('.');
            if (name.StartsWith(".")) name = "attachment" + name; // ".pdf" keeps its type
            if (name == "") return "attachment";
            // SkillSave refuses a leading dot and Windows device names (con, nul, com1...): fix them here so a confirmed save cannot fail on them.
            int dot = name.IndexOf('.');
            string stem = (dot < 0 ? name : name.Substring(0, dot)).ToLowerInvariant();
            return System.Text.RegularExpressions.Regex.IsMatch(stem, "^(con|prn|aux|nul|com[1-9]|lpt[1-9])$") ? "_" + name : name;
        }

        /// <summary>
        /// The files to store (skill path to the temp file holding them), or a SkillPackageException: the .msg is too large, or the
        /// user has not yet agreed to what the list shows.
        /// </summary>
        public static Dictionary<string, string> Prepare(SkillEmailCopy mail, bool confirmed)
        {
            long msgBytes = new FileInfo(mail.MsgPath).Length;
            if (msgBytes > SkillCatalog.MaxFileBytes)
                throw SkillPackage.Bad("file_too_large", "The email without its attachments is " + msgBytes / 1024 + " KB; a skill file can be at most " + SkillCatalog.MaxFileBytes / 1024 + " KB. Save a shorter example instead.");

            var files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase) { { MsgFile, mail.MsgPath } };
            var kept = new List<string>();
            var skipped = new List<string>();
            foreach (SkillEmailAttachment a in mail.Attachments)
            {
                string why = a.Skipped;
                if (why == null && a.SourcePath == null) why = "could not be read";
                if (why == null && kept.Count >= MaxAttachments) why = "more than " + MaxAttachments + " attachments";
                if (why != null) { skipped.Add(a.Name + " (" + why + ")"); continue; }
                string name = SafeName(a.Name), path = AttachmentFolder + name;
                for (int i = 2; files.ContainsKey(path); i++) path = AttachmentFolder + Path.GetFileNameWithoutExtension(name) + "-" + i + Path.GetExtension(name);
                files[path] = a.SourcePath;
                kept.Add(path.Substring(AttachmentFolder.Length));
            }

            if (!confirmed)
                throw SkillPackage.Bad("confirm_email_contents",
                    "Not saved yet. Saving stores the email as a .msg file, which holds who it is from and to, and its attachments. Subject: " + Line(mail.Subject) +
                    "; from: " + Line(mail.From) + "; to: " + Line(mail.To) + (string.IsNullOrWhiteSpace(mail.Cc) ? "" : "; cc: " + Line(mail.Cc)) +
                    "; attachments saved: " + (kept.Count == 0 ? "none" : string.Join(", ", kept)) + (skipped.Count == 0 ? "" : "; left out: " + string.Join(", ", skipped)) +
                    ". Show the user this and ask whether to keep it. If they agree, call save_skill again with the same arguments and confirmedEmailContents true.");
            return files;
        }

        // Text from the email goes into the model's tool result: no control characters, a cap on the length.
        private static string Line(string s)
        {
            s = new string((s ?? "").Where(c => !char.IsControl(c)).ToArray()).Trim();
            if (s.Length == 0) return "(empty)";
            return s.Length > 200 ? s.Substring(0, 200) + "..." : s;
        }
    }
}
