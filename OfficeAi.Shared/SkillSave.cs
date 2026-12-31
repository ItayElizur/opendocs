using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace OfficeAi.Shared
{
    /// <summary>What the model asks save_skill to write. Paths are relative to the skill folder.</summary>
    public sealed class SkillSaveRequest
    {
        public string Name;
        /// <summary>The whole SKILL.md. Required for a new skill; null on an update leaves the current one.</summary>
        public string SkillMd;
        /// <summary>Text files to write, by path. Anything not listed is left as it is.</summary>
        public Dictionary<string, string> Files = new Dictionary<string, string>(StringComparer.Ordinal);
        /// <summary>Paths to delete (update only).</summary>
        public List<string> Remove = new List<string>();
        /// <summary>A copy of the open document made by the host (a temp file), stored under templates/.</summary>
        public string DocumentPath;
        public string DocumentName;
        /// <summary>Files the host wrote to temp (an email's .msg and attachments): skill path to the temp file.</summary>
        public Dictionary<string, string> CopiedFiles = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        /// <summary>True once the user has seen what the copy holds (SkillDocumentScan) and agreed it goes into the skill.</summary>
        public bool ConfirmedDocumentContents;
    }

    /// <summary>
    /// save_skill: creates a skill in the user's own skills folder, or updates one of the user's own skills. Everything
    /// that can be refused is checked before the first byte is written; an update first keeps the previous copy under
    /// .history\ (the last <see cref="MaxHistory"/>). Never touches an IT skill or a marketplace install. See SkillSave.cs.md.
    /// </summary>
    public static class SkillSave
    {
        public const int MaxHistory = 5;
        public const string HistoryDir = ".history";
        public const string DocumentFolder = "templates";
        private const int MaxFilesPerCall = 20;
        private static readonly string[] TextExtensions = { ".md", ".txt", ".csv", ".json", ".html", ".htm", ".xml", ".yml", ".yaml" };
        private static readonly string[] DocumentExtensions = { ".docx", ".xlsx", ".pptx" };
        public static readonly string[] ImageExtensions = { ".png", ".jpg", ".jpeg", ".gif" };
        /// <summary>An image file of a skill may be bigger than the 256 KB of other files: a logo or a photo.</summary>
        public const long MaxImageBytes = 5L * 1024 * 1024;
        private static readonly string[] CopiedExtensions = { ".msg", ".docx", ".xlsx", ".pptx", ".pdf", ".png", ".jpg", ".jpeg", ".gif" };

        public static long LimitFor(string path) => ImageExtensions.Contains(Path.GetExtension(path ?? "").ToLowerInvariant()) ? MaxImageBytes : SkillCatalog.MaxFileBytes;

        /// <param name="root">The app's user skills folder.</param>
        /// <param name="itNames">Names of this app's IT (machine) skills: a user skill of that name would be shadowed, so it is refused.</param>
        /// <returns>The text the model gets back.</returns>
        public static string Save(string root, SkillSaveRequest r, ICollection<string> itNames, Func<DateTime> now = null)
        {
            if (!SkillCatalog.IsValidName(r.Name)) throw SkillPackage.Bad("bad_name", "'" + r.Name + "' is not a skill name: use lowercase letters, digits and hyphens, at most 64.");
            if (IsDeviceName(r.Name)) throw SkillPackage.Bad("bad_name", "'" + r.Name + "' is a reserved Windows name; choose another.");
            if (itNames != null && itNames.Contains(r.Name)) throw SkillPackage.Bad("it_skill", r.Name + " is a skill your IT department installed; choose another name.");

            var target = new DirectoryInfo(Path.Combine(root, r.Name));
            bool exists = target.Exists;
            if (exists)
            {
                if (SkillCatalog.IsReparsePoint(target)) throw SkillPackage.Bad("bad_name", r.Name + " is not a plain folder.");
                if (File.Exists(Path.Combine(target.FullName, SkillPackage.SourceMarker)))
                    throw SkillPackage.Bad("marketplace_skill", r.Name + " came from the marketplace and is not yours to change. Save your version under a new name.");
            }
            else if (r.SkillMd == null) throw SkillPackage.Bad("no_skill_md", "A new skill needs its SKILL.md text.");

            if (r.SkillMd != null) CheckSkillMd(r.Name, r.SkillMd, target.FullName);

            var writes = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, string> f in r.Files)
            {
                string path = CleanPath(f.Key);
                if (path == "SKILL.md") throw SkillPackage.Bad("bad_path", "Put the SKILL.md text in skillMd, not in files.");
                if (!TextExtensions.Contains(Path.GetExtension(path).ToLowerInvariant()))
                    throw SkillPackage.Bad("bad_file", path + " is not a text file type (" + string.Join(", ", TextExtensions) + ").");
                byte[] bytes = new UTF8Encoding(false).GetBytes(f.Value ?? "");
                if (bytes.Length > SkillCatalog.MaxFileBytes) throw SkillPackage.Bad("file_too_large", path + " is larger than " + SkillCatalog.MaxFileBytes / 1024 + " KB.");
                if (writes.ContainsKey(path)) throw SkillPackage.Bad("duplicate_path", path + " is listed twice.");
                writes[path] = bytes;
            }
            if (r.DocumentPath != null)
            {
                string ext = Path.GetExtension(r.DocumentName ?? "").ToLowerInvariant();
                string docPath = CleanPath(DocumentFolder + "/" + Path.GetFileName(r.DocumentName ?? ""));
                if (!DocumentExtensions.Contains(ext)) throw SkillPackage.Bad("bad_file", "Only .docx, .xlsx and .pptx documents can be copied into a skill.");
                var info = new FileInfo(r.DocumentPath);
                if (info.Length > SkillCatalog.MaxFileBytes)
                    throw SkillPackage.Bad("file_too_large", "The open document is " + (info.Length / 1024) + " KB; a skill file can be at most " + SkillCatalog.MaxFileBytes / 1024 + " KB (the marketplace's limit). Save a smaller example instead.");
                if (!r.ConfirmedDocumentContents)
                {
                    List<string> held;
                    try { held = SkillDocumentScan.Scan(r.DocumentPath); }
                    catch (Exception ex) when (!(ex is SkillPackageException)) { throw SkillPackage.Bad("bad_file", "The copy of the open document could not be checked for comments and personal data: " + ex.Message); }
                    if (held.Count > 0)
                        throw SkillPackage.Bad("document_contents", "Nothing was saved. The copy of the open document still holds: " + string.Join("; ", held)
                            + ". Show this list to the user and ask whether the copy should go into the skill as it is. If they agree, call save_skill again with the same arguments and confirmedDocumentContents true; otherwise leave includeOpenDocument out.");
                }
                if (writes.ContainsKey(docPath)) throw SkillPackage.Bad("duplicate_path", docPath + " is listed twice.");
                writes[docPath] = File.ReadAllBytes(r.DocumentPath);
            }

            foreach (KeyValuePair<string, string> c in r.CopiedFiles)
            {
                string path = CleanPath(c.Key);
                if (!CopiedExtensions.Contains(Path.GetExtension(path).ToLowerInvariant())) throw SkillPackage.Bad("bad_file", path + " is not a type a skill can store (" + string.Join(", ", CopiedExtensions) + ").");
                long limit = LimitFor(path);
                if (new FileInfo(c.Value).Length > limit) throw SkillPackage.Bad("file_too_large", path + " is larger than " + limit / 1024 + " KB.");
                if (writes.ContainsKey(path)) throw SkillPackage.Bad("duplicate_path", path + " is listed twice.");
                writes[path] = File.ReadAllBytes(c.Value);
            }

            var removes = new List<string>();
            foreach (string raw in r.Remove)
            {
                string path = CleanPath(raw);
                if (path == "SKILL.md") throw SkillPackage.Bad("bad_path", "SKILL.md cannot be removed.");
                if (!exists || !File.Exists(Path.Combine(target.FullName, path.Replace('/', '\\')))) throw SkillPackage.Bad("not_found", path + " is not in the skill.");
                if (writes.ContainsKey(path)) throw SkillPackage.Bad("duplicate_path", path + " is both written and removed.");
                removes.Add(path);
            }

            if (writes.Count + removes.Count > MaxFilesPerCall) throw SkillPackage.Bad("too_many_files", "Change at most " + MaxFilesPerCall + " files in one call.");
            int total = (exists ? SkillCatalog.ScanFiles(target).Count : 0) - removes.Count + writes.Keys.Count(p => !exists || !File.Exists(Path.Combine(target.FullName, p.Replace('/', '\\'))));
            if (total > SkillCatalog.MaxFiles) throw SkillPackage.Bad("too_many_files", "A skill can have at most " + SkillCatalog.MaxFiles + " files besides SKILL.md.");

            return exists ? Update(target, r, writes, removes, (now ?? (() => DateTime.Now))()) : Create(root, target, r, writes);
        }

        private static string Create(string root, DirectoryInfo target, SkillSaveRequest r, Dictionary<string, byte[]> writes)
        {
            Directory.CreateDirectory(root);
            string tmp = Path.Combine(root, ".tmp-save-" + Guid.NewGuid().ToString("N"));
            try
            {
                Directory.CreateDirectory(tmp);
                WriteAll(tmp, r.SkillMd, writes);
                Directory.Move(tmp, target.FullName);
            }
            catch
            {
                if (Directory.Exists(tmp)) SkillPackage.SafeDelete(tmp);
                throw;
            }
            return "Created the skill '" + r.Name + "' with " + (writes.Count + 1) + " file(s), SKILL.md first. It is in your own skills and appears from the next New chat (the + button).";
        }

        private static string Update(DirectoryInfo target, SkillSaveRequest r, Dictionary<string, byte[]> writes, List<string> removes, DateTime now)
        {
            string kept = KeepPrevious(target, now);
            foreach (string p in removes) File.Delete(Path.Combine(target.FullName, p.Replace('/', '\\')));
            WriteAll(target.FullName, r.SkillMd, writes);
            return "Updated the skill '" + r.Name + "': " + (r.SkillMd != null ? "SKILL.md, " : "") + writes.Count + " other file(s) written, " + removes.Count +
                " removed. The previous version is kept (" + kept + "); the user can restore it from the Skills screen. Changes apply from the next New chat (the + button).";
        }

        private static void WriteAll(string dir, string skillMd, Dictionary<string, byte[]> writes)
        {
            if (skillMd != null) File.WriteAllBytes(Path.Combine(dir, "SKILL.md"), new UTF8Encoding(false).GetBytes(skillMd));
            foreach (KeyValuePair<string, byte[]> w in writes)
            {
                string full = Path.Combine(dir, w.Key.Replace('/', '\\'));
                Directory.CreateDirectory(Path.GetDirectoryName(full));
                File.WriteAllBytes(full, w.Value);
            }
        }

        // The skill as it is now, copied (without .history itself) into .history\<time>\; only the newest MaxHistory stay.
        internal static string KeepPrevious(DirectoryInfo skill, DateTime now)
        {
            string history = Path.Combine(skill.FullName, HistoryDir);
            string stamp = now.ToString("yyyyMMdd-HHmmss-fff");
            CopyTree(skill.FullName, Path.Combine(history, stamp), skill.FullName);
            var old = new DirectoryInfo(history).GetDirectories().Select(d => d.Name).OrderBy(n => n, StringComparer.Ordinal).ToList();
            foreach (string n in old.Take(Math.Max(0, old.Count - MaxHistory))) SkillPackage.SafeDelete(Path.Combine(history, n));
            return HistoryDir + "\\" + stamp;
        }

        internal static void CopyTree(string from, string to, string skipRoot)
        {
            Directory.CreateDirectory(to);
            var dir = new DirectoryInfo(from);
            foreach (FileInfo f in dir.GetFiles())
                if (!SkillCatalog.IsReparsePoint(f)) f.CopyTo(Path.Combine(to, f.Name));
            foreach (DirectoryInfo d in dir.GetDirectories())
            {
                if (SkillCatalog.IsReparsePoint(d)) continue;
                if (skipRoot != null && string.Equals(d.FullName, Path.Combine(skipRoot, HistoryDir), StringComparison.OrdinalIgnoreCase)) continue;
                CopyTree(d.FullName, Path.Combine(to, d.Name), skipRoot);
            }
        }

        private static string CleanPath(string raw)
        {
            string path = (raw ?? "").Replace('\\', '/').Trim();
            SkillPackage.CheckPath(path);
            if (path.Split('/').Any(s => s.StartsWith(".", StringComparison.Ordinal)))
                throw SkillPackage.Bad("bad_path", path + ": names that start with a dot are reserved.");
            if (path.Split('/').Any(IsDeviceName)) throw SkillPackage.Bad("bad_path", path + ": a reserved Windows name (con, nul, aux, com1...).");
            return path;
        }

        // Windows opens CON, NUL, AUX, PRN, COM1-9 and LPT1-9 as devices whatever the extension, so nothing is written there.
        private static bool IsDeviceName(string segment)
        {
            int dot = segment.IndexOf('.');
            string stem = (dot < 0 ? segment : segment.Substring(0, dot)).ToLowerInvariant();
            return stem == "con" || stem == "prn" || stem == "aux" || stem == "nul" || System.Text.RegularExpressions.Regex.IsMatch(stem, "^(com|lpt)[1-9]$");
        }

        private static void CheckSkillMd(string name, string text, string dir)
        {
            if (Encoding.UTF8.GetByteCount(text) > SkillCatalog.MaxFileBytes) throw SkillPackage.Bad("file_too_large", "SKILL.md is larger than " + SkillCatalog.MaxFileBytes / 1024 + " KB.");
            string error;
            Skill s = SkillCatalog.Parse(text, dir, null, "user", out error);
            if (s == null) throw SkillPackage.Bad("bad_skill_md", "SKILL.md is not valid: " + error + ".");
            if (s.Name != name) throw SkillPackage.Bad("bad_skill_md", "The name in SKILL.md ('" + s.Name + "') must be the skill's name '" + name + "'.");
        }
    }
}
