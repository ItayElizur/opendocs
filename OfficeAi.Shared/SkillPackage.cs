using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace OfficeAi.Shared
{
    /// <summary>A refusal the page shows the user: a short code for its logic and an English message.</summary>
    public sealed class SkillPackageException : Exception
    {
        public readonly string Code;
        public SkillPackageException(string code, string message) : base(message) { Code = code; }
    }

    public sealed class InstalledSkill
    {
        public string Name;
        public string App;
        /// <summary>"marketplace" (installed from the pane), "own" (a folder the user made) or "it" (the machine folder).</summary>
        public string Source;
        public string Id;
        public string Server;
        /// <summary>For an own skill the user published from the pane: its id on the server.</summary>
        public string PublishedId;
    }

    // Installs marketplace skills into the user's skills folders and removes them again. The zip came from a server, so
    // it is checked here as if nothing had checked it before. See SkillPackage.cs.md.
    public static class SkillPackage
    {
        public const string SourceMarker = ".opendocs-source.json";
        public const string PublishedMarker = ".opendocs-published.json";
        public static readonly string[] Apps = { "Word", "Excel", "PowerPoint", "Outlook" };
        private const int MaxEntries = 1000;
        private const long MaxTotalBytes = 10L * 1024 * 1024;
        private const int S_IFMT = 0xF000, S_IFLNK = 0xA000;

        private static SkillPackageException Bad(string code, string message) => new SkillPackageException(code, message);

        public static string Sha256Hex(byte[] data)
        {
            using (var sha = SHA256.Create())
                return string.Concat(sha.ComputeHash(data).Select(b => b.ToString("x2")));
        }

        /// <summary>The zip's files by '/'-separated path, after the same checks the skill server makes: no path that
        /// leaves the folder, no links, no name twice (also not in another case), the add-in's file limits, and
        /// SKILL.md at the root. Dot-entries and __MACOSX are dropped.</summary>
        public static Dictionary<string, byte[]> ReadZip(byte[] zip)
        {
            var files = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            long total = 0;
            try
            {
                using (var archive = new ZipArchive(new MemoryStream(zip), ZipArchiveMode.Read))
                {
                    if (archive.Entries.Count > MaxEntries) throw Bad("too_many_files", "The zip has more than " + MaxEntries + " entries.");
                    foreach (ZipArchiveEntry e in archive.Entries)
                    {
                        string path = e.FullName.Replace('\\', '/');
                        CheckPath(path);
                        if (((e.ExternalAttributes >> 16) & S_IFMT) == S_IFLNK) throw Bad("symlink", path + " is a link; a skill can only hold real files.");
                        if (path.EndsWith("/", StringComparison.Ordinal) || Skipped(path)) continue;
                        if (!seen.Add(path)) throw Bad("duplicate_path", "The zip holds " + path + " twice (names that differ only in case are the same file on Windows).");
                        if (e.Length > SkillCatalog.MaxFileBytes) throw TooBig(path);
                        if (files.Count >= SkillCatalog.MaxFiles + 1) throw Bad("too_many_files", "A skill can have at most " + SkillCatalog.MaxFiles + " files besides SKILL.md.");
                        files[path] = ReadCapped(e, path, ref total);
                    }
                }
            }
            catch (InvalidDataException ex)
            {
                throw Bad("bad_zip", "The skill's zip is damaged: " + ex.Message);
            }
            if (!files.ContainsKey("SKILL.md")) throw Bad("no_skill_md", "The skill's zip has no SKILL.md at its top.");
            return files;
        }

        // Counted while inflating, so an entry whose header lies about its size cannot get past the limits.
        private static byte[] ReadCapped(ZipArchiveEntry e, string path, ref long total)
        {
            using (Stream s = e.Open())
            using (var buffer = new MemoryStream())
            {
                var chunk = new byte[81920];
                int n;
                while ((n = s.Read(chunk, 0, chunk.Length)) > 0)
                {
                    buffer.Write(chunk, 0, n);
                    total += n;
                    if (buffer.Length > SkillCatalog.MaxFileBytes) throw TooBig(path);
                    if (total > MaxTotalBytes) throw Bad("too_large", "The skill is larger than " + MaxTotalBytes / 1024 / 1024 + " MB unpacked.");
                }
                return buffer.ToArray();
            }
        }

        private static SkillPackageException TooBig(string path) => Bad("file_too_large", path + " is larger than " + SkillCatalog.MaxFileBytes / 1024 + " KB.");

        private static void CheckPath(string path)
        {
            string[] segments = path.TrimEnd('/').Split('/');
            bool unsafePath = path.IndexOf('\0') >= 0 || path.StartsWith("/", StringComparison.Ordinal) || Regex.IsMatch(path, "^[A-Za-z]:") ||
                // Windows drops a trailing dot or space, so "SKILL.md." would be written over the SKILL.md just checked.
                segments.Any(s => s == "" || s == "." || s == ".." || s.IndexOf(':') >= 0 || s.EndsWith(".", StringComparison.Ordinal) || s.EndsWith(" ", StringComparison.Ordinal));
            if (unsafePath) throw Bad("unsafe_path", "The skill's zip has an entry with an unsafe path: " + path);
        }

        // Never part of a skill, and ignored by SkillCatalog anyway.
        private static bool Skipped(string path)
        {
            string[] segments = path.Split('/');
            return segments[0] == "__MACOSX" || segments.Any(s => s.StartsWith(".", StringComparison.Ordinal));
        }

        /// <summary>Installs the skill into every root (one per app), or into none: everything that can be refused is
        /// checked before the first folder is written. A folder that already holds a different skill of that name
        /// (the user's own, or another marketplace id) is refused with "exists" unless <paramref name="replace"/>.</summary>
        public static void Install(byte[] zip, string sha256, string name, string id, string server, IList<string> roots, bool replace)
        {
            if (!string.Equals(Sha256Hex(zip), sha256 ?? "", StringComparison.OrdinalIgnoreCase))
                throw Bad("sha_mismatch", "The download does not match the server's checksum. Try again.");
            Dictionary<string, byte[]> files = ReadZip(zip);
            string error;
            Skill skill = SkillCatalog.Parse(Encoding.UTF8.GetString(files["SKILL.md"]), name ?? "", null, "user", out error);
            if (skill == null) throw Bad("bad_skill_md", "SKILL.md: " + error);
            if (skill.Name != name) throw Bad("name_mismatch", "The download is the skill '" + skill.Name + "', not '" + name + "'.");

            foreach (string root in roots)
            {
                string target = Path.Combine(root, name);
                if (!Directory.Exists(target) || replace) continue;
                string[] marker = ReadMarker(target, SourceMarker);
                if (marker == null || marker[0] != id)
                    throw Bad("exists", "There is already a skill called " + name + " in " + Path.GetFileName(Path.GetDirectoryName(root)) + ".");
            }
            string json = JsonSerializer.Serialize(new { server, id, sha256 = sha256.ToLowerInvariant(), installedAt = DateTime.UtcNow.ToString("o") });
            foreach (string root in roots) Write(files, json, root, name);
        }

        // Writes the skill into a temporary folder next to the target, then swaps it in, so a failure halfway leaves
        // the old folder (or no folder) rather than half a skill. Dot-folders are never loaded by SkillCatalog.
        private static void Write(Dictionary<string, byte[]> files, string markerJson, string root, string name)
        {
            Directory.CreateDirectory(root);
            string target = Path.Combine(root, name);
            string tmp = Path.Combine(root, ".tmp-" + Guid.NewGuid().ToString("N"));
            string old = null;
            try
            {
                string tmpFull = Path.GetFullPath(tmp) + Path.DirectorySeparatorChar;
                foreach (var f in files)
                {
                    string full = Path.GetFullPath(Path.Combine(tmp, f.Key.Replace('/', Path.DirectorySeparatorChar)));
                    if (!full.StartsWith(tmpFull, StringComparison.OrdinalIgnoreCase)) throw Bad("unsafe_path", "The skill's zip has an entry with an unsafe path: " + f.Key);
                    Directory.CreateDirectory(Path.GetDirectoryName(full));
                    File.WriteAllBytes(full, f.Value);
                }
                File.WriteAllText(Path.Combine(tmp, SourceMarker), markerJson, new UTF8Encoding(false));
                if (Directory.Exists(target))
                {
                    old = Path.Combine(root, ".old-" + Guid.NewGuid().ToString("N"));
                    Directory.Move(target, old);
                }
                try { Directory.Move(tmp, target); }
                catch
                {
                    if (old != null) { Directory.Move(old, target); old = null; }
                    throw;
                }
            }
            finally
            {
                if (Directory.Exists(tmp)) SafeDelete(tmp);
                if (old != null && Directory.Exists(old)) SafeDelete(old);
            }
        }

        /// <summary>Removes a skill the pane installed from every root (one per app), or from none: every folder is checked
        /// before the first is deleted. A folder without the marketplace marker is the user's own and is never deleted
        /// from here.</summary>
        public static void Uninstall(IList<string> roots, string name)
        {
            if (!SkillCatalog.IsValidName(name)) throw Bad("bad_name", "'" + name + "' is not a skill name.");
            foreach (string root in roots)
            {
                string target = Path.Combine(root, name);
                if (!Directory.Exists(target)) throw Bad("not_installed", name + " is not installed in " + Path.GetFileName(Path.GetDirectoryName(root)) + ".");
                if (ReadMarker(target, SourceMarker) == null) throw Bad("not_marketplace", name + " is your own skill; delete its folder yourself if you want it gone.");
            }
            foreach (string root in roots) SafeDelete(Path.Combine(root, name));
        }

        /// <summary>Removes one of the user's own skill folders (no marketplace marker) by moving it to the Recycle Bin, so a
        /// mistaken Remove can be undone there. A marketplace skill is refused: Uninstall removes those.</summary>
        public static void RemoveOwn(string root, string name, Action<string> recycle = null)
        {
            if (!SkillCatalog.IsValidName(name)) throw Bad("bad_name", "'" + name + "' is not a skill name.");
            var target = new DirectoryInfo(Path.Combine(root, name));
            // The installed list never shows a linked folder, so there is nothing of the user's here to remove.
            if (!target.Exists || SkillCatalog.IsReparsePoint(target)) throw Bad("not_installed", name + " is not installed in " + Path.GetFileName(Path.GetDirectoryName(root)) + ".");
            if (ReadMarker(target.FullName, SourceMarker) != null) throw Bad("not_own", name + " came from the marketplace; uninstall it instead.");
            (recycle ?? (dir => Microsoft.VisualBasic.FileIO.FileSystem.DeleteDirectory(dir, Microsoft.VisualBasic.FileIO.UIOption.OnlyErrorDialogs, Microsoft.VisualBasic.FileIO.RecycleOption.SendToRecycleBin)))(target.FullName);
        }

        // Deletes a folder tree without ever following a link: a junction or symlink inside is removed as a link, so its
        // target (anything else on the disk) is untouched.
        private static void SafeDelete(string dir)
        {
            var info = new DirectoryInfo(dir);
            if (SkillCatalog.IsReparsePoint(info)) { info.Delete(); return; }
            foreach (FileSystemInfo entry in info.GetFileSystemInfos())
            {
                if (entry is DirectoryInfo sub) { SafeDelete(sub.FullName); continue; }
                entry.Attributes = FileAttributes.Normal;
                entry.Delete();
            }
            info.Delete();
        }

        /// <summary>The skills in one app's user folder, with where each came from.</summary>
        public static List<InstalledSkill> ScanUserRoot(string app, string root)
        {
            var found = new List<InstalledSkill>();
            var rootInfo = new DirectoryInfo(root);
            if (!rootInfo.Exists) return found;
            foreach (DirectoryInfo dir in rootInfo.GetDirectories().OrderBy(d => d.Name, StringComparer.Ordinal))
            {
                if (dir.Name.StartsWith(".", StringComparison.Ordinal) || SkillCatalog.IsReparsePoint(dir)) continue;
                var md = new FileInfo(Path.Combine(dir.FullName, "SKILL.md"));
                if (!md.Exists || md.Length > SkillCatalog.MaxFileBytes) continue;
                string error;
                Skill s = SkillCatalog.Parse(File.ReadAllText(md.FullName, Encoding.UTF8), dir.FullName, null, "user", out error);
                if (s == null) continue;
                string[] source = ReadMarker(dir.FullName, SourceMarker);
                string[] published = source == null ? ReadMarker(dir.FullName, PublishedMarker) : null;
                found.Add(new InstalledSkill
                {
                    Name = s.Name,
                    App = app,
                    Source = source != null ? "marketplace" : "own",
                    Id = source?[0],
                    Server = source?[1],
                    PublishedId = published?[0],
                });
            }
            return found;
        }

        // [id, server] from a marker file, or null when it is missing or unreadable.
        private static string[] ReadMarker(string dir, string file)
        {
            try
            {
                string path = Path.Combine(dir, file);
                if (!File.Exists(path)) return null;
                using (var doc = JsonDocument.Parse(File.ReadAllText(path, Encoding.UTF8)))
                {
                    JsonElement id, server;
                    if (!doc.RootElement.TryGetProperty("id", out id) || id.ValueKind != JsonValueKind.String) return null;
                    return new[] { id.GetString(), doc.RootElement.TryGetProperty("server", out server) && server.ValueKind == JsonValueKind.String ? server.GetString() : null };
                }
            }
            catch (Exception ex) when (ex is IOException || ex is JsonException || ex is UnauthorizedAccessException)
            {
                return null;
            }
        }
    }
}
