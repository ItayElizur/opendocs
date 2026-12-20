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
        /// <summary>For an own skill: how many previous versions are kept (SkillSave's .history).</summary>
        public int Versions;
        /// <summary>For an own, published skill: its files differ from what was published.</summary>
        public bool ChangedSincePublished;
        /// <summary>The description from SKILL.md, so a skill made a moment ago shows it before the next New chat.</summary>
        public string Description;
        /// <summary>For an own skill: the newest kept version was made by a restore, so the next restore undoes it.</summary>
        public bool NextIsUndo;
    }

    public sealed class PackedFile
    {
        public string Path;
        public long Size;
    }

    /// <summary>The user's own skill, packed for upload: SKILL.md at the zip's root.</summary>
    public sealed class PackedSkill
    {
        public string Name;
        public string Description;
        /// <summary>Every file but SKILL.md.</summary>
        public List<PackedFile> Files = new List<PackedFile>();
        public byte[] Zip;
        /// <summary>The id it was published under from this folder before, or null.</summary>
        public string PublishedId;
    }

    // Installs marketplace skills into the user's skills folders and removes them again. The zip came from a server, so
    // it is checked here as if nothing had checked it before. See SkillPackage.cs.md.
    // Properties, not fields: System.Text.Json writes only properties, and the pane reads these names.
    public sealed class LocalFile { public string path { get; set; } public long size { get; set; } }

    public sealed class LocalSkill
    {
        public string name { get; set; }
        public string description { get; set; }
        public string argumentHint { get; set; }
        public string body { get; set; }
        public List<LocalFile> files { get; set; }
    }

    public static class SkillPackage
    {
        public const string SourceMarker = ".opendocs-source.json";
        public const string PublishedMarker = ".opendocs-published.json";
        public static readonly string[] Apps = { "Word", "Excel", "PowerPoint", "Outlook" };
        private const int MaxEntries = 1000;
        private const long MaxTotalBytes = 10L * 1024 * 1024;
        private const int S_IFMT = 0xF000, S_IFLNK = 0xA000;

        internal static SkillPackageException Bad(string code, string message) => new SkillPackageException(code, message);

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
            Dictionary<string, byte[]> files = ReadEntries(zip);
            if (!files.ContainsKey("SKILL.md")) throw Bad("no_skill_md", "The skill's zip has no SKILL.md at its top.");
            return files;
        }

        private static Dictionary<string, byte[]> ReadEntries(byte[] zip)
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

        internal static void CheckPath(string path)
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
        /// <summary>The folder of one skill for the Detail page: IT's if IT has one of that name (the catalog loads IT's too), else the user's.</summary>
        public static string FindDir(string userRoot, string itDir, string name)
        {
            if (!SkillCatalog.IsValidName(name)) throw Bad("bad_name", "'" + name + "' is not a skill name.");
            var own = new DirectoryInfo(Path.Combine(userRoot, name));
            string dir = itDir ?? (own.Exists && !SkillCatalog.IsReparsePoint(own) ? own.FullName : null);
            if (dir == null || !Directory.Exists(dir)) throw Bad("not_installed", name + " is not installed.");
            return dir;
        }

        /// <summary>A skill's instructions and file list, read from its folder.</summary>
        public static LocalSkill ReadLocal(string dir)
        {
            var md = new FileInfo(Path.Combine(dir, "SKILL.md"));
            if (!md.Exists || md.Length > SkillCatalog.MaxFileBytes) throw Bad("not_installed", Path.GetFileName(dir) + " has no readable SKILL.md.");
            string error;
            Skill s = SkillCatalog.Parse(File.ReadAllText(md.FullName, Encoding.UTF8), dir, null, "user", out error);
            if (s == null) throw Bad("bad_skill_md", error);
            var files = SkillCatalog.ScanFiles(new DirectoryInfo(dir))
                .ConvertAll(f => new LocalFile { path = f, size = new FileInfo(Path.Combine(dir, f.Replace('/', '\\'))).Length });
            return new LocalSkill { name = s.Name, description = s.Description, argumentHint = s.ArgumentHint, body = s.Body, files = files };
        }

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
        internal static void SafeDelete(string dir)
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
                string publishedHash = published == null ? null : ReadMarkerHash(dir.FullName);
                found.Add(new InstalledSkill
                {
                    Name = s.Name,
                    App = app,
                    Source = source != null ? "marketplace" : "own",
                    Id = source?[0],
                    Server = source?[1],
                    PublishedId = published?[0],
                    Versions = source == null ? HistoryEntries(dir.FullName).Count : 0,
                    ChangedSincePublished = publishedHash != null && publishedHash != ContentHash(dir.FullName),
                    Description = s.Description,
                    NextIsUndo = source == null && NewestIsRestorePoint(dir.FullName),
                });
            }
            return found;
        }

        // ---- Upload: the user's own skill, packed for the skill server ----

        /// <summary>Packs a skill folder the user picked for upload, read the way SkillCatalog reads it (no dot-entries,
        /// no links) and within the same limits. A skill installed from the marketplace is refused.</summary>
        public static PackedSkill PackFolder(string dir)
        {
            var info = new DirectoryInfo(dir);
            if (!info.Exists) throw Bad("not_found", "The folder " + dir + " doesn't exist.");
            if (SkillCatalog.IsReparsePoint(info)) throw Bad("symlink", "The folder is a link; pick the real skill folder.");
            if (ReadMarker(dir, SourceMarker) != null) throw Bad("from_marketplace", "This skill came from the marketplace. Only skills you made can be published.");
            // Before reading anything: a wrong folder (Documents) should say so, not "larger than 10 MB".
            if (!File.Exists(Path.Combine(dir, "SKILL.md"))) throw NoSkillMd();
            var files = new Dictionary<string, byte[]>(StringComparer.Ordinal);
            long total = 0;
            Collect(info, "", files, ref total);
            PackedSkill packed = Pack(files);
            packed.PublishedId = ReadMarker(dir, PublishedMarker)?[0];
            return packed;
        }

        private static SkillPackageException NoSkillMd() =>
            Bad("no_skill_md", "There is no SKILL.md here, so it is not a skill. Pick the folder that holds SKILL.md.");

        private static void Collect(DirectoryInfo dir, string prefix, Dictionary<string, byte[]> files, ref long total)
        {
            foreach (FileSystemInfo entry in dir.GetFileSystemInfos().OrderBy(e => e.Name, StringComparer.Ordinal))
            {
                if (entry.Name.StartsWith(".", StringComparison.Ordinal) || SkillCatalog.IsReparsePoint(entry)) continue;
                string rel = prefix + entry.Name;
                if (entry is DirectoryInfo sub) { Collect(sub, rel + "/", files, ref total); continue; }
                long length = ((FileInfo)entry).Length;
                if (length > SkillCatalog.MaxFileBytes) throw TooBig(rel);
                if (files.Count >= SkillCatalog.MaxFiles + 1) throw Bad("too_many_files", "A skill can have at most " + SkillCatalog.MaxFiles + " files besides SKILL.md.");
                total += length;
                if (total > MaxTotalBytes) throw Bad("too_large", "The skill is larger than " + MaxTotalBytes / 1024 / 1024 + " MB.");
                files[rel] = File.ReadAllBytes(entry.FullName);
            }
        }

        /// <summary>Checks a zip the user chose for upload with the install checks, and re-packs it. A zip that holds
        /// one folder with SKILL.md in it (what "Send to > Compressed folder" makes) is accepted too.</summary>
        public static PackedSkill CheckUploadZip(byte[] zip)
        {
            Dictionary<string, byte[]> files = ReadEntries(zip);
            if (!files.ContainsKey("SKILL.md"))
            {
                string[] tops = files.Keys.Select(k => k.Split('/')[0]).Distinct().ToArray();
                if (tops.Length == 1 && files.ContainsKey(tops[0] + "/SKILL.md") && files.Keys.All(k => k.StartsWith(tops[0] + "/", StringComparison.Ordinal)))
                    files = files.ToDictionary(f => f.Key.Substring(tops[0].Length + 1), f => f.Value, StringComparer.Ordinal);
            }
            return Pack(files);
        }

        // SKILL.md must name the skill itself: the zip has SKILL.md at its root, so there is no folder name to fall back
        // on (the skill server refuses it the same way).
        private static PackedSkill Pack(Dictionary<string, byte[]> files)
        {
            byte[] md;
            if (!files.TryGetValue("SKILL.md", out md)) throw NoSkillMd();
            string error;
            Skill skill = SkillCatalog.Parse(Encoding.UTF8.GetString(md), "", null, "user", out error);
            if (skill == null) throw Bad("bad_skill_md", error.StartsWith("the name ''", StringComparison.Ordinal) ? "SKILL.md needs a name: line." : "SKILL.md: " + error + ".");

            var packed = new PackedSkill { Name = skill.Name, Description = skill.Description };
            using (var buffer = new MemoryStream())
            {
                using (var archive = new ZipArchive(buffer, ZipArchiveMode.Create, true))
                {
                    foreach (string path in new[] { "SKILL.md" }.Concat(files.Keys.Where(k => k != "SKILL.md").OrderBy(k => k, StringComparer.Ordinal)))
                    {
                        using (Stream s = archive.CreateEntry(path, CompressionLevel.Optimal).Open()) s.Write(files[path], 0, files[path].Length);
                        if (path != "SKILL.md") packed.Files.Add(new PackedFile { Path = path, Size = files[path].Length });
                    }
                }
                packed.Zip = buffer.ToArray();
            }
            return packed;
        }

        /// <summary>Marks the user's own skill folder as published under <paramref name="id"/>, so the Marketplace shows
        /// it as "Yours" and won't offer to publish it again.</summary>
        public static void MarkPublished(string dir, string id, string server)
        {
            if (!Directory.Exists(dir)) throw Bad("not_found", "The folder " + dir + " doesn't exist any more.");
            if (ReadMarker(dir, SourceMarker) != null) throw Bad("from_marketplace", "This skill came from the marketplace.");
            string json = JsonSerializer.Serialize(new { server, id, publishedAt = DateTime.UtcNow.ToString("o"), hash = ContentHash(dir) });
            File.WriteAllText(Path.Combine(dir, PublishedMarker), json, new UTF8Encoding(false));
        }

        /// <summary>A hash of the skill's files as the catalog sees them (SKILL.md and every non-dot file, by path), to tell whether
        /// a published skill has changed since. Dot-entries (.history, the markers) are not part of it.</summary>
        public static string ContentHash(string dir)
        {
            var info = new DirectoryInfo(dir);
            var paths = new List<string> { "SKILL.md" };
            paths.AddRange(SkillCatalog.ScanFiles(info));
            using (var sha = SHA256.Create())
            {
                var all = new MemoryStream();
                foreach (string p in paths.OrderBy(x => x, StringComparer.Ordinal))
                {
                    string full = Path.Combine(dir, p.Replace('/', '\\'));
                    byte[] name = Encoding.UTF8.GetBytes(p + "\0");
                    all.Write(name, 0, name.Length);
                    byte[] data = File.Exists(full) ? File.ReadAllBytes(full) : new byte[0];
                    all.Write(data, 0, data.Length);
                    all.WriteByte(0);
                }
                return string.Concat(sha.ComputeHash(all.ToArray()).Select(b => b.ToString("x2")));
            }
        }

        private static string ReadMarkerHash(string dir)
        {
            try
            {
                using (var doc = JsonDocument.Parse(File.ReadAllText(Path.Combine(dir, PublishedMarker), Encoding.UTF8)))
                    return doc.RootElement.TryGetProperty("hash", out var h) && h.ValueKind == JsonValueKind.String ? h.GetString() : null;
            }
            catch (Exception ex) when (ex is IOException || ex is JsonException || ex is UnauthorizedAccessException) { return null; }
        }

        // The kept previous versions of an own skill, oldest first.
        internal static List<string> HistoryEntries(string skillDir)
        {
            string history = Path.Combine(skillDir, SkillSave.HistoryDir);
            if (!Directory.Exists(history)) return new List<string>();
            return new DirectoryInfo(history).GetDirectories().Select(d => d.Name).OrderBy(n => n, StringComparer.Ordinal).ToList();
        }

        /// <summary>Puts the newest kept version of one of the user's own skills back. The current files are kept as a version first,
        /// so a second call undoes the first. Only non-dot entries are replaced: the markers and .history itself stay.</summary>
        public static bool RestorePrevious(string root, string name, Func<DateTime> now = null)
        {
            if (!SkillCatalog.IsValidName(name)) throw Bad("bad_name", "'" + name + "' is not a skill name.");
            var skill = new DirectoryInfo(Path.Combine(root, name));
            if (!skill.Exists || SkillCatalog.IsReparsePoint(skill)) throw Bad("not_installed", name + " is not installed.");
            if (ReadMarker(skill.FullName, SourceMarker) != null) throw Bad("not_own", name + " came from the marketplace; it has no versions of yours.");
            List<string> entries = HistoryEntries(skill.FullName);
            if (entries.Count == 0) throw Bad("no_history", name + " has no earlier version.");
            string newest = Path.Combine(skill.FullName, SkillSave.HistoryDir, entries[entries.Count - 1]);
            bool undoes = File.Exists(Path.Combine(newest, RestoreMarker)); // the version being put back was kept by an earlier restore
            string kept = SkillSave.KeepPrevious(skill, (now ?? (() => DateTime.Now))());
            if (!undoes) File.WriteAllText(Path.Combine(skill.FullName, kept, RestoreMarker), "restore"); // so the button can say Undo
            foreach (FileSystemInfo e in skill.GetFileSystemInfos())
            {
                if (e.Name.StartsWith(".", StringComparison.Ordinal)) continue;
                if (e is DirectoryInfo d) SafeDelete(d.FullName); else { e.Attributes = FileAttributes.Normal; e.Delete(); }
            }
            foreach (FileSystemInfo e in new DirectoryInfo(newest).GetFileSystemInfos())
            {
                if (e.Name.StartsWith(".", StringComparison.Ordinal) || SkillCatalog.IsReparsePoint(e)) continue;
                string to = Path.Combine(skill.FullName, e.Name);
                if (e is DirectoryInfo d) SkillSave.CopyTree(d.FullName, to, null); else ((FileInfo)e).CopyTo(to);
            }
            SafeDelete(newest);
            return undoes;
        }

        private const string RestoreMarker = ".opendocs-restore";

        private static bool NewestIsRestorePoint(string skillDir)
        {
            List<string> entries = HistoryEntries(skillDir);
            return entries.Count > 0 && File.Exists(Path.Combine(skillDir, SkillSave.HistoryDir, entries[entries.Count - 1], RestoreMarker));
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
