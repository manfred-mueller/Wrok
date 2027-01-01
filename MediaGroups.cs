using System.Diagnostics;
using System.IO.Compression;
using System.Text;
using System.Text.Json;

namespace Wrok
{
    /// <summary>
    /// Eine Medien-Schnellwahl: Anzeigename und Adresse (Link oder lokaler Pfad,
    /// optional mit Klammerliste für Haltepunkte und Geschwindigkeit).
    /// </summary>
    internal record VideoSlot(string Name, string Url);

    /// <summary>
    /// Eine Mediengruppe: Name, Ordnername unter media (leer = noch nicht angelegt)
    /// und zehn Slots. Lokale Dateien im Gruppenordner sind relativ gespeichert –
    /// so überstehen sie das Umbenennen der Gruppe und das Wiederherstellen auf
    /// einem anderen Rechner.
    /// </summary>
    internal sealed record MediaGroup(string Name, string Folder, List<VideoSlot> Slots);

    /// <summary>
    /// Speichert die Mediengruppen in %LOCALAPPDATA%\Wrok\videos.json. Strg+1 bis
    /// Strg+9 und Strg+0 spielen die Slots der aktiven Gruppe. Nach außen liefert die
    /// Klasse immer vollständige Pfade; relativ gespeichert wird nur intern.
    /// </summary>
    internal static class VideoSlotStore
    {
        public const int SlotCount  = 10;
        public const int GroupCount = 10;

        private const int FileFormatVersion   = 2;
        private const int ArchiveFormatVersion = 1;
        private const int LegacyExportVersion  = 1;
        private const string ArchiveManifest   = "wrok-media.json";
        private const string ArchiveFilesDir   = "files/";

        private sealed record StoreFile(int Version, int Active, List<MediaGroup> Groups);
        private sealed record GroupArchive(int WrokMediaGroup, string Name, List<VideoSlot> Slots);
        internal record VideoSlotExport(int WrokVideoSlots, List<VideoSlot> Slots);   // Format bis 1.9

        private static readonly object _lock = new();
        private static List<MediaGroup>? _groups;
        private static int _active;

        private static string FilePath => Path.Combine(MediaProtection.WrokDir, "videos.json");

        // ------------------------------------------------------------------
        // Laden und Speichern
        // ------------------------------------------------------------------

        private static void EnsureLoaded()
        {
            if (_groups != null) return;

            List<MediaGroup>? groups = null;
            int active = 0;
            bool legacy = false;
            try
            {
                if (File.Exists(FilePath))
                {
                    string json = File.ReadAllText(FilePath);
                    if (json.TrimStart().StartsWith('['))
                    {
                        // Format bis 1.9: eine schlichte Slot-Liste. Sie wird zu Gruppe 1;
                        // die absoluten Pfade bleiben gültig, bis MigrateLooseFiles die
                        // Dateien in den Gruppenordner holt.
                        var list = JsonSerializer.Deserialize<List<VideoSlot>>(json);
                        groups = new List<MediaGroup> { new(string.Empty, string.Empty, list ?? new()) };
                        legacy = true;
                        try { File.Copy(FilePath, FilePath + ".v1.bak", overwrite: true); } catch { }
                    }
                    else
                    {
                        var doc = JsonSerializer.Deserialize<StoreFile>(json);
                        groups = doc?.Groups;
                        active = doc?.Active ?? 0;
                    }
                }
            }
            catch (Exception ex) { Log(ex, "Laden fehlgeschlagen"); }

            _groups = NormalizeGroups(groups);
            _active = Math.Clamp(active, 0, GroupCount - 1);
            if (legacy) Save();
        }

        private static List<MediaGroup> NormalizeGroups(List<MediaGroup>? groups)
        {
            var result = new List<MediaGroup>();
            foreach (var g in (groups ?? new()).Take(GroupCount))
                result.Add(new MediaGroup(g?.Name ?? string.Empty, g?.Folder ?? string.Empty, NormalizeSlots(g?.Slots)));
            while (result.Count < GroupCount)
                result.Add(new MediaGroup(string.Empty, string.Empty, NormalizeSlots(null)));
            return result;
        }

        private static List<VideoSlot> NormalizeSlots(List<VideoSlot>? list)
        {
            var result = (list ?? new())
                .Take(SlotCount)
                .Select(s => new VideoSlot(s?.Name ?? string.Empty, s?.Url ?? string.Empty))
                .ToList();
            while (result.Count < SlotCount)
                result.Add(new VideoSlot(string.Empty, string.Empty));
            return result;
        }

        private static void Save()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath)!);
                var json = JsonSerializer.Serialize(new StoreFile(FileFormatVersion, _active, _groups!),
                                                    new JsonSerializerOptions { WriteIndented = true });
                var tmp = FilePath + ".tmp";
                File.WriteAllText(tmp, json);
                File.Move(tmp, FilePath, overwrite: true);
            }
            catch (Exception ex) { Log(ex, "Speichern fehlgeschlagen"); }
        }

        // ------------------------------------------------------------------
        // Gruppen
        // ------------------------------------------------------------------

        public static int ActiveGroup
        {
            get { lock (_lock) { EnsureLoaded(); return _active; } }
        }

        public static void SetActiveGroup(int group)
        {
            lock (_lock)
            {
                EnsureLoaded();
                _active = Math.Clamp(group, 0, GroupCount - 1);
                Save();
            }
        }

        /// <summary>Anzeigename einer Gruppe; ohne Namen „Gruppe N".</summary>
        public static string GroupLabel(int group)
        {
            lock (_lock)
            {
                EnsureLoaded();
                return LabelOf(group);
            }
        }

        private static string LabelOf(int group) =>
            string.IsNullOrWhiteSpace(_groups![group].Name)
                ? string.Format(Properties.Resources.MediaGroupDefault, group + 1)
                : _groups[group].Name;

        public static string GroupName(int group)
        {
            lock (_lock) { EnsureLoaded(); return _groups![group].Name; }
        }

        /// <summary>Hat die Gruppe einen Namen oder mindestens einen belegten Slot?</summary>
        public static bool IsGroupUsed(int group)
        {
            lock (_lock)
            {
                EnsureLoaded();
                var g = _groups![group];
                return !string.IsNullOrWhiteSpace(g.Name) || g.Slots.Any(s => !string.IsNullOrWhiteSpace(s.Url));
            }
        }

        public static int FirstUnusedGroup(int exclude)
        {
            for (int i = 0; i < GroupCount; i++)
                if (i != exclude && !IsGroupUsed(i)) return i;
            return -1;
        }

        /// <summary>Ordner der Gruppe oder null, solange noch keiner vergeben ist.</summary>
        public static string? GroupDir(int group)
        {
            lock (_lock)
            {
                EnsureLoaded();
                return DirOf(group);
            }
        }

        private static string? DirOf(int group) =>
            string.IsNullOrEmpty(_groups![group].Folder)
                ? null
                : Path.Combine(MediaProtection.MediaDir, _groups[group].Folder);

        /// <summary>
        /// Liefert den Ordner der Gruppe und legt ihn bei Bedarf an. Der Ordnername
        /// entsteht beim ersten Mal aus dem Gruppennamen.
        /// </summary>
        public static string EnsureGroupDir(int group)
        {
            lock (_lock)
            {
                EnsureLoaded();
                if (string.IsNullOrEmpty(_groups![group].Folder))
                {
                    _groups[group] = _groups[group] with { Folder = UniqueFolderName(LabelOf(group), group) };
                    Save();
                }
                var dir = DirOf(group)!;
                Directory.CreateDirectory(dir);
                return dir;
            }
        }

        /// <summary>
        /// Benennt die Gruppe um. Gibt es ihren Ordner schon, zieht er mit um; die
        /// Slots bleiben gültig, weil sie relativ gespeichert sind.
        /// </summary>
        public static void RenameGroup(int group, string name)
        {
            lock (_lock)
            {
                EnsureLoaded();
                name = (name ?? string.Empty).Trim();
                var g = _groups![group];
                string folder = g.Folder;

                if (!string.IsNullOrEmpty(folder))
                {
                    string label     = string.IsNullOrWhiteSpace(name) ? string.Format(Properties.Resources.MediaGroupDefault, group + 1) : name;
                    string newFolder = UniqueFolderName(label, group);
                    if (!string.Equals(newFolder, folder, StringComparison.Ordinal))
                    {
                        string oldDir = Path.Combine(MediaProtection.MediaDir, folder);
                        string newDir = Path.Combine(MediaProtection.MediaDir, newFolder);
                        if (Directory.Exists(oldDir))
                        {
                            // Nur Groß-/Kleinschreibung geändert: Windows braucht einen Zwischenschritt.
                            if (string.Equals(oldDir, newDir, StringComparison.OrdinalIgnoreCase))
                            {
                                string tmp = oldDir + ".~rename";
                                Directory.Move(oldDir, tmp);
                                Directory.Move(tmp, newDir);
                            }
                            else Directory.Move(oldDir, newDir);
                        }
                        folder = newFolder;
                    }
                }

                _groups[group] = g with { Name = name, Folder = folder };
                Save();
            }
        }

        // Ordnernamen, die Windows nicht zulässt.
        private static readonly HashSet<string> ReservedNames = new(StringComparer.OrdinalIgnoreCase)
        {
            "CON", "PRN", "AUX", "NUL",
            "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
            "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
        };

        /// <summary>Macht aus einem Gruppennamen einen gültigen Ordnernamen.</summary>
        internal static string SanitizeFolderName(string name)
        {
            var invalid = Path.GetInvalidFileNameChars();
            var sb = new StringBuilder();
            foreach (char c in (name ?? string.Empty).Trim())
                sb.Append(c < 32 || invalid.Contains(c) ? '_' : c);

            string s = sb.ToString().Trim().TrimEnd('.', ' ');
            if (s.Length > 60) s = s[..60].TrimEnd('.', ' ');
            if (s.Length == 0) return string.Empty;
            if (ReservedNames.Contains(s.Split('.')[0])) s = "_" + s;
            return s;
        }

        /// <summary>
        /// Eindeutiger Ordnername für eine Gruppe: nicht „view", nicht der Ordner einer
        /// anderen Gruppe und kein fremder, schon vorhandener Ordner.
        /// </summary>
        private static string UniqueFolderName(string label, int group)
        {
            string stem = SanitizeFolderName(label);
            if (stem.Length == 0) stem = SanitizeFolderName(string.Format(Properties.Resources.MediaGroupDefault, group + 1));
            if (stem.Length == 0) stem = "Group " + (group + 1);

            string own = _groups![group].Folder;
            for (int n = 1; ; n++)
            {
                string candidate = n == 1 ? stem : $"{stem} ({n})";
                if (string.Equals(candidate, "view", StringComparison.OrdinalIgnoreCase)) continue;

                bool taken = false;
                for (int i = 0; i < _groups.Count; i++)
                    if (i != group && string.Equals(_groups[i].Folder, candidate, StringComparison.OrdinalIgnoreCase))
                        taken = true;
                if (!taken && !string.Equals(candidate, own, StringComparison.OrdinalIgnoreCase) &&
                    Directory.Exists(Path.Combine(MediaProtection.MediaDir, candidate)))
                    taken = true;

                if (!taken) return candidate;
            }
        }

        // ------------------------------------------------------------------
        // Slots
        // ------------------------------------------------------------------

        /// <summary>Slots der aktiven Gruppe, mit vollständigen Pfaden.</summary>
        public static List<VideoSlot> Get() => Get(ActiveGroup);

        /// <summary>Slots einer Gruppe, mit vollständigen Pfaden.</summary>
        public static List<VideoSlot> Get(int group)
        {
            lock (_lock)
            {
                EnsureLoaded();
                string? dir = DirOf(group);
                return _groups![group].Slots.Select(s => s with { Url = Resolve(s.Url, dir) }).ToList();
            }
        }

        public static void Set(int index, VideoSlot slot) => Set(ActiveGroup, index, slot);

        public static void Set(int group, int index, VideoSlot slot)
        {
            lock (_lock)
            {
                EnsureLoaded();
                string? dir = DirOf(group);
                var slots = _groups![group].Slots.ToList();
                slots[index] = slot with { Url = Relativize(slot.Url, dir) };
                _groups[group] = _groups[group] with { Slots = slots };
                Save();
            }
        }

        /// <summary>Alle lokalen Dateien, auf die irgendein Slot zeigt (vollständige Pfade).</summary>
        public static List<string> AllLocalPaths()
        {
            var result = new List<string>();
            for (int g = 0; g < GroupCount; g++)
                foreach (var s in Get(g))
                    if (LocalPathOf(s.Url) is string p) result.Add(p);
            return result;
        }

        private static bool IsLink(string s) =>
            s.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
            s.StartsWith("https://", StringComparison.OrdinalIgnoreCase);

        /// <summary>Vollständiger lokaler Pfad einer Slot-Adresse oder null (Link, leer, relativ).</summary>
        private static string? LocalPathOf(string url)
        {
            if (string.IsNullOrWhiteSpace(url)) return null;
            string bare = VideoViewerForm.SplitStops(url, out _);
            if (IsLink(bare)) return null;
            try { return Path.IsPathFullyQualified(bare) ? Path.GetFullPath(bare) : null; }
            catch { return null; }
        }

        private static string Resolve(string url, string? groupDir)
        {
            if (string.IsNullOrWhiteSpace(url) || groupDir == null) return url ?? string.Empty;
            string bare = VideoViewerForm.SplitStops(url, out _);
            if (IsLink(bare)) return url;
            try
            {
                if (Path.IsPathFullyQualified(bare)) return url;
                return Path.Combine(groupDir, bare) + url[bare.Length..];
            }
            catch { return url; }
        }

        private static string Relativize(string url, string? groupDir)
        {
            if (string.IsNullOrWhiteSpace(url) || groupDir == null) return url ?? string.Empty;
            string bare = VideoViewerForm.SplitStops(url, out _);
            if (IsLink(bare)) return url;
            try
            {
                if (Path.IsPathFullyQualified(bare) && MediaProtection.IsUnder(bare, groupDir))
                    return Path.GetRelativePath(groupDir, Path.GetFullPath(bare)) + url[bare.Length..];
            }
            catch { }
            return url;
        }

        // ------------------------------------------------------------------
        // Umzug: Dateien direkt im Medienordner wandern in Gruppenordner
        // ------------------------------------------------------------------

        /// <summary>
        /// Holt Dateien, die direkt im Medienordner liegen (Ablage bis 1.9), in den
        /// Ordner der Gruppe, deren Slot auf sie zeigt – sonst in den von Gruppe 1 –
        /// und stellt die Slots um. Muss bei entsperrtem Ordner laufen. Liefert die
        /// Anzahl der verschobenen Dateien.
        /// </summary>
        public static int MigrateLooseFiles()
        {
            var root = MediaProtection.MediaDir;
            if (!Directory.Exists(root)) return 0;
            var files = Directory.GetFiles(root);
            if (files.Length == 0) return 0;

            lock (_lock)
            {
                EnsureLoaded();
                int moved = 0;
                foreach (var file in files)
                {
                    string full = Path.GetFullPath(file);
                    int target = -1;
                    for (int g = 0; g < GroupCount && target < 0; g++)
                        if (Get(g).Any(s => string.Equals(LocalPathOf(s.Url), full, StringComparison.OrdinalIgnoreCase)))
                            target = g;
                    if (target < 0) target = 0;

                    string dir  = EnsureGroupDir(target);
                    string dest = MediaProtection.UniquePath(dir, Path.GetFileName(full));
                    try { File.Move(full, dest); }
                    catch (Exception ex) { Log(ex, $"Umzug von '{full}' fehlgeschlagen"); continue; }
                    moved++;

                    // Alle Slots, die auf die alte Datei zeigten, umstellen.
                    for (int g = 0; g < GroupCount; g++)
                    {
                        var slots = Get(g);
                        for (int i = 0; i < slots.Count; i++)
                        {
                            if (!string.Equals(LocalPathOf(slots[i].Url), full, StringComparison.OrdinalIgnoreCase)) continue;
                            string bare = VideoViewerForm.SplitStops(slots[i].Url, out _);
                            Set(g, i, slots[i] with { Url = dest + slots[i].Url[bare.Length..] });
                        }
                    }

                    var settings = Properties.Settings.Default;
                    if (string.Equals(settings.LastImageUrl, full, StringComparison.OrdinalIgnoreCase))
                    {
                        settings.LastImageUrl = dest;
                        settings.Save();
                    }
                }
                return moved;
            }
        }

        // ------------------------------------------------------------------
        // Export und Import (ZIP mit Dateien): eine Gruppe oder alle Gruppen
        // ------------------------------------------------------------------

        private const string AllManifest = "wrok-media-all.json";
        private sealed record AllArchive(int WrokMediaAll, int Active, List<GroupArchive> Groups);

        /// <summary>Was eine Importdatei enthält.</summary>
        public enum ArchiveKind { Invalid, SingleGroup, AllGroups, LegacyJson }

        /// <summary>Erkennt, ob eine Datei eine Gruppe, alle Gruppen oder ein alter JSON-Export ist.</summary>
        public static ArchiveKind InspectArchive(string path)
        {
            try
            {
                if (string.Equals(Path.GetExtension(path), ".json", StringComparison.OrdinalIgnoreCase))
                    return ArchiveKind.LegacyJson;
                using var zip = ZipFile.OpenRead(path);
                if (zip.GetEntry(AllManifest) != null) return ArchiveKind.AllGroups;
                if (zip.GetEntry(ArchiveManifest) != null) return ArchiveKind.SingleGroup;
            }
            catch (Exception ex) { Log(ex, "Importdatei nicht lesbar"); }
            return ArchiveKind.Invalid;
        }

        /// <summary>
        /// Schreibt die lokalen Dateien einer Gruppe unter <paramref name="prefix"/>files/
        /// ins Archiv und liefert ihren Eintrag fürs Manifest (Slots mit relativen Pfaden).
        /// </summary>
        private static GroupArchive WriteGroup(ZipArchive zip, int group, string prefix, ref int files, ref int missing)
        {
            var slots = Get(group);
            string? dir = GroupDir(group);

            var outSlots = new List<VideoSlot>();
            var entries  = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);   // Pfad -> Eintrag
            var used     = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var slot in slots)
            {
                string? local = LocalPathOf(slot.Url);
                if (local == null) { outSlots.Add(slot); continue; }

                string bare   = VideoViewerForm.SplitStops(slot.Url, out _);
                string suffix = slot.Url[bare.Length..];

                if (!entries.TryGetValue(local, out var rel))
                {
                    if (!File.Exists(local)) { missing++; outSlots.Add(slot); continue; }

                    rel = dir != null && MediaProtection.IsUnder(local, dir)
                        ? Path.GetRelativePath(dir, local).Replace('\\', '/')
                        : Path.GetFileName(local);
                    string stem = rel;
                    for (int n = 2; !used.Add(rel); n++)
                        rel = Path.ChangeExtension(stem, null) + $" ({n})" + Path.GetExtension(stem);

                    try
                    {
                        zip.CreateEntryFromFile(local, prefix + ArchiveFilesDir + rel, CompressionLevel.SmallestSize);
                        files++;
                        entries[local] = rel;
                    }
                    catch (Exception ex)
                    {
                        Log(ex, $"Export von '{local}' fehlgeschlagen");
                        missing++;
                        outSlots.Add(slot);
                        continue;
                    }
                }
                outSlots.Add(slot with { Url = rel + suffix });
            }
            return new GroupArchive(ArchiveFormatVersion, GroupName(group), outSlots);
        }

        private static void WriteManifest(ZipArchive zip, string name, object doc)
        {
            var manifest = zip.CreateEntry(name, CompressionLevel.SmallestSize);
            using var w = new StreamWriter(manifest.Open(), new UTF8Encoding(false));
            w.Write(JsonSerializer.Serialize(doc, new JsonSerializerOptions { WriteIndented = true }));
        }

        /// <summary>
        /// Schreibt eine Gruppe als ZIP (höchste Kompression): wrok-media.json mit Name
        /// und Slots, die lokalen Dateien unter files/. Links bleiben Links.
        /// Liefert (Dateien, fehlende/fehlgeschlagene) oder wirft bei Schreibfehlern.
        /// </summary>
        public static (int Files, int Missing) ExportGroup(int group, string zipPath)
        {
            int files = 0, missing = 0;
            string tmp = zipPath + ".tmp";
            using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                var doc = WriteGroup(zip, group, string.Empty, ref files, ref missing);
                WriteManifest(zip, ArchiveManifest, doc);
            }
            File.Move(tmp, zipPath, overwrite: true);
            return (files, missing);
        }

        /// <summary>
        /// Schreibt alle Gruppen in ein ZIP: wrok-media-all.json mit allen Namen und
        /// Slots, die Dateien jeder Gruppe unter groups/N/files/. Für Datensicherungen.
        /// </summary>
        public static (int Files, int Missing) ExportAllGroups(string zipPath)
        {
            int files = 0, missing = 0;
            string tmp = zipPath + ".tmp";
            using (var fs = new FileStream(tmp, FileMode.Create, FileAccess.Write))
            using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
            {
                var groups = new List<GroupArchive>();
                for (int g = 0; g < GroupCount; g++)
                    groups.Add(WriteGroup(zip, g, $"groups/{g + 1}/", ref files, ref missing));
                WriteManifest(zip, AllManifest, new AllArchive(ArchiveFormatVersion, ActiveGroup, groups));
            }
            File.Move(tmp, zipPath, overwrite: true);
            return (files, missing);
        }

        /// <summary>
        /// Legt die Dateien einer Gruppe aus dem Archiv (unter <paramref name="prefix"/>files/)
        /// im Gruppenordner ab und ersetzt ihre Slots. Inhaltsgleiche Dateien im Ordner
        /// werden wiederverwendet. Pfade wie ../ werden nie außerhalb entpackt.
        /// </summary>
        private static int ReadGroup(ZipArchive zip, int group, GroupArchive doc, string prefix)
        {
            // Name übernehmen; ein leerer Name im Archiv setzt die Gruppe auf „Gruppe N" zurück
            // – aber nur beim Gesamtimport, sonst bleibt der bisherige Name.
            if (!string.IsNullOrWhiteSpace(doc.Name) || prefix.Length > 0)
                RenameGroup(group, doc.Name ?? string.Empty);
            string filesPrefix = prefix + ArchiveFilesDir;
            var entries = zip.Entries
                .Where(e => e.FullName.StartsWith(filesPrefix, StringComparison.OrdinalIgnoreCase) && !string.IsNullOrEmpty(e.Name))
                .ToList();

            // Ordner nur anlegen, wenn die Gruppe auch Dateien mitbringt.
            string dir = entries.Count > 0 ? EnsureGroupDir(group) : string.Empty;

            var map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);   // relativer Pfad -> Ziel
            int files = 0;
            foreach (var entry in entries)
            {
                if (!entry.FullName.StartsWith(filesPrefix, StringComparison.OrdinalIgnoreCase)) continue;
                if (string.IsNullOrEmpty(entry.Name)) continue;   // Ordnereintrag

                string rel    = entry.FullName[filesPrefix.Length..];
                string target = Path.GetFullPath(Path.Combine(dir, rel.Replace('/', Path.DirectorySeparatorChar)));
                if (!MediaProtection.IsUnder(target, dir)) continue;

                string targetDir = Path.GetDirectoryName(target)!;
                Directory.CreateDirectory(targetDir);
                string tmp = MediaProtection.UniquePath(targetDir, "~wrok-import-" + Guid.NewGuid().ToString("N") + ".part");
                entry.ExtractToFile(tmp);

                string? same = MediaProtection.FindIdenticalFile(tmp, targetDir, exceptSelf: true);
                if (same != null)
                {
                    File.Delete(tmp);
                    target = same;
                }
                else
                {
                    if (File.Exists(target)) target = MediaProtection.UniquePath(targetDir, Path.GetFileName(target));
                    File.Move(tmp, target);
                }
                map[rel] = target;
                files++;
            }

            var slots = NormalizeSlots(doc.Slots);
            for (int i = 0; i < slots.Count; i++)
            {
                var s = slots[i];
                string url = s.Url;
                if (!string.IsNullOrWhiteSpace(url))
                {
                    string bare = VideoViewerForm.SplitStops(url, out _);
                    if (!IsLink(bare) && map.TryGetValue(bare.Replace('\\', '/'), out var path))
                        url = path + url[bare.Length..];
                }
                Set(group, i, s with { Url = url });
            }
            return files;
        }

        /// <summary>
        /// Ersetzt die Slots einer Gruppe durch den Inhalt einer ZIP-Exportdatei. Hat das
        /// Archiv einen Gruppennamen, übernimmt die Gruppe ihn. Liefert die Anzahl der
        /// Dateien oder -1, wenn die Datei keine Mediengruppe ist.
        /// </summary>
        public static int ImportGroup(int group, string zipPath)
        {
            using var zip = ZipFile.OpenRead(zipPath);
            var manifestEntry = zip.GetEntry(ArchiveManifest);
            if (manifestEntry == null) return -1;

            GroupArchive? doc;
            using (var r = new StreamReader(manifestEntry.Open()))
                doc = JsonSerializer.Deserialize<GroupArchive>(r.ReadToEnd());
            if (doc == null || doc.WrokMediaGroup != ArchiveFormatVersion || doc.Slots == null) return -1;

            return ReadGroup(zip, group, doc, string.Empty);
        }

        /// <summary>
        /// Ersetzt alle Gruppen durch den Inhalt einer Gesamtsicherung und stellt die
        /// damals aktive Gruppe wieder ein. Liefert die Anzahl der Dateien oder -1.
        /// </summary>
        public static int ImportAllGroups(string zipPath)
        {
            using var zip = ZipFile.OpenRead(zipPath);
            var manifestEntry = zip.GetEntry(AllManifest);
            if (manifestEntry == null) return -1;

            AllArchive? doc;
            using (var r = new StreamReader(manifestEntry.Open()))
                doc = JsonSerializer.Deserialize<AllArchive>(r.ReadToEnd());
            if (doc == null || doc.WrokMediaAll != ArchiveFormatVersion || doc.Groups == null) return -1;

            int files = 0;
            for (int g = 0; g < GroupCount; g++)
            {
                var groupDoc = g < doc.Groups.Count && doc.Groups[g] != null
                    ? doc.Groups[g]
                    : new GroupArchive(ArchiveFormatVersion, string.Empty, new List<VideoSlot>());
                files += ReadGroup(zip, g, groupDoc, $"groups/{g + 1}/");
            }
            SetActiveGroup(doc.Active);
            return files;
        }

        /// <summary>Tauscht zwei Slots einer Gruppe (zum Verschieben im Menü).</summary>
        public static void SwapSlots(int group, int a, int b)
        {
            lock (_lock)
            {
                EnsureLoaded();
                if (a < 0 || b < 0 || a >= SlotCount || b >= SlotCount || a == b) return;
                var slots = _groups![group].Slots.ToList();
                (slots[a], slots[b]) = (slots[b], slots[a]);
                _groups[group] = _groups[group] with { Slots = slots };
                Save();
            }
        }

        /// <summary>Liest eine JSON-Exportdatei bis 1.9 in eine Gruppe ein (ohne Dateien).</summary>
        public static bool ImportLegacyJson(int group, string path)
        {
            try
            {
                var doc = JsonSerializer.Deserialize<VideoSlotExport>(File.ReadAllText(path));
                if (doc == null || doc.WrokVideoSlots != LegacyExportVersion || doc.Slots == null) return false;
                var slots = NormalizeSlots(doc.Slots);
                for (int i = 0; i < slots.Count; i++) Set(group, i, slots[i]);
                return true;
            }
            catch (Exception ex)
            {
                Log(ex, "Import (JSON) fehlgeschlagen");
                return false;
            }
        }

        private static void Log(Exception ex, string message) =>
            Trace.WriteLine($"{DateTime.Now:yyyy-MM-dd HH:mm:ss} [VideoSlotStore] {message}: {ex}");
    }
}
