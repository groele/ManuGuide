using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal sealed class BackupEntry
    {
        internal readonly string FileName;
        internal readonly DateTime Created;
        private readonly DateTime modified;
        private readonly long length;
        private readonly string digest;
        private readonly BackupFolders owner;
        internal readonly BackupDetails Details;
        internal readonly string DetailsFolder;
        internal readonly string RecordName;
        internal bool HasDigest => digest != null;
        internal bool MatchesDigest(string value) => digest != null && digest == value;
        internal bool BelongsTo(BackupFolders folders) => owner != null && HasDigest &&
            owner.Home.Equals(folders.Home, StringComparison.OrdinalIgnoreCase) && owner.Generation == folders.Generation;
        internal long Length => length;
        public string Title => Details.Title;
        public string Notes => Details.Notes;
        public bool Pinned => Details.Pinned;
        public string DisplayName => Title.Length > 0 ? Title : When;
        public string Subtitle => Title.Length > 0 ? When + " · " + Kind : Kind;
        public string PinLabel => Details.Unavailable ? "受保护" : Pinned ? "已固定" : "";
        public string Hint => (Notes.Length == 0 ? "" : Notes + "\n") + FileName;
        public string Kind { get; }
        public bool IsRecoveryPoint => Kind == "批量修复前" || Kind == "排版前" || Kind == "恢复前";
        public string Size => FormatSize(length);
        internal static string FormatSize(long bytes) => bytes == 0 ? "0 KB" : bytes < 1048576 ?
            $"{(bytes + 1023) / 1024} KB" : bytes < 1073741824 ? $"{bytes / 1048576d:0.0} MB" : $"{bytes / 1073741824d:0.00} GB";
        public string When => (Created.Date == DateTime.Today ? "今天" :
            Created.Date == DateTime.Today.AddDays(-1) ? "昨天" : Created.ToString("yyyy/M/d")) + Created.ToString("  HH:mm:ss");
        public string FullPath => FileName;
        public override string ToString() => (Title.Length > 0 ? Title + " · " : "") + When + " · " + Kind;

        internal BackupEntry(FileInfo file, DateTime created, string kind, string digest, string folder,
            BackupIdentity identity = null, BackupFolders owner = null)
        {
            FileName = file.FullName;
            length = file.Length;
            modified = file.LastWriteTimeUtc;
            Created = created;
            Kind = kind;
            this.digest = digest;
            this.owner = owner;
            DetailsFolder = folder;
            Details = BackupDetails.Find(folder, FileName, identity, out RecordName);
        }

        internal void CheckUnchanged()
        {
            owner?.RequireOwner();
            var info = new FileInfo(FileName);
            if (!info.Exists || info.Length != length || info.LastWriteTimeUtc != modified)
                throw new InvalidOperationException("所选备份已变化或移走，请刷新时间线。");
            PackageReader.ValidateLocal(FileName);
        }

        internal byte[] Read(CancellationToken token)
        {
            CheckUnchanged();
            byte[] bytes = new ManuscriptVersionStore(FileName).ReadSource(token);
            using (var data = new MemoryStream(bytes, false))
                if (digest != null && TimedBackupPlan.Digest(data) != digest)
                    throw new InvalidOperationException("副本内容已被修改或损坏，请选择其他备份。");
            return bytes;
        }

        internal void Restore(string original, string destination, CancellationToken token)
        {
            if (string.Equals(Path.GetFullPath(destination), original, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请为恢复的副本选择新文件名。");
            new ManuscriptVersionStore(FileName).WriteCopy(Read(token), destination, token);
        }
    }

    internal static class BackupTimeline
    {
        private static readonly Regex Normal = new Regex(
            @"\A(?<stem>.+)_backup_(?<time>\d{8}_\d{6}_\d{3})_[a-f0-9]{8}(?:_(?<kind>[MBFR])_(?<source>[A-F0-9]{24})_(?<digest>[A-F0-9]{24}))?\.docx\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        // Never infer ownership from a shared fallback directory or a truncated legacy name.
        internal static IReadOnlyList<BackupEntry> List(string path, string recovery, CancellationToken token)
            => ListCore(path, recovery, token, null);

        // An incomplete transfer must not conceal a legacy backup created at
        // the destination after the original checks were made.
        internal static bool HasIndependentHistory(string path, BackupIdentity identity, CancellationToken token)
            => ListCore(path, identity.Folders.Root, token, identity).Count != 0;

        private static IReadOnlyList<BackupEntry> ListCore(string path, string recovery, CancellationToken token,
            BackupIdentity identity)
        {
            token.ThrowIfCancellationRequested();
            bool cloud = DocumentBackupService.IsCloudPath(path);
            if (!cloud && (!Path.IsPathRooted(path) || !path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException("请先将稿件保存为 DOCX。");
            identity = identity ?? BackupIdentity.Resolve(path, recovery);
            string key = identity.Key;
            string details = Path.Combine(recovery, "Details", key);
            string parent = cloud ? null : Path.GetDirectoryName(path);
            string stem = cloud ? null : Path.GetFileNameWithoutExtension(path);
            var entries = new List<BackupEntry>();
            void Load(string folder, bool timed, bool local, BackupFolders owner = null)
            {
                if (folder == null || !Directory.Exists(folder)) return;
                PackageReader.ValidateLocal(folder);
                foreach (var file in new DirectoryInfo(folder).EnumerateFiles(timed ? "mg_*.docx" : "*_backup_*.docx"))
                {
                    token.ThrowIfCancellationRequested();
                    if ((file.Attributes & (FileAttributes.ReparsePoint | FileAttributes.Offline)) != 0 ||
                        file.FullName.Equals(path, StringComparison.OrdinalIgnoreCase)) continue;
                    if (timed)
                    {
                        if (TimedBackupPlan.TryTimestamp(file.Name, out var utc))
                            entries.Add(new BackupEntry(file, utc.ToLocalTime(), "定时备份",
                                Path.GetFileNameWithoutExtension(file.Name).Split('_').Last(), Path.Combine(folder, "Details"),
                                owner: owner));
                        continue;
                    }

                    var match = Normal.Match(file.Name);
                    if (!match.Success || !DateTime.TryParseExact(match.Groups["time"].Value, "yyyyMMdd_HHmmss_fff",
                        CultureInfo.InvariantCulture, DateTimeStyles.None, out var created)) continue;
                    if (match.Groups["source"].Success)
                    {
                        if (match.Groups["source"].Value != key) continue;
                        string kind = match.Groups["kind"].Value;
                        entries.Add(new BackupEntry(file, created, kind == "M" ? "手动备份" :
                            kind == "F" ? "排版前" : kind == "R" ? "恢复前" : "批量修复前",
                            match.Groups["digest"].Value, details, identity, owner));
                    }
                    else if (local && identity.OriginalAddress && stem.Length < 48 && match.Groups["stem"].Value.Equals(stem, StringComparison.OrdinalIgnoreCase))
                        entries.Add(new BackupEntry(file, created, "旧版备份", null, details));
                }
            }
            var folders = identity.Folders;
            if (folders.IsAvailable())
            {
                Load(folders.Timed, true, false, folders);
                Load(folders.Manual, false, false, folders);
                Load(folders.Points, false, false, folders);
            }
            // Leave previous releases' copies, pins and notes in place. Rotation
            // is scoped to new scheduled files in the verified home above.
            Load(folders.LegacyTimed, true, false);
            Load(Path.Combine(recovery, "Points", key), false, false);
            Load(recovery, false, false);
            if (parent != null && !parent.Equals(recovery, StringComparison.OrdinalIgnoreCase))
                Load(parent, false, true);
            foreach (var prior in identity.PriorFolders)
            {
                token.ThrowIfCancellationRequested();
                if (prior.Equals(recovery, StringComparison.OrdinalIgnoreCase)) continue;
                try { Load(prior, false, false); }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is InvalidDataException)
                { System.Diagnostics.Debug.WriteLine(ex); }
            }
            return entries.GroupBy(e => e.FileName, StringComparer.OrdinalIgnoreCase).Select(g => g.First())
                .OrderByDescending(e => e.Created).ThenBy(e => e.FileName, StringComparer.Ordinal).ToArray();
        }
    }
}
