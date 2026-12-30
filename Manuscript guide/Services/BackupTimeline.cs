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
        public string Kind { get; }
        public string Size => length < 1048576 ? $"{Math.Max(1, (length + 1023) / 1024)} KB" : $"{length / 1048576d:0.0} MB";
        public string When => (Created.Date == DateTime.Today ? "今天" :
            Created.Date == DateTime.Today.AddDays(-1) ? "昨天" : Created.ToString("yyyy/M/d")) + Created.ToString("  HH:mm:ss");
        public string FullPath => FileName;
        public override string ToString() => When + " · " + Kind;

        internal BackupEntry(FileInfo file, DateTime created, string kind, string digest)
        {
            FileName = file.FullName;
            length = file.Length;
            modified = file.LastWriteTimeUtc;
            Created = created;
            Kind = kind;
            this.digest = digest;
        }

        internal byte[] Read(CancellationToken token)
        {
            var info = new FileInfo(FileName);
            if (!info.Exists || info.Length != length || info.LastWriteTimeUtc != modified)
                throw new InvalidOperationException("所选备份已变化或移走，请刷新时间线。");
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
            @"\A(?<stem>.+)_backup_(?<time>\d{8}_\d{6}_\d{3})_[a-f0-9]{8}(?:_(?<kind>[MB])_(?<source>[A-F0-9]{24})_(?<digest>[A-F0-9]{24}))?\.docx\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        // Never infer ownership from a shared fallback directory or a truncated legacy name.
        internal static IReadOnlyList<BackupEntry> List(string path, string recovery, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            bool cloud = DocumentBackupService.IsCloudPath(path);
            if (!cloud && (!Path.IsPathRooted(path) || !path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException("请先将稿件保存为 DOCX。");
            string key = TimedBackupPlan.SourceKey(path);
            string parent = cloud ? null : Path.GetDirectoryName(path);
            string stem = cloud ? null : Path.GetFileNameWithoutExtension(path);
            var entries = new List<BackupEntry>();
            void Load(string folder, bool timed, bool local)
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
                        if (!TimedBackupPlan.Owned.IsMatch(file.Name)) continue;
                        if (DateTime.TryParseExact(file.Name.Substring(3, 23), "yyyyMMdd_HHmmss_fffffff",
                            CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out var utc))
                            entries.Add(new BackupEntry(file, utc.ToLocalTime(), "定时备份",
                                Path.GetFileNameWithoutExtension(file.Name).Split('_').Last()));
                        continue;
                    }

                    var match = Normal.Match(file.Name);
                    if (!match.Success || !DateTime.TryParseExact(match.Groups["time"].Value, "yyyyMMdd_HHmmss_fff",
                        CultureInfo.InvariantCulture, DateTimeStyles.None, out var created)) continue;
                    if (match.Groups["source"].Success)
                    {
                        if (match.Groups["source"].Value != key) continue;
                        entries.Add(new BackupEntry(file, created, match.Groups["kind"].Value == "M" ? "手动备份" : "批量修复前",
                            match.Groups["digest"].Value));
                    }
                    else if (local && stem.Length < 48 && match.Groups["stem"].Value.Equals(stem, StringComparison.OrdinalIgnoreCase))
                        entries.Add(new BackupEntry(file, created, "旧版备份", null));
                }
            }
            Load(Path.Combine(recovery, "Timed", key), true, false);
            Load(recovery, false, false);
            if (parent != null && !parent.Equals(recovery, StringComparison.OrdinalIgnoreCase))
                Load(parent, false, true);
            return entries.OrderByDescending(e => e.Created).ThenBy(e => e.FileName, StringComparer.Ordinal).ToArray();
        }
    }
}
