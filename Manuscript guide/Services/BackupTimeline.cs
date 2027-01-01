using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal static class BackupTimeline
    {
        private static readonly Regex Normal = new Regex(
            @"\A.+_backup_(?<time>\d{8}_\d{6}_\d{3})_[a-f0-9]{8}_(?<kind>[MBFR])_(?<source>[A-F0-9]{24})_(?<digest>[A-F0-9]{24})\.docx\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

        // The timeline only accepts indexed, digest-bearing files under the verified manuscript home.
        internal static IReadOnlyList<BackupEntry> List(string path, string recovery, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            bool cloud = DocumentBackupService.IsCloudPath(path);
            if (!cloud && (!Path.IsPathRooted(path) || !path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)))
                throw new InvalidOperationException("请先将稿件保存为 DOCX。");
            var identity = BackupIdentity.Resolve(path, recovery);
            string key = identity.Key;
            string details = Path.Combine(recovery, "Details", key);
            var owner = identity.Folders;
            if (!owner.IsAvailable()) return Array.Empty<BackupEntry>();
            var entries = new List<BackupEntry>();
            void Load(string folder, bool timed)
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
                    if (match.Groups["source"].Value != key) continue;
                    string kind = match.Groups["kind"].Value;
                    entries.Add(new BackupEntry(file, created, kind == "M" ? "手动备份" :
                        kind == "F" ? "排版前" : kind == "R" ? "恢复前" : "批量修复前",
                        match.Groups["digest"].Value, details, identity, owner));
                }
            }
            Load(owner.Timed, true);
            Load(owner.Manual, false);
            Load(owner.Points, false);
            return entries.GroupBy(e => e.FileName, StringComparer.OrdinalIgnoreCase).Select(g => g.First())
                .OrderByDescending(e => e.Created).ThenBy(e => e.FileName, StringComparer.Ordinal).ToArray();
        }
    }
}
