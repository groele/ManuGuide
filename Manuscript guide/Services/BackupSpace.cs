using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using System.Xml.Linq;

namespace Manuscript_guide.Services
{
    internal sealed class BackupSpace
    {
        internal sealed class Item
        {
            internal readonly BackupEntry Entry;
            public bool Selected { get; set; }
            public bool CanRemove => Reason.Length == 0;
            public string Reason { get; }
            public string Label => Entry.Title.Length == 0 ? Entry.Kind : Entry.Title;
            public string Description => Entry.When + " · " + Entry.Size;
            internal Item(BackupEntry entry, bool latest, string activePath)
            {
                Entry = entry;
                Reason = entry.FileName.Equals(activePath, StringComparison.OrdinalIgnoreCase) ? "正在使用" :
                    entry.Details.Unavailable ? "版本信息不可用" : entry.Pinned ? "已固定" :
                    !entry.HasDigest ? "缺少校验值" : latest ? "最新备份" : "";
            }
        }

        internal readonly Item[] Items;
        internal long Total => Items.Sum(i => i.Entry.Length);
        internal BackupSpace(IReadOnlyList<BackupEntry> entries, string activePath = null)
        {
            var newest = entries.FirstOrDefault(e => e.HasDigest);
            Items = entries.Select(entry => new Item(entry, entry == newest, activePath)).ToArray();
        }

        internal sealed class Result
        {
            internal int Removed, Skipped;
            internal long Bytes;
            internal bool Cancelled;
        }

        // Re-enumerate after confirmation. Never let an earlier selection remove a
        // replacement file, a newly pinned copy, or the last remaining usable copy.
        internal static Result Clean(string source, string recovery, BackupEntry[] selected, CancellationToken token,
            string activePath = null)
        {
            var result = new Result();
            var fresh = new BackupSpace(BackupTimeline.List(source, recovery, token), activePath);
            var allowed = new HashSet<string>(fresh.Items.Where(i => i.CanRemove).Select(i => i.Entry.FileName),
                StringComparer.OrdinalIgnoreCase);
            var requested = new HashSet<string>(selected.Select(e => e.FileName).Where(allowed.Contains), StringComparer.OrdinalIgnoreCase);
            if (!fresh.Items.Any(i => !requested.Contains(i.Entry.FileName) && i.Entry.HasDigest &&
                TimedBackupPlan.Intact(i.Entry.FileName)))
                throw new InvalidOperationException("请至少保留一份通过校验的备份。");
            foreach (var entry in selected)
            {
                if (token.IsCancellationRequested) { result.Cancelled = true; break; }
                if (!allowed.Remove(entry.FileName) || entry.Pinned || !entry.HasDigest)
                { result.Skipped++; continue; }
                try
                {
                    using (BackupDetails.Lock(entry.DetailsFolder))
                    {
                        entry.Details.CheckCurrent(entry.DetailsFolder, entry.RecordName);
                        entry.CheckUnchanged();
                        if (!TimedBackupPlan.Intact(entry.FileName)) { result.Skipped++; continue; }
                        if (token.IsCancellationRequested) { result.Cancelled = true; break; }
                        entry.CheckUnchanged();
                        BackupDetails.Remove(entry.DetailsFolder, entry.FileName, entry.RecordName);
                        result.Removed++;
                        result.Bytes += entry.Length;
                    }
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException ||
                    ex is InvalidOperationException || ex is InvalidDataException) { result.Skipped++; }
            }
            return result;
        }
    }
}
