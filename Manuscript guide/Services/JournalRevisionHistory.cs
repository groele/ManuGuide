using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;

namespace Manuscript_guide.Services
{
    // Snapshots are portable journal files, never a second settings database.
    // The original journal ID partitions history, even after a rename.
    internal sealed class JournalRevisionHistory
    {
        private const string Stamp = "yyyyMMdd-HHmmss-fff";
        private readonly string id;
        internal string Folder { get; }

        internal sealed class Record
        {
            internal string FileName { get; }
            private readonly DateTime saved;
            internal Record(string fileName, DateTime utc)
            {
                FileName = fileName;
                saved = DateTime.SpecifyKind(utc, DateTimeKind.Utc).ToLocalTime();
            }
            public override string ToString() => saved.ToString("yyyy-MM-dd  HH:mm:ss.fff", CultureInfo.InvariantCulture);
        }

        internal JournalRevisionHistory(string journalId, string root = null)
        {
            if (!Guid.TryParseExact(journalId, "N", out var key) || key == Guid.Empty || journalId.Length != 32)
                throw new InvalidDataException("期刊编号无效。");
            id = key.ToString("N");
            if (root == null)
            {
                string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                if (string.IsNullOrWhiteSpace(local)) throw new IOException("无法获取本机应用数据目录。");
                root = Path.Combine(local, "ManuscriptGuide", "JournalVersions");
            }
            Folder = Path.Combine(root, id);
        }

        internal List<Record> List()
        {
            var result = new List<Record>();
            if (!Directory.Exists(Folder)) return result;
            foreach (string path in Directory.EnumerateFiles(Folder, "*.json"))
            {
                var name = Path.GetFileNameWithoutExtension(path);
                if (name.Length != Stamp.Length + 33 || name[Stamp.Length] != '-' ||
                    !Guid.TryParseExact(name.Substring(Stamp.Length + 1), "N", out _) ||
                    !DateTime.TryParseExact(name.Substring(0, Stamp.Length), Stamp, CultureInfo.InvariantCulture,
                        DateTimeStyles.None, out DateTime time)) continue;
                result.Add(new Record(Path.GetFileName(path), time));
            }
            return result.OrderByDescending(item => item.FileName, StringComparer.Ordinal).ToList();
        }

        internal string Save(JournalStandard journal)
        {
            Check(journal);
            var snapshot = journal.Copy();
            snapshot.ClearRepairPermissions();
            string name = DateTime.UtcNow.ToString(Stamp, CultureInfo.InvariantCulture) + "-" +
                Guid.NewGuid().ToString("N") + ".json";
            JournalFile.Write(Path.Combine(Folder, name), snapshot);
            return name;
        }

        internal JournalStandard Read(Record record)
        {
            if (record == null || Path.GetFileName(record.FileName) != record.FileName)
                throw new InvalidDataException("请选择一个本机版本。");
            var result = JournalFile.Read(Path.Combine(Folder, record.FileName));
            Check(result);
            result.ClearRepairPermissions();
            return result;
        }

        private void Check(JournalStandard value)
        {
            if (!string.Equals(value?.Id, id, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("版本与期刊编号不符，未改动当前方案。");
        }
    }
}
