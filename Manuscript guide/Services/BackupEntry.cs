using System;
using System.Globalization;
using System.IO;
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
}
