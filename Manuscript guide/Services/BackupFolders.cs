using System;
using System.IO;
using System.Linq;
using System.Text;

namespace Manuscript_guide.Services
{
    // The readable part is frozen at registration. The short suffix is for people.
    // Never trust it (or the name of a directory) as evidence of ownership.
    internal sealed class BackupFolders
    {
        private readonly string key;
        // Only a user-confirmed transfer rotates this value. A stale registration
        // must not acquire the same directory if the previous file reappears.
        internal string Generation { get; }
        private string Marker => Generation == null ? key : key + "\n" + Generation;
        internal string Root { get; }
        internal string Label { get; }
        internal string ProjectCaption { get; }
        internal string Home { get; }
        internal string Timed => Path.Combine(Home, "定时备份");
        internal string Manual => Path.Combine(Home, "手动备份");
        internal string Points => Path.Combine(Home, "操作恢复点");
        internal string LegacyTimed => Path.Combine(Root, "Timed", key);
        private string Owner => Path.Combine(Home, ".mg-id");

        internal BackupFolders(string root, string path, string key, string label, string generation = null)
        {
            Root = Path.GetFullPath(root);
            this.key = key;
            if (generation != null && !Guid.TryParseExact(generation, "N", out _))
                throw new IOException("备份接续记录不可用。");
            Generation = generation;
            Label = label ?? Describe(path);
            if (Label.Length == 0 || Label.Length > 48 || Label != Clean(Label, 48) || Label.Contains(".."))
                throw new IOException("备份目录的稿件名称无法核实。");
            Home = Path.Combine(Root, "稿件", Label + " [" + key.Substring(0, 10) + "]");
            int split = Label.IndexOf(" · ", StringComparison.Ordinal);
            ProjectCaption = (split > 0 ? Label.Substring(0, split) : "本稿") + "  [" + key.Substring(0, 10) + "]";
        }

        private static string Clean(string text, int limit)
        {
            var invalid = Path.GetInvalidFileNameChars();
            var value = new string((text ?? "").Select(c => invalid.Contains(c) || char.IsControl(c) ? '_' : c).ToArray())
                .Trim(' ', '.');
            if (value.Length <= limit) return value;
            return value.Substring(0, char.IsHighSurrogate(value[limit - 1]) ? limit - 1 : limit).TrimEnd(' ', '.');
        }

        private static string Describe(string path)
        {
            string local = DocumentBackupService.IsCloudPath(path)
                ? Uri.UnescapeDataString(new Uri(path).AbsolutePath).Replace('/', '\\') : path;
            string leaf = Clean(Path.GetFileNameWithoutExtension(local), 23);
            string project = Clean(Path.GetFileName(Path.GetDirectoryName(local)), 20);
            if (leaf.Length == 0) leaf = "稿件";
            return (project.Length == 0 ? leaf : project + " · " + leaf).Replace("..", "…");
        }

        private static bool Exists(string path)
        {
            try { File.GetAttributes(path); return true; }
            catch (DirectoryNotFoundException) { return false; }
            catch (FileNotFoundException) { return false; }
        }

        internal bool IsAvailable()
        {
            if (!Exists(Home)) return false;
            PackageReader.ValidateLocal(Home);
            if (!Exists(Owner) && !Directory.EnumerateFileSystemEntries(Home).Any()) return false;
            if (MatchesOwner()) return true;
            throw new IOException("备份目录标识缺失或与本稿不符，已暂停读写。请核对目录 " + Home);
        }

        internal bool MatchesOwner()
        {
            if (!Exists(Owner)) return false;
            PackageReader.ValidateLocal(Owner);
            return new FileInfo(Owner).Length == Marker.Length && File.ReadAllText(Owner, Encoding.ASCII) == Marker;
        }

        internal void RequireOwner()
        {
            if (!IsAvailable()) throw new IOException("未找到本稿专属备份目录。");
        }

        internal void TransferTo(BackupFolders next)
        {
            if (next.Home != Home || next.key != key || next.Generation == null || next.Generation == Generation)
                throw new InvalidOperationException("接续目标已改变。");
            string temp = Path.Combine(Home, Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                RequireOwner();
                using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    var bytes = Encoding.ASCII.GetBytes(next.Marker);
                    stream.Write(bytes, 0, bytes.Length);
                    stream.Flush(true);
                }
                File.SetAttributes(temp, FileAttributes.Hidden);
                RequireOwner();
                File.Replace(temp, Owner, null);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }

        internal void Prepare(string folder)
        {
            if (folder != Manual && folder != Timed && folder != Points) throw new InvalidDataException();
            Directory.CreateDirectory(Root);
            PackageReader.ValidateLocal(Root);
            if (!IsAvailable())
            {
                if (Generation != null) throw new IOException("已接续的备份目录已移走，请检查目录位置。");
                string parent = Directory.CreateDirectory(Path.GetDirectoryName(Home)).FullName;
                PackageReader.ValidateLocal(parent);
                using (BackupDetails.Lock(parent))
                {
                    Directory.CreateDirectory(Home);
                    if (!IsAvailable())
                    {
                        var bytes = Encoding.ASCII.GetBytes(key);
                        using (var file = new FileStream(Owner, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                        {
                            file.Write(bytes, 0, bytes.Length);
                            file.Flush(true);
                        }
                        File.SetAttributes(Owner, FileAttributes.Hidden);
                    }
                }
            }
            RequireOwner();
            Directory.CreateDirectory(folder);
            PackageReader.ValidateLocal(folder);
        }
    }
}
