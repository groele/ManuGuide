using System;
using System.IO;
using System.Collections.Generic;
using System.Linq;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal sealed class PrivateGitChannel : IVersionChannel
    {
        private readonly ManuscriptVersionStore store;
        private readonly VersionProfile profile;
        private readonly Func<string, CancellationToken, string> transport;

        internal PrivateGitChannel(ManuscriptVersionStore store, VersionProfile profile,
            Func<string, CancellationToken, string> transport)
        { this.store = store; this.profile = profile; this.transport = transport; }

        private string RemoteHead(CancellationToken token)
        {
            string row = transport("ls-remote --refs manuguide " + profile.Branch, token);
            if (row.Length == 0) return null;
            string[] fields = row.Split('\t');
            if (fields.Length != 2 || fields[1] != profile.Branch)
                throw new InvalidOperationException("无法确认远端稿件分支，请检查稿件标识。");
            return ManuscriptVersionStore.Id(fields[0]);
        }

        public string Inspect(CancellationToken token)
        {
            string tip = RemoteHead(token);
            // Re-inspection and a local lead commonly reference a commit we already have.
            // The store still validates the incoming range and checks the plan before publishing.
            if (tip == null || store.HasCommit(tip, token)) return tip;
            // Import objects without a checkout, configured remote or change to main.
            transport("fetch --quiet --no-tags --no-write-fetch-head --no-recurse-submodules manuguide " +
                profile.Branch, token);
            Verify(tip, token);
            return tip;
        }

        public void Verify(string expected, CancellationToken token)
        {
            if (expected != RemoteHead(token))
                throw new InvalidOperationException("远端稿件已更新，请重新检查。");
        }

        public bool AllowsPublish => true;
        public void Publish(string commit, string expected, CancellationToken token)
        {
            ManuscriptVersionStore.Id(commit);
            // Enforce both ancestry and the exact remote ID observed during review.
            // The lease alone could permit a divergent update, so never omit this graph check.
            if (expected != null)
                store.Run("merge-base --is-ancestor " + ManuscriptVersionStore.Id(expected) + " " + commit, token);
            transport("push --porcelain --force-with-lease=" + profile.Branch + ":" + (expected ?? "") +
                " manuguide " + commit + ":" + profile.Branch, token);
            Verify(commit, token);
        }
    }

    // Never ask a background drive client to synchronize a live Git repository.
    // A completed bundle is standalone, never overwritten, and named by its tip.
    internal sealed class BundleChannel : IVersionChannel
    {
        private const long MaxBundle = 1024L * 1024 * 1024;
        private readonly ManuscriptVersionStore store;
        private readonly VersionProfile profile;
        private readonly string selected;
        private string[] snapshots;
        public bool AllowsPublish => selected == null;

        internal BundleChannel(ManuscriptVersionStore store, VersionProfile profile, string selected)
        {
            this.store = store;
            this.profile = profile;
            this.selected = string.IsNullOrWhiteSpace(selected) ? null : Path.GetFullPath(selected);
            if (this.selected != null && !string.Equals(this.selected, FileFor(Tip(this.selected)), StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请选择该网盘目录中与稿件标识相符的版本包。");
        }

        private string FileFor(string tip) => Path.Combine(profile.Target, profile.Project + "-" + tip + ".bundle");

        private string Tip(string file)
        {
            string name = Path.GetFileNameWithoutExtension(file);
            if (!name.StartsWith(profile.Project + "-", StringComparison.Ordinal))
                throw new InvalidOperationException("版本包与稿件标识不符。");
            return ManuscriptVersionStore.Id(name.Substring(profile.Project.Length + 1));
        }

        // Cloud Files API uses reparse tags for hydrated OneDrive files. Permit cloud
        // placeholders only when already local, never junctions, symlinks or online-only items.
        private void CheckDirectory()
        {
            var drive = new DriveInfo(Path.GetPathRoot(profile.Target));
            if (drive.DriveType != DriveType.Fixed && drive.DriveType != DriveType.Removable ||
                !Directory.Exists(profile.Target) || profile.Target.StartsWith(store.Repository, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("请选择已同步到本机的网盘文件夹。");
            for (var dir = new DirectoryInfo(profile.Target); dir != null; dir = dir.Parent)
                CheckEntry(dir.FullName);
        }

        private static void CheckEntry(string path)
        {
            var flags = File.GetAttributes(path);
            if ((flags & (FileAttributes.Offline | (FileAttributes)0x40000 | (FileAttributes)0x400000)) != 0 ||
                (flags & FileAttributes.ReparsePoint) != 0 && !IsCloudItem(path))
                throw new InvalidOperationException("请在网盘中选择“始终保留在此设备上”，并避开快捷方式和目录链接。");
        }

        [System.Runtime.InteropServices.StructLayout(System.Runtime.InteropServices.LayoutKind.Sequential,
            CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
        private struct FindData
        {
            internal uint Attributes;
            internal System.Runtime.InteropServices.ComTypes.FILETIME Created, Accessed, Written;
            internal uint High, Low, Tag, Reserved;
            [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValTStr, SizeConst = 260)]
            internal string Name;
            [System.Runtime.InteropServices.MarshalAs(System.Runtime.InteropServices.UnmanagedType.ByValTStr, SizeConst = 14)]
            internal string Alternate;
        }

        [System.Runtime.InteropServices.DllImport("kernel32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
        private static extern IntPtr FindFirstFile(string path, out FindData info);
        [System.Runtime.InteropServices.DllImport("kernel32.dll")]
        private static extern bool FindClose(IntPtr handle);

        private static bool IsCloudItem(string path)
        {
            var h = FindFirstFile(path, out var data);
            if (h == new IntPtr(-1)) return false;
            try { return (data.Tag & 0xffff0fffU) == 0x9000001aU; }
            finally { FindClose(h); }
        }

        private FileInfo[] Inventory(CancellationToken token)
        {
            CheckDirectory();
            var files = new List<FileInfo>();
            foreach (var item in new DirectoryInfo(profile.Target).EnumerateFiles(profile.Project + "-*.bundle"))
            {
                token.ThrowIfCancellationRequested();
                if (item.Name.Length != profile.Project.Length + 48) continue;
                if (item.Name != Path.GetFileName(FileFor(Tip(item.Name))))
                    throw new InvalidOperationException("版本包名称不一致，请检查大小写。");
                files.Add(item);
                if (files.Count > 4096) throw new InvalidOperationException("目录中版本包过多，请先单独归档旧包。");
            }
            return files.OrderByDescending(f => f.LastWriteTimeUtc).ThenBy(f => f.Name, StringComparer.Ordinal).ToArray();
        }

        private static string[] Manifest(FileInfo[] files) =>
            files.Select(f => f.Name + "|" + f.Length + "|" + f.LastWriteTimeUtc.Ticks).ToArray();

        private static string Temporary() => "mg" + Guid.NewGuid().ToString("N") + ".bundle";

        private static void Copy(string from, string to, CancellationToken token)
        {
            using (var input = new FileStream(from, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                if (input.Length > MaxBundle || input.Length == 0)
                    throw new InvalidOperationException("版本包为空或超过 1 GiB 上限。");
                using (var output = new FileStream(to, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    var buffer = new byte[81920];
                    int count;
                    while ((count = input.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        token.ThrowIfCancellationRequested();
                        output.Write(buffer, 0, count);
                    }
                    output.Flush(true);
                }
            }
        }

        private void Import(string tip, CancellationToken token)
        {
            string file = FileFor(tip);
            CheckEntry(file);
            string name = Temporary(), temp = Path.Combine(store.Repository, name);
            try
            {
                Copy(file, temp, token);
                if (store.Run("bundle list-heads " + name, token) != tip + " " + ManuscriptVersionStore.Main)
                    throw new InvalidOperationException("版本包内容与名称不符。");
                store.Run("bundle unbundle " + name, token);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }

        public string Inspect(CancellationToken token)
        {
            var files = Inventory(token);
            snapshots = Manifest(files);
            if (selected != null)
            {
                string id = Tip(selected);
                Import(id, token);
                return id;
            }

            // A drive client may touch an old bundle last. The newest timestamp is
            // only a starting point. The selected tip must contain every other tip.
            string tip = null;
            var ancestors = new HashSet<string>(StringComparer.Ordinal);
            foreach (var file in files)
            {
                string id = Tip(file.Name);
                if (ancestors.Contains(id)) continue;
                Import(id, token);
                ancestors = new HashSet<string>(store.Run("rev-list --first-parent " + id, token,
                    limit: 4 * 1024 * 1024).Split(new[] { '\r','\n' }, StringSplitOptions.RemoveEmptyEntries));
                if (tip != null && !ancestors.Contains(tip))
                    throw new InvalidOperationException("网盘存在多条分叉历史。请选择具体版本包另存核对，上传时请使用不同标识。");
                tip = id;
            }
            Verify(tip, token);
            return tip;
        }

        public void Verify(string expected, CancellationToken token)
        {
            if (snapshots == null || !Manifest(Inventory(token)).SequenceEqual(snapshots) ||
                expected != null && !File.Exists(FileFor(expected)))
                throw new InvalidOperationException("网盘版本已更新，请重新检查。");
        }

        public void Publish(string commit, string expected, CancellationToken token)
        {
            if (!AllowsPublish) throw new InvalidOperationException("上传前请自动核对整个网盘目录。");
            string path = FileFor(ManuscriptVersionStore.Id(commit));
            string name = Temporary(), temp = Path.Combine(store.Repository, name);
            try
            {
                store.Run("bundle create --version=2 " + name + " " + ManuscriptVersionStore.Main, token);
                if (store.Run("bundle list-heads " + name, token) != commit + " " + ManuscriptVersionStore.Main ||
                    new FileInfo(temp).Length > MaxBundle)
                    throw new InvalidOperationException("本机历史已变化或版本包超过 1 GiB，请重新检查。");
                Verify(expected, token);
                token.ThrowIfCancellationRequested();
                // A same-volume rename never exposes a partial package. A drive on a
                // different volume needs a locked staging file that no client can read.
                if (string.Equals(Path.GetPathRoot(temp), Path.GetPathRoot(path), StringComparison.OrdinalIgnoreCase))
                    File.Move(temp, path);
                else PublishAcrossVolumes(temp, path, expected, token);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
        }

        private void PublishAcrossVolumes(string from, string to, string expected, CancellationToken token)
        {
            string temp = Path.Combine(profile.Target, Temporary() + ".partial");
            bool moved = false;
            try
            {
                using (var input = File.OpenRead(from))
                using (var output = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    var buffer = new byte[81920];
                    int n;
                    while ((n = input.Read(buffer, 0, buffer.Length)) != 0)
                    {
                        token.ThrowIfCancellationRequested();
                        output.Write(buffer, 0, n);
                    }
                    output.Flush(true);
                }
                Verify(expected, token);
                token.ThrowIfCancellationRequested();
                // Close output before renaming so FAT32/exFAT removable drives never fail with ERROR_SHARING_VIOLATION.
                File.Move(temp, to);
                moved = true;
            }
            finally
            {
                if (!moved)
                {
                    try { if (File.Exists(temp)) File.Delete(temp); }
                    catch (IOException) { }
                    catch (UnauthorizedAccessException) { }
                }
            }
        }
    }
}
