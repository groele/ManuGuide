using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal enum VersionMode { Local, PrivateGit, Folder }

    internal sealed class VersionProfile
    {
        internal VersionMode Mode { get; }
        internal string Target { get; }
        internal string Project { get; }
        internal string Branch => "refs/heads/manuguide/" + Project;
        internal VersionProfile(VersionMode mode, string target, string project)
        {
            Mode = mode;
            Target = (target ?? "").Trim();
            Project = (project ?? "").Trim();
            if (mode == VersionMode.Local) { Project = ""; Target = ""; return; }
            if (!Regex.IsMatch(Project, @"\A[a-zA-Z0-9][a-zA-Z0-9_-]{0,47}\z"))
                throw new InvalidOperationException("稿件标识应为 1 至 48 个英文字母、数字、短横线或下划线，以字母或数字开头。");
            if (mode == VersionMode.PrivateGit)
            {
                if (Target.Length > 1024 || !Uri.TryCreate(Target, UriKind.Absolute, out var url) ||
                    url.Scheme != Uri.UriSchemeHttps || url.UserInfo.Length != 0 || url.IsLoopback ||
                    url.HostNameType != UriHostNameType.Dns || url.IsDefaultPort == false ||
                    !Regex.IsMatch(Target, @"\Ahttps://[a-zA-Z0-9.-]+(?:/[a-zA-Z0-9_.-]+){2,}/?\z") ||
                    Target.Split('/').Any(part => part == ".." || part == "."))
                    throw new InvalidOperationException("请输入 HTTPS 仓库地址，包含组织和仓库名，不要附带账号、令牌或查询参数。");
                Target = url.AbsoluteUri.TrimEnd('/');
            }
            else if (mode == VersionMode.Folder)
            {
                if (Target.Length < 3 || Target[1] != ':' || (Target[2] != '\\' && Target[2] != '/') ||
                    Target.IndexOf(':', 2) >= 0 || Target.Any(char.IsControl))
                    throw new InvalidOperationException("请选择已同步至本机的网盘文件夹。");
                Target = Path.GetFullPath(Target);
            }
            else throw new InvalidOperationException("不支持这种同步方式。");
        }
    }

    internal interface IVersionChannel
    {
        string Inspect(CancellationToken token);
        void Verify(string expected, CancellationToken token);
        bool AllowsPublish { get; }
        void Publish(string commit, string expected, CancellationToken token);
    }

    internal sealed class VersionSyncPlan
    {
        internal ManuscriptVersionStore Store { get; }
        internal IVersionChannel Channel { get; }
        internal string Local { get; }
        internal string Remote { get; }
        internal bool CanUpload { get; }
        internal bool CanDownload { get; }
        internal bool CanRestore => Remote != null;
        internal string Summary { get; }

        internal VersionSyncPlan(ManuscriptVersionStore store, IVersionChannel channel, string local, string remote,
            int ahead, int behind, string summary)
        {
            Store = store; Channel = channel; Local = local; Remote = remote;
            CanUpload = ahead > 0 && behind == 0 && channel.AllowsPublish;
            CanDownload = behind > 0 && ahead == 0;
            string state = ahead == 0 && behind == 0 ? (local == null ? "两端都没有节点。" : "双方历史一致。") :
                ahead > 0 && behind == 0 && !channel.AllowsPublish ? "当前为指定版本包。上传前请先自动核对整个目录。" :
                CanUpload ? $"可上传 {ahead} 个本机节点。" :
                CanDownload ? $"可接收 {behind} 个云端节点。接收只更新历史，不修改当前文件。" :
                $"历史已分叉。本机独有 {ahead} 个，云端独有 {behind} 个。请另存云端副本核对，或为本机稿另选标识。";
            Summary = state + "\r\n" + summary;
        }
    }

    internal sealed partial class ManuscriptVersionStore
    {
        // Profiles live outside Git. No remote URL, directory or account travels with a manuscript.
        private string ProfileFile => Path.Combine(root, fingerprint + ".sync");
        internal string ModeLabel
        {
            get
            {
                try
                {
                    var mode = LoadProfile().Mode;
                    return mode == VersionMode.Folder ? "网盘同步" : mode == VersionMode.PrivateGit ? "私有 Git" : "本地模式";
                }
                catch (Exception) { return "检查设置"; }
            }
        }

        internal VersionProfile LoadProfile()
        {
            if (!File.Exists(ProfileFile)) return new VersionProfile(VersionMode.Local, "", "");
            Local(ProfileFile);
            var lines = PortableInput.ReadText(ProfileFile, 8192, "版本设置").Split('\n');
            if (lines.Length != 4 || lines[0] != "ManuGuide.Sync/1" || lines[1] != "git" && lines[1] != "folder")
                throw new InvalidOperationException("同步设置无法读取，请重新设置。");
            return new VersionProfile(lines[1] == "git" ? VersionMode.PrivateGit : VersionMode.Folder, lines[2], lines[3]);
        }

        internal void SaveProfile(VersionProfile profile)
        {
            if (profile.Mode == VersionMode.Local)
            {
                if (File.Exists(ProfileFile)) { Local(ProfileFile); File.Delete(ProfileFile); }
                return;
            }
            Directory.CreateDirectory(root);
            Local(root);
            string temp = Path.Combine(root, Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                byte[] payload = Utf8.GetBytes("ManuGuide.Sync/1\n" + (profile.Mode == VersionMode.Folder ? "folder" : "git") +
                    "\n" + profile.Target + "\n" + profile.Project);
                using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    stream.Write(payload, 0, payload.Length);
                    stream.Flush(true);
                }
                if (File.Exists(ProfileFile)) { Local(ProfileFile); File.Replace(temp, ProfileFile, null); }
                else File.Move(temp, ProfileFile);
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }

        internal VersionSyncPlan Inspect(VersionProfile profile, string bundlePath, CancellationToken token)
        {
            if (profile.Mode == VersionMode.Local) throw new InvalidOperationException("本地模式无需同步。");
            EnsureRepository(token);
            if (profile.Mode == VersionMode.PrivateGit)
                return Inspect(new PrivateGitChannel(this, profile,
                    (args, ct) => Utf8.GetString(Git.RunRemote(args, profile.Target, 8192, ct)).TrimEnd('\r','\n')), token);
            return Inspect(new BundleChannel(this, profile, bundlePath), token);
        }

        internal VersionSyncPlan Inspect(IVersionChannel channel, CancellationToken token)
        {
            EnsureRepository(token);
            string local = Head(token), remote = channel.Inspect(token);
            var history = CheckChains(local, remote, token, out int ahead, out int behind);
            string Caption(string id)
            {
                if (id == null) return "无节点";
                var item = history[id].Version;
                return id.Substring(0, 8) + "   " + item.Created.LocalDateTime.ToString("yyyy-MM-dd HH:mm") + "   " + item.Message;
            }
            string localCaption = Caption(local);
            return new VersionSyncPlan(this, channel, local, remote, ahead, behind,
                "本机    " + localCaption + "\r\n云端    " + (local == remote ? localCaption : Caption(remote)));
        }

        private sealed class HistoryNode
        {
            internal ManuscriptVersion Version;
            internal string Parent, PreviousBlob, Blob;
        }

        private static InvalidOperationException IncompatibleHistory() =>
            new InvalidOperationException("版本历史不完整或包含非稿件文件、合并节点或不兼容的提交。请检查版本库和稿件标识。");

        internal void ValidateHistory(string tip, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            Id(tip);
            EnsureRepository(token);
            CheckChains(tip, null, token, out _, out _);
        }

        // Every commit is a complete, single-file tree. Check its actual tree ID as well
        // as the diff so that even entries absent from a recursive raw diff are rejected.
        private static string ManuscriptTreeId(string blob)
        {
            byte[] file = Encoding.ASCII.GetBytes("100644 " + FileName + "\0");
            byte[] header = Encoding.ASCII.GetBytes("tree " + (file.Length + 20).ToString(
                System.Globalization.CultureInfo.InvariantCulture) + "\0");
            var data = new byte[header.Length + file.Length + 20];
            header.CopyTo(data, 0);
            file.CopyTo(data, header.Length);
            for (int i = 0; i < 20; i++) data[header.Length + file.Length + i] = Convert.ToByte(blob.Substring(i * 2, 2), 16);
            using (var sha = System.Security.Cryptography.SHA1.Create()) return Hex(sha.ComputeHash(data));
        }

        // One walk of the union, including shared ancestors. NUL delimiters keep commit
        // messages distinct from raw changes. The same DOCX is streamed only once per walk.
        private Dictionary<string, HistoryNode> CheckChains(string local, string remote, CancellationToken token,
            out int ahead, out int behind)
        {
            token.ThrowIfCancellationRequested();
            var nodes = new Dictionary<string, HistoryNode>(StringComparer.Ordinal);
            ahead = behind = 0;
            if (local == null && remote == null) return nodes;
            if (File.Exists(Path.Combine(Repository, "shallow")) || File.Exists(Path.Combine(Repository, "info", "grafts")))
                throw IncompatibleHistory();

            string tips = Id(local ?? remote);
            if (remote != null && remote != tips) tips += " " + Id(remote);
            var fields = Run("log --root --raw --no-ext-diff --no-textconv --no-renames --no-abbrev --no-notes " +
                "--no-decorate --format=%x00%H%x09%ct%x09%P%x09%T%x00%B%x00 " + tips, token,
                limit: 8 * 1024 * 1024).Split('\0');
            if (fields.Length % 3 != 1 || fields[0].Length != 0) throw IncompatibleHistory();
            var trees = new Dictionary<string, string>(StringComparer.Ordinal);
            for (int i = 1; i < fields.Length; i += 3)
            {
                token.ThrowIfCancellationRequested();
                string[] meta = fields[i].Split('\t');
                if (meta.Length != 4 || nodes.ContainsKey(meta[0]) || meta[2].Contains(" ")) throw IncompatibleHistory();
                string parent = meta[2].Length == 0 ? null : Id(meta[2]);
                string note = fields[i + 1].TrimEnd('\r', '\n');
                var item = Parse(meta[0] + "\t" + meta[1] + "\t" + note);
                var row = Regex.Match(fields[i + 2].Trim('\r', '\n'),
                    @"\A:(000000|100644) 100644 ([0-9a-f]{40}) ([0-9a-f]{40}) ([AM])\tmanuscript\.docx\z");
                if (!row.Success || (parent == null) != (row.Groups[1].Value == "000000") ||
                    (parent == null) != (row.Groups[4].Value == "A")) throw IncompatibleHistory();
                string previous = row.Groups[2].Value, blob = Id(row.Groups[3].Value);
                if (parent == null && previous != new string('0', 40)) throw IncompatibleHistory();
                if (!trees.TryGetValue(blob, out string tree)) trees.Add(blob, tree = ManuscriptTreeId(blob));
                if (tree != meta[3]) throw IncompatibleHistory();
                nodes.Add(item.Id, new HistoryNode { Version = item, Parent = parent, PreviousBlob = previous, Blob = blob });
            }

            int Length(string id)
            {
                int count = 0;
                HistoryNode child = null;
                while (id != null)
                {
                    token.ThrowIfCancellationRequested();
                    if (++count > nodes.Count || !nodes.TryGetValue(id, out var node) ||
                        child != null && child.PreviousBlob != node.Blob) throw IncompatibleHistory();
                    child = node;
                    id = node.Parent;
                }
                return count;
            }
            // For two linear histories |A \ B| = |A union B| - |B|.
            int localLength = Length(local);
            int remoteLength = remote == local ? localLength : Length(remote);
            ahead = nodes.Count - remoteLength;
            behind = nodes.Count - localLength;
            ValidateBlobs(trees.Keys, token);
            return nodes;
        }

        private void VerifyPlan(VersionSyncPlan plan, CancellationToken token)
        {
            if (!ReferenceEquals(this, plan.Store) || Head(token) != plan.Local) throw Changed();
            plan.Channel.Verify(plan.Remote, token);
            // An unchanged ref cannot guarantee that the stored objects are still readable.
            // Recheck the complete chain being sent or adopted immediately before writing.
            string tip = plan.CanUpload ? plan.Local : plan.Remote;
            string ancestor = plan.CanUpload ? plan.Remote : plan.Local;
            var history = CheckChains(tip, null, token, out _, out _);
            if (ancestor != null && !history.ContainsKey(ancestor)) throw Changed();
            token.ThrowIfCancellationRequested();
        }

        internal void Upload(VersionSyncPlan plan, CancellationToken token)
        {
            if (!plan.CanUpload) throw Changed();
            VerifyPlan(plan, token);
            plan.Channel.Publish(plan.Local, plan.Remote, token);
        }

        internal void Download(VersionSyncPlan plan, CancellationToken token)
        {
            if (!plan.CanDownload) throw Changed();
            VerifyPlan(plan, token);
            Advance(plan.Local, plan.Remote, token);
        }

        internal void RestoreRemote(VersionSyncPlan plan, string destination, CancellationToken token)
        {
            if (!plan.CanRestore || !ReferenceEquals(this, plan.Store)) throw Changed();
            WriteCopy(ReadCommit(plan.Remote, token, false), destination, token);
        }
    }
}
