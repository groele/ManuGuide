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
            if (mode == VersionMode.Local) { Project = "paper"; Target = ""; return; }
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
                File.WriteAllText(temp, "ManuGuide.Sync/1\n" + (profile.Mode == VersionMode.Folder ? "folder" : "git") +
                    "\n" + profile.Target + "\n" + profile.Project, Utf8);
                if (File.Exists(ProfileFile)) { Local(ProfileFile); File.Replace(temp, ProfileFile, null); }
                else File.Move(temp, ProfileFile);
            }
            finally { if (File.Exists(temp)) File.Delete(temp); }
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
            if (remote != null)
            {
                Id(remote);
                ValidateIncoming(remote, local, token);
            }
            int ahead = Count(local, remote, token), behind = Count(remote, local, token);
            string Caption(string id)
            {
                if (id == null) return "无节点";
                var item = Describe(id, token);
                return id.Substring(0, 8) + "   " + item.Created.LocalDateTime.ToString("yyyy-MM-dd HH:mm") + "   " + item.Message;
            }
            return new VersionSyncPlan(this, channel, local, remote, ahead, behind,
                "本机    " + Caption(local) + "\r\n云端    " + Caption(remote));
        }

        private int Count(string tip, string except, CancellationToken token)
        {
            if (tip == null || tip == except) return 0;
            string n = Run("rev-list --count " + Id(tip) + (except == null ? "" : " ^" + Id(except)), token);
            if (!int.TryParse(n, out int result) || result < 0) throw Changed();
            return result;
        }

        // Only a single-parent series of complete, regular manuscript.docx files may enter main.
        // Validate the full incoming range in one process, including file modes and other paths.
        private void ValidateIncoming(string tip, string local, CancellationToken token)
        {
            if (tip == local) return;
            string range = Id(tip) + (local == null ? "" : " ^" + Id(local));
            string log = Run("log --root --raw --no-ext-diff --no-textconv --no-renames --no-abbrev --format=@%H%x09%ct%x09%s%x09%P " +
                range, token, limit: 8 * 1024 * 1024);
            bool pending = false;
            foreach (string line in log.Split(new[] { '\r','\n' }, StringSplitOptions.RemoveEmptyEntries))
            {
                token.ThrowIfCancellationRequested();
                if (line[0] == '@' && !pending)
                {
                    int i = line.LastIndexOf('\t');
                    if (i > 0)
                    {
                        Parse(line.Substring(1, i - 1));
                        if (i + 1 < line.Length) Id(line.Substring(i + 1));
                        pending = true;
                        continue;
                    }
                }
                else if (pending && Regex.IsMatch(line,
                    @"\A:(?:000000|100644) 100644 [0-9a-f]{40} [0-9a-f]{40} [AM]\tmanuscript\.docx\z"))
                { pending = false; continue; }
                throw new InvalidOperationException("云端分支包含非稿件文件或不兼容的提交，请使用独立的稿件标识。");
            }
            if (pending) throw new InvalidOperationException("云端提交缺少稿件。");
            PackageReader.VersionText(ReadCommit(tip, token, false), token, true);
        }

        private void VerifyPlan(VersionSyncPlan plan, CancellationToken token)
        {
            if (!ReferenceEquals(this, plan.Store) || Head(token) != plan.Local) throw Changed();
            plan.Channel.Verify(plan.Remote, token);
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
