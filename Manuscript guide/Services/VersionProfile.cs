using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace Manuscript_guide.Services
{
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
}
