using System.Text;

namespace Manuscript_guide.Services
{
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
}
