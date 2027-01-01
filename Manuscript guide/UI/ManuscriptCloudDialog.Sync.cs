using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Interop;
using Manuscript_guide.Services;
using Microsoft.Win32;
using Forms = System.Windows.Forms;

namespace Manuscript_guide.UI
{
    internal sealed partial class ManuscriptCloudDialog
    {
        private sealed class OwnerHandle : Forms.IWin32Window
        {
            public IntPtr Handle { get; }
            internal OwnerHandle(Window owner) { Handle = new WindowInteropHelper(owner).Handle; }
        }

        private void ChooseFolder()
        {
            if (active != null || current != VersionMode.Folder) return;
            try
            {
                using (var picker = new Forms.FolderBrowserDialog { Description = "选择已同步到本机的网盘目录", ShowNewFolderButton = false })
                {
                    if (picker.ShowDialog(new OwnerHandle(window)) == Forms.DialogResult.OK) target.Text = picker.SelectedPath;
                }
            }
            catch (Exception) { Report("无法打开目录选择器，请输入本机同步目录。", true); }
        }

        private void ChoosePackage()
        {
            if (active != null || current != VersionMode.Folder) return;
            try
            {
                var profile = Profile();
                var picker = new OpenFileDialog { Title = "在所选目录中选择本稿件的完整版本包", InitialDirectory = profile.Target,
                    Filter = "当前稿件的版本包|" + profile.Project + "-*.bundle", CheckFileExists = true, Multiselect = false };
                if (picker.ShowDialog(window) == true) Changed(picker.FileName);
            }
            catch (Exception ex) { Report(Message(ex, "无法选择版本包，请检查网盘目录和稿件标识。"), true); }
        }

        internal string UploadNotice()
        {
            if (plan?.CanUpload != true) return null;
            var profile = Profile();
            bool git = profile.Mode == VersionMode.PrivateGit;
            string destination = git ? profile.Target + "\n分支　manuguide/" + profile.Project :
                profile.Target + "\n稿件标识　" + profile.Project;
            string notice = git ? "插件无法检查仓库可见性。请确认该仓库为私有且访问者均有权限。" :
                "将写入完整版本包，网盘客户端可能自动上传。请确认共享范围。";
            return "确认上传这份稿件的版本历史吗？\n\n本机稿件　" + store.SourcePath +
                "\n同步目标　" + destination + "\n\n" + plan.Summary +
                "\n\n对方可读取截至节点 " + plan.Local.Substring(0, 8) +
                " 的全部历史，包括原文、修订、批注和节点说明。未存入节点的修改不随本次上传。\n" + notice;
        }

        private async Task RunAsync(Operation operation)
        {
            if (active != null || current == VersionMode.Local) return;
            var previous = plan;
            if (operation == Operation.Upload && previous?.CanUpload != true ||
                operation == Operation.Download && previous?.CanDownload != true ||
                operation == Operation.Restore && previous?.CanRestore != true) return;

            int stamp = revision;
            string selected = bundlePath, destination = null;
            VersionProfile profile;
            try
            {
                profile = Profile();
                if (operation == Operation.Upload && MessageBox.Show(window, UploadNotice(), "确认上传稿件历史",
                    MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) != MessageBoxResult.Yes) return;
                if (operation == Operation.Restore)
                {
                    var picker = new SaveFileDialog { Title = "仅存云端副本 · " + profile.Project + " · " + previous.Remote.Substring(0, 8), Filter = "Word 文档 (*.docx)|*.docx",
                        FileName = profile.Project + "-云端-" + previous.Remote.Substring(0, 8) + ".docx",
                        DefaultExt = ".docx", AddExtension = true, OverwritePrompt = false };
                    if (picker.ShowDialog(window) != true) return;
                    destination = picker.FileName;
                    if (File.Exists(destination)) { Report("不能覆盖已有文件，请换一个文件名。", true); return; }
                }
            }
            catch (Exception ex) { Report(Message(ex, "请检查目标、稿件标识和副本位置。"), true); return; }
            if (stamp != revision || active != null) return;

            using (var source = new CancellationTokenSource())
            {
                active = source;
                plan = null;
                summary.Text = previous?.Summary ?? "正在核对本机与目标的稿件历史。检查期间可随时取消。";
                Report(operation == Operation.Inspect ? "正在检查同步状态…" : operation == Operation.Upload ?
                    "正在上传版本历史…" : operation == Operation.Download ? "正在接收历史…" : "正在另存云端副本…");
                UpdateActions();
                try
                {
                    var result = await Task.Run(() =>
                    {
                        var token = source.Token;
                        if (operation == Operation.Inspect) return store.Inspect(profile, selected, token);
                        if (operation == Operation.Upload) store.Upload(previous, token);
                        else if (operation == Operation.Download) store.Download(previous, token);
                        else store.RestoreRemote(previous, destination, token);
                        return null;
                    }, source.Token);
                    if (stamp != revision) return;
                    if (operation == Operation.Inspect)
                    {
                        source.Token.ThrowIfCancellationRequested();
                        plan = result;
                        string next = plan.CanUpload ? "上传前请核对目标、稿件标识和完整历史的共享范围。" :
                            plan.CanDownload ? "要继续写作，请接收历史后返回版本窗口。只需查看文件时可另存云端副本。" :
                            plan.Local == plan.Remote ? (plan.Local == null ? "返回版本窗口，在 Word 保存稿件后创建首个节点。" :
                                "两端无需同步。如需继续写作，可返回版本窗口另存并接续。") :
                            "暂不上传。请核对云端副本或重新检查目标和稿件标识。";
                        summary.Text = plan.Summary + "\r\n\r\n" + next;
                        bool blocked = !plan.CanUpload && !plan.CanDownload && plan.Local != plan.Remote;
                        Report(blocked ? "自动同步已阻止。请先核对两个版本。" :
                            "检查完成。本机历史和 Word 稿件保持不变。", blocked);
                    }
                    else
                    {
                        // Do not report a late cancellation as a rollback of an already completed write.
                        if (operation == Operation.Upload && bundlePath != null) Changed();
                        if (operation == Operation.Download)
                        {
                            ReceivedId = previous.Remote;
                            summary.Text = "点击“返回版本”定位接收节点。选择“另存并接续”，再用 Word 打开新稿继续写作。新稿不会继承云端设置。";
                            Report($"已接收节点 {ReceivedId.Substring(0, 8)}。当前 Word 稿件未更新。", true);
                        }
                        else
                        {
                            if (operation == Operation.Restore)
                            {
                                summary.Text = "副本位置\r\n" + destination + "\r\n\r\n此文件不附带历史。如需接续，请先重新检查并接收历史。";
                                Report("已另存云端副本。原稿和历史保持不变。");
                            }
                            else
                            {
                                bool folderMode = profile.Mode == VersionMode.Folder;
                                summary.Text = (folderMode ? "请在网盘客户端确认版本包已传输完成。" :
                                    "已上传至分支 manuguide/" + profile.Project + "。") +
                                    "\r\n\r\n在另一台电脑选择相同目标和稿件标识，检查后接收历史，再选择“另存并接续”。";
                                Report(folderMode ? "完整版本包已写入本机网盘目录。" : "已上传到指定 Git 分支。");
                            }
                        }
                    }
                    summary.ScrollToHome();
                }
                catch (OperationCanceledException)
                {
                    summary.Text = "若传输已启动，取消不代表已回退。请重新检查双方状态。";
                    Report("已取消。请重新检查。", true);
                }
                catch (Exception ex)
                {
                    summary.Text = Message(ex, "请检查 Git、网络、目录和访问权限。");
                    Report("操作未完成。请核对提示，再检查同步状态。", true);
                }
                finally { active = null; UpdateActions(); }
            }
        }

        private void CancelOrClose()
        {
            if (active == null) { window?.Close(); return; }
            status.Text = "正在取消…";
            active.Cancel();
        }
    }
}
