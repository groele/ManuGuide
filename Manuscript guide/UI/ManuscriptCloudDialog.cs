using System;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using Manuscript_guide.Services;
using Microsoft.Win32;
using Forms = System.Windows.Forms;

namespace Manuscript_guide.UI
{
    internal sealed class ManuscriptCloudDialog : DockPanel
    {
        private enum Operation { Inspect, Upload, Download, Restore }
        private readonly ManuscriptVersionStore store;
        private readonly ComboBox mode = new ComboBox { Padding = new Thickness(6, 4, 4, 4), VerticalContentAlignment = VerticalAlignment.Center };
        private readonly TextBox target = Field(), project = Field();
        private readonly StackPanel settings = new StackPanel(), remote = new StackPanel();
        private readonly TextBlock explanation = Note(), hint = Note(), status = Note(), bundle = Note();
        private readonly Label address;
        private readonly DockPanel packageRow = new DockPanel { Margin = new Thickness(0, 7, 0, 0) };
        private readonly Button save = Command("保存设置(_S)"), folder = Command("选择目录…(_F)");
        private readonly Button package = Command("选择版本包…(_B)"), latest = Command("用最近包(_L)");
        private readonly Button inspect = Command("检查同步状态(_I)"), upload = Command("上传(_U)");
        private readonly Button download = Command("接收历史(_D)"), restore = Command("云端另存副本…(_R)");
        private readonly Button close = Command("关闭");
        private readonly TextBox summary = new TextBox { MinHeight = 110, IsReadOnly = true, IsReadOnlyCaretVisible = true,
            TextWrapping = TextWrapping.Wrap, AcceptsReturn = true, Padding = new Thickness(9, 7, 9, 7),
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled };
        private VersionMode current;
        private VersionSyncPlan plan;
        private CancellationTokenSource active;
        private string gitAddress = "", folderPath = "", bundlePath;
        private int revision;
        private Window window;

        internal ManuscriptCloudDialog(ManuscriptVersionStore store)
        {
            this.store = store;
            NameScope.SetNameScope(this, new NameScope());
            Margin = new Thickness(18, 14, 18, 14);
            Identify(mode, "CloudMode", "同步方式", 0);
            Identify(target, "CloudTarget", "同步目标", 1);
            Identify(folder, "CloudFolder", "选择已同步到本机的目录", 2);
            Identify(project, "CloudProject", "稿件标识", 3);
            Identify(package, "CloudPackage", "选择指定版本包", 4);
            Identify(latest, "CloudLatest", "自动识别最新版本包", 5);
            Identify(save, "CloudSave", "保存本机设置", 6);
            Identify(inspect, "CloudInspect", "检查同步状态", 7);
            Identify(summary, "CloudSummary", "本机和云端版本摘要", 8);
            Identify(upload, "CloudUpload", "上传本机版本历史", 9);
            Identify(download, "CloudDownload", "接收云端版本历史", 10);
            Identify(restore, "CloudRestore", "将云端节点另存为副本", 11);
            Identify(close, "CloudClose", "关闭", 12);
            Identify(status, "CloudStatus", "同步提示", 13);
            AutomationProperties.SetLiveSetting(status, AutomationLiveSetting.Polite);

            var foot = new DockPanel { Margin = new Thickness(0, 10, 0, 0) };
            close.Margin = new Thickness(8, 0, 0, 0);
            Right(foot, close);
            foot.Children.Add(status);
            SetDock(foot, Dock.Bottom);
            Children.Add(foot);

            mode.Items.Add("本机");
            mode.Items.Add("私有 Git");
            mode.Items.Add("网盘目录");
            var header = new DockPanel();
            Right(header, save);
            header.Children.Add(Caption("同步方式(_M)", mode));
            header.Children.Add(mode);
            settings.Children.Add(header);
            explanation.Margin = new Thickness(0, 9, 0, 2);
            settings.Children.Add(explanation);
            settings.Children.Add(remote);
            var location = new DockPanel { Margin = new Thickness(0, 7, 0, 0) };
            Right(location, folder);
            address = Caption("", target);
            location.Children.Add(address);
            location.Children.Add(target);
            remote.Children.Add(location);
            var identifier = new DockPanel { Margin = new Thickness(0, 7, 0, 0) };
            identifier.Children.Add(Caption("稿件标识(_P)", project));
            identifier.Children.Add(project);
            project.ToolTip = "1 至 48 个英文字母、数字、短横线或下划线，以字母或数字开头。请为不同稿件使用不同标识。";
            remote.Children.Add(identifier);
            Right(packageRow, latest);
            Right(packageRow, package);
            bundle.TextWrapping = TextWrapping.NoWrap;
            bundle.TextTrimming = TextTrimming.CharacterEllipsis;
            packageRow.Children.Add(bundle);
            remote.Children.Add(packageRow);
            hint.Margin = new Thickness(0, 8, 0, 0);
            remote.Children.Add(hint);

            var body = new DockPanel();
            SetDock(settings, Dock.Top);
            body.Children.Add(settings);
            var actions = new WrapPanel { Margin = new Thickness(0, 12, 0, 2) };
            foreach (var button in new[] { inspect, upload, download, restore })
            {
                button.Margin = new Thickness(0, 0, 7, 6);
                actions.Children.Add(button);
            }
            SetDock(actions, Dock.Top);
            body.Children.Add(actions);
            body.Children.Add(summary);
            Children.Add(new ScrollViewer { Content = body, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, Focusable = false });
            inspect.ToolTip = "取回远端历史到本机，不更新当前分支或 Word 文档。";
            save.ToolTip = "仅在本机记住此稿件的同步方式、目标和稿件标识，不联网。";
            download.ToolTip = "仅更新本机版本历史，当前 Word 稿件保持不变。";
            restore.ToolTip = "另存检查到的云端节点，不更改本机历史或已有文件。";

            VersionProfile profile;
            string error = null;
            try { profile = store.LoadProfile(); }
            catch (Exception ex)
            {
                profile = new VersionProfile(VersionMode.Local, "", "");
                error = Message(ex, "无法读取本机同步设置，请重新选择。");
            }
            if (profile.Mode == VersionMode.Folder) folderPath = profile.Target;
            if (profile.Mode == VersionMode.PrivateGit) gitAddress = profile.Target;
            project.Text = profile.Project;
            mode.SelectedIndex = (int)profile.Mode;
            SelectMode();
            if (error != null) status.Text = error;

            mode.SelectionChanged += (s, e) => SelectMode();
            target.TextChanged += (s, e) => Changed();
            project.TextChanged += (s, e) => Changed();
            folder.Click += (s, e) => ChooseFolder();
            package.Click += (s, e) => ChoosePackage();
            latest.Click += (s, e) => Changed();
            save.Click += (s, e) => Save();
            inspect.Click += async (s, e) => await RunAsync(Operation.Inspect);
            upload.Click += async (s, e) => await RunAsync(Operation.Upload);
            download.Click += async (s, e) => await RunAsync(Operation.Download);
            restore.Click += async (s, e) => await RunAsync(Operation.Restore);
            close.Click += (s, e) => CancelOrClose();
        }

        internal static void Show(Window owner, ManuscriptVersionStore store)
        {
            var dialog = new ManuscriptCloudDialog(store);
            var area = SystemParameters.WorkArea;
            var host = new Window { Title = "稿件版本同步 · ManuGuide", Content = dialog, Owner = owner, ShowInTaskbar = false,
                Width = Math.Min(660, Math.Max(410, area.Width - 32)), Height = Math.Min(522, Math.Max(360, area.Height - 42)),
                MinWidth = 410, MinHeight = 360, Background = SystemColors.WindowBrush, Foreground = SystemColors.WindowTextBrush,
                FontFamily = new FontFamily("Segoe UI, Microsoft YaHei UI"), FontSize = 13, UseLayoutRounding = true,
                WindowStartupLocation = WindowStartupLocation.CenterOwner };
            dialog.window = host;
            host.Loaded += (s, e) => dialog.mode.Focus();
            host.Closing += (s, e) =>
            {
                if (dialog.active == null) return;
                e.Cancel = true;
                dialog.CancelOrClose();
            };
            host.KeyDown += (s, e) =>
            {
                if (e.Key != Key.Escape || dialog.mode.IsDropDownOpen) return;
                e.Handled = true;
                dialog.CancelOrClose();
            };
            host.ShowDialog();
        }

        private static TextBlock Note() => new TextBlock { TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };
        private static TextBox Field() => new TextBox { Padding = new Thickness(6, 4, 6, 4), VerticalContentAlignment = VerticalAlignment.Center };
        private static Button Command(string text) => new Button { Content = text, MinWidth = 64, Padding = new Thickness(9, 5, 9, 5),
            Margin = new Thickness(7, 0, 0, 0) };
        private static Label Caption(string text, Control field) => new Label { Content = text, Target = field,
            Width = 98, Padding = new Thickness(0, 3, 6, 3), VerticalAlignment = VerticalAlignment.Center };
        private static void Right(DockPanel panel, UIElement child) { SetDock(child, Dock.Right); panel.Children.Add(child); }

        private void Identify(FrameworkElement field, string id, string label, int order)
        {
            field.Name = id;
            RegisterName(id, field);
            KeyboardNavigation.SetTabIndex(field, order);
            AutomationProperties.SetAutomationId(field, id);
            AutomationProperties.SetName(field, label);
        }

        private void SelectMode()
        {
            if (current == VersionMode.PrivateGit) gitAddress = target.Text;
            if (current == VersionMode.Folder) folderPath = target.Text;
            current = mode.SelectedIndex < 0 ? VersionMode.Local : (VersionMode)mode.SelectedIndex;
            bool git = current == VersionMode.PrivateGit;
            remote.Visibility = current == VersionMode.Local ? Visibility.Collapsed : Visibility.Visible;
            folder.Visibility = packageRow.Visibility = git ? Visibility.Collapsed : Visibility.Visible;
            address.Content = git ? "仓库地址(_T)" : "同步目录(_T)";
            AutomationProperties.SetName(target, git ? "HTTPS 私有仓库地址" : "本机网盘目录");
            target.ToolTip = git ? "https://github.com/your-team/manuscripts.git" : "选择网盘客户端已同步至本机的文件夹。";
            explanation.Text = current == VersionMode.Local ?
                "本机模式不联网。切换为本机并保存，只移除此稿件的本机同步设置，已有云端记录仍保留。" :
                git ? "仅使用你已确认私有的 HTTPS 仓库。插件无法检查仓库可见性。通过现有 Git Credential Manager 认证，请勿输入账号、密码或令牌。" :
                "请选择网盘已同步到本机的目录。每次上传写入一个独立完整版本包，由网盘客户端负责传输。在另一台电脑选择相同目录和稿件标识。";
            target.Text = git ? gitAddress : folderPath;
            Changed();
        }

        private VersionProfile Profile() => new VersionProfile(current, target.Text, project.Text);

        private void Changed(string selectedPackage = null)
        {
            revision++;
            plan = null;
            bundlePath = selectedPackage;
            bundle.Text = bundlePath == null ? "按提交历史识别最新包" : Path.GetFileName(bundlePath);
            bundle.ToolTip = bundlePath ?? "自动使用该标识下按提交历史识别最新包，也可手动选择。";
            string id = project.Text.Trim();
            hint.Text = (current == VersionMode.PrivateGit && id.Length <= 48 ? "分支 manuguide/" + id + "。 " : "") +
                "手动同步完整历史，含原文、修订和批注。请为每份稿件设置独立标识。";
            summary.Text = current == VersionMode.Local ?
                "节点只保存在当前电脑。若要跨电脑查看同一份稿件的历史，请选择私有 Git 或网盘目录。" :
                "检查会取回远端历史，不修改本机分支或当前文档。接收后可将版本另存为副本。";
            status.Text = "保存设置后才会记住选择。保存不联网。";
            UpdateActions();
        }

        private void UpdateActions()
        {
            bool idle = active == null, enabled = idle && current != VersionMode.Local;
            settings.IsEnabled = idle;
            latest.IsEnabled = bundlePath != null;
            package.IsEnabled = !string.IsNullOrWhiteSpace(target.Text);
            inspect.IsEnabled = enabled && !string.IsNullOrWhiteSpace(project.Text) && !string.IsNullOrWhiteSpace(target.Text);
            upload.IsEnabled = enabled && plan?.CanUpload == true;
            download.IsEnabled = enabled && plan?.CanDownload == true;
            restore.IsEnabled = enabled && plan?.CanRestore == true;
            close.Content = idle ? "关闭" : "取消";
            AutomationProperties.SetName(close, (string)close.Content);
        }

        private void Save()
        {
            if (active != null) return;
            try
            {
                store.SaveProfile(Profile());
                status.Text = current == VersionMode.Local ? "已设为本机模式，未删除任何云端记录。" : "设置已保存到本机。没有同步稿件。";
            }
            catch (Exception ex) { status.Text = Message(ex, "保存失败，请检查本机目录权限。"); }
        }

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
            catch (Exception) { status.Text = "无法打开目录选择器，请输入本机同步目录。"; }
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
            catch (Exception ex) { status.Text = Message(ex, "无法选择版本包，请检查网盘目录和稿件标识。"); }
        }

        private bool ConfirmUpload(VersionProfile profile)
        {
            bool git = profile.Mode == VersionMode.PrivateGit;
            string destination = git ? profile.Target + "\n分支 manuguide/" + profile.Project :
                profile.Target + "\n稿件标识 " + profile.Project;
            string notice = git ? "插件无法检查仓库可见性。请确认该仓库为私有且访问者均有权限。" :
                "将写入完整版本包。网盘客户端可能自动将其传到云端，请确认共享范围。";
            return MessageBox.Show(window, "要将本机稿件历史上传至以下目标吗？\n\n" + destination +
                "\n\n历史包含原文、修订、批注和节点说明。" + notice, "确认上传稿件历史",
                MessageBoxButton.YesNo, MessageBoxImage.Warning, MessageBoxResult.No) == MessageBoxResult.Yes;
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
                if (operation == Operation.Upload && !ConfirmUpload(profile)) return;
                if (operation == Operation.Restore)
                {
                    var picker = new SaveFileDialog { Title = "将云端稿件另存为新副本", Filter = "Word 文档 (*.docx)|*.docx",
                        FileName = profile.Project + "-云端-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".docx",
                        DefaultExt = ".docx", AddExtension = true, OverwritePrompt = false };
                    if (picker.ShowDialog(window) != true) return;
                    destination = picker.FileName;
                    if (File.Exists(destination)) { status.Text = "不能覆盖已有文件，请换一个文件名。"; return; }
                }
            }
            catch (Exception ex) { status.Text = Message(ex, "请检查目标、稿件标识和副本位置。"); return; }
            if (stamp != revision || active != null) return;

            using (var source = new CancellationTokenSource())
            {
                active = source;
                plan = null;
                summary.Clear();
                status.Text = operation == Operation.Inspect ? "正在检查同步状态…" : operation == Operation.Upload ?
                    "正在上传版本历史…" : operation == Operation.Download ? "正在接收历史…" : "正在另存云端副本…";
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
                        summary.Text = plan.Summary;
                        status.Text = "检查完成。当前分支和 Word 稿件保持不变。";
                    }
                    else
                    {
                        // Do not report a late cancellation as a rollback of an already completed write.
                        if (operation == Operation.Upload && bundlePath != null) Changed();
                        summary.Text = "再次操作前请重新检查同步状态。";
                        status.Text = operation == Operation.Restore ? "已另存云端副本。原稿和历史保持不变。" :
                            operation == Operation.Download ? "已接收版本历史。当前 Word 稿件保持不变。" :
                            profile.Mode == VersionMode.Folder ? "已写入完整版本包。请在网盘客户端确认传输进度。" : "已上传到指定 Git 分支。";
                    }
                    summary.ScrollToHome();
                }
                catch (OperationCanceledException) { status.Text = "已取消。若传输已启动，请重新检查双方状态。"; }
                catch (Exception ex) { status.Text = Message(ex, "操作未完成，请检查 Git、网络、目录和访问权限。"); }
                finally { active = null; UpdateActions(); }
            }
        }

        private static string Message(Exception ex, string fallback) => ex is InvalidOperationException ? ex.Message : fallback;

        private void CancelOrClose()
        {
            if (active == null) { window?.Close(); return; }
            status.Text = "正在取消…";
            active.Cancel();
        }
    }
}
