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
        private readonly ComboBox mode = new ComboBox { Padding = new Thickness(8, 4, 4, 4), VerticalContentAlignment = VerticalAlignment.Center };
        private readonly TextBox target = Field(), project = Field();
        private readonly StackPanel settings = new StackPanel(), remote = new StackPanel();
        private readonly TextBlock explanation = Note(), hint = Note(), status = Note(), bundle = Note();
        private readonly Label address;
        private readonly DockPanel packageRow = new DockPanel { Margin = new Thickness(0, 8, 0, 0) };
        private readonly Button save = Command("保存设置(_S)"), folder = Command("选择目录…(_F)");
        private readonly Button package = Command("选择版本包…(_B)"), latest = Command("用最近包(_L)");
        private readonly Button inspect = Command("检查同步状态(_I)"), upload = Command("上传(_U)");
        private readonly Button download = Command("接收历史(_D)"), restore = Command("云端另存副本…(_R)");
        private readonly Button close = Command("关闭");
        private readonly TextBox summary = new TextBox { MinHeight = 110, IsReadOnly = true, IsReadOnlyCaretVisible = true,
            TextWrapping = TextWrapping.Wrap, AcceptsReturn = true, Padding = new Thickness(12, 8, 12, 8),
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled };
        private VersionMode current;
        private VersionSyncPlan plan;
        private CancellationTokenSource active;
        private string gitAddress = "", folderPath = "", bundlePath;
        private int revision;
        private bool valid;
        private Window window;
        internal string ReceivedId { get; private set; }

        internal ManuscriptCloudDialog(ManuscriptVersionStore store)
        {
            this.store = store;
            NameScope.SetNameScope(this, new NameScope());
            VersionAppearance.Apply(this, inspect);
            Margin = new Thickness(20, 16, 20, 16);
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            UseLayoutRounding = true;
            foreach (var note in new[] { explanation, hint, status }) note.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            summary.SetResourceReference(Control.BorderBrushProperty, "PaneLine");
            summary.SetResourceReference(Control.BackgroundProperty, "PaneQuiet");
            summary.MaxHeight = 208;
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

            var foot = new DockPanel { Margin = new Thickness(0, 12, 0, 0) };
            close.Margin = new Thickness(8, 0, 0, 0);
            Right(foot, close);
            foot.Children.Add(status);
            SetDock(foot, Dock.Bottom);
            Children.Add(foot);

            var manuscript = new TextBlock { Text = ManuscriptVersionDialog.FileIdentity(store.SourcePath),
                TextTrimming = TextTrimming.CharacterEllipsis, ToolTip = ManuscriptVersionDialog.WrappedTip(store.SourcePath),
                FontSize = 18, FontWeight = FontWeights.SemiBold, Margin = new Thickness(0, 0, 0, 12) };
            Identify(manuscript, "CloudManuscript", "本机稿件 " + manuscript.Text, 14);
            settings.Children.Add(manuscript);
            mode.Items.Add("本机");
            mode.Items.Add("私有 Git");
            mode.Items.Add("网盘目录");
            var header = new DockPanel();
            Right(header, save);
            header.Children.Add(Caption("同步方式(_M)", mode));
            header.Children.Add(mode);
            settings.Children.Add(header);
            explanation.Margin = new Thickness(0, 8, 0, 4);
            settings.Children.Add(explanation);
            settings.Children.Add(remote);
            var location = new DockPanel { Margin = new Thickness(0, 8, 0, 0) };
            Right(location, folder);
            address = Caption("", target);
            location.Children.Add(address);
            location.Children.Add(target);
            remote.Children.Add(location);
            var identifier = new DockPanel { Margin = new Thickness(0, 8, 0, 0) };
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
            var actions = new WrapPanel { Margin = new Thickness(0, 12, 0, 0) };
            foreach (var button in new[] { inspect, upload, download, restore })
            {
                button.Margin = new Thickness(0, 0, 8, 8);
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
            project.Text = profile.Mode == VersionMode.Local ? "" : profile.Project;
            mode.SelectedIndex = (int)profile.Mode;
            SelectMode();
            if (error != null) Report(error, true);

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

        internal static string Show(Window owner, ManuscriptVersionStore store)
        {
            var dialog = new ManuscriptCloudDialog(store);
            var area = SystemParameters.WorkArea;
            var host = new Window { Title = "稿件版本同步 · ManuGuide", Content = dialog, Owner = owner, ShowInTaskbar = false,
                Width = Math.Min(688, Math.Max(410, area.Width - 32)), Height = Math.Min(568, Math.Max(360, area.Height - 42)),
                MinWidth = 410, MinHeight = 360,
                WindowStartupLocation = WindowStartupLocation.CenterOwner };
            VersionAppearance.Surface(host);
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
            return dialog.ReceivedId;
        }

        private static TextBlock Note() => new TextBlock { TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };
        private static TextBox Field() => new TextBox { Padding = new Thickness(8, 4, 8, 4), VerticalContentAlignment = VerticalAlignment.Center };
        private static Button Command(string text) => new Button { Content = text, MinWidth = 64, Padding = new Thickness(12, 4, 12, 4),
            Margin = new Thickness(8, 0, 0, 0) };
        private static Label Caption(string text, Control field) => new Label { Content = text, Target = field,
            Width = 104, Padding = new Thickness(0, 4, 8, 4), VerticalAlignment = VerticalAlignment.Center };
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
            bundle.ToolTip = ManuscriptVersionDialog.WrappedTip(bundlePath ?? "按提交历史识别最新包，也可手动选择。");
            string id = project.Text.Trim();
            hint.Text = id.Length == 0 ? "新稿请填写独立标识，例如 optics-2026。换机接收请沿用原标识。" :
                (current == VersionMode.PrivateGit && id.Length <= 48 ? "分支 manuguide/" + id + "。 " : "") +
                "每稿使用独立标识。同步历史含原文、修订和批注。";
            valid = false;
            string issue = null;
            if (current != VersionMode.Local && id.Length != 0 && !string.IsNullOrWhiteSpace(target.Text))
            {
                try { Profile(); valid = true; }
                catch (Exception ex) { issue = Message(ex, "请检查目标位置和稿件标识。"); }
            }
            target.ToolTip = ManuscriptVersionDialog.WrappedTip(valid ? target.Text.Trim() :
                current == VersionMode.PrivateGit ? "请输入私有 HTTPS 地址，请勿粘贴令牌。" : "选择已同步至本机的文件夹。");
            summary.Text = issue ?? (current == VersionMode.Local ?
                "只保留本机历史。跨电脑继续写作时，选择私有 Git 或网盘目录，使用两台电脑共用的稿件标识。" :
                "先检查同步状态，再决定上传、接收或仅另存云端副本。\r\n检查不会改写当前稿件。换机接收后，请在版本窗口选择“另存并接续”。");
            Report(issue == null ? "保存设置后才会记住选择。保存不联网。" : "请修正上方设置后再检查。", issue != null);
            UpdateActions();
        }

        private void UpdateActions()
        {
            bool idle = active == null, enabled = idle && current != VersionMode.Local;
            settings.IsEnabled = idle;
            latest.IsEnabled = bundlePath != null;
            bool ready = enabled && valid;
            package.IsEnabled = inspect.IsEnabled = ready;
            save.IsEnabled = idle && (current == VersionMode.Local || ready);
            upload.IsEnabled = enabled && plan?.CanUpload == true;
            download.IsEnabled = enabled && plan?.CanDownload == true;
            restore.IsEnabled = enabled && plan?.CanRestore == true;
            close.Content = !idle ? "取消" : ReceivedId == null ? "关闭" : "返回版本";
            AutomationProperties.SetName(close, (string)close.Content);
        }

        private void Save()
        {
            if (active != null) return;
            try
            {
                store.SaveProfile(Profile());
                Report(current == VersionMode.Local ? "已设为本机模式。云端记录仍保留。" :
                    "设置已保存到本机，尚未同步。点击“检查同步状态”查看双方节点。");
            }
            catch (Exception ex) { Report(Message(ex, "保存失败，请检查本机目录权限。"), true); }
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

        private void Report(string text, bool warning = false)
        {
            status.Text = text;
            status.SetResourceReference(TextBlock.ForegroundProperty, warning ? "PaneWarning" : "PaneSecondary");
            status.FontWeight = warning ? FontWeights.SemiBold : FontWeights.Normal;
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
