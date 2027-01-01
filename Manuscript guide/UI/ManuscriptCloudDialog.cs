using System;
using System.IO;
using System.Threading;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    internal sealed partial class ManuscriptCloudDialog : DockPanel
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

        private void Report(string text, bool warning = false)
        {
            status.Text = text;
            status.SetResourceReference(TextBlock.ForegroundProperty, warning ? "PaneWarning" : "PaneSecondary");
            status.FontWeight = warning ? FontWeights.SemiBold : FontWeights.Normal;
        }

        private static string Message(Exception ex, string fallback) => ex is InvalidOperationException ? ex.Message : fallback;
    }
}
