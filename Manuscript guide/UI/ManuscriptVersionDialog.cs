using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Interop;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    internal sealed partial class ManuscriptVersionDialog : DockPanel
    {
        private readonly string path;

        private readonly Func<bool> savedAndActive;

        private readonly ManuscriptVersionStore store;

        private readonly TextBox message = new TextBox { MaxLength = 120, Padding = new Thickness(8, 4, 8, 4),
            VerticalContentAlignment = VerticalAlignment.Center, ToolTip = "用一句话描述这次修改，例如“补充图 2 的实验条件”。最多 120 字，按 Ctrl+Enter 保存。" };

        private readonly TextBox query = new TextBox { MaxLength = 160, Padding = new Thickness(8, 4, 8, 4),
            VerticalContentAlignment = VerticalAlignment.Center, ToolTip = "搜索全部本机节点。用空格组合说明、短 ID 前缀和本机日期，例如 2026-12-27 图注。按 Enter 搜索。" };

        private readonly Button find = Command("搜索(_Q)");

        private readonly Button clear = Command("清除");

        private readonly Button commit = Command("保存节点(_S)");

        private readonly Button refresh = Command("刷新(_R)");

        private readonly Button restore = Command("仅存副本(_O)…");

        private readonly Button resume = Command("另存并接续(_A)…");

        private readonly Button compare = Command("并排比较(_C)");

        private readonly Button files = Command("比较两个文件(_F)…");

        private const int PageSize = 100;

        private readonly Button cloud = Command("本地模式 ▾");

        private readonly Button newer = PageButton("较新", "上一页，查看较新的节点");

        private readonly Button older = PageButton("更早", "下一页，查看更早的节点");

        private readonly StackPanel pages = new StackPanel { Orientation = Orientation.Horizontal, Visibility = Visibility.Collapsed };

        private readonly Button close = Command("关闭");

        private readonly ListBox history = new ListBox { HorizontalContentAlignment = HorizontalAlignment.Stretch };

        private readonly TextBlock count = new TextBlock { VerticalAlignment = VerticalAlignment.Center, TextTrimming = TextTrimming.CharacterEllipsis };

        private readonly TextBlock empty = new TextBlock { Text = "还没有保存节点", VerticalAlignment = VerticalAlignment.Center,
            HorizontalAlignment = HorizontalAlignment.Center, IsHitTestVisible = false, Visibility = Visibility.Collapsed };

        private readonly ComboBox target = new ComboBox { VerticalContentAlignment = VerticalAlignment.Center,
            Padding = new Thickness(8, 4, 4, 4), MaxDropDownHeight = 272 };

        private readonly TextBox preview = new TextBox { IsReadOnly = true, IsReadOnlyCaretVisible = true,
            AcceptsReturn = true, TextWrapping = TextWrapping.Wrap, Padding = new Thickness(12, 8, 12, 8),
            HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };

        private readonly TextBlock status = new TextBlock { TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };

        private IReadOnlyList<ManuscriptVersion> entries = Array.Empty<ManuscriptVersion>();

        private IReadOnlyList<ManuscriptVersion> matches;

        private string appliedQuery = "", returnId;

        private int returnOffset;

        private bool PendingQuery => !string.Equals(query.Text.Trim(), appliedQuery, StringComparison.Ordinal);

        private Window window;

        private CancellationTokenSource active;

        private bool initialized, binding, hasMore;

        private int offset;

        private readonly Func<CancellationToken, Task<bool>> beforeRestore;

        private readonly RestoreParagraphAction restoreParagraph;

        internal ManuscriptVersionDialog(string path, Func<bool> savedAndActive, ManuscriptVersionStore store,
            Func<CancellationToken, Task<bool>> beforeRestore = null, RestoreParagraphAction restoreParagraph = null)
        {
            this.beforeRestore = beforeRestore;
            this.restoreParagraph = restoreParagraph;
            NameScope.SetNameScope(this, new NameScope());
            VersionAppearance.Apply(this, compare);
            this.path = path;
            this.savedAndActive = savedAndActive;
            this.store = store;
            Margin = new Thickness(16, 12, 16, 12);
            TextOptions.SetTextFormattingMode(this, TextFormattingMode.Display);
            UseLayoutRounding = true;
            var file = new TextBlock { Text = FileIdentity(path), ToolTip = WrappedTip(path), TextTrimming = TextTrimming.CharacterEllipsis,
                FontSize = 18, FontWeight = FontWeights.SemiBold };
            var top = new DockPanel();
            file.VerticalAlignment = VerticalAlignment.Center;
            Right(top, cloud);
            Right(top, files);
            top.Children.Add(file);
            Place(top, Dock.Top);
            Place(new TextBlock { Text = "按路径在本机保留完整稿件，含批注和修订。不会自动上传。",
                TextWrapping = TextWrapping.Wrap, Foreground = ComparisonView.Muted, Margin = new Thickness(0, 4, 0, 8) }, Dock.Top);

            Identify(files, "VersionFiles", "比较两份已保存的 DOCX 文件，无需 Git 节点", 14);
            files.ToolTip = "先选左侧原稿，再选右侧对照稿。只读磁盘文件，不需要 Git 节点。";
            Identify(cloud, "VersionCloud", "选择同步方式", 15);
            Identify(newer, "VersionNewer", "较新的节点", 7);
            Identify(older, "VersionOlder", "更早的节点", 8);
            Identify(message, "VersionMessage", "节点说明", 0);
            Identify(commit, "VersionCommit", "保存节点", 1);
            Identify(query, "VersionQuery", "按说明、短 ID 或本机日期搜索全部历史", 2);
            Identify(find, "VersionFind", "搜索全部版本", 3);
            Identify(clear, "VersionClear", "清除搜索，返回原来选择的节点", 4);
            Identify(history, "VersionHistory", "稿件版本历史，最新节点在前", 6);
            Identify(refresh, "VersionRefresh", "刷新历史", 5);
            Identify(restore, "VersionRestore", "仅将所选节点另存为副本", 9);
            Identify(resume, "VersionContinue", "从所选节点另存并接续本机历史", 10);
            Identify(target, "VersionTarget", "对照版本", 11);
            Identify(compare, "VersionCompare", "比较正文", 12);
            Identify(preview, "VersionPreview", "正文差异", 13);
            Identify(close, "VersionClose", "关闭", 16);
            status.Name = "VersionStatus";
            RegisterName(status.Name, status);
            AutomationProperties.SetAutomationId(status, status.Name);
            AutomationProperties.SetLiveSetting(status, AutomationLiveSetting.Polite);
            ScrollViewer.SetHorizontalScrollBarVisibility(history, ScrollBarVisibility.Disabled);
            empty.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            count.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            preview.SetResourceReference(Control.BackgroundProperty, "PaneQuiet");
            preview.SetResourceReference(Control.BorderBrushProperty, "PaneLine");
            preview.Text = "选择历史节点可查看详情。也可以直接比较两份已保存的 DOCX 文件。";
            restore.Padding = resume.Padding = new Thickness(8, 4, 8, 4);
            restore.ToolTip = "另存所选节点的 DOCX，不附带历史，不覆盖原稿。";
            resume.ToolTip = "另存为新 DOCX，在本机接续到所选节点为止的历史。新稿不继承云端设置。";
            cloud.ToolTip = "设置私有 Git 或网盘，手动同步版本历史。";
            ShowMode();
            status.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            refresh.ToolTip = "刷新当前路径的版本历史 (F5)";
            compare.ToolTip = restoreParagraph == null ? "并排查看选中节点与对照版本的正文，保留下方摘要。" :
                "并排比较两个版本。要恢复一段文字，请先在 Word 中选中要替换的正文，再从比较窗口预览。";
            AutomationProperties.SetHelpText(compare, (string)compare.ToolTip);

            Place(Row("节点说明(_M)", message, commit), Dock.Top);
            var search = new DockPanel { Margin = new Thickness(0, 8, 0, 0) };
            find.MinWidth = clear.MinWidth = refresh.MinWidth = 48;
            find.Padding = clear.Padding = refresh.Padding = new Thickness(8, 4, 8, 4);
            Right(search, refresh);
            Right(search, clear);
            Right(search, find);
            search.Children.Add(Caption("检索历史(_Q)", query));
            var searchBox = new Grid();
            var prompt = new TextBlock { Text = "说明、短 ID 或日期", Foreground = ComparisonView.Muted,
                VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(12,0,4,0),
                IsHitTestVisible = false, TextTrimming = TextTrimming.CharacterEllipsis };
            searchBox.Children.Add(query);
            searchBox.Children.Add(prompt);
            search.Children.Add(searchBox);
            Place(search, Dock.Top);
            var head = new DockPanel { Margin = new Thickness(0, 8, 0, 4) };
            var heading = Caption("版本历史(_H)", history);
            heading.FontWeight = FontWeights.SemiBold;
            head.Children.Add(heading);
            head.Children.Add(count);
            pages.Children.Add(newer);
            pages.Children.Add(older);
            var tools = new WrapPanel { HorizontalAlignment = HorizontalAlignment.Right };
            tools.Children.Add(pages);
            tools.Children.Add(restore);
            tools.Children.Add(resume);
            head.Children.Add(tools);
            Place(head, Dock.Top);
            var foot = new DockPanel { Margin = new Thickness(0, 8, 0, 0) };
            Right(foot, close);
            foot.Children.Add(status);
            Place(foot, Dock.Bottom);

            var body = new Grid();
            body.RowDefinitions.Add(new RowDefinition { Height = new GridLength(5, GridUnitType.Star) });
            body.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            body.RowDefinitions.Add(new RowDefinition { Height = new GridLength(5, GridUnitType.Star) });
            body.Children.Add(history);
            body.Children.Add(empty);
            var choice = Row("对照版本(_T)", target, compare);
            choice.Margin = new Thickness(0, 8, 0, 4);
            // Keep both history and the summary visible on a small work area.
            SizeChanged += (sender, args) =>
            {
                bool roomy = args.NewSize.Height >= 496;
                head.Margin = choice.Margin = roomy ? new Thickness(0, 16, 0, 8) : new Thickness(0, 8, 0, 4);
                foot.Margin = new Thickness(0, roomy ? 12 : 8, 0, 0);
            };
            Grid.SetRow(choice, 1);
            body.Children.Add(choice);
            Grid.SetRow(preview, 2);
            body.Children.Add(preview);
            Children.Add(body);

            query.TextChanged += (s, e) =>
            {
                prompt.Visibility = query.Text.Length == 0 ? Visibility.Visible : Visibility.Collapsed;
                if (binding || active != null) return;
                if (PendingQuery) Tell("按 Enter 搜索全部版本。尚未应用新条件。");
                else Tell(matches == null ? "显示全部版本。" : $"共找到 {matches.Count} 个匹配节点。");
                UpdateActions();
            };
            query.KeyDown += async (s, e) =>
            {
                if (e.Key != Key.Enter || active != null) return;
                e.Handled = true;
                await SearchAsync();
            };
            PreviewKeyDown += (s, e) =>
            {
                if (e.Key != Key.F || Keyboard.Modifiers != ModifierKeys.Control || active != null) return;
                e.Handled = true;
                query.Focus();
                query.SelectAll();
            };
            find.Click += async (s, e) => await SearchAsync();
            clear.Click += async (s, e) => await ClearSearchAsync();
            message.TextChanged += (s, e) => UpdateActions();
            message.KeyDown += async (s, e) =>
            {
                if (e.Key != Key.Enter || Keyboard.Modifiers != ModifierKeys.Control) return;
                e.Handled = true;
                if (commit.IsEnabled) await CommitAsync();
            };
            history.SelectionChanged += (s, e) => SelectionChanged();
            target.SelectionChanged += (s, e) => SelectionChanged();
            older.Click += async (s, e) => await PageAsync(offset + PageSize);
            newer.Click += async (s, e) => await PageAsync(Math.Max(0, offset - PageSize));
            cloud.Click += async (s, e) =>
            {
                if (active != null) return;
                string received;
                try { received = ManuscriptCloudDialog.Show(window, store); }
                catch (Exception) { status.Text = "无法打开同步设置，请稍后重试。"; return; }
                await RefreshAfterSyncAsync(received);
            };
            refresh.Click += async (s, e) => await RefreshCurrentAsync();
            commit.Click += async (s, e) => await CommitAsync();
            compare.Click += async (s, e) => await CompareAsync();
            files.Click += async (s, e) => await ChooseFilesAsync();
            restore.Click += async (s, e) => await RestoreAsync(false);
            resume.Click += async (s, e) => await RestoreAsync(true);
            close.Click += (s, e) => CancelOrClose();
            Loaded += async (s, e) =>
            {
                if (initialized) return;
                initialized = true;
                await RefreshAsync();
                if (IsLoaded && !IsKeyboardFocusWithin) message.Focus();
            };
            UpdateActions();
        }

        internal static TextBlock WrappedTip(string text) => new TextBlock
        {
            Text = text, MaxWidth = Math.Min(410, SystemParameters.WorkArea.Width * .8), TextWrapping = TextWrapping.Wrap
        };

        internal static string FileIdentity(string file)
        {
            string parent = Path.GetFileName(Path.GetDirectoryName(file));
            return Path.GetFileName(file) + (string.IsNullOrEmpty(parent) ? "" : "    ·    " + parent);
        }

        private static Button PageButton(string text, string hint) => new Button { Content = text,
            Padding = new Thickness(8, 4, 8, 4), Margin = new Thickness(4, 0, 0, 0),
            ToolTip = hint + "。跨页比较请先选好对照版本。" };

        private static Button Command(string text) => new Button { Content = text, MinWidth = 70,
            Padding = new Thickness(12, 4, 12, 4), Margin = new Thickness(8, 0, 0, 0) };

        private void Identify(Control element, string id, string label, int order)
        {
            element.Name = id;
            RegisterName(id, element);
            element.TabIndex = order;
            AutomationProperties.SetAutomationId(element, id);
            AutomationProperties.SetName(element, label);
        }

        private static Label Caption(string text, Control field) => new Label { Content = text, Target = field,
            VerticalAlignment = VerticalAlignment.Center, Padding = new Thickness(0, 4, 8, 4) };

        private static void Right(DockPanel panel, UIElement child)
        {
            SetDock(child, Dock.Right);
            panel.Children.Add(child);
        }

        private void Place(UIElement element, Dock edge) { SetDock(element, edge); Children.Add(element); }

        private static DockPanel Row(string title, Control field, Button button)
        {
            var row = new DockPanel();
            Right(row, button);
            row.Children.Add(Caption(title, field));
            row.Children.Add(field);
            return row;
        }

        internal void ShowFor(TaskPaneWPFControl host)
        {
            var area = SystemParameters.WorkArea;
            window = new Window { Title = "稿件版本 · ManuGuide", Content = this, MinWidth = 480, MinHeight = 448,
                Width = Math.Min(784, Math.Max(480, area.Width - 32)), Height = Math.Min(688, Math.Max(448, area.Height - 42)),
                ShowInTaskbar = false, UseLayoutRounding = true, WindowStartupLocation = WindowStartupLocation.CenterOwner };
            VersionAppearance.Surface(window);
            if (PresentationSource.FromDependencyObject(host) is HwndSource source)
                new WindowInteropHelper(window).Owner = source.Handle;
            window.Closing += (s, e) =>
            {
                if (active == null) return;
                e.Cancel = true;
                CancelOrClose();
            };
            window.KeyDown += async (s, e) =>
            {
                if (target.IsDropDownOpen) return;
                if (e.Key == Key.Escape) { e.Handled = true; CancelOrClose(); }
                else if (e.Key == Key.F5 && active == null) { e.Handled = true; await RefreshCurrentAsync(); }
            };
            window.ShowDialog();
        }

        private void CancelOrClose()
        {
            if (active == null) { window?.Close(); return; }
            status.Text = "正在取消…";
            active.Cancel();
        }

        private ManuscriptVersion Selected => history.SelectedIndex >= 0 ? entries[history.SelectedIndex] : null;

        private ManuscriptVersion Target => (target.SelectedItem as ComboBoxItem)?.Tag as ManuscriptVersion;

        private static string Short(ManuscriptVersion version) => version.Id.Substring(0, Math.Min(8, version.Id.Length));
    }
}
