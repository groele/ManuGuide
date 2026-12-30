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
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    // Only the UI thread talks to Word. Workers see a store, immutable IDs and plain strings.
    internal sealed class ManuscriptVersionDialog : DockPanel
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

        private void ShowMode()
        {
            string mode = store.ModeLabel;
            cloud.Content = mode + " ▾";
            AutomationProperties.SetName(cloud, "同步设置，当前为" + mode);
        }

        private void Tell(string text, bool warning = false)
        {
            status.SetResourceReference(TextBlock.ForegroundProperty, warning ? "PaneWarning" : "PaneSecondary");
            status.FontWeight = warning ? FontWeights.SemiBold : FontWeights.Normal;
            status.Text = text;
            status.ToolTip = null;
        }

        private void UpdateActions()
        {
            bool idle = active == null;
            bool current = idle && !PendingQuery;
            bool chosen = current && history.SelectedIndex >= 0;
            message.IsEnabled = query.IsEnabled = refresh.IsEnabled = cloud.IsEnabled = files.IsEnabled = idle;
            find.IsEnabled = idle && (query.Text.Trim().Length > 0 || matches != null);
            clear.IsEnabled = idle && (query.Text.Length > 0 || matches != null);
            newer.IsEnabled = current && offset > 0;
            older.IsEnabled = current && hasMore;
            commit.IsEnabled = idle && !string.IsNullOrWhiteSpace(message.Text);
            history.IsEnabled = current && entries.Count != 0;
            target.IsEnabled = restore.IsEnabled = resume.IsEnabled = chosen;
            compare.IsEnabled = chosen && target.SelectedIndex >= 0 && Selected.Id != Target?.Id;
            close.Content = idle ? "关闭" : "取消";
            AutomationProperties.SetName(close, (string)close.Content);
        }

        private void SelectionChanged()
        {
            if (binding) return;
            if (active == null) Tell("仅存副本只保留文件。要在新稿继续记录历史，请选“另存并接续”。");
            UpdateActions();
            if (Selected == null)
                preview.Text = matches != null ? "未找到匹配节点。可试用部分说明、ID 前缀或日期，例如 2026-12-27。\r\n清除搜索可返回之前选中的节点。" :
                    "输入说明并保存第一个节点，或在同步设置中接收历史。\r\n还没有节点时，也可以直接比较两份已保存的 DOCX 文件。";
            else
            {
                string source = "所选节点  " + Title(Selected);
                preview.Text = source + "\r\n" + (Target?.Id == Selected.Id ?
                    "两边选择了同一个节点。请换一个对照版本。" :
                    "对照版本  " + (Target == null ? "当前已保存稿" : Title(Target)) +
                    "\r\n\r\n点击“并排比较”查看正文差异。另存时始终使用上方所选节点。");
            }
            preview.ScrollToHome();
        }

        private static string LocalTime(ManuscriptVersion version) =>
            version.Created.ToLocalTime().ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture);

        private static string Title(ManuscriptVersion version) =>
            $"{LocalTime(version)}    {Short(version)}    {version.Message}";

        private static ListBoxItem VersionItem(ManuscriptVersion version)
        {
            var row = new DockPanel();
            var id = new TextBlock { Text = Short(version), FontFamily = new FontFamily("Consolas"), FontSize = 12,
                Width = 62, TextAlignment = TextAlignment.Right, VerticalAlignment = VerticalAlignment.Center };
            var date = new TextBlock { Text = LocalTime(version), FontSize = 12, Margin = new Thickness(8,0,8,0),
                VerticalAlignment = VerticalAlignment.Center };
            if (!SystemParameters.HighContrast)
            {
                id.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
                date.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            }
            Right(row, id);
            Right(row, date);
            row.Children.Add(new TextBlock { Text = version.Message, TextTrimming = TextTrimming.CharacterEllipsis,
                FontWeight = FontWeights.SemiBold, VerticalAlignment = VerticalAlignment.Center });
            var item = new ListBoxItem { Content = row, Tag = version,
                ToolTip = new TextBlock { MaxWidth = 400, TextWrapping = TextWrapping.Wrap,
                    Text = version.Message + "\n" + LocalTime(version) + "\n" + version.Id },
                HorizontalContentAlignment = HorizontalAlignment.Stretch };
            AutomationProperties.SetName(item, Title(version));
            return item;
        }

        private void AddTarget(ManuscriptVersion version)
        {
            target.Items.Add(new ComboBoxItem { Content = Short(version) + "    " + version.Message, ToolTip = Title(version),
                Tag = version, MaxWidth = 620 });
        }

        private void SetHistory(IReadOnlyList<ManuscriptVersion> versions, string select, int start,
            ManuscriptVersion pinned = null, bool more = false)
        {
            binding = true;
            try
            {
                history.Items.Clear();
                target.Items.Clear();
                offset = start;
                hasMore = more || versions.Count > PageSize;
                pages.Visibility = hasMore || offset != 0 ? Visibility.Visible : Visibility.Collapsed;
                entries = versions.Take(PageSize).ToArray();
                target.Items.Add("当前已保存稿");
                int index = entries.Count > 0 ? 0 : -1;
                int targetIndex = 0;
                for (int i = 0; i < entries.Count; i++)
                {
                    var version = entries[i];
                    history.Items.Add(VersionItem(version));
                    AddTarget(version);
                    if (version.Id == pinned?.Id) targetIndex = i + 1;
                    if (version.Id == select) index = i;
                }
                if (targetIndex == 0 && pinned != null)
                {
                    targetIndex = target.Items.Count;
                    AddTarget(pinned);
                }
                count.Text = offset != 0 || hasMore ? $"{offset + 1}–{offset + entries.Count}" : $"{entries.Count} 个";
                if (matches != null)
                {
                    count.Text = hasMore || offset > 0 ? count.Text + "/" + matches.Count : $"匹配 {matches.Count} 个";
                    count.SetResourceReference(TextBlock.ForegroundProperty, SystemParameters.HighContrast ? "PaneText" : "PaneAccent");
                }
                else count.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
                count.ToolTip = count.Text;
                empty.Text = matches != null ? "没有符合条件的节点" : "还没有保存节点";
                empty.Visibility = entries.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
                history.SelectedIndex = index;
                if (index >= 0) history.ScrollIntoView(history.SelectedItem);
                target.SelectedIndex = targetIndex;
            }
            finally { binding = false; }
            SelectionChanged();
        }

        private Task SearchAsync()
        {
            if (active != null) return Task.CompletedTask;
            string text = query.Text.Trim();
            if (text.Length == 0) return ClearSearchAsync();
            var selected = Selected;
            var pinned = Target;
            return RunAsync("正在搜索全部本机版本…", token => store.SearchHistory(text, token), found =>
            {
                if (matches == null)
                {
                    returnId = selected?.Id;
                    returnOffset = offset;
                }
                bool sameQuery = appliedQuery == text;
                appliedQuery = text;
                matches = found;
                int start = sameQuery && offset < found.Count ? offset : 0;
                ShowMatches(start, selected?.Id, pinned);
            });
        }

        private void ShowMatches(int start, string selected, ManuscriptVersion pinned)
        {
            SetHistory(matches.Skip(start).Take(PageSize + 1).ToArray(), selected, start, pinned);
            Tell(matches.Count == 0 ? "没有匹配项。按 Ctrl+F 修改搜索条件，或清除搜索。" :
                $"全部本机历史中找到 {matches.Count} 个节点。清除搜索可回到原位置。");
        }

        private Task PageAsync(int start)
        {
            if (active != null || PendingQuery) return Task.CompletedTask;
            if (matches == null) return RefreshAsync(start);
            if (start >= 0 && start < matches.Count) ShowMatches(start, null, Target);
            return Task.CompletedTask;
        }

        private void ResetSearch()
        {
            matches = null;
            query.Text = appliedQuery = "";
            returnOffset = 0;
            returnId = null;
        }

        private Task ClearSearchAsync()
        {
            if (active != null) return Task.CompletedTask;
            if (matches != null) return RefreshAsync(returnOffset, restoreSelection: returnId, endSearch: true);
            query.Clear();
            query.Focus();
            return Task.CompletedTask;
        }

        private Task RefreshCurrentAsync() => matches != null || PendingQuery ?
            SearchAsync() : RefreshAsync(offset);

        internal Task RefreshAfterSyncAsync(string received)
        {
            ShowMode();
            return received == null ? RefreshCurrentAsync() : RefreshAsync(received: received, endSearch: true);
        }

        private Task RefreshAsync(int start = 0, string received = null, string restoreSelection = null, bool endSearch = false)
        {
            string selected = received ?? restoreSelection ?? Selected?.Id;
            var pinned = Target;
            return RunAsync("正在读取本机版本…", token => store.History(start, token), versions =>
            {
                if (start != 0 && versions.Count == 0) { Tell("历史已变化，请刷新后再试。", true); return; }
                if (endSearch) ResetSearch();
                SetHistory(versions, selected, start, pinned);
                if (received != null)
                {
                    if (Selected?.Id != received)
                    {
                        history.SelectedIndex = -1;
                        Tell("已接收历史，当前 Word 稿件未更新。新节点不在本页，请翻页核对。", true);
                        return;
                    }
                    Tell($"已选中接收节点 {Short(Selected)}。当前 Word 稿件未更新。", true);
                    preview.Text = "如需在这台电脑继续写作，请点“另存并接续”，再用 Word 打开新稿。新稿保留截至此节点的本机历史，云端同步需另行设置。";
                    return;
                }
                status.Text = entries.Count == 0 ? "本机需有 Git。在 Word 中保存文档后，输入说明即可保存节点。" :
                    "已载入版本。选择节点后可比较正文或另存副本。";
            });
        }

        private bool ConfirmSaved()
        {
            try { if (savedAndActive()) return true; }
            catch (Exception) { }
            Tell("请关闭此窗口，在 Word 中打开并保存相同路径的原稿后再试。", true);
            return false;
        }

        private async Task CommitAsync()
        {
            string note = message.Text.Trim();
            if (active != null || note.Length == 0 || !ConfirmSaved()) return;
            ManuscriptVersion saved = null;
            bool reload = offset != 0 || matches != null;
            await RunAsync("正在保存完整稿件…", token => store.Commit(note, token), version =>
            {
                message.Clear();
                saved = version;
                if (reload) return;
                ResetSearch();
                SetHistory(new[] { version }.Concat(entries.Where(v => v.Id != version.Id)).ToArray(),
                    version.Id, 0, Target, more: hasMore);
            }, writes: true);
            if (saved == null) return;
            if (reload) await RefreshAsync(restoreSelection: saved.Id, endSearch: true);
            bool visible = Selected?.Id == saved.Id;
            Tell($"已保存节点 {Short(saved)}。" + (visible ? "原稿保持不变。" : "请清除搜索并刷新列表。"), !visible);
        }

        private static string ShortCaption(ManuscriptVersion version)
        {
            if (version == null) return "当前已保存稿";
            string text = version.Message;
            if (text.Length > 28) text = text.Substring(0, char.IsHighSurrogate(text[27]) ? 27 : 28) + "…";
            return Short(version) + "  " + text;
        }

        private async Task CompareAsync()
        {
            var before = Selected;
            var after = Target;
            if (active != null || before == null || before.Id == after?.Id || (after == null && !ConfirmSaved())) return;
            ManuscriptComparison diff = null;
            await RunAsync("正在比较正文…", token => store.CompareDetailed(before.Id, after?.Id, token), result =>
            {
                if (after == null && !ConfirmSaved()) { preview.Text = "稿件状态已变化，请保存后重新比较。"; return; }
                preview.Text = result.Summary;
                preview.ScrollToHome();
                status.Text = $"从 {Short(before)} 到 {(after == null ? "当前已保存稿" : Short(after))}。仅比较可读取的正文。";
                diff = result;
            }, comparing: true);
            Present(diff, ShortCaption(before), ShortCaption(after), restoreParagraph);
        }

        private async Task ChooseFilesAsync()
        {
            if (active != null) return;
            string first, second;
            try
            {
                if (!TaskPaneWPFControl.ChooseManuscriptPair(window, Path.GetDirectoryName(path), out first, out second)) return;
            }
            catch (Exception) { status.Text = "未能打开文件选择器，请检查路径后重试。"; return; }
            await CompareSavedFilesAsync(first, second);
        }

        internal async Task CompareSavedFilesAsync(string first, string second)
        {
            if (active != null) return;
            ManuscriptComparison comparison = null;
            TaskPaneWPFControl.ComparisonCaptions(first, second, out var left, out var right);
            await RunAsync("正在读取两份已保存的稿件…", token => ManuscriptVersionStore.CompareFiles(first, second, token), value =>
            {
                comparison = value;
                preview.Text = left + "  →  " + right + "\r\n" + value.Summary;
                preview.ScrollToHome();
                status.Text = "已比较两份磁盘稿。未包含 Word 中尚未保存的编辑。";
            }, comparing: true);
            Present(comparison, left, right);
        }

        private void Present(ManuscriptComparison diff, string left, string right, RestoreParagraphAction restore = null)
        {
            if (diff == null || window?.IsVisible != true) return;
            try
            {
                new ManuscriptComparisonDialog(diff, left, right, restore) { Owner = window }.ShowDialog();
            }
            catch (Exception) { status.Text = "无法展开并排对照，仍可在下方查看本次比较摘要。"; }
        }

        private Task RestoreAsync(bool withHistory)
        {
            var selected = Selected;
            if (active != null || selected == null) return Task.CompletedTask;
            try
            {
                string stem = Path.GetFileNameWithoutExtension(path);
                string action = withHistory ? "另存并接续本机历史" : "仅存副本，不附带历史";
                var dialog = new SaveFileDialog { Title = action + " · " + Title(selected), InitialDirectory = Path.GetDirectoryName(path),
                    Filter = "Word 文档 (*.docx)|*.docx", DefaultExt = ".docx", AddExtension = true, OverwritePrompt = false,
                    FileName = $"{(stem.Length <= 80 ? stem : "稿件")}-{(withHistory ? "接续" : "副本")}-{Short(selected)}.docx" };
                if (dialog.ShowDialog(window) != true) return Task.CompletedTask;
                return SaveSelectedAsync(selected.Id, dialog.FileName, withHistory);
            }
            catch (Exception) { status.Text = "无法选择副本位置，请检查文件名和目录。"; return Task.CompletedTask; }
        }

        internal Task SaveSelectedAsync(string expectedId, string destination, bool withHistory)
        {
            var selected = Selected;
            if (active != null || selected == null || selected.Id != expectedId) return Task.CompletedTask;
            if (File.Exists(destination) || string.Equals(path, destination, StringComparison.OrdinalIgnoreCase))
            {
                Tell("无法覆盖原稿或已有文件。请换一个文件名。", true);
                return Task.CompletedTask;
            }
            bool protectedOriginal = false;
            return RunAsync(withHistory ? "正在另存稿件并接续本机历史…" : "正在另存副本…", token =>
            {
                if (withHistory) store.ContinueAt(selected.Id, destination, token);
                else store.Restore(selected.Id, destination, token);
                return destination;
            }, file =>
            {
                status.Text = withHistory ? $"已接续至 {Short(selected)}。请在 Word 中打开新稿，云端同步需另行设置。" :
                    $"已另存 {Short(selected)} 的副本，未附带历史。原稿保持不变。";
                if (protectedOriginal) status.Text += " 已建立恢复前副本。";
                status.ToolTip = WrappedTip(file);
                preview.Text = (withHistory ? "新稿位置" : "副本位置") + "\r\n" + file;
                preview.ScrollToHome();
            }, writes: true, prepare: async token =>
            {
                if (beforeRestore != null) protectedOriginal = await beforeRestore(token);
            });
        }

        private async Task RunAsync<T>(string progress, Func<CancellationToken, T> operation, Action<T> success,
            bool writes = false, bool comparing = false, Func<CancellationToken, Task> prepare = null)
        {
            if (active != null) return;
            using (var source = new CancellationTokenSource())
            {
                active = source;
                Tell(progress);
                if (comparing) preview.Text = progress;
                void Failure(string text)
                {
                    Tell(text, true);
                    if (comparing) preview.Text = "本次未生成比较结果。请检查所选稿件和节点后重试。";
                }
                UpdateActions();
                try
                {
                    if (prepare != null) await prepare(source.Token);
                    var value = await Task.Run(() => operation(source.Token), source.Token);
                    // Respect a late cancellation except when a write has already succeeded.
                    if (!writes) source.Token.ThrowIfCancellationRequested();
                    success(value);
                }
                catch (OperationCanceledException) { Failure("已取消。"); }
                catch (InvalidOperationException ex) { Failure(ex.Message); }
                catch (Exception) { Failure("操作未完成。请检查本机 Git、文档和目录权限后重试。"); }
                finally { active = null; UpdateActions(); }
            }
        }
    }
}
