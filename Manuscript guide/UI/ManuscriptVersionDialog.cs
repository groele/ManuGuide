using System;
using System.Collections.Generic;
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
        private readonly TextBox message = new TextBox { MaxLength = 120, Padding = new Thickness(6, 3, 6, 3),
            VerticalContentAlignment = VerticalAlignment.Center, ToolTip = "用一句话描述这次修改，例如“补充图 2 的实验条件”。最多 120 字，按 Ctrl+Enter 保存。" };
        private readonly Button commit = Command("保存节点(_S)");
        private readonly Button refresh = Command("刷新(_R)");
        private readonly Button restore = Command("恢复副本(_O)…");
        private readonly Button compare = Command("比较(_C)");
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
            Padding = new Thickness(6, 4, 4, 4), MaxDropDownHeight = 272 };
        private readonly TextBox preview = new TextBox { IsReadOnly = true, IsReadOnlyCaretVisible = true,
            AcceptsReturn = true, TextWrapping = TextWrapping.Wrap, Padding = new Thickness(9, 7, 9, 7),
            HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
        private readonly TextBlock status = new TextBlock { TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };
        private IReadOnlyList<ManuscriptVersion> entries = Array.Empty<ManuscriptVersion>();
        private Window window;
        private CancellationTokenSource active;
        private bool initialized, binding, hasMore;
        private int offset;

        internal ManuscriptVersionDialog(string path, Func<bool> savedAndActive, ManuscriptVersionStore store)
        {
            NameScope.SetNameScope(this, new NameScope());
            this.path = path;
            this.savedAndActive = savedAndActive;
            this.store = store;
            Margin = new Thickness(18, 14, 18, 14);
            var file = new TextBlock { Text = Path.GetFileName(path), ToolTip = path, TextTrimming = TextTrimming.CharacterEllipsis,
                FontSize = 15, FontWeight = FontWeights.SemiBold };
            var top = new DockPanel();
            file.VerticalAlignment = VerticalAlignment.Center;
            Right(top, cloud);
            top.Children.Add(file);
            Place(top, Dock.Top);
            Place(new TextBlock { Text = "按原路径在本机保存完整 DOCX，包括批注和修订。可手动同步，不会自动上传。",
                TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 4, 0, 10) }, Dock.Top);

            Identify(cloud, "VersionCloud", "选择同步方式", 9);
            Identify(newer, "VersionNewer", "较新的节点", 10);
            Identify(older, "VersionOlder", "更早的节点", 11);
            Identify(message, "VersionMessage", "节点说明", 0);
            Identify(commit, "VersionCommit", "保存节点", 1);
            Identify(history, "VersionHistory", "稿件版本历史，最新节点在前", 2);
            Identify(refresh, "VersionRefresh", "刷新历史", 3);
            Identify(restore, "VersionRestore", "将所选节点恢复为新副本", 4);
            Identify(target, "VersionTarget", "对照版本", 5);
            Identify(compare, "VersionCompare", "比较正文", 6);
            Identify(preview, "VersionPreview", "正文差异", 7);
            Identify(close, "VersionClose", "关闭", 8);
            status.Name = "VersionStatus";
            RegisterName(status.Name, status);
            AutomationProperties.SetAutomationId(status, status.Name);
            AutomationProperties.SetLiveSetting(status, AutomationLiveSetting.Polite);
            ScrollViewer.SetHorizontalScrollBarVisibility(history, ScrollBarVisibility.Disabled);
            restore.ToolTip = "把所选节点另存为新 DOCX，不覆盖已有文件。";
            cloud.ToolTip = "设置私有 Git 或网盘，手动同步版本历史。";
            ShowMode();
            refresh.ToolTip = "刷新当前路径的版本历史 (F5)";
            compare.ToolTip = "从所选节点到对照版本，仅比较可提取的正文文字。";

            Place(Row("节点说明(_M)", message, commit), Dock.Top);
            var head = new DockPanel { Margin = new Thickness(0, 12, 0, 5) };
            Right(head, restore);
            Right(head, refresh);
            pages.Children.Add(newer);
            pages.Children.Add(older);
            Right(head, pages);
            head.Children.Add(Caption("版本历史(_H)", history));
            head.Children.Add(count);
            Place(head, Dock.Top);
            var foot = new DockPanel { Margin = new Thickness(0, 10, 0, 0) };
            Right(foot, close);
            foot.Children.Add(status);
            Place(foot, Dock.Bottom);

            var body = new Grid();
            body.RowDefinitions.Add(new RowDefinition { Height = new GridLength(4, GridUnitType.Star) });
            body.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            body.RowDefinitions.Add(new RowDefinition { Height = new GridLength(5, GridUnitType.Star) });
            body.Children.Add(history);
            body.Children.Add(empty);
            var choice = Row("对照版本(_T)", target, compare);
            choice.Margin = new Thickness(0, 10, 0, 7);
            Grid.SetRow(choice, 1);
            body.Children.Add(choice);
            Grid.SetRow(preview, 2);
            body.Children.Add(preview);
            Children.Add(body);

            message.TextChanged += (s, e) => UpdateActions();
            message.KeyDown += async (s, e) =>
            {
                if (e.Key != Key.Enter || Keyboard.Modifiers != ModifierKeys.Control) return;
                e.Handled = true;
                if (commit.IsEnabled) await CommitAsync();
            };
            history.SelectionChanged += (s, e) => SelectionChanged();
            target.SelectionChanged += (s, e) => SelectionChanged();
            older.Click += async (s, e) => await RefreshAsync(offset + PageSize);
            newer.Click += async (s, e) => await RefreshAsync(Math.Max(0, offset - PageSize));
            cloud.Click += async (s, e) =>
            {
                if (active != null) return;
                try { ManuscriptCloudDialog.Show(window, store); ShowMode(); }
                catch (Exception) { status.Text = "无法打开同步设置，请稍后重试。"; return; }
                await RefreshAsync();
            };
            refresh.Click += async (s, e) => await RefreshAsync();
            commit.Click += async (s, e) => await CommitAsync();
            compare.Click += async (s, e) => await CompareAsync();
            restore.Click += async (s, e) => await RestoreAsync();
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

        private static Button PageButton(string text, string hint) => new Button { Content = text,
            Padding = new Thickness(6, 2, 6, 2), Margin = new Thickness(4, 0, 0, 0),
            ToolTip = hint + "。跨页比较请先选好对照版本。" };

        private static Button Command(string text) => new Button { Content = text, MinWidth = 70,
            Padding = new Thickness(10, 5, 10, 5), Margin = new Thickness(7, 0, 0, 0) };

        private void Identify(Control element, string id, string label, int order)
        {
            element.Name = id;
            RegisterName(id, element);
            element.TabIndex = order;
            AutomationProperties.SetAutomationId(element, id);
            AutomationProperties.SetName(element, label);
        }

        private static Label Caption(string text, Control field) => new Label { Content = text, Target = field,
            VerticalAlignment = VerticalAlignment.Center, Padding = new Thickness(0, 3, 9, 3) };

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
                Width = Math.Min(740, Math.Max(480, area.Width - 32)), Height = Math.Min(644, Math.Max(448, area.Height - 42)),
                Background = SystemColors.WindowBrush, Foreground = SystemColors.WindowTextBrush,
                FontFamily = new FontFamily("Segoe UI, Microsoft YaHei UI"), FontSize = 13,
                ShowInTaskbar = false, UseLayoutRounding = true, WindowStartupLocation = WindowStartupLocation.CenterOwner };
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
                else if (e.Key == Key.F5 && active == null) { e.Handled = true; await RefreshAsync(); }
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

        private void UpdateActions()
        {
            bool idle = active == null;
            bool chosen = idle && history.SelectedIndex >= 0;
            message.IsEnabled = refresh.IsEnabled = cloud.IsEnabled = idle;
            newer.IsEnabled = idle && offset > 0;
            older.IsEnabled = idle && hasMore;
            commit.IsEnabled = idle && !string.IsNullOrWhiteSpace(message.Text);
            history.IsEnabled = idle && entries.Count != 0;
            target.IsEnabled = restore.IsEnabled = chosen;
            compare.IsEnabled = chosen && target.SelectedIndex >= 0 && Selected.Id != Target?.Id;
            close.Content = idle ? "关闭" : "取消";
            AutomationProperties.SetName(close, (string)close.Content);
        }

        private void SelectionChanged()
        {
            if (binding) return;
            if (active == null) { status.Text = "上方选择起点，下方选择对照版本。恢复副本只使用上方所选节点。"; status.ToolTip = null; }
            UpdateActions();
            if (Selected == null)
                preview.Text = "保存第一个节点后，可与后续保存的稿件对照，也可以将任一节点恢复为副本。";
            else if (Target?.Id == Selected.Id)
                preview.Text = "两边选择了同一个节点。请换一个对照版本。";
            else
                preview.Text = $"从 {Short(Selected)} 到 {(Target == null ? "当前已保存稿" : Short(Target))}。点击“比较”查看正文增删。";
            preview.ScrollToHome();
        }

        private static string Title(ManuscriptVersion version) =>
            $"{version.Created.ToLocalTime():yyyy-MM-dd HH:mm}    {Short(version)}    {version.Message}";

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
                    string title = Title(version);
                    var line = new TextBlock { Text = title, TextTrimming = TextTrimming.CharacterEllipsis };
                    var item = new ListBoxItem { Content = line, ToolTip = version.Message + "\n" + version.Id,
                        Padding = new Thickness(6, 4, 6, 4), HorizontalContentAlignment = HorizontalAlignment.Stretch };
                    AutomationProperties.SetName(item, title);
                    history.Items.Add(item);
                    AddTarget(version);
                    if (version.Id == pinned?.Id) targetIndex = i + 1;
                    if (version.Id == select) index = i;
                }
                if (targetIndex == 0 && pinned != null)
                {
                    targetIndex = target.Items.Count;
                    AddTarget(pinned);
                }
                count.Text = offset != 0 || hasMore ? $"{offset + 1}–{offset + entries.Count}" : $"{entries.Count} 个节点";
                count.ToolTip = count.Text;
                empty.Visibility = entries.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
                history.SelectedIndex = index;
                if (index >= 0) history.ScrollIntoView(history.SelectedItem);
                target.SelectedIndex = targetIndex;
            }
            finally { binding = false; }
            SelectionChanged();
        }

        private Task RefreshAsync(int start = 0)
        {
            string selected = Selected?.Id;
            var pinned = start != offset ? Target : null;
            return RunAsync("正在读取本机版本…", token => store.History(start, token), versions =>
            {
                if (start != 0 && versions.Count == 0) { status.Text = "历史已变化，请刷新后再试。"; return; }
                SetHistory(versions, selected, start, pinned);
                status.Text = entries.Count == 0 ? "本机需有 Git。在 Word 中保存文档后，输入说明即可保存节点。" :
                    "已载入版本。选择节点后可比较正文或另存副本。";
            });
        }

        private bool ConfirmSaved()
        {
            try { if (savedAndActive()) return true; }
            catch (Exception) { }
            status.Text = "请关闭此窗口，在 Word 中打开并保存相同路径的原稿后再试。";
            return false;
        }

        private async Task CommitAsync()
        {
            string note = message.Text.Trim();
            if (active != null || note.Length == 0 || !ConfirmSaved()) return;
            ManuscriptVersion saved = null;
            await RunAsync("正在保存完整稿件…", token => store.Commit(note, token), version =>
            {
                message.Clear();
                saved = version;
                if (offset == 0) SetHistory(new[] { version }.Concat(entries.Where(v => v.Id != version.Id)).ToArray(),
                    version.Id, 0, more: hasMore);
            });
            if (saved == null) return;
            if (offset != 0) await RefreshAsync();
            status.Text = $"已保存节点 {Short(saved)}。" + (offset == 0 ? "原稿保持不变。" : "请按 F5 刷新节点列表。");
        }

        private Task CompareAsync()
        {
            var before = Selected;
            var after = Target;
            if (active != null || before == null || before.Id == after?.Id || (after == null && !ConfirmSaved())) return Task.CompletedTask;
            preview.Clear();
            return RunAsync("正在比较正文…", token => store.Compare(before.Id, after?.Id, token), result =>
            {
                if (after == null && !ConfirmSaved()) return;
                preview.Text = result;
                preview.ScrollToHome();
                status.Text = $"从 {Short(before)} 到 {(after == null ? "当前已保存稿" : Short(after))}。仅比较可读取的正文。";
            });
        }

        private Task RestoreAsync()
        {
            var selected = Selected;
            if (active != null || selected == null) return Task.CompletedTask;
            try
            {
                string stem = Path.GetFileNameWithoutExtension(path);
                var dialog = new SaveFileDialog { Title = "恢复为新副本，不覆盖已有文件", InitialDirectory = Path.GetDirectoryName(path),
                    Filter = "Word 文档 (*.docx)|*.docx", DefaultExt = ".docx", AddExtension = true, OverwritePrompt = false,
                    FileName = $"{(stem.Length <= 80 ? stem : "稿件")}-恢复-{Short(selected)}.docx" };
                if (dialog.ShowDialog(window) != true) return Task.CompletedTask;
                string destination = dialog.FileName;
                if (File.Exists(destination) || string.Equals(path, destination, StringComparison.OrdinalIgnoreCase))
                {
                    status.Text = "无法覆盖原稿或已有文件。请换一个文件名。";
                    return Task.CompletedTask;
                }
                return RunAsync("正在恢复为新副本…", token => { store.Restore(selected.Id, destination, token); return destination; },
                    file => { status.Text = $"已恢复 {Short(selected)} 的副本。原稿保持不变。"; status.ToolTip = file; });
            }
            catch (Exception) { status.Text = "无法选择副本位置，请检查文件名和目录。"; return Task.CompletedTask; }
        }

        private async Task RunAsync<T>(string progress, Func<CancellationToken, T> operation, Action<T> success)
        {
            if (active != null) return;
            using (var source = new CancellationTokenSource())
            {
                active = source;
                status.ToolTip = null;
                status.Text = progress;
                UpdateActions();
                try
                {
                    var value = await Task.Run(() => operation(source.Token), source.Token);
                    // If the commit or file creation already completed, report that result even after a late click on Cancel.
                    success(value);
                }
                catch (OperationCanceledException) { status.Text = "已取消。"; }
                catch (InvalidOperationException ex) { status.Text = ex.Message; }
                catch (Exception) { status.Text = "操作未完成。请检查本机 Git、文档和目录权限后重试。"; }
                finally { active = null; UpdateActions(); }
            }
        }
    }
}
