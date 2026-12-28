using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Input;
using System.Windows.Media;
using Microsoft.Win32;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private void PackageAudit_Click(object sender, RoutedEventArgs args)
        {
            if (!IsIdle) return;
            try { new PackageAuditDialog(JournalStandards.Active(SettingsManager.Current), SettingsManager.Current.WhitelistAcronyms).ShowFor(this); }
            catch (Exception) { ShowToast("无法打开多文件核对，请稍后重试。"); }
        }
    }

    // This dialog works on explicit, saved copies. It never requests Word's active path
    // and never sends text, control objects or COM pointers between Word and a worker.
    internal sealed class PackageAuditDialog : DockPanel
    {
        private static readonly string[] Roles = { "主稿", "独立图注", "补充材料", "回复信" };
        private readonly List<PackageInput> files = new List<PackageInput>();
        private readonly ListBox listing = new ListBox { MinHeight = 76, MaxHeight = 138, Margin = new Thickness(0, 4, 0, 8) };
        private readonly TextBlock summary = Text("先添加一份主稿，再选择需要对照的文件。");
        private readonly TextBox findings = new TextBox { IsReadOnly = true, AcceptsReturn = true, TextWrapping = TextWrapping.Wrap,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto, Padding = new Thickness(10), IsReadOnlyCaretVisible = true };
        // A read-only TextBox still supports selection, clipboard copy and drag.
        // Private hints must never enter its document, even while filtering.
        private readonly TextBlock localText = Text("");
        private readonly ScrollViewer localScroll = new ScrollViewer
        {
            HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            Focusable = true, MaxHeight = 82, Padding = new Thickness(8, 4, 8, 4)
        };
        private readonly Expander localHints = new Expander
        {
            Visibility = Visibility.Collapsed, HorizontalContentAlignment = HorizontalAlignment.Stretch,
            Margin = new Thickness(0, 6, 0, 0)
        };
        private readonly Button remove = Action("移除");
        private readonly Button run = Action("开始核对");
        private readonly Button export = Action("导出清单…");
        private readonly Button close = Action("关闭");
        private readonly CheckBox pending = new CheckBox { Content = "只看待办", VerticalAlignment = VerticalAlignment.Center };
        private readonly WrapPanel toolbar = new WrapPanel { Margin = new Thickness(0, 7, 0, 0) };
        private readonly CheckBox useTerms = new CheckBox { Content = "按期刊核对用词", VerticalAlignment = VerticalAlignment.Center };
        private readonly TextBlock profileName = new TextBlock { TextTrimming = TextTrimming.CharacterEllipsis,
            Margin = new Thickness(12, 0, 6, 0), VerticalAlignment = VerticalAlignment.Center };
        private readonly Button choose = Action("选择方案…");
        private readonly TextBox filter = new TextBox { MinWidth = 110, Padding = new Thickness(4, 2, 4, 2),
            VerticalContentAlignment = VerticalAlignment.Center, MaxLength = 128, IsUndoEnabled = false };
        private readonly Button clearFilter = Action("清除");
        private JournalStandard journal;
        private readonly string acronymExceptions;
        private Window window;
        private CancellationTokenSource active;
        private PackageResult report;

        internal PackageAuditDialog() : this(null) { }

        internal PackageAuditDialog(JournalStandard saved) : this(saved, null) { }

        internal PackageAuditDialog(JournalStandard saved, string exceptions)
        {
            acronymExceptions = exceptions;
            Margin = new Thickness(18, 14, 18, 14);
            VersionAppearance.Apply(this, run);
            LastChildFill = true;
            var intro = Text("核对图表编号、标题、缩写释义和交稿残留。只读本机 DOCX 和 UTF-8 文本，请先保存改动。");
            AddDocked(intro, System.Windows.Controls.Dock.Top);
            for (int i = 0; i < Roles.Length; ++i)
            {
                var role = (PackageRole)i;
                var add = Action("＋ " + Roles[i]);
                add.Click += (s, e) => Pick(role);
                toolbar.Children.Add(add);
            }
            remove.Click += (s, e) =>
            {
                int index = listing.SelectedIndex;
                if (active != null || index < 0) return;
                files.RemoveAt(index);
                Changed(Math.Min(index, files.Count - 1));
            };
            toolbar.Children.Add(remove);
            AddDocked(toolbar, System.Windows.Controls.Dock.Top);
            AutomationProperties.SetName(listing, "核对文件和角色");
            listing.SelectionChanged += (s, e) => remove.IsEnabled = listing.SelectedIndex >= 0;
            AddDocked(listing, System.Windows.Controls.Dock.Top);
            var profile = new DockPanel { Margin = new Thickness(0, 0, 0, 6) };
            choose.Margin = new Thickness(0);
            choose.Click += (s, e) => ChooseJournal();
            SetDock(choose, System.Windows.Controls.Dock.Right);
            profile.Children.Add(choose);
            useTerms.Click += (s, e) => ResetChecks();
            profile.Children.Add(useTerms);
            profile.Children.Add(profileName);
            SetJournal(saved, false);
            AddDocked(profile, System.Windows.Controls.Dock.Top);
            var footer = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                Margin = new Thickness(0, 10, 0, 0) };
            run.IsDefault = true;
            run.Click += async (s, e) => await AuditAsync(null);
            export.Click += async (s, e) =>
            {
                if (report == null || active != null) return;
                var save = new SaveFileDialog { Filter = "HTML 清单 (*.html)|*.html", DefaultExt = ".html",
                    FileName = "交稿文件核对-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".html", OverwritePrompt = true };
                if (save.ShowDialog(window) == true) await AuditAsync(save.FileName);
            };
            close.Margin = new Thickness(0);
            close.Click += (s, e) => { if (active != null) active.Cancel(); else window?.Close(); };
            footer.Children.Add(run);
            footer.Children.Add(export);
            footer.Children.Add(close);
            AddDocked(footer, System.Windows.Controls.Dock.Bottom);
            var row = new DockPanel { Margin = new Thickness(0, 0, 0, 7) };
            SetDock(pending, System.Windows.Controls.Dock.Right);
            pending.Click += (s, e) => Display();
            row.Children.Add(pending);
            summary.FontWeight = FontWeights.SemiBold;
            AutomationProperties.SetLiveSetting(summary, AutomationLiveSetting.Polite);
            row.Children.Add(summary);
            AddDocked(row, System.Windows.Controls.Dock.Top);
            var search = new DockPanel { Margin = new Thickness(0, 0, 0, 7) };
            var label = new Label { Content = "筛选(_F)", Target = filter, Padding = new Thickness(0, 3, 9, 3) };
            AutomationProperties.SetName(filter, "筛选文件角色、编号、缩写或期刊用词");
            filter.ToolTip = "可按角色、编号、缩写和原词筛选。Ctrl+H 展开本机提示。筛选不影响导出。";
            filter.TextChanged += (s, e) => { clearFilter.IsEnabled = filter.Text.Length > 0; Display(); };
            clearFilter.MinWidth = 52;
            clearFilter.Margin = new Thickness(6, 0, 0, 0);
            clearFilter.Click += (s, e) => { filter.Clear(); filter.Focus(); };
            SetDock(clearFilter, System.Windows.Controls.Dock.Right);
            search.Children.Add(clearFilter);
            search.Children.Add(label);
            search.Children.Add(filter);
            AddDocked(search, System.Windows.Controls.Dock.Top);
            localScroll.Content = localText;
            localHints.Content = localScroll;
            // Share the vertical budget with the file list when using a small window.
            localHints.Expanded += (s, e) => listing.MaxHeight = listing.MinHeight;
            localHints.Collapsed += (s, e) => listing.MaxHeight = 138;
            localHints.SetResourceReference(Control.ForegroundProperty, "PaneText");
            localHints.ToolTip = "Ctrl+H 展开或收起。按项目编号对应上方结果，可用方向键滚动。";
            AutomationProperties.SetName(localScroll, "仅本机显示的缩写和期刊用词");
            AutomationProperties.SetAcceleratorKey(localHints, "Ctrl+H");
            AddDocked(localHints, System.Windows.Controls.Dock.Bottom);
            AutomationProperties.SetName(findings, "核对结果");
            findings.IsUndoEnabled = false;
            Children.Add(findings);
            Changed(-1);
        }

        private void ChooseJournal()
        {
            if (active != null) return;
            var picker = new OpenFileDialog { Filter = "期刊规范 (*.json)|*.json", Title = "选择本次核对的期刊方案" };
            if (picker.ShowDialog(window) != true) return;
            try
            {
                PackageReader.ValidateLocal(picker.FileName);
                SetJournal(JournalFile.ReadWithFontValidation(picker.FileName, false), true);
                ResetChecks();
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                summary.Text = "无法读取该期刊方案。已保留原来的设置，请检查本地 JSON 文件。";
            }
        }

        private void SetJournal(JournalStandard value, bool enabled)
        {
            journal = value?.Copy();
            journal?.ClearRepairPermissions();
            profileName.Text = journal?.Name ?? "选择本地期刊 JSON";
            profileName.ToolTip = journal == null ? "不会导入或更改当前期刊。" :
                journal.Name + "。本次使用已保存的规则副本。仅核对文字，不改写文件。";
            useTerms.IsChecked = enabled && journal != null;
        }

        private void ResetChecks()
        {
            ClearResults();
            summary.Text = "核对设置已变化，请重新核对。";
            findings.Text = useTerms.IsChecked == true ?
                "检查本次方案中已启用的手工和脚本用词。规则写法仅在本窗口显示，清单只列规则编号、文件角色、次数和段号。字体与正斜体请在 Word 中检查。" :
                "本次检查标题、图表编号、交叉引用报错和草稿标记。";
            UpdateActions();
        }

        private void AddDocked(UIElement child, System.Windows.Controls.Dock side) { SetDock(child, side); Children.Add(child); }
        private static Button Action(string label) => new Button { Content = label, MinWidth = 66,
            Padding = new Thickness(10, 5, 10, 5), Margin = new Thickness(0, 0, 6, 2) };
        private static TextBlock Text(string value) => new TextBlock { Text = value, TextWrapping = TextWrapping.Wrap };

        internal void ShowFor(DependencyObject owner)
        {
            window = new Window { Title = "多文件核对 · ManuGuide", Content = this,
                Width = 694, Height = 620, MinWidth = 514, MinHeight = 500, ShowInTaskbar = false,
                Background = SystemColors.WindowBrush, Foreground = SystemColors.WindowTextBrush,
                FontFamily = new FontFamily("Microsoft YaHei UI"), FontSize = 13,
                WindowStartupLocation = WindowStartupLocation.CenterOwner };
            VersionAppearance.Surface(window);
            if (PresentationSource.FromDependencyObject(owner) is HwndSource host)
                new WindowInteropHelper(window).Owner = host.Handle;
            window.Closing += (s, e) => { if (active != null) { e.Cancel = true; active.Cancel(); } };
            window.PreviewKeyDown += (s, e) =>
            {
                if (e.Key == Key.H && Keyboard.Modifiers == ModifierKeys.Control &&
                    localHints.Visibility == Visibility.Visible)
                {
                    e.Handled = true;
                    localHints.IsExpanded = !localHints.IsExpanded;
                    if (localHints.IsExpanded) localScroll.Focus(); else findings.Focus();
                    return;
                }
                if (e.Key != Key.Escape) return;
                e.Handled = true;
                if (active == null) window.Close(); else active.Cancel();
            };
            window.ShowDialog();
        }

        private void Pick(PackageRole role)
        {
            var picker = new OpenFileDialog { Multiselect = role != PackageRole.Main, CheckFileExists = true,
                Title = "添加" + Roles[(int)role], Filter = "Word 文档或 UTF-8 文本|*.docx;*.txt" };
            if (picker.ShowDialog(window) != true) return;
            if (!Add(role, picker.FileNames))
                summary.Text = "文件已选过或超过 20 个文件的上限。请先移除重复项。";
        }

        internal bool Add(PackageRole role, IEnumerable<string> paths)
        {
            if (active != null) return false;
            var incoming = paths.Select(path => new PackageInput(role, Path.GetFullPath(path))).ToList();
            if (incoming.Count == 0 || role == PackageRole.Main && incoming.Count != 1) return false;
            var next = files.Where(f => role != PackageRole.Main || f.Role != role).ToList();
            if (role == PackageRole.Main) next.InsertRange(0, incoming); else next.AddRange(incoming);
            if (next.Count > PackageAudit.MaxFiles ||
                next.Select(f => f.Path).Distinct(StringComparer.OrdinalIgnoreCase).Count() != next.Count) return false;
            files.Clear();
            files.AddRange(next);
            Changed(role == PackageRole.Main ? 0 : files.Count - 1);
            return true;
        }

        private void Changed(int index)
        {
            ClearResults();
            listing.Items.Clear();
            for (int n = 0; n < files.Count; ++n)
            {
                var item = files[n];
                listing.Items.Add(new ListBoxItem { Content = $"{Roles[(int)item.Role]} #{n + 1}　{Path.GetFileName(item.Path)}",
                    ToolTip = item.Path, Padding = new Thickness(5, 3, 5, 3) });
            }
            listing.SelectedIndex = index;
            if (index >= 0) listing.ScrollIntoView(listing.SelectedItem);
            summary.Text = files.Any(f => f.Role == PackageRole.Main) ?
                $"已选 {files.Count} 个文件。添加新主稿会替换列表中的主稿。" : "请添加一份主稿，可选独立图注、补充材料和回复信。";
            findings.Text = "核对结果使用角色和编号标识文件。导出的清单不含文件路径、文件名或原文。";
            UpdateActions();
        }

        private void UpdateActions()
        {
            bool idle = active == null;
            toolbar.IsEnabled = listing.IsEnabled = idle;
            remove.IsEnabled = listing.SelectedIndex >= 0;
            choose.IsEnabled = idle;
            useTerms.IsEnabled = idle && journal != null;
            filter.IsEnabled = idle && report != null;
            clearFilter.IsEnabled = filter.IsEnabled && filter.Text.Length > 0;
            run.IsEnabled = idle && files.Any(f => f.Role == PackageRole.Main);
            run.Content = report == null ? "开始核对" : "重新核对";
            export.IsEnabled = pending.IsEnabled = idle && report != null;
            close.Content = idle ? "关闭" : "取消";
        }

        internal void ShowResult(PackageResult value)
        {
            report = value;
            localHints.IsExpanded = false;
            summary.Text = report.Summary;
            Display();
            UpdateActions();
        }

        private void ClearResults(bool keepFilters = false)
        {
            report = null;
            findings.Clear();
            ShowLocalHints("", 0);
            if (keepFilters) return;
            pending.IsChecked = false;
            filter.Clear();
        }

        private void ShowLocalHints(string text, int count)
        {
            localText.Text = text;
            localScroll.ScrollToHome();
            localHints.Header = count == 0 ? "" : $"本机提示 · {count} 项（不随结果复制或导出）";
            if (count == 0) localHints.IsExpanded = false;
            localHints.Visibility = count == 0 ? Visibility.Collapsed : Visibility.Visible;
        }

        private void Display()
        {
            if (report == null) return;
            string query = filter.Text.Trim();
            var items = report.Findings.OrderBy(row => row.Level == "Unknown" ? 0 : row.Level == "Review" ? 1 : 2);
            var shared = new StringBuilder();
            var hints = new StringBuilder();
            int number = 0, count = 0;
            foreach (var row in items)
            {
                // Assign before filtering so the same row keeps its reference in both views.
                ++number;
                if (pending.IsChecked == true && row.Level == "Info") continue;
                if (query.Length > 0 && (row.Title + " " + row.Detail + " " + row.LocalHint)
                    .IndexOf(query, StringComparison.OrdinalIgnoreCase) < 0) continue;
                if (shared.Length != 0) shared.AppendLine().AppendLine();
                shared.Append(number).Append("  【").Append(row.Label).Append("】").AppendLine(row.Title).Append(row.Detail);
                if (string.IsNullOrEmpty(row.LocalHint)) continue;
                if (count++ > 0) hints.AppendLine();
                hints.Append(number).Append("  ").Append(row.Title).Append("　").Append(row.LocalHint);
            }
            ShowLocalHints(hints.ToString(), count);
            string text = shared.ToString();
            findings.Text = text.Length != 0 ? text : query.Length == 0 ?
                "本次核对范围内没有待办项。" : "没有符合筛选条件的项目。请清除筛选或取消“只看待办”。";
            findings.ScrollToHome();
        }

        private async Task AuditAsync(string destination)
        {
            if (active != null) return;
            var previous = report;
            var snapshot = files.ToArray();
            var profile = useTerms.IsChecked == true ? journal : null;
            using (var pendingRun = new CancellationTokenSource())
            {
                active = pendingRun;
                ClearResults(keepFilters: destination != null);
                summary.Text = "正在读取已保存的文件并核对各项要求…";
                UpdateActions();
                try
                {
                    var current = await Task.Run(() => PackageAudit.Run(snapshot, profile, acronymExceptions, pendingRun.Token), pendingRun.Token);
                    pendingRun.Token.ThrowIfCancellationRequested();
                    ShowResult(current);
                    if (destination == null) return;
                    if (previous == null || previous.ToText() != current.ToText() ||
                        !previous.Findings.Select(r => r.LocalHint).SequenceEqual(current.Findings.Select(r => r.LocalHint)))
                    {
                        summary.Text = "结果已变化，请复核最新清单后再导出。";
                        return;
                    }
                    if (!Path.GetExtension(destination).Equals(".html", StringComparison.OrdinalIgnoreCase) ||
                        snapshot.Any(i => i.Path.Equals(destination, StringComparison.OrdinalIgnoreCase)))
                        throw new InvalidDataException();
                    SettingsStore.WriteExport(destination, new UTF8Encoding(false, true).GetBytes(current.ToHtml()));
                    summary.Text = "已导出全部项目。 " + report.Summary;
                }
                catch (OperationCanceledException) { summary.Text = "核对已取消。"; }
                catch (Exception) { summary.Text = "读取或导出失败，请确认文件可用并重试。"; }
                finally { if (report == null) ClearResults(); active = null; UpdateActions(); }
            }
        }
    }
}
