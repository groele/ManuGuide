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
        private const string Scope = "核对图表、标题、缩写和草稿残留。只读已保存的 DOCX 或 UTF-8 文本。";
        private readonly TextBlock scope = Text(Scope);
        private readonly Button mainButton = Action("＋主稿");
        private readonly ComboBox rolePicker = new ComboBox
        {
            Width = 96, MinHeight = 32, IsTextSearchEnabled = false,
            ToolTip = "更改所选文件的角色。设为主稿时，原主稿会接替所选文件的角色。"
        };
        private readonly Button remove = Action("移除");
        private readonly Button run = Action("开始核对");
        private readonly Button export = Action("导出清单…");
        private readonly ComboBox privacy = new ComboBox
        {
            MinHeight = 32, Width = 150, Margin = new Thickness(0, 0, 10, 0), IsTextSearchEnabled = false,
            VerticalContentAlignment = VerticalAlignment.Center,
            ToolTip = "额外检查已保存文件的身份线索。仅主稿适合单独提交署名回复信，全部文件包括每份附件。"
        };
        private readonly Button close = Action("关闭");
        private readonly CheckBox pending = new CheckBox { Content = "只看待办", VerticalAlignment = VerticalAlignment.Center };
        private readonly WrapPanel toolbar = new WrapPanel { Margin = new Thickness(0, 7, 0, 0) };
        private readonly CheckBox useMain = new CheckBox { Content = "核对主稿", VerticalAlignment = VerticalAlignment.Center,
            Margin = new Thickness(0, 0, 12, 0), ToolTip = "同时核对主稿的投稿要求。按所选期刊检查，没有方案时使用通用要求。" };
        private readonly CheckBox useTerms = new CheckBox { Content = "按期刊核对用词", VerticalAlignment = VerticalAlignment.Center,
            ToolTip = "按所选期刊的文字规则核对所有已读文件。不修改文件。" };
        private readonly CheckBox useFiles = new CheckBox { Content = "交稿要求", VerticalAlignment = VerticalAlignment.Center,
            Margin = new Thickness(0, 0, 12, 0), ToolTip = "按期刊规范检查附件份数、重复正文与文件角色。不会修改或自动上传文件。" };
        private PackageRequirements requirements;
        private bool canCheckTerms;
        private bool hasStudy;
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
        // Never attach local file identities to the shareable PackageResult.
        private PackageReader.FileStamp[] reviewedFiles;
        private int reviewedOptions;
        private PackageFinding[] ordered = Array.Empty<PackageFinding>();
        private int toolbarPadding = -1;

        internal PackageAuditDialog() : this(null) { }

        internal PackageAuditDialog(JournalStandard saved) : this(saved, null) { }

        internal PackageAuditDialog(JournalStandard saved, string exceptions)
        {
            acronymExceptions = exceptions;
            Margin = new Thickness(18, 14, 18, 14);
            VersionAppearance.Apply(this, run);
            LastChildFill = true;
            scope.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            AddDocked(scope, System.Windows.Controls.Dock.Top);
            for (int i = 0; i < Roles.Length; ++i)
            {
                var role = (PackageRole)i;
                var add = i == 0 ? mainButton : Action("＋" + Roles[i]);
                add.Click += (s, e) => Pick(role);
                toolbar.Children.Add(add);
            }
            // Treat this picker as a command. Merely navigating between files must not change a role.
            rolePicker.Items.Add(new ComboBoxItem { Content = "更改角色", IsEnabled = false });
            for (int i = 0; i < Roles.Length; ++i)
                rolePicker.Items.Add(new ComboBoxItem { Content = Roles[i], ToolTip = "Ctrl+" + (i + 1) });
            rolePicker.SelectedIndex = 0;
            rolePicker.PreviewMouseWheel += (s, e) => { if (!rolePicker.IsDropDownOpen) e.Handled = true; };
            rolePicker.SelectionChanged += (s, e) =>
            {
                int chosen = rolePicker.SelectedIndex;
                if (chosen <= 0) return;
                rolePicker.SelectedIndex = 0;
                ChangeRole(listing.SelectedIndex, (PackageRole)(chosen - 1));
            };
            AutomationProperties.SetName(rolePicker, "更改所选文件角色");
            AutomationProperties.SetHelpText(rolePicker, "在文件列表按 Ctrl+1 至 Ctrl+4 依次指定主稿、独立图注、补充材料或回复信。");
            toolbar.Children.Add(rolePicker);
            remove.Click += (s, e) => RemoveSelected();
            remove.ToolTip = "从列表移除选中文件（Delete），不会删除原文件。";
            AutomationProperties.SetAcceleratorKey(remove, "Delete");
            toolbar.Children.Add(remove);
            foreach (var action in toolbar.Children.OfType<Button>()) action.MinWidth = 0;
            AddDocked(toolbar, System.Windows.Controls.Dock.Top);
            AutomationProperties.SetName(listing, "核对文件和角色");
            listing.ToolTip = "选中文件后按 Ctrl+1 设为主稿，Ctrl+2 指定为独立图注，Ctrl+3 指定为补充材料，Ctrl+4 指定为回复信。";
            AutomationProperties.SetHelpText(listing, (string)listing.ToolTip);
            ScrollViewer.SetHorizontalScrollBarVisibility(listing, ScrollBarVisibility.Disabled);
            listing.SelectionChanged += (s, e) => UpdateSelection();
            listing.PreviewKeyDown += FileKeyDown;
            AddDocked(listing, System.Windows.Controls.Dock.Top);
            var profile = new DockPanel { Margin = new Thickness(0, 0, 0, 6) };
            choose.Margin = new Thickness(0);
            choose.Click += (s, e) => ChooseJournal();
            SetDock(choose, System.Windows.Controls.Dock.Right);
            profile.Children.Add(choose);
            useMain.Click += (s, e) => ResetChecks();
            profile.Children.Add(useMain);
            useFiles.Click += (s, e) => ResetChecks();
            profile.Children.Add(useFiles);
            useTerms.Click += (s, e) => ResetChecks();
            profile.Children.Add(useTerms);
            profile.Children.Add(profileName);
            SetJournal(saved, false);
            AddDocked(profile, System.Windows.Controls.Dock.Top);
            var footer = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                Margin = new Thickness(0, 10, 0, 0) };
            run.IsDefault = true;
            run.Click += async (s, e) => await AuditAsync(null);
            export.ToolTip = "在保存类型中选完整清单或仅列待办。导出前逐份复核文件，文件有变化时请先确认新结果。";
            run.ToolTip = "重新核对同一组材料时，查看变动文件和前后待办数。";
            export.Click += async (s, e) =>
            {
                if (report == null || active != null) return;
                var save = new SaveFileDialog { Filter = "完整清单 (*.html)|*.html|仅列待办 · 未核验和待确认 (*.html)|*.html", DefaultExt = ".html",
                    FileName = "交稿文件核对-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + ".html", OverwritePrompt = true };
                if (save.ShowDialog(window) == true) await AuditAsync(save.FileName, save.FilterIndex == 2);
            };
            close.Margin = new Thickness(0);
            close.Click += (s, e) => { if (active != null) CancelRun(); else window?.Close(); };
            privacy.Items.Add("隐私复查 · 关");
            privacy.Items.Add("隐私复查 · 仅主稿");
            privacy.Items.Add("隐私复查 · 全部文件");
            privacy.SelectedIndex = 0;
            AutomationProperties.SetName(privacy, "文件隐私复查范围");
            AutomationProperties.SetHelpText(privacy, (string)privacy.ToolTip);
            privacy.PreviewMouseWheel += (s, e) => { if (!privacy.IsDropDownOpen) e.Handled = true; };
            privacy.SelectionChanged += (s, e) =>
            {
                if (active == null) ResetChecks();
            };
            footer.Children.Add(privacy);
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
            AutomationProperties.SetAcceleratorKey(filter, "Ctrl+F");
            filter.ToolTip = "Ctrl+F 筛选角色、编号、缩写和原词。Ctrl+H 展开本机提示。筛选不影响导出。";
            PreviewKeyDown += (s, e) =>
            {
                if (Keyboard.Modifiers != ModifierKeys.Control || e.Key != Key.F || !filter.IsEnabled ||
                    rolePicker.IsDropDownOpen) return;
                e.Handled = true;
                filter.Focus();
                filter.SelectAll();
            };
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
            localHints.Expanded += (s, e) => listing.MaxHeight = 86;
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

        protected override Size MeasureOverride(Size availableSize)
        {
            // The client area excludes the window frame and outer padding. Keep the remove
            // command on the first line even at the minimum desktop window size.
            int padding = availableSize.Width < 450 ? 3 : availableSize.Width < 502 ? 4 :
                availableSize.Width < 560 ? 8 : 10;
            if (toolbarPadding != padding)
            {
                toolbarPadding = padding;
                int gap = Math.Min(padding, 6);
                foreach (var button in toolbar.Children.OfType<Button>())
                {
                    button.Padding = new Thickness(padding, 4, padding, 4);
                    button.Margin = new Thickness(0, 0, button == remove ? 0 : gap, 2);
                }
                rolePicker.Margin = new Thickness(gap, 0, gap, 2);
            }
            // In short windows allow the hints to scroll independently of the shared report.
            localScroll.MaxHeight = Math.Max(34, Math.Min(82, availableSize.Height - 444));
            return base.MeasureOverride(availableSize);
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
            var copy = value?.Copy();
            copy?.ClearRepairPermissions();
            var policy = copy?.PolicyForSubmission();
            bool hasTerms = copy != null && copy.ForScan().Rules.Any(rule => rule.Enabled);
            requirements = policy != null && policy.FileRules.Count != 0 ? new PackageRequirements(policy, files) : null;
            journal = copy;
            canCheckTerms = hasTerms;
            hasStudy = policy?.HasStudy == true;
            useFiles.Visibility = requirements == null ? Visibility.Collapsed : Visibility.Visible;
            useFiles.IsChecked = requirements != null;
            profileName.Text = journal?.Name ?? "选择本地期刊 JSON";
            profileName.ToolTip = journal == null ? "不会导入或更改当前期刊。" :
                journal.Name + "。本次使用已保存的规则副本。仅核对文字，不改写文件。";
            useTerms.IsChecked = enabled && canCheckTerms;
        }

        private void ResetChecks()
        {
            ClearResults();
            summary.Text = "核对设置已变化，请重新核对。";
            ShowPreview();
            UpdateActions();
        }

        private void ShowPreview()
        {
            string preview = requirements != null && useFiles.IsChecked == true
                ? requirements.Preview() + Environment.NewLine + Environment.NewLine : "";
            if (useMain.IsChecked == true)
                preview += (journal == null ? "按通用投稿要求核对主稿。" : "按所选期刊的投稿要求核对主稿。") +
                    "仅检查已保存的正文。" + Environment.NewLine;
            else if (hasStudy)
                preview += "勾选“核对主稿”后才检查条件声明。" + Environment.NewLine;
            if (privacy.SelectedIndex > 0)
                preview += (privacy.SelectedIndex == 1 ? "仅复查主稿的身份线索。" : "复查主稿与附件的身份线索。") +
                    "DOCX 另查常规作者属性、批注及页眉页脚。TXT 仅查文字。" + Environment.NewLine;
            findings.Text = preview + (useTerms.IsChecked == true
                ? "同时核对已启用的期刊用词。清单只列规则编号、文件角色、次数和段号。字体与正斜体请在 Word 中检查。"
                : "核对结果使用角色和编号标识文件。导出的清单不含文件路径、文件名或原文。");
            findings.ScrollToHome();
        }

        private void AddDocked(UIElement child, System.Windows.Controls.Dock side) { SetDock(child, side); Children.Add(child); }
        private static Button Action(string label) => new Button { Content = label, MinWidth = 66,
            Padding = new Thickness(10, 5, 10, 5), Margin = new Thickness(0, 0, 6, 2) };
        private static TextBlock Text(string value) => new TextBlock { Text = value, TextWrapping = TextWrapping.Wrap };

        internal void ShowFor(DependencyObject owner)
        {
            window = new Window { Title = "多文件核对 · ManuGuide", Content = this,
                Width = Math.Min(694, SystemParameters.WorkArea.Width), Height = Math.Min(620, SystemParameters.WorkArea.Height),
                MinWidth = Math.Min(480, SystemParameters.WorkArea.Width), MinHeight = Math.Min(500, SystemParameters.WorkArea.Height),
                ShowInTaskbar = false,
                Background = SystemColors.WindowBrush, Foreground = SystemColors.WindowTextBrush,
                FontFamily = new FontFamily("Microsoft YaHei UI"), FontSize = 13,
                WindowStartupLocation = WindowStartupLocation.CenterOwner };
            VersionAppearance.Surface(window);
            if (PresentationSource.FromDependencyObject(owner) is HwndSource host)
                new WindowInteropHelper(window).Owner = host.Handle;
            window.Closing += (s, e) => { if (active != null) { e.Cancel = true; CancelRun(); } };
            window.PreviewKeyDown += (s, e) =>
            {
                if (rolePicker.IsDropDownOpen) return; // Let Escape close the picker first.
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
                if (active == null) window.Close(); else CancelRun();
            };
            window.ShowDialog();
        }

        private void Pick(PackageRole role)
        {
            var picker = new OpenFileDialog { Multiselect = role != PackageRole.Main, CheckFileExists = true,
                Title = "添加" + Roles[(int)role], Filter = "Word 文档或 UTF-8 文本|*.docx;*.txt" };
            if (picker.ShowDialog(window) != true) return;
            Add(role, picker.FileNames);
        }

        private bool Reject(string message)
        {
            // A failed batch leaves the previous selection and its results intact.
            summary.Text = message;
            return false;
        }

        internal bool Add(PackageRole role, IEnumerable<string> paths)
        {
            if (active != null) return false;
            if (paths == null || (uint)role >= Roles.Length) return Reject("请选择文件及其角色。");
            var incoming = new List<PackageInput>();
            int main = files.FindIndex(f => f.Role == PackageRole.Main);
            bool replacing = role == PackageRole.Main && main >= 0;
            var known = new HashSet<string>(files.Select(f => f.Path), StringComparer.OrdinalIgnoreCase);
            try
            {
                foreach (string path in paths)
                {
                    if (string.IsNullOrWhiteSpace(path)) return Reject("路径无效，请重新选择本地文件。");
                    string full = Path.GetFullPath(path);
                    string ext = Path.GetExtension(full);
                    if (!string.Equals(ext, ".txt", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(ext, ".docx", StringComparison.OrdinalIgnoreCase))
                        return Reject("只支持 DOCX 和 UTF-8 TXT。此次选择未添加。");
                    if (!known.Add(full)) return Reject("该文件已选过。请选择列表中的文件并使用“更改角色”，或去掉重复项后重试。");
                    if (role == PackageRole.Main && incoming.Count != 0)
                        return Reject("一次只能指定一份主稿。");
                    if (files.Count + incoming.Count - (replacing ? 1 : 0) >= PackageAudit.MaxFiles)
                        return Reject($"最多核对 {PackageAudit.MaxFiles} 个文件。已选 {files.Count} 个，此次选择未添加。");
                    incoming.Add(new PackageInput(role, full));
                }
            }
            catch (Exception e) when (e is ArgumentException || e is NotSupportedException || e is IOException ||
                e is System.Security.SecurityException || e is UnauthorizedAccessException)
            {
                return Reject("路径无效或不可用。请检查本地文件后重试。");
            }
            if (incoming.Count == 0) return Reject("请先选择文件。");
            if (replacing) files[main] = incoming[0];
            else if (role == PackageRole.Main) files.Insert(0, incoming[0]);
            else files.AddRange(incoming);
            Changed(replacing ? main : role == PackageRole.Main ? 0 : files.Count - 1,
                replacing ? $"已替换列表中的主稿 #{main + 1}。原文件保留在本机。" : null);
            return true;
        }

        private void FileKeyDown(object sender, KeyEventArgs e)
        {
            if (active != null || listing.SelectedIndex < 0) return;
            if (Keyboard.Modifiers == ModifierKeys.None && e.Key == Key.Delete)
            {
                e.Handled = true;
                if (!e.IsRepeat) RemoveSelected();
                return;
            }
            if (Keyboard.Modifiers != ModifierKeys.Control) return;
            int digit = (int)e.Key - (int)Key.D1;
            if ((uint)digit >= Roles.Length) digit = (int)e.Key - (int)Key.NumPad1;
            if ((uint)digit >= Roles.Length) return;
            e.Handled = true;
            if (!e.IsRepeat) ChangeRole(listing.SelectedIndex, (PackageRole)digit);
        }

        private void RemoveSelected()
        {
            int index = listing.SelectedIndex;
            if (active != null || index < 0 || index >= files.Count) return;
            files.RemoveAt(index);
            Changed(Math.Min(index, files.Count - 1));
        }

        // File numbers are stable across a role correction, including promotion to main.
        // Swapping with the previous main preserves both inputs and is reversible.
        internal bool ChangeRole(int index, PackageRole role)
        {
            if (active != null || (uint)index >= files.Count || (uint)role >= Roles.Length) return false;
            var current = files[index];
            if (current.Role == role) return false;
            int main = files.FindIndex(f => f.Role == PackageRole.Main);
            string notice = $"已将 #{index + 1} 设为{Roles[(int)role]}。";
            if (role == PackageRole.Main && main >= 0)
            {
                files[main] = new PackageInput(current.Role, files[main].Path);
                notice += $"原主稿 #{main + 1} 已改为{Roles[(int)current.Role]}。";
            }
            files[index] = new PackageInput(role, current.Path);
            Changed(index, notice);
            return true;
        }

        private void UpdateSelection()
        {
            int index = listing.SelectedIndex;
            bool selected = active == null && index >= 0 && index < files.Count;
            remove.IsEnabled = rolePicker.IsEnabled = selected;
            if (!selected) return;
            int main = files.FindIndex(f => f.Role == PackageRole.Main);
            for (int i = 0; i < Roles.Length; ++i)
            {
                var command = (ComboBoxItem)rolePicker.Items[i + 1];
                command.IsEnabled = files[index].Role != (PackageRole)i;
                command.Content = i == (int)PackageRole.Main && main >= 0 && main != index
                    ? $"主稿（与 #{main + 1} 交换角色）" : Roles[i];
            }
        }

        private void Changed(int index, string notice = null)
        {
            bool restoreFocus = listing.IsKeyboardFocusWithin;
            ClearResults();
            listing.Items.Clear();
            for (int n = 0; n < files.Count; ++n)
            {
                var item = files[n];
                string name = $"{Roles[(int)item.Role]} #{n + 1}　{Path.GetFileName(item.Path)}";
                var row = new ListBoxItem { Content = new TextBlock { Text = name, TextTrimming = TextTrimming.CharacterEllipsis },
                    ToolTip = item.Path, HorizontalContentAlignment = HorizontalAlignment.Stretch };
                AutomationProperties.SetName(row, name);
                listing.Items.Add(row);
            }
            listing.SelectedIndex = index;
            if (index >= 0)
            {
                listing.ScrollIntoView(listing.SelectedItem);
                if (restoreFocus) ((ListBoxItem)listing.SelectedItem).Focus();
            }
            else if (restoreFocus) mainButton.Focus();
            bool hasMain = files.Any(f => f.Role == PackageRole.Main);
            mainButton.Content = hasMain ? "换主稿" : "＋主稿";
            mainButton.ToolTip = hasMain ? "选择新的主稿替换原主稿。要保留原主稿，请在列表中选择文件并更改角色。" :
                "添加一份已保存的主稿。";
            summary.Text = hasMain ? notice ?? $"已选 {files.Count} 个文件。选中列表中的文件可更改角色。" :
                files.Count == 0 ? (useFiles.IsChecked == true ? "请添加一份主稿，并按下方要求选择附件。" :
                    "请添加一份主稿，可选独立图注、补充材料和回复信。") :
                $"已选 {files.Count} 个文件，缺少主稿。请添加主稿或选中文件后按 Ctrl+1。";
            ShowPreview();
            UpdateActions();
        }

        private void UpdateActions()
        {
            bool idle = active == null;
            toolbar.IsEnabled = listing.IsEnabled = idle;
            UpdateSelection();
            choose.IsEnabled = idle;
            privacy.IsEnabled = idle;
            useMain.IsEnabled = idle;
            useFiles.IsEnabled = idle && requirements != null;
            useTerms.IsEnabled = idle && canCheckTerms;
            filter.IsEnabled = idle && report != null;
            clearFilter.IsEnabled = filter.IsEnabled && filter.Text.Length > 0;
            run.IsEnabled = idle && files.Any(f => f.Role == PackageRole.Main);
            run.Content = report == null ? "开始核对" : "重新核对";
            export.IsEnabled = pending.IsEnabled = idle && report != null;
            close.IsEnabled = idle || !active.IsCancellationRequested;
            close.Content = idle ? "关闭" : "取消";
        }

        internal void ShowResult(PackageResult value)
        {
            reviewedFiles = null;
            report = value;
            ordered = report.OrderedFindings;
            scope.Text = string.IsNullOrWhiteSpace(report.EvidenceSummary) ? Scope : report.EvidenceSummary;
            localHints.IsExpanded = false;
            Display();
            UpdateActions();
        }

        private void ClearResults(bool keepFilters = false)
        {
            reviewedFiles = null;
            report = null;
            ordered = Array.Empty<PackageFinding>();
            scope.Text = Scope;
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
            var shared = new StringBuilder();
            var hints = new StringBuilder();
            int number = 0, count = 0, shown = 0;
            foreach (var row in ordered)
            {
                // Assign before filtering so the same row keeps its reference in both views.
                ++number;
                if (pending.IsChecked == true && row.Level == "Info") continue;
                if (query.Length > 0 && !Matches(row.Title, query) && !Matches(row.Detail, query) && !Matches(row.LocalHint, query))
                    continue;
                ++shown;
                if (shared.Length != 0) shared.AppendLine().AppendLine();
                shared.Append(number).Append("  【").Append(row.Label).Append("】").AppendLine(row.Title).Append(row.Detail);
                if (string.IsNullOrEmpty(row.LocalHint)) continue;
                if (count++ > 0) hints.AppendLine();
                hints.Append(number).Append("  ").Append(row.Title).Append("　").Append(row.LocalHint);
            }
            summary.Text = report.Summary + (shown == ordered.Length ? "" : $"  ·  显示 {shown}/{ordered.Length}");
            ShowLocalHints(hints.ToString(), count);
            string text = shared.ToString();
            findings.Text = text.Length != 0 ? text : query.Length == 0 ?
                "本次核对范围内没有待办项。" : "没有符合筛选条件的项目。请清除筛选或取消“只看待办”。";
            findings.ScrollToHome();
        }

        private static bool Matches(string text, string query) =>
            !string.IsNullOrEmpty(text) && text.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0;

        private void CancelRun()
        {
            if (active == null || active.IsCancellationRequested) return;
            summary.Text = "正在取消核对…";
            active.Cancel();
            UpdateActions();
        }

        private static bool VerifyFiles(PackageReader.FileStamp[] stamps, CancellationToken token)
        {
            foreach (var stamp in stamps)
            {
                token.ThrowIfCancellationRequested();
                if (stamp == null || !stamp.StillCurrent(token)) return false;
            }
            return stamps.All(stamp => stamp.MetadataCurrent(token));
        }

        private static string ChangedFiles(PackageInput[] inputs,
            PackageReader.FileStamp[] before, PackageReader.FileStamp[] after)
        {
            if (before == null || before.Length != inputs.Length) return "";
            var changed = new List<string>();
            for (int i = 0; i < inputs.Length; ++i)
            {
                // Two failed reads give no evidence of a change, or of a match.
                if (before[i] == null ? after[i] == null : before[i].SameVersion(after[i])) continue;
                changed.Add(PackageAudit.RoleName(inputs[i].Role) + " #" + (i + 1));
            }
            if (changed.Count == 0) return "";
            string names = string.Join("、", changed.Take(2));
            return names + (changed.Count > 2 ? " 等 " + changed.Count + " 份" : "");
        }

        internal async Task AuditAsync(string destination, bool pendingOnly = false)
        {
            if (active != null || !files.Any(f => f.Role == PackageRole.Main) ||
                (destination != null && report == null)) return;
            var previous = report;
            var snapshot = files.ToArray();
            SettingsStore target = null;
            if (destination != null)
            {
                try
                {
                    destination = Path.GetFullPath(destination);
                    if (!Path.GetExtension(destination).Equals(".html", StringComparison.OrdinalIgnoreCase) ||
                        snapshot.Any(i => i.Path.Equals(destination, StringComparison.OrdinalIgnoreCase)))
                        throw new InvalidDataException();
                    target = SettingsStore.CaptureExport(destination);
                }
                catch (Exception error) when (!(error is OutOfMemoryException))
                {
                    summary.Text = "无法确认导出位置，请另存为新的 HTML 清单。";
                    return;
                }
            }
            bool checkTerms = useTerms.IsChecked == true, checkFiles = useFiles.IsChecked == true;
            bool checkMain = useMain.IsChecked == true;
            var privacyScope = (PackagePrivacyScope)privacy.SelectedIndex;
            int options = (checkTerms ? 1 : 0) | (checkFiles ? 2 : 0) | (checkMain ? 4 : 0) |
                ((int)privacyScope << 3);
            var before = options == reviewedOptions ? reviewedFiles : null;
            var profile = checkTerms || checkFiles || checkMain ? journal : null;
            bool verify = destination != null && before?.Length == snapshot.Length &&
                previous?.ReadCount == snapshot.Length;
            using (var pendingRun = new CancellationTokenSource())
            {
                active = pendingRun;
                ClearResults(keepFilters: destination != null);
                summary.Text = verify ? "正在逐份复核导出前的文件内容…" : "正在读取已保存的文件并核对各项要求…";
                UpdateActions();
                try
                {
                    // Show the busy state and service a queued cancellation before starting file I/O.
                    await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);
                    pendingRun.Token.ThrowIfCancellationRequested();
                    var token = pendingRun.Token;
                    bool reused = verify && await Task.Run(() => VerifyFiles(before, token), token);
                    token.ThrowIfCancellationRequested();
                    var stamps = reused ? before : new PackageReader.FileStamp[snapshot.Length];
                    var current = reused ? previous : await Task.Run(() => PackageAudit.RunSelected(snapshot, profile,
                        acronymExceptions, checkTerms, checkFiles, token, checkMain, stamps, privacyScope), token);
                    token.ThrowIfCancellationRequested();
                    string changed = reused ? "" : ChangedFiles(snapshot, before, stamps);
                    ShowResult(current);
                    reviewedFiles = stamps;
                    reviewedOptions = options;
                    if (changed.Length != 0)
                    {
                        scope.Text = changed + " 有变化　待确认 " + previous.ReviewCount + " → " + current.ReviewCount +
                            "　未核验 " + previous.UnknownCount + " → " + current.UnknownCount;
                    }
                    if (destination == null) return;
                    // Do not silently export a different revision even if its findings
                    // are identical. Unreadable inputs are fully rechecked every time.
                    if (!reused && (verify || changed.Length != 0 || before == null ||
                        previous.EvidenceSummary != current.EvidenceSummary || previous.ToText() != current.ToText() ||
                        !previous.Findings.Select(r => r.LocalHint).SequenceEqual(current.Findings.Select(r => r.LocalHint))))
                    {
                        pending.IsChecked = false;
                        filter.Clear();
                        Display();
                        summary.Text = "清单已更新，请复核后再导出。";
                        return;
                    }
                    pendingRun.Token.ThrowIfCancellationRequested();
                    string html = pendingOnly ? current.ToPendingHtml() : current.ToHtml();
                    try { target.WriteCheckedExport(new UTF8Encoding(false, true).GetBytes(html)); }
                    catch (IOException)
                    {
                        summary.Text = "目标清单已变化或无法写入，请另存为新文件。";
                        return;
                    }
                    summary.Text = (pendingOnly ? "已导出待办清单。 " : "已导出全部项目。 ") + report.Summary;
                }
                catch (OperationCanceledException) { summary.Text = "核对已取消。"; }
                catch (Exception) { summary.Text = "读取或导出失败，请确认文件可用并重试。"; }
                finally { if (report == null) ClearResults(); active = null; UpdateActions(); }
            }
        }
    }
}
