using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Manuscript_guide.Services;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    internal sealed partial class PackageAuditDialog : DockPanel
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

        private static Button Action(string label) => new Button { Content = label, MinWidth = 66,
            Padding = new Thickness(10, 5, 10, 5), Margin = new Thickness(0, 0, 6, 2) };

        private static TextBlock Text(string value) => new TextBlock { Text = value, TextWrapping = TextWrapping.Wrap };
    }
}
