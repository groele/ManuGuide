using System;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    // The dialog can write a snapshot explicitly. Only the pane may commit a new journal.
    internal sealed class JournalRevisionDialog : DockPanel
    {
        private readonly PluginSettings settings;
        private readonly JournalStandard current;
        private readonly JournalRevisionHistory history;
        private readonly ComboBox versions = new ComboBox { MinHeight = 29, Padding = new Thickness(6, 4, 4, 4) };
        private readonly Button save = ActionButton("保留当前版本");
        private readonly Button accept = ActionButton("导入副本");
        private readonly Button cancel = ActionButton("取消");
        private readonly TextBlock heading = Label("", true);
        private readonly TextBlock summary = Label("");
        private readonly TextBlock status = Label("");
        private readonly TabControl tabs = new TabControl { Margin = new Thickness(0, 10, 0, 6) };
        private readonly TextBox details, incoming;
        internal JournalStandard Candidate { get; private set; }

        private static Button ActionButton(string text) => new Button
        {
            Content = text, MinWidth = 76, Padding = new Thickness(10, 5, 10, 5), Margin = new Thickness(6, 0, 0, 0)
        };

        private static TextBlock Label(string text, bool strong = false) => new TextBlock
        {
            Text = text, TextWrapping = TextWrapping.Wrap, Margin = new Thickness(0, 4, 0, 3),
            FontWeight = strong ? FontWeights.SemiBold : FontWeights.Normal
        };

        private TextBox AddTab(string title, string content)
        {
            var field = new TextBox
            {
                Text = content, IsReadOnly = true, TextWrapping = TextWrapping.Wrap, BorderThickness = new Thickness(0),
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                Padding = new Thickness(8), AcceptsReturn = true
            };
            AutomationProperties.SetName(field, title);
            tabs.Items.Add(new TabItem { Header = title, Content = field, Padding = new Thickness(9, 5, 9, 5) });
            return field;
        }

        private void Place(UIElement item, Dock dock)
        {
            SetDock(item, dock);
            Children.Add(item);
        }

        internal JournalRevisionDialog(PluginSettings settings, JournalStandard current, JournalStandard external,
            string historyRoot = null)
        {
            VersionAppearance.Apply(this, accept);
            this.settings = settings;
            this.current = current;
            Margin = new Thickness(16, 10, 16, 14);
            var actions = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                Margin = new Thickness(0, 8, 0, 0) };
            cancel.IsCancel = true;
            accept.IsEnabled = false;
            actions.Children.Add(accept);
            actions.Children.Add(cancel);
            Place(actions, Dock.Bottom);
            Place(Label("仅添加未启用的期刊副本。原方案和稿件保持不变，手工和脚本修复均需重新授权。"), Dock.Bottom);
            Place(status, Dock.Bottom);
            Place(Label(current == null ? "对照方案　空白方案" : "对照方案　" + current.Name + "（已保存内容）"), Dock.Top);
            if (external == null)
            {
                history = new JournalRevisionHistory(current.Id, historyRoot);
                var bar = new DockPanel { Margin = new Thickness(0, 5, 0, 6) };
                SetDock(save, Dock.Right);
                bar.Children.Add(save);
                AutomationProperties.SetName(versions, "选择本机保留的版本");
                bar.Children.Add(versions);
                Place(bar, Dock.Top);
                accept.Content = "恢复为副本";
                save.ToolTip = "保留当前已保存的规则、版式和脚本，清除修复权限。";
                versions.SelectionChanged += (sender, args) => SelectRecord();
                save.Click += (sender, args) => SaveSnapshot();
            }
            Place(heading, Dock.Top);
            Place(summary, Dock.Top);
            details = AddTab("差异", "");
            AddTab("原脚本", current?.RuleScript ?? "");
            incoming = AddTab("副本脚本", "");
            Children.Add(tabs);
            if (history == null) Display(external);
            else RefreshVersions();
        }

        private void Display(JournalStandard source)
        {
            var preview = new JournalRevision(settings, current, source);
            Candidate = preview.Candidate;
            heading.Text = "副本名称　" + Candidate.Name;
            summary.Text = preview.Summary;
            details.Text = preview.Details;
            incoming.Text = Candidate.RuleScript;
            tabs.SelectedIndex = 0;
            details.ScrollToHome();
            incoming.ScrollToHome();
            accept.IsEnabled = true;
        }

        private void ClearPreview(string message)
        {
            Candidate = null;
            accept.IsEnabled = false;
            heading.Text = message;
            summary.Text = incoming.Text = details.Text = "";
            tabs.SelectedIndex = 0;
        }

        private void SelectRecord()
        {
            if (!(versions.SelectedItem is JournalRevisionHistory.Record record))
            {
                ClearPreview("还没有保留版本。点击“保留当前版本”后，日后可在这里查看差异。");
                return;
            }
            try { Display(history.Read(record)); }
            catch (Exception ex) { ClearPreview("无法恢复该版本。请查看下方说明。"); details.Text = ex.Message; }
        }

        private void RefreshVersions(string select = null)
        {
            var records = history.List();
            versions.ItemsSource = records;
            versions.SelectedItem = records.FirstOrDefault(r => r.FileName == select) ?? records.FirstOrDefault();
            versions.IsEnabled = records.Count != 0;
            if (records.Count == 0) SelectRecord();
            status.Text = $"本机保留 {records.Count} 个版本，删除期刊后版本文件仍保留。";
            status.ToolTip = history.Folder;
            if (!tabs.Items.OfType<TabItem>().Any(tab => Equals(tab.Header, "位置")))
                AddTab("位置", "版本只保存在本机。可从下列目录复制或备份 JSON 文件，也可通过“导入”读取其他方案的版本。\n\n" +
                    history.Folder);
        }

        internal void SaveSnapshot()
        {
            try { RefreshVersions(history.Save(current)); }
            catch (Exception ex) { status.Text = "无法保留或读取本机版本。" + ex.Message; }
        }

        internal static JournalStandard Show(DependencyObject owner, PluginSettings settings,
            JournalStandard current, JournalStandard external = null)
        {
            var form = new JournalRevisionDialog(settings, current, external);
            var dialog = new Window
            {
                Title = external == null ? "期刊规范 · 本机版本" : "期刊规范 · 导入预览",
                Width = Math.Min(640, Math.Max(358, SystemParameters.WorkArea.Width - 32)),
                Height = Math.Min(560, Math.Max(410, SystemParameters.WorkArea.Height - 42)),
                MinWidth = 358, MinHeight = 410, WindowStartupLocation = WindowStartupLocation.CenterOwner,
                FontFamily = new FontFamily("Segoe UI, Microsoft YaHei UI"), FontSize = 13, Content = form,
                Background = SystemColors.WindowBrush, Foreground = SystemColors.WindowTextBrush,
                ShowInTaskbar = false, UseLayoutRounding = true
            };
            VersionAppearance.Surface(dialog);
            if (PresentationSource.FromDependencyObject(owner) is HwndSource host)
                new WindowInteropHelper(dialog).Owner = host.Handle;
            form.accept.Click += (sender, args) =>
            {
                if (form.Candidate != null) dialog.DialogResult = true;
            };
            dialog.ContentRendered += (sender, args) => form.details.Focus();
            return dialog.ShowDialog() == true ? form.Candidate : null;
        }
    }
}
