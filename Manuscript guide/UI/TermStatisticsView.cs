using System;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    // The modal view only receives managed rows. Word and the keyword draft stay with the pane.
    internal sealed class TermStatisticsView : DockPanel
    {
        private readonly TermStatistics.Result result;
        internal readonly TextBox Filter = new TextBox { Padding = new Thickness(8,4,8,4), MaxLength = 64 };
        internal readonly CheckBox Variants = new CheckBox { Content = "仅看大小写变体", Margin = new Thickness(0,12,8,12) };
        internal readonly ListBox Terms = new ListBox { MinHeight = 78 };
        private readonly ComboBox forms = new ComboBox { Padding = new Thickness(8,4,8,4), MaxDropDownHeight = 180 };
        private readonly Button add = new Button { Content = "添加到关键词", Padding = new Thickness(12,4,12,4), IsDefault = true };
        private readonly TextBlock status = new TextBlock { Margin = new Thickness(0,12,0,8), TextWrapping = TextWrapping.Wrap };
        private Window dialog;
        internal string Selected => (forms.SelectedItem as ComboBoxItem)?.Tag as string;

        internal TermStatisticsView(TermStatistics.Result result)
        {
            this.result = result;
            VersionAppearance.Apply(this, add);
            Filter.MinHeight = forms.MinHeight = 32;
            Filter.VerticalContentAlignment = forms.VerticalContentAlignment = VerticalAlignment.Center;
            status.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
            Margin = new Thickness(20,16,20,16);
            void Place(UIElement item, Dock side = Dock.Top) { SetDock(item, side); Children.Add(item); }
            Place(new TextBlock { Text = (result.Selection ? "当前选区" : "正文") + "  ·  " + result.Rows.Length +
                " 组候选词  ·  " + result.Total + " 次", FontSize = 18, FontWeight = FontWeights.SemiBold,
                TextWrapping = TextWrapping.Wrap });
            Place(new TextBlock { Text = (result.Limited ? "已达上限，仅显示部分统计。" : "") +
                "按频次排列，跳过保护区、纯数字和常用词。中文按连接词分段，仅供筛选。", TextWrapping = TextWrapping.Wrap,
                LineHeight = 20, Foreground = ComparisonView.Muted, Margin = new Thickness(0,8,0,16) });
            Place(new TextBlock { Text = "搜索候选词", Margin = new Thickness(0,0,0,4) });
            AutomationProperties.SetName(Filter, "搜索候选词");
            Place(Filter);
            Place(Variants);
            var actions = new WrapPanel { HorizontalAlignment = HorizontalAlignment.Right, Margin = new Thickness(0,16,0,0) };
            var close = new Button { Content = "关闭", Padding = new Thickness(12,4,12,4), Margin = new Thickness(8,0,0,0),
                IsCancel = true };
            actions.Children.Add(add);
            actions.Children.Add(close);
            Place(actions, Dock.Bottom);
            AutomationProperties.SetName(forms, "选择要添加的写法");
            Place(forms, Dock.Bottom);
            Place(status, Dock.Bottom);
            ScrollViewer.SetHorizontalScrollBarVisibility(Terms, ScrollBarVisibility.Disabled);
            AutomationProperties.SetName(Terms, "候选词及出现次数");
            Terms.HorizontalContentAlignment = HorizontalAlignment.Stretch;
            Children.Add(Terms);
            Filter.TextChanged += (s,e) => Refresh();
            Variants.Checked += (s,e) => Refresh();
            Variants.Unchecked += (s,e) => Refresh();
            Terms.SelectionChanged += (s,e) => UpdateForms();
            add.Click += (s,e) => { if (dialog != null && Selected != null) dialog.DialogResult = true; };
            Refresh();
        }

        private void Refresh()
        {
            string query = Filter.Text.Trim();
            Terms.Items.Clear();
            foreach (var row in result.Rows)
            {
                if (Variants.IsChecked == true && row.Forms.Count < 2 ||
                    row.Word.IndexOf(query, StringComparison.OrdinalIgnoreCase) < 0) continue;
                var line = new DockPanel();
                var count = new TextBlock { Text = row.Count + " 次", Margin = new Thickness(8,0,0,0) };
                if (!SystemParameters.HighContrast) count.SetResourceReference(TextBlock.ForegroundProperty, "PaneSecondary");
                SetDock(count, Dock.Right);
                line.Children.Add(count);
                line.Children.Add(new TextBlock { Text = row.Word + (row.Forms.Count > 1 ? "   ·   " + row.Forms.Count + " 种写法" : ""),
                    TextTrimming = TextTrimming.CharacterEllipsis });
                var item = new ListBoxItem { Content = line, Tag = row, HorizontalContentAlignment = HorizontalAlignment.Stretch,
                    ToolTip = row.Word };
                AutomationProperties.SetName(item, row.Word + "，" + row.Count + " 次");
                Terms.Items.Add(item);
                if (Terms.Items.Count == 100) break;
            }
            if (Terms.Items.Count > 0) Terms.SelectedIndex = 0;
            else UpdateForms();
        }

        private void UpdateForms()
        {
            forms.Items.Clear();
            var row = (Terms.SelectedItem as ListBoxItem)?.Tag as TermStatistics.Row;
            if (row != null)
                foreach (string form in row.Ranked.Take(100))
                    forms.Items.Add(new ComboBoxItem { Content = form + "   ·   " + row.Forms[form] + " 次", Tag = form });
            status.Text = row == null ? "未找到候选词，请调整筛选。" :
                (Terms.Items.Count == 100 ? "显示前 100 组，可继续搜索。" : "") +
                (row.Forms.Count > 100 ? "显示最常见的 100 种写法。" : "选择要添加的写法");
            forms.IsEnabled = add.IsEnabled = row != null;
            if (row != null) forms.SelectedIndex = 0;
        }

        internal string Choose(DependencyObject owner)
        {
            var viewport = new ScrollViewer { Content = this, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
            viewport.SizeChanged += (s,e) => Height = Math.Max(456, viewport.ActualHeight - Margin.Top - Margin.Bottom);
            var work = SystemParameters.WorkArea;
            dialog = new Window { Title = "术语统计", Width = Math.Min(460, work.Width), Height = Math.Min(590, work.Height),
                MinWidth = Math.Min(310, work.Width), MinHeight = Math.Min(300, work.Height),
                WindowStartupLocation = WindowStartupLocation.CenterOwner, Content = viewport, ShowInTaskbar = false,
                UseLayoutRounding = true };
            VersionAppearance.Surface(dialog);
            if (PresentationSource.FromDependencyObject(owner) is HwndSource host)
                new WindowInteropHelper(dialog).Owner = host.Handle;
            dialog.Loaded += (s,e) => Filter.Focus();
            return dialog.ShowDialog() == true ? Selected : null;
        }
    }
}
