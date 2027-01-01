using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    internal sealed partial class ComparisonView : DockPanel
    {
        private readonly ManuscriptComparison model;

        internal readonly ListBox Body;

        internal readonly CheckBox Filter;

        internal readonly Button Next, Previous, Swap, Find, FindNext, FindPrevious;

        internal readonly Button CopyLeft, CopyRight, SaveLeft, SaveRight, RestoreLeft, RestoreRight;

        private readonly RestoreParagraphAction restoreParagraph;

        internal readonly TextBox Query;

        internal readonly TextBlock MatchCount;

        internal Task SearchPending { get; private set; } = Task.CompletedTask;

        internal ComparisonHit CurrentHit { get; private set; }

        private readonly DockPanel searchBar;

        private readonly Grid headers;

        private readonly TextBlock leftCaption, rightCaption;

        private readonly TextBlock position, metrics;

        private readonly TextBlock selectionStatus;

        private readonly string scope;

        private readonly string original, comparison;

        private readonly int inserted, deleted;

        private CancellationTokenSource pending;

        private CancellationTokenSource saving;

        private ComparisonSearch matches;

        private bool reversed;

        private int index, hitIndex;

        // One binding per realized pair. No visual-row enumeration, even for long drafts.
        private static readonly DependencyProperty MarkerProperty = DependencyProperty.Register(
            "Marker", typeof(ComparisonMarker), typeof(ComparisonView));

        // Diff colors have distinct semantic roles. Cache both theme variants, never a theme decision.
        private static readonly Dictionary<string, Brush> Colors = new Dictionary<string, Brush>();

        internal static Brush Shade(string light, string dark, Brush alternative)
        {
            if (SystemParameters.HighContrast) return alternative;
            string hex = FluentPalette.Dark ? dark : light;
            lock (Colors)
            {
                if (Colors.TryGetValue(hex, out var cached)) return cached;
                var brush = new SolidColorBrush((Color)ColorConverter.ConvertFromString(hex));
                brush.Freeze();
                Colors.Add(hex, brush);
                return brush;
            }
        }

        internal static Brush Ink => Shade("#242424", "#F5F5F5", SystemColors.WindowTextBrush);

        internal static Brush Muted => Shade("#525252", "#C7C7C7", SystemColors.WindowTextBrush);

        internal static Brush Rule => Shade("#E0E0E0", "#454545", SystemColors.WindowTextBrush);

        internal static Brush Accent => Shade("#0F6CBD", "#75B6E7", SystemColors.HighlightBrush);

        private static Brush Bar => Shade("#F5F5F5", FluentPalette.Current == WordTheme.DarkGray ? "#404040" : "#292929", SystemColors.WindowBrush);

        internal static Brush Paper => Shade("#FFFFFF", FluentPalette.Current == WordTheme.DarkGray ? "#363636" : "#202020", SystemColors.WindowBrush);

        internal static void Announce(TextBlock message, string text)
        {
            message.Text = text;
            if (message.IsVisible && AutomationPeer.ListenerExists(AutomationEvents.LiveRegionChanged))
                UIElementAutomationPeer.CreatePeerForElement(message)?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);
        }

        private readonly string subject;

        internal ComparisonView(ManuscriptComparison model, string left, string right, string category = null,
            RestoreParagraphAction restoreParagraph = null)
        {
            this.model = model;
            this.restoreParagraph = restoreParagraph;
            subject = category ?? "正文";
            original = left;
            comparison = right;
            var bar = new DockPanel { Margin = new Thickness(16, 12, 16, 12) };
            var commands = new StackPanel { Orientation = Orientation.Horizontal };
            Find = Command("查找", $"查找两侧{subject}  Ctrl+F", OpenFind);
            Swap = Command("交换左右", "交换标题和段号，按新方向显示增删", SwapSides);
            Previous = Command("上一处", "上一处改动  Shift+F7", () => Jump(-1));
            Next = Command("下一处", "下一处改动  F7", () => Jump(1));
            Previous.IsEnabled = Next.IsEnabled = model.Changes.Count > 1;
            Find.IsEnabled = Swap.IsEnabled = model.Rows.Count != 0;
            VersionAppearance.Apply(this, Next);
            commands.Children.Add(Find);
            commands.Children.Add(Swap);
            Previous.Margin = new Thickness(16,0,0,0);
            commands.Children.Add(Previous);
            commands.Children.Add(Next);
            Filter = new CheckBox { Content = "只看改动", IsEnabled = model.Changes.Count > 0,
                ToolTip = "隐藏未改段落，查找范围也会同步缩小", VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(16,0,0,0) };
            if (category == null) commands.Children.Add(Filter);
            SetDock(commands, Dock.Right);
            bar.Children.Add(commands);
            position = new TextBlock { VerticalAlignment = VerticalAlignment.Center, FontSize = 14,
                FontWeight = FontWeights.SemiBold, Foreground = Ink, TextTrimming = TextTrimming.CharacterEllipsis };
            metrics = new TextBlock { Foreground = Muted, Margin = new Thickness(16,0,0,0),
                VerticalAlignment = VerticalAlignment.Center, Visibility = Visibility.Collapsed };
            var info = new DockPanel { LastChildFill = true };
            SetDock(metrics, Dock.Right);
            info.Children.Add(metrics);
            info.Children.Add(position);
            foreach (var row in model.Changes)
            {
                if (row.Left == null) inserted++;
                if (row.Right == null) deleted++;
            }
            SizeChanged += (s,e) => metrics.Visibility = category == null && e.NewSize.Width >= 880 && model.Changes.Count != 0 ?
                Visibility.Visible : Visibility.Collapsed;
            bar.Children.Add(info);
            Add(bar, Dock.Top);

            searchBar = new DockPanel { Margin = new Thickness(16, 0, 16, 12), Visibility = Visibility.Collapsed };
            Query = new TextBox { MaxLength = 128, MinHeight = 32, Padding = new Thickness(8,4,8,4),
                VerticalContentAlignment = VerticalAlignment.Center, ToolTip = "同时查找两侧可见段落，不区分大小写。Enter 下一个，Shift+Enter 上一个。" };
            AutomationProperties.SetName(Query, "查找两侧" + subject);
            AutomationProperties.SetAutomationId(Query, "ComparisonQuery");
            MatchCount = new TextBlock { Foreground = Muted, Margin = new Thickness(8,0,4,0), VerticalAlignment = VerticalAlignment.Center };
            AutomationProperties.SetLiveSetting(MatchCount, AutomationLiveSetting.Polite);
            FindPrevious = Command("上一个", "上一个匹配  Shift+F3", () => MoveMatch(-1));
            FindNext = Command("下一个", "下一个匹配  F3", () => MoveMatch(1));
            var dismiss = Command("关闭查找", "关闭查找  Esc", () => CloseFind());
            foreach (var action in new UIElement[] { dismiss, FindNext, FindPrevious, MatchCount })
            {
                SetDock(action, Dock.Right);
                searchBar.Children.Add(action);
            }
            searchBar.Children.Add(new Label { Content = "查找" + subject, Target = Query,
                Foreground = Ink, VerticalAlignment = VerticalAlignment.Center, Padding = new Thickness(0,2,10,2) });
            searchBar.Children.Add(Query);
            Add(searchBar, Dock.Top);
            Query.TextChanged += (s, e) => RunSearch(null, true);

            headers = Columns();
            headers.Margin = new Thickness(3, 0, SystemParameters.VerticalScrollBarWidth, 0);
            if (category == null && model.Complete && model.Rows.Count > 0)
            {
                CopyLeft = ParagraphCommand(true, false);
                CopyRight = ParagraphCommand(false, false);
                SaveLeft = ParagraphCommand(true, true);
                SaveRight = ParagraphCommand(false, true);
                if (restoreParagraph != null)
                {
                    RestoreLeft = RestoreCommand(true);
                    RestoreRight = RestoreCommand(false);
                }
            }
            leftCaption = Caption(headers, 0, CopyLeft, SaveLeft, RestoreLeft);
            rightCaption = Caption(headers, 1, CopyRight, SaveRight, RestoreRight);
            UpdateHeaders();
            Add(new Border { Child = headers, Background = Bar, BorderBrush = Rule,
                BorderThickness = new Thickness(0,1,0,1) }, Dock.Top);
            scope = category != null ? category + "变化按正文段号排列，不含页眉、页脚和批注。" : model.Complete ?
                (RestoreLeft == null ? "按接受修订后的正文对齐。复制和另存仅取所选段落的纯文本。" :
                    "恢复仅替换 Word 已选文字。先预览，再创建恢复点。") + model.Layout.Warning :
                "未完成对齐。可另存副本后使用 Word 的“比较”查看。";
            var footer = new DockPanel { Margin = new Thickness(16, 8, 16, 8) };
            var keys = new TextBlock { Text = "Ctrl+F  查找      F7  下一处      Shift+F7  上一处", Foreground = Muted,
                FontSize = 12, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(16,0,0,0) };
            SetDock(keys, Dock.Right);
            footer.Children.Add(keys);
            selectionStatus = new TextBlock { Text = scope, Foreground = Muted, FontSize = 12,
                TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center };
            AutomationProperties.SetLiveSetting(selectionStatus, AutomationLiveSetting.Polite);
            footer.Children.Add(selectionStatus);
            Add(new Border { Child = footer, BorderThickness = new Thickness(0,1,0,0), BorderBrush = Rule }, Dock.Bottom);
            Body = new ListBox { BorderThickness = new Thickness(0), Background = Paper,
                HorizontalContentAlignment = HorizontalAlignment.Stretch, Padding = new Thickness(0) };
            AutomationProperties.SetName(Body, $"两个版本的{subject}，左右同步滚动");
            ScrollViewer.SetHorizontalScrollBarVisibility(Body, ScrollBarVisibility.Disabled);
            ScrollViewer.SetVerticalScrollBarVisibility(Body, ScrollBarVisibility.Visible);
            ScrollViewer.SetCanContentScroll(Body, true);
            VirtualizingPanel.SetIsVirtualizing(Body, true);
            VirtualizingPanel.SetVirtualizationMode(Body, VirtualizationMode.Recycling);
            VirtualizingPanel.SetScrollUnit(Body, ScrollUnit.Pixel);
            var cell = new FrameworkElementFactory(typeof(ComparisonCells));
            cell.SetBinding(ComparisonCells.RowProperty, new Binding());
            cell.SetBinding(ComparisonCells.MarkerProperty, new Binding { Source = this, Path = new PropertyPath(MarkerProperty) });
            Body.ItemTemplate = new DataTemplate { VisualTree = cell };
            // A narrow focus line keeps inline edit colors legible while navigating.
            var container = new Style(typeof(ListBoxItem));
            var template = new ControlTemplate(typeof(ListBoxItem));
            var outline = new FrameworkElementFactory(typeof(Border));
            outline.SetValue(Border.BorderThicknessProperty, new Thickness(3,0,0,0));
            outline.SetBinding(Border.BorderBrushProperty, new Binding("BorderBrush") { RelativeSource = RelativeSource.TemplatedParent });
            outline.AppendChild(new FrameworkElementFactory(typeof(ContentPresenter)));
            template.VisualTree = outline;
            container.Setters.Add(new Setter(Control.TemplateProperty, template));
            container.Setters.Add(new Setter(Control.BorderBrushProperty, Brushes.Transparent));
            var selected = new Trigger { Property = ListBoxItem.IsSelectedProperty, Value = true };
            selected.Setters.Add(new Setter(Control.BorderBrushProperty, Accent));
            container.Triggers.Add(selected);
            Body.ItemContainerStyle = container;
            if (model.Rows.Count > 0)
            {
                Children.Add(Body);
                Body.ItemsSource = model.Rows;
                Body.SelectionChanged += (s, e) =>
                {
                    UpdateParagraphActions();
                    if (Body.SelectedItem is ComparisonRow row && row.Changed)
                    {
                        index = model.IndexOf(row);
                        UpdateCount();
                    }
                };
                Filter.Checked += (s, e) => ApplyFilter();
                Filter.Unchecked += (s, e) => ApplyFilter();
            }
            else Children.Add(new TextBox { Text = model.Summary, TextWrapping = TextWrapping.Wrap,
                IsReadOnly = true, IsReadOnlyCaretVisible = true, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                BorderThickness = new Thickness(0), Padding = new Thickness(16), Foreground = Ink });
            UpdateCount();
            UpdateParagraphActions();
            Loaded += (s, e) => { if (Body.SelectedItem == null) { Body.Focus(); Jump(0); } };
            Unloaded += (s, e) => { pending?.Cancel(); saving?.Cancel(); };
            PreviewKeyDown += (s, e) => e.Handled = HandleKey(e.Key, Keyboard.Modifiers);
        }

        private void Add(UIElement element, Dock side) { SetDock(element, side); Children.Add(element); }
    }
}
