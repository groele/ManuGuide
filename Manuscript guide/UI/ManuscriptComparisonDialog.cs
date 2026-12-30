using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Input;
using System.Windows.Media;
using Manuscript_guide.Services;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
    // All resources live on the dialog tree. Do not change Word's application resources.
    internal static class VersionAppearance
    {
        internal static void Surface(FrameworkElement host)
        {
            FluentPalette.RefreshWord();
            FluentPalette.Apply(host);
            host.UseLayoutRounding = true;
            TextOptions.SetTextFormattingMode(host, TextFormattingMode.Display);
            TextElement.SetFontFamily(host, new FontFamily("Segoe UI Variable Text, Segoe UI, Microsoft YaHei UI"));
            TextElement.SetFontSize(host, 14);
            host.SetResourceReference(TextElement.ForegroundProperty, "PaneText");
            if (host is Panel) host.SetResourceReference(Panel.BackgroundProperty, "PaneSurface");
            else if (host is Control) host.SetResourceReference(Control.BackgroundProperty, "PaneSurface");
            else if (host is Border) host.SetResourceReference(Border.BackgroundProperty, "PaneSurface");
        }

        internal static void Apply(FrameworkElement host, Button primary = null)
        {
            FluentFields.Attach(host);
            Surface(host);
            // System themes own selection, keyboard focus and disabled colors in high contrast.
            if (SystemParameters.HighContrast) return;
            host.Resources[typeof(Button)] = ActionStyle(false);
            if (primary != null) primary.Style = ActionStyle(true);
            host.Resources[typeof(TextBox)] = TextField();
            var label = new Style(typeof(Label));
            label.Setters.Add(BrushSetter(Control.ForegroundProperty, "PaneText"));
            host.Resources[typeof(Label)] = label;
            var list = new Style(typeof(ListBox));
            list.Setters.Add(BrushSetter(Control.ForegroundProperty, "PaneText"));
            list.Setters.Add(BrushSetter(Control.BackgroundProperty, "PaneField"));
            list.Setters.Add(BrushSetter(Control.BorderBrushProperty, "PaneLine"));
            list.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(1)));
            list.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(4)));
            host.Resources[typeof(ListBox)] = list;
            host.Resources[typeof(ListBoxItem)] = ListRow();
        }

        private static Setter BrushSetter(DependencyProperty property, string key) =>
            new Setter(property, new DynamicResourceExtension(key));

        private static void State(Style style, DependencyProperty property, bool value, params Setter[] setters)
        {
            var trigger = new Trigger { Property = property, Value = value };
            foreach (var setter in setters) trigger.Setters.Add(setter);
            style.Triggers.Add(trigger);
        }

        private static FrameworkElementFactory Frame()
        {
            var frame = new FrameworkElementFactory(typeof(Border));
            frame.SetValue(Border.CornerRadiusProperty, new CornerRadius(4));
            frame.SetValue(UIElement.SnapsToDevicePixelsProperty, true);
            foreach (var property in new[] { Border.BackgroundProperty, Border.BorderBrushProperty, Border.BorderThicknessProperty })
                frame.SetBinding(property, new Binding(property.Name) { RelativeSource = RelativeSource.TemplatedParent });
            return frame;
        }

        // Painting focus above the frame keeps the toolbar and text caret stationary.
        private static ControlTemplate FocusTemplate(Type type, FrameworkElementFactory frame, bool underline)
        {
            var root = new FrameworkElementFactory(typeof(Grid));
            root.AppendChild(frame);
            var focus = new FrameworkElementFactory(typeof(Border), "FocusRing");
            focus.SetValue(UIElement.IsHitTestVisibleProperty, false);
            focus.SetValue(UIElement.VisibilityProperty, Visibility.Hidden);
            focus.SetValue(Border.CornerRadiusProperty, new CornerRadius(4));
            focus.SetValue(Border.BorderThicknessProperty, underline ? new Thickness(0, 0, 0, 2) : new Thickness(2));
            focus.SetResourceReference(Border.BorderBrushProperty, underline ? "PaneAccent" : "PaneFocus");
            root.AppendChild(focus);
            var template = new ControlTemplate(type) { VisualTree = root };
            var active = new Trigger { Property = UIElement.IsKeyboardFocusWithinProperty, Value = true };
            active.Setters.Add(new Setter(UIElement.VisibilityProperty, Visibility.Visible, "FocusRing"));
            template.Triggers.Add(active);
            return template;
        }

        private static Style ActionStyle(bool primary)
        {
            var frame = Frame();
            frame.SetBinding(Border.PaddingProperty, new Binding("Padding") { RelativeSource = RelativeSource.TemplatedParent });
            var content = new FrameworkElementFactory(typeof(ContentPresenter));
            content.SetValue(ContentPresenter.RecognizesAccessKeyProperty, true);
            content.SetValue(FrameworkElement.HorizontalAlignmentProperty, HorizontalAlignment.Center);
            content.SetValue(FrameworkElement.VerticalAlignmentProperty, VerticalAlignment.Center);
            frame.AppendChild(content);
            var style = new Style(typeof(Button));
            style.Setters.Add(new Setter(Control.TemplateProperty, FocusTemplate(typeof(Button), frame, false)));
            style.Setters.Add(new Setter(FrameworkElement.MinHeightProperty, 32d));
            style.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(12,4,12,4)));
            style.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(1)));
            style.Setters.Add(new Setter(Control.FontWeightProperty, primary ? FontWeights.SemiBold : FontWeights.Normal));
            style.Setters.Add(BrushSetter(Control.BorderBrushProperty, primary ? "PanePrimary" : "PaneOutline"));
            style.Setters.Add(BrushSetter(Control.BackgroundProperty, primary ? "PanePrimary" : "PaneField"));
            style.Setters.Add(BrushSetter(Control.ForegroundProperty, primary ? "PaneOnAccent" : "PaneText"));
            State(style, UIElement.IsMouseOverProperty, true,
                BrushSetter(Control.BackgroundProperty, primary ? "PanePrimaryHover" : "PaneHover"));
            State(style, Button.IsPressedProperty, true,
                BrushSetter(Control.BackgroundProperty, primary ? "PanePrimaryPressed" : "PanePressed"));
            State(style, UIElement.IsEnabledProperty, false, BrushSetter(Control.BackgroundProperty, "PaneQuiet"),
                BrushSetter(Control.BorderBrushProperty, "PaneLine"), BrushSetter(Control.ForegroundProperty, "PaneDisabled"));
            return style;
        }

        private static Style TextField()
        {
            var frame = Frame();
            var content = new FrameworkElementFactory(typeof(ScrollViewer), "PART_ContentHost");
            content.SetValue(UIElement.FocusableProperty, false);
            frame.AppendChild(content);
            var style = new Style(typeof(TextBox));
            style.Setters.Add(new Setter(Control.TemplateProperty, FocusTemplate(typeof(TextBox), frame, true)));
            style.Setters.Add(new Setter(FrameworkElement.MinHeightProperty, 32d));
            style.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(1)));
            style.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(8,4,8,4)));
            style.Setters.Add(BrushSetter(Control.BackgroundProperty, "PaneField"));
            style.Setters.Add(BrushSetter(Control.ForegroundProperty, "PaneText"));
            style.Setters.Add(BrushSetter(TextBox.CaretBrushProperty, "PaneText"));
            style.Setters.Add(BrushSetter(Control.BorderBrushProperty, "PaneOutline"));
            State(style, UIElement.IsMouseOverProperty, true, BrushSetter(Control.BorderBrushProperty, "PaneSecondary"));
            State(style, UIElement.IsEnabledProperty, false, BrushSetter(Control.BackgroundProperty, "PaneQuiet"),
                BrushSetter(Control.ForegroundProperty, "PaneDisabled"));
            return style;
        }

        internal static Style ComparisonTabs()
        {
            if (SystemParameters.HighContrast) return null;
            var frame = Frame();
            frame.SetValue(Border.CornerRadiusProperty, new CornerRadius(0));
            frame.SetValue(Border.PaddingProperty, new Thickness(18, 9, 18, 7));
            var header = new FrameworkElementFactory(typeof(ContentPresenter));
            header.SetValue(ContentPresenter.ContentSourceProperty, "Header");
            frame.AppendChild(header);
            var style = new Style(typeof(TabItem));
            style.Setters.Add(new Setter(Control.TemplateProperty, FocusTemplate(typeof(TabItem), frame, false)));
            style.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0, 0, 0, 2)));
            style.Setters.Add(new Setter(Control.BackgroundProperty, Brushes.Transparent));
            style.Setters.Add(new Setter(Control.BorderBrushProperty, Brushes.Transparent));
            style.Setters.Add(BrushSetter(Control.ForegroundProperty, "PaneText"));
            State(style, UIElement.IsMouseOverProperty, true, BrushSetter(Control.BackgroundProperty, "PaneHover"));
            State(style, TabItem.IsSelectedProperty, true, BrushSetter(Control.ForegroundProperty, "PaneAccent"),
                BrushSetter(Control.BorderBrushProperty, "PaneAccent"), new Setter(Control.FontWeightProperty, FontWeights.SemiBold));
            return style;
        }

        private static Style ListRow()
        {
            var frame = Frame();
            frame.SetValue(Border.PaddingProperty, new Thickness(8,8,8,8));
            frame.AppendChild(new FrameworkElementFactory(typeof(ContentPresenter)));
            var style = new Style(typeof(ListBoxItem));
            style.Setters.Add(new Setter(Control.TemplateProperty, new ControlTemplate(typeof(ListBoxItem)) { VisualTree = frame }));
            style.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(3,0,0,0)));
            style.Setters.Add(new Setter(Control.BackgroundProperty, Brushes.Transparent));
            style.Setters.Add(new Setter(Control.BorderBrushProperty, Brushes.Transparent));
            style.Setters.Add(BrushSetter(Control.ForegroundProperty, "PaneText"));
            State(style, UIElement.IsMouseOverProperty, true, BrushSetter(Control.BackgroundProperty, "PaneHover"));
            State(style, ListBoxItem.IsSelectedProperty, true, BrushSetter(Control.BackgroundProperty, "PaneSelection"),
                BrushSetter(Control.BorderBrushProperty, "PaneAccent"));
            State(style, UIElement.IsKeyboardFocusedProperty, true, BrushSetter(Control.BorderBrushProperty, "PaneFocus"));
            return style;
        }
    }

    internal sealed class ManuscriptComparisonDialog : Window
    {
        internal ManuscriptComparisonDialog(ManuscriptComparison comparison, string left, string right,
            RestoreParagraphAction restoreParagraph = null)
        {
            VersionAppearance.Surface(this);
            Title = "并排比较稿件";
            WindowStartupLocation = WindowStartupLocation.CenterOwner;
            ShowInTaskbar = false;
            MinWidth = Math.Min(640, SystemParameters.WorkArea.Width);
            MinHeight = Math.Min(390, SystemParameters.WorkArea.Height);
            Width = Math.Min(1100, SystemParameters.WorkArea.Width * .94);
            Height = Math.Min(760, SystemParameters.WorkArea.Height * .90);
            var view = new ComparisonView(comparison, left, right, restoreParagraph: restoreParagraph);
            var layout = comparison.Layout;
            var tabs = new TabControl { Background = ComparisonView.Paper, BorderThickness = new Thickness(0) };
            void Changes(string label, List<ComparisonRow> rows)
            {
                if (rows.Count == 0) return;
                tabs.Items.Add(new TabItem
                {
                    Header = $"{label} ({rows.Count})",
                    Content = new ComparisonView(new ManuscriptComparison(label, rows), left, right, label)
                });
            }
            if (layout.Formats.Count != 0 || layout.Pictures.Count != 0)
            {
                tabs.ItemContainerStyle = VersionAppearance.ComparisonTabs();
                tabs.Items.Add(new TabItem { Header = $"正文 ({comparison.Changes.Count})", Content = view });
                Changes("格式", layout.Formats);
                Changes("图片", layout.Pictures);
                tabs.SelectedIndex = comparison.Changes.Count == 0 ? 1 : 0;
                Content = tabs;
            }
            else Content = view;
            PreviewKeyDown += (s, e) =>
            {
                if (e.Key != Key.Escape) return;
                e.Handled = true;
                var active = (tabs.SelectedItem as TabItem)?.Content as ComparisonView ?? view;
                if (!active.CloseFind()) Close();
            };
        }
    }

    internal sealed class ComparisonMarker
    {
        internal bool Reversed;
        internal ComparisonHit Hit;
    }

    internal sealed class ComparisonView : DockPanel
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

        internal bool HandleKey(Key key, ModifierKeys modifiers)
        {
            if (key == Key.F && modifiers == ModifierKeys.Control && Find.IsEnabled) { OpenFind(); return true; }
            if (key == Key.Escape) return CloseFind();
            bool backwards = modifiers.HasFlag(ModifierKeys.Shift);
            if (key == Key.F7) { Jump(backwards ? -1 : 1); return true; }
            if (searchBar.Visibility == Visibility.Visible && (key == Key.F3 || key == Key.Enter && Query.IsKeyboardFocused))
            {
                MoveMatch(backwards ? -1 : 1);
                return true;
            }
            return false;
        }

        private void Add(UIElement element, Dock side) { SetDock(element, side); Children.Add(element); }

        private static Button Command(string label, string tip, Action action)
        {
            var button = new Button { Content = label, MinWidth = 58, Padding = new Thickness(12,4,12,4),
                Margin = new Thickness(8,0,0,0), ToolTip = tip };
            button.Click += (s,e) => action();
            return button;
        }

        private void OpenFind()
        {
            if (searchBar.Visibility != Visibility.Visible)
            {
                searchBar.Visibility = Visibility.Visible;
                RunSearch(null, false);
            }
            Query.Focus();
            Query.SelectAll();
        }

        internal bool CloseFind()
        {
            if (searchBar.Visibility != Visibility.Visible) return false;
            searchBar.Visibility = Visibility.Collapsed;
            Query.Clear();
            Body.Focus();
            return true;
        }

        private void ApplyFilter()
        {
            var selected = Body.SelectedItem as ComparisonRow;
            bool changesOnly = Filter.IsChecked == true;
            Body.ItemsSource = changesOnly ? model.Changes : model.Rows;
            if (selected != null && (!changesOnly || selected.Changed)) SelectRow(selected);
            else Jump(0);
            if (searchBar.Visibility == Visibility.Visible) RunSearch(CurrentHit, false);
        }

        private void UpdateHeaders()
        {
            void Title(TextBlock caption, string label, string text)
            {
                caption.Inlines.Clear();
                caption.ToolTip = text;
                caption.Inlines.Add(new Run(label + "    ") { FontWeight = FontWeights.SemiBold, Foreground = Muted });
                caption.Inlines.Add(new Run(text));
            }
            Title(leftCaption, "原稿", reversed ? comparison : original);
            Title(rightCaption, "对照稿", reversed ? original : comparison);
            metrics.Text = $"改写 {model.Changes.Count - inserted - deleted}    新增 {(reversed ? deleted : inserted)}    删除 {(reversed ? inserted : deleted)}";
            position.ToolTip = metrics.Text;
        }

        private void SwapSides()
        {
            reversed = !reversed;
            UpdateHeaders();
            UpdateParagraphActions();
            if (searchBar.Visibility == Visibility.Visible) RunSearch(CurrentHit, false);
            else Mark(null);
        }

        private void RunSearch(ComparisonHit previous, bool delay)
        {
            pending?.Cancel();
            matches = null;
            FindPrevious.IsEnabled = FindNext.IsEnabled = false;
            Mark(null);
            string query = Query.Text;
            if (query.Length == 0)
            {
                MatchCount.Text = Filter.IsChecked == true ? "改动段落" : "两侧" + subject;
                return;
            }
            MatchCount.Text = "查找中…";
            var rows = Filter.IsChecked == true ? model.Changes : model.Rows;
            SearchPending = SearchAsync(query, rows, reversed, previous, delay);
        }

        private async Task SearchAsync(string query, IReadOnlyList<ComparisonRow> rows, bool flip, ComparisonHit previous, bool delay)
        {
            using (var source = new CancellationTokenSource())
            {
                pending = source;
                try
                {
                    ComparisonSearch result;
                    if (model.SearchVolume > 65536)
                    {
                        if (delay) await Task.Delay(125, source.Token);
                        result = await Task.Run(() => new ComparisonSearch(rows, query, flip, source.Token), source.Token);
                    }
                    else result = new ComparisonSearch(rows, query, flip, source.Token);
                    source.Token.ThrowIfCancellationRequested();
                    matches = result;
                    FindPrevious.IsEnabled = FindNext.IsEnabled = matches.Count > 1;
                    if (matches.Count == 0)
                    {
                        MatchCount.Text = Filter.IsChecked == true ? "改动中未找到" : "未找到";
                        return;
                    }
                    hitIndex = Math.Max(0, matches.Locate(previous));
                    MoveMatch(0);
                }
                catch (OperationCanceledException) { }
                finally { if (pending == source) pending = null; }
            }
        }

        private void Mark(ComparisonHit hit)
        {
            CurrentHit = hit;
            SetValue(MarkerProperty, new ComparisonMarker { Reversed = reversed, Hit = hit });
        }

        private void MoveMatch(int direction)
        {
            if (matches == null || matches.Count == 0) return;
            hitIndex = (hitIndex + direction + matches.Count) % matches.Count;
            var hit = matches.At(hitIndex);
            Mark(hit);
            SelectRow(hit.Row);
            MatchCount.Text = $"{hitIndex + 1} / {matches.Count}   {(hit.Left != reversed ? "左栏" : "右栏")}";
        }

        private void SelectRow(ComparisonRow row)
        {
            Body.SelectedItem = row;
            Body.ScrollIntoView(row);
        }

        private void UpdateCount()
        {
            position.Text = !model.Complete ? "未完成比较" : model.Changes.Count == 0 ?
                (model.Summary.StartsWith("两个版本的完整", StringComparison.Ordinal) ? "两个 DOCX 文件完全相同" : "可见正文相同") :
                $"第 {index+1} / {model.Changes.Count} 处改动";
        }

        private void Jump(int delta)
        {
            if (model.Changes.Count == 0) return;
            index = (index + delta + model.Changes.Count) % model.Changes.Count;
            SelectRow(model.Changes[index]);
            UpdateCount();
        }

        internal static Grid Columns()
        {
            var grid = new Grid();
            grid.ColumnDefinitions.Add(new ColumnDefinition());
            grid.ColumnDefinitions.Add(new ColumnDefinition());
            return grid;
        }

        private Button ParagraphCommand(bool visualLeft, bool save)
        {
            var button = new Button
            {
                Content = save ? "另存…" : "复制本段",
                FontSize = 12, MinHeight = 28, Padding = new Thickness(7, 2, 7, 2),
                VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(4, 0, 0, 0)
            };
            AutomationProperties.SetAutomationId(button, (save ? "Save" : "Copy") + (visualLeft ? "Left" : "Right") + "Paragraph");
            ToolTipService.SetShowOnDisabled(button, true);
            button.Click += async (s, e) => await ExtractAsync(visualLeft, save);
            return button;
        }

        private Button RestoreCommand(bool visualLeft)
        {
            var button = new Button { Content = "恢复选区…", FontSize = 12, MinHeight = 28,
                Padding = new Thickness(7, 2, 7, 2), VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(4, 0, 0, 0) };
            AutomationProperties.SetAutomationId(button, visualLeft ? "RestoreLeftParagraph" : "RestoreRightParagraph");
            ToolTipService.SetShowOnDisabled(button, true);
            button.Click += async (s, e) => await RestoreToWordAsync(visualLeft);
            return button;
        }

        // Resolve against the data row, never the visible page of a long paragraph,
        // the highlighted search fragment or the inserted/deleted display decorations.
        internal string ParagraphText(bool visualLeft, out int number)
        {
            number = 0;
            if (CopyLeft == null || !(Body.SelectedItem is ComparisonRow row)) return null;
            bool sourceLeft = visualLeft != reversed;
            var text = sourceLeft ? row.Left : row.Right;
            if (string.IsNullOrWhiteSpace(text)) return null;
            number = sourceLeft ? row.LeftNumber : row.RightNumber;
            return text;
        }

        private void UpdateParagraphActions()
        {
            if (CopyLeft == null) return;
            void Update(bool visualLeft, Button copy, Button save, Button restore)
            {
                string side = visualLeft ? "左栏" : "右栏";
                bool available = ParagraphText(visualLeft, out int number) != null;
                string target = side + (available ? $"第 {number} 段" : "");
                string empty = Body.SelectedItem == null ? "请先选择正文段落。" : side + "没有可提取的文字。";
                copy.IsEnabled = save.IsEnabled = available && saving == null;
                AutomationProperties.SetName(copy, "复制" + target + "的纯文本");
                AutomationProperties.SetName(save, "将" + target + "另存为新 Word 文档");
                copy.ToolTip = available ? $"复制{target}的完整纯文本，不含段号、格式、图片或批注。" : empty;
                save.ToolTip = available ? $"将{target}整段纯文本另存为新 DOCX，不更改当前稿件。" : empty;
                if (restore != null)
                {
                    restore.IsEnabled = copy.IsEnabled;
                    string source = visualLeft != reversed ? original : comparison;
                    AutomationProperties.SetName(restore, "预览并将" + target + "恢复到 Word 选区 · " + source);
                    AutomationProperties.SetHelpText(restore, available ? "确认后先创建恢复点，再用整段纯文本替换选区。" : empty);
                    restore.ToolTip = available ? $"预览{target}的纯文本，确认后创建恢复点并替换 Word 选区。" : empty;
                }
            }
            Update(true, CopyLeft, SaveLeft, RestoreLeft);
            Update(false, CopyRight, SaveRight, RestoreRight);
            selectionStatus.Text = saving != null ? "正在校验并另存段落…" : scope;
            selectionStatus.ToolTip = null;
        }

        internal async Task RestoreToWordAsync(bool visualLeft)
        {
            string text = ParagraphText(visualLeft, out int number);
            if (restoreParagraph == null || text == null || saving != null) return;
            string title = visualLeft != reversed ? original : comparison;
            string origin = (visualLeft ? "左栏" : "右栏") + $"第 {number} 段 · {title}";
            using (var source = new CancellationTokenSource())
            {
                saving = source;
                UpdateParagraphActions();
                Announce(selectionStatus, "正在复核 Word 选区和恢复点…");
                string result = "已取消恢复，选区未改动。";
                try
                {
                    if (await restoreParagraph(Window.GetWindow(this), origin, text, source.Token))
                        result = "已创建恢复点并替换选中文字。返回 Word 后可按 Ctrl+Z 一次撤销。";
                }
                catch (OperationCanceledException) { result = "恢复已取消。"; }
                catch (InvalidOperationException error) { result = error.Message; }
                catch (Exception error)
                {
                    System.Diagnostics.Debug.WriteLine(error);
                    result = "无法核实 Word 选区或创建恢复点，请检查文档状态和备份目录。";
                }
                finally
                {
                    saving = null;
                    UpdateParagraphActions();
                    Announce(selectionStatus, result);
                }
            }
        }

        private async Task ExtractAsync(bool visualLeft, bool save)
        {
            string text = ParagraphText(visualLeft, out int number);
            if (text == null || saving != null) return;
            string target = (visualLeft ? "左栏" : "右栏") + $"第 {number} 段";
            selectionStatus.ToolTip = null;
            try
            {
                if (!save)
                {
                    Clipboard.SetText(text, TextDataFormat.UnicodeText);
                    selectionStatus.Text = $"已复制{target}的纯文本。";
                    return;
                }
                var dialog = new SaveFileDialog
                {
                    Title = $"另存{target}的纯文本 · 不含格式、图片或批注",
                    FileName = $"段落摘录_{target}_{DateTime.Now:yyyyMMdd_HHmmss}.docx",
                    Filter = "Word 文档 (*.docx)|*.docx", DefaultExt = ".docx",
                    AddExtension = true, CheckPathExists = true, RestoreDirectory = true, OverwritePrompt = false
                };
                if (dialog.ShowDialog(Window.GetWindow(this)) != true) return;
                string destination = dialog.FileName;
                using (var source = new CancellationTokenSource())
                {
                    saving = source;
                    UpdateParagraphActions();
                    try
                    {
                        await Task.Run(() => ManuscriptVersionStore.SaveParagraph(text, destination, source.Token), source.Token);
                    }
                    finally
                    {
                        saving = null;
                        UpdateParagraphActions();
                    }
                }
                selectionStatus.Text = $"已另存{target}的纯文本。当前稿件未改动。";
                selectionStatus.ToolTip = destination;
            }
            catch (OperationCanceledException) { selectionStatus.Text = "已取消另存。"; }
            catch (InvalidOperationException error) { selectionStatus.Text = error.Message; }
            catch (Exception error)
            {
                System.Diagnostics.Debug.WriteLine(error);
                selectionStatus.Text = save ? "另存失败，请选择可写目录和新的文件名。" : "剪贴板暂不可用，请稍后再试。";
            }
        }

        private static TextBlock Caption(Grid grid, int col, Button copy, Button save, Button restore)
        {
            var caption = new TextBlock { TextTrimming = TextTrimming.CharacterEllipsis,
                Foreground = Ink, Margin = new Thickness(16,12,8,12) };
            AutomationProperties.SetAutomationId(caption, col == 0 ? "ComparisonLeft" : "ComparisonRight");
            var panel = new DockPanel { Margin = new Thickness(0, 0, 8, 0) };
            if (copy != null)
            {
                if (restore != null)
                {
                    SetDock(restore, Dock.Right);
                    panel.Children.Add(restore);
                }
                SetDock(save, Dock.Right);
                SetDock(copy, Dock.Right);
                panel.Children.Add(save);
                panel.Children.Add(copy);
            }
            panel.Children.Add(caption);
            var header = new Border { Child = panel, BorderBrush = Rule, BorderThickness = new Thickness(col,0,0,0) };
            Grid.SetColumn(header, col);
            grid.Children.Add(header);
            return caption;
        }
    }

    internal sealed class ComparisonCells : Decorator
    {
        public static readonly DependencyProperty RowProperty = DependencyProperty.Register("Row", typeof(ComparisonRow),
            typeof(ComparisonCells), new PropertyMetadata(null, (sender, e) => ((ComparisonCells)sender).Draw(e.NewValue as ComparisonRow)));
        public ComparisonCells() { }
        private static Brush Deleted => ComparisonView.Shade("#FFF5F3", "#3C2326", SystemColors.WindowBrush);
        private static Brush Added => ComparisonView.Shade("#EFF9F2", "#173628", SystemColors.WindowBrush);
        private static Brush Minus => ComparisonView.Shade("#FFD5CD", "#743538", SystemColors.HighlightBrush);
        private static Brush Plus => ComparisonView.Shade("#BEECCB", "#205735", SystemColors.HighlightBrush);
        private static Brush Red => ComparisonView.Shade("#993B32", "#FFADA6", SystemColors.WindowTextBrush);
        private static Brush Green => ComparisonView.Shade("#10653E", "#86D69F", SystemColors.WindowTextBrush);
        private static Brush Gap => ComparisonView.Shade("#F5F6F8", "#292929", SystemColors.WindowBrush);

        private static Brush Found => ComparisonView.Shade("#FFD867", "#FFD867", SystemColors.HighlightBrush);
        internal static readonly DependencyProperty MarkerProperty = DependencyProperty.Register("Marker", typeof(ComparisonMarker),
            typeof(ComparisonCells), new PropertyMetadata(null, (s, e) => ((ComparisonCells)s).ChangeMarker(
                e.OldValue as ComparisonMarker, e.NewValue as ComparisonMarker)));
        private ComparisonRow row;
        private List<ComparisonRow.Span> left, right;
        private int page;
        internal const int PageSize = 3000;
        private ComparisonMarker Marker => GetValue(MarkerProperty) as ComparisonMarker;

        private void ChangeMarker(ComparisonMarker old, ComparisonMarker current)
        {
            if (row != null && (old?.Reversed != current?.Reversed || old?.Hit?.Row == row || current?.Hit?.Row == row))
                Draw(row);
        }

        private void Draw(ComparisonRow value)
        {
            Child = null;
            if (row != value)
            {
                row = value;
                left = right = null;
                if (row == null) return;
                row.Highlights(out left, out right);
                page = left.Count > 0 ? PageFor(row.Left, left[0].Start) :
                    right.Count > 0 ? PageFor(row.Right, right[0].Start) : 0;
            }
            if (row == null) return;
            bool reversed = Marker?.Reversed == true;
            var hit = Marker?.Hit;
            if (hit?.Row != row) hit = null;
            if (hit != null) page = PageFor(hit.Left ? row.Left : row.Right, hit.Start);
            int pages = (Math.Max(row.Left?.Length ?? 0, row.Right?.Length ?? 0) + PageSize - 1) / PageSize;
            if (pages <= 1) { Child = RenderPair(reversed, hit); return; }

            // Only format one section of a very long paragraph. Both panes stay on the
            // same page. Reversing columns keeps the section selected by the reader.
            var panel = new DockPanel();
            var nav = new StackPanel { Orientation = Orientation.Horizontal, Margin = new Thickness(12,8,12,8) };
            var back = new Button { Content = "上一节", Padding = new Thickness(8,2,8,2) };
            var forward = new Button { Content = "下一节", Padding = new Thickness(8,2,8,2) };
            var label = new TextBlock { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(12,0,12,0) };
            AutomationProperties.SetLiveSetting(label, AutomationLiveSetting.Polite);
            nav.Children.Add(back); nav.Children.Add(label); nav.Children.Add(forward);
            DockPanel.SetDock(nav, Dock.Top);
            panel.Children.Add(nav);
            var cells = new Decorator();
            panel.Children.Add(cells);
            void Display(int target)
            {
                page = target;
                ComparisonView.Announce(label, $"长段分节  {page + 1} / {pages}");
                back.IsEnabled = page > 0;
                forward.IsEnabled = page + 1 < pages;
                cells.Child = RenderPair(reversed, hit);
            }
            back.Click += (s,e) => Display(page - 1);
            forward.Click += (s,e) => Display(page + 1);
            Display(page);
            Child = panel;
        }

        internal static int PageFor(string text, int offset)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            offset = Math.Min(offset, text.Length - 1);
            int page = offset / PageSize;
            return offset >= Boundary(text, (page + 1) * PageSize) ? page + 1 : page;
        }

        private static int Boundary(string text, int index) => ManuscriptParagraphRestore.Boundary(text, index);

        private Grid RenderPair(bool reversed, ComparisonHit hit)
        {
            var grid = ComparisonView.Columns();
            for (int col = 0; col < 2; col++)
            {
                bool old = col == 0, sourceLeft = old != reversed;
                string text = sourceLeft ? row.Left : row.Right;
                int number = sourceLeft ? row.LeftNumber : row.RightNumber;
                string sign = row.Changed && text != null ? (old ? "− " : "+ ") : "";
                var cell = new DockPanel { Margin = new Thickness(8,12,16,12) };
                var numberLabel = new TextBlock { Text = number == 0 ? "—" : sign + number, FontSize = 12,
                    Foreground = row.Changed && text != null ? (old ? Red : Green) : ComparisonView.Muted,
                    TextAlignment = TextAlignment.Right, MinWidth = 38, Margin = new Thickness(0,2,12,0) };
                DockPanel.SetDock(numberLabel, Dock.Left);
                cell.Children.Add(numberLabel);
                var paragraph = new TextBlock { Foreground = string.IsNullOrEmpty(text) ? ComparisonView.Muted : ComparisonView.Ink,
                    TextWrapping = TextWrapping.Wrap, FontSize = 16, LineHeight = 26 };
                if (text == null) paragraph.Text = "";
                else if (text.Length == 0) paragraph.Text = "（空段）";
                else Fill(paragraph, text, sourceLeft ? left : right, old, hit?.Left == sourceLeft ? hit : null);
                cell.Children.Add(paragraph);
                var border = new Border { Child = cell, BorderBrush = ComparisonView.Rule,
                    BorderThickness = new Thickness(col,0,0,1), Background = text == null ? Gap :
                        row.Changed ? (old ? Deleted : Added) : ComparisonView.Paper };
                Grid.SetColumn(border, col);
                grid.Children.Add(border);
            }
            return grid;
        }

        private void Fill(TextBlock paragraph, string text, List<ComparisonRow.Span> edits, bool old, ComparisonHit hit)
        {
            int start = Boundary(text, page * PageSize), end = Boundary(text, (page + 1) * PageSize);
            // A hit on the seam belongs to its first section; do not split or duplicate it.
            if (hit != null)
            {
                if (start > hit.Start && start < hit.End) start = hit.End;
                if (end > hit.Start && end < hit.End) end = hit.End;
            }
            if (start == end) { paragraph.Text = "（本侧段落已结束）"; return; }
            void Append(int stop, bool changed)
            {
                while (start < stop)
                {
                    bool focused = hit != null && start >= hit.Start && start < hit.End;
                    int next = stop;
                    if (focused) next = Math.Min(stop, hit.End);
                    else if (hit != null && start < hit.Start) next = Math.Min(stop, hit.Start);
                    var run = new Run(text.Substring(start, next - start));
                    if (changed)
                    {
                        run.Background = old ? Minus : Plus;
                        run.TextDecorations = old ? TextDecorations.Strikethrough : TextDecorations.Underline;
                    }
                    if (focused) { run.Background = Found; run.Foreground = Brushes.Black; run.FontWeight = FontWeights.Bold; }
                    if (SystemParameters.HighContrast && (focused || changed)) run.Foreground = SystemColors.HighlightTextBrush;
                    paragraph.Inlines.Add(run);
                    if (focused && start == hit.Start)
                    {
                        // ScrollIntoView selects the pair. Reveal the actual line even if a
                        // paragraph is taller than the entire comparison window.
                        paragraph.Loaded += (s, e) => paragraph.Dispatcher.BeginInvoke(
                            System.Windows.Threading.DispatcherPriority.Loaded, new Action(() =>
                            {
                                if (!paragraph.IsVisible || !run.ContentStart.HasValidLayout) return;
                                var rect = run.ContentStart.GetCharacterRect(LogicalDirection.Forward);
                                if (!rect.IsEmpty) { rect.Inflate(0, 16); paragraph.BringIntoView(rect); }
                            }));
                    }
                    start = next;
                }
            }
            foreach (var edit in edits)
            {
                if (edit.End <= start || edit.Start >= end) continue;
                Append(Math.Max(start, edit.Start), false);
                Append(Math.Min(end, edit.End), true);
            }
            Append(end, false);
        }
    }
}
