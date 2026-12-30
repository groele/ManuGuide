using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using System.Windows.Media;

namespace Manuscript_guide.UI
{
    // Office can make a floating or top-docked host much smaller than the
    // fixed action rows. Keep the normal page scroll bars and only expose an
    // outer scroll axis when its controls would otherwise be unreachable.
    internal sealed class PaneViewport : ScrollViewer
    {
        private const double MinimumWidth = 260, MinimumHeight = 300;
        private readonly Border surface;

        internal PaneViewport(FrameworkElement child)
        {
            Focusable = IsTabStop = false;
            UseLayoutRounding = true;
            HorizontalScrollBarVisibility = VerticalScrollBarVisibility = ScrollBarVisibility.Disabled;
            // The fallback bars are ancestors of the module. Share its live
            // palette and Fluent scroll thumb, including system contrast changes.
            Resources.MergedDictionaries.Add(child.Resources);
            surface = new Border { Child = child };
            Content = surface;
            SetBinding(BackgroundProperty, new Binding("Background") { Source = child });
        }

        internal void Release()
        {
            surface.Child = null;
            Resources.MergedDictionaries.Clear();
            BindingOperations.ClearBinding(this, BackgroundProperty);
        }

        protected override Size MeasureOverride(Size constraint)
        {
            bool narrow = constraint.Width < MinimumWidth;
            bool shortPane = constraint.Height < MinimumHeight;
            if (shortPane && constraint.Width < MinimumWidth + SystemParameters.VerticalScrollBarWidth) narrow = true;
            if (narrow && constraint.Height < MinimumHeight + SystemParameters.HorizontalScrollBarHeight) shortPane = true;
            // Fluent and system bars need different space at fractional scales.
            // Let the template remove a redundant bar at the breakpoint.
            if (narrow != (HorizontalScrollBarVisibility == ScrollBarVisibility.Auto))
            {
                surface.Width = narrow ? MinimumWidth : double.NaN;
                HorizontalScrollBarVisibility = narrow ? ScrollBarVisibility.Auto : ScrollBarVisibility.Disabled;
            }
            if (shortPane != (VerticalScrollBarVisibility == ScrollBarVisibility.Auto))
            {
                surface.Height = shortPane ? MinimumHeight : double.NaN;
                VerticalScrollBarVisibility = shortPane ? ScrollBarVisibility.Auto : ScrollBarVisibility.Disabled;
            }
            return base.MeasureOverride(constraint);
        }

        protected override void OnScrollChanged(ScrollChangedEventArgs e)
        {
            base.OnScrollChanged(e);
            if (e.ExtentWidthChange != 0 || e.ViewportWidthChange != 0)
                AutomationProperties.SetHelpText(this, ScrollableWidth > 0 ?
                    "按住 Shift 并滚动鼠标滚轮可左右查看。按 Tab 移到下一个控件。" : "");
        }

        protected override void OnPreviewMouseWheel(MouseWheelEventArgs e)
        {
            base.OnPreviewMouseWheel(e);
            if (!e.Handled && (ScrollableWidth > 0 || ScrollableHeight > 0))
                e.Handled = ScrollAtEdge(e.OriginalSource as DependencyObject, e.Delta, Keyboard.Modifiers);
        }

        // WPF scroll viewers consume the wheel even at their limits. In a short
        // floating host, continue to the actions below the inner form at that edge.
        internal bool ScrollAtEdge(DependencyObject source, int delta, ModifierKeys modifiers)
        {
            bool horizontal = modifiers == ModifierKeys.Shift;
            if (delta == 0 || ScrollInfo == null || (!horizontal && modifiers != ModifierKeys.None) ||
                (horizontal ? ScrollableWidth : ScrollableHeight) <= 0) return false;

            bool CanScroll(ScrollViewer viewer)
            {
                double offset = horizontal ? viewer.HorizontalOffset : viewer.VerticalOffset;
                double limit = horizontal ? viewer.ScrollableWidth : viewer.ScrollableHeight;
                return delta > 0 ? offset > 0 : offset < limit;
            }

            bool nested = false;
            while (source != null && source != this)
            {
                if (source is ComboBox picker && (picker.IsDropDownOpen || picker.IsKeyboardFocusWithin)) return false;
                if (source is ScrollViewer viewer)
                {
                    if (CanScroll(viewer)) return false;
                    nested = true;
                }
                source = source is Visual ? VisualTreeHelper.GetParent(source) :
                    (source as FrameworkContentElement)?.Parent;
            }
            if (source != this || (!horizontal && (!nested || !CanScroll(this)))) return false;
            if (horizontal)
            {
                if (delta > 0) ScrollInfo.MouseWheelLeft();
                else ScrollInfo.MouseWheelRight();
            }
            else if (delta > 0) ScrollInfo.MouseWheelUp();
            else ScrollInfo.MouseWheelDown();
            return true;
        }

        protected override void OnGotKeyboardFocus(KeyboardFocusChangedEventArgs e)
        {
            base.OnGotKeyboardFocus(e);
            var field = e.NewFocus as FrameworkElement;
            if (field != null && (ScrollableWidth > 0 || ScrollableHeight > 0) && IsAncestorOf(field))
                field.BringIntoView();
        }
    }

    // Each module is a separate WPF tree. Only status values, styles and the
    // operation coordinator are shared with the review pane for this Word window.
    public partial class ModulePane : UserControl
    {
        internal ModulePane(TaskPaneWPFControl owner, Grid page, RoutedEventHandler cancelOperation)
        {
            InitializeComponent();
            AutomationProperties.SetName(this, AutomationProperties.GetName(page));
            AutomationProperties.SetAutomationId(this, "ManuCheck." + page.Tag);
            Resources.MergedDictionaries.Add(owner.Resources);
            NameScope.SetNameScope(page, NameScope.GetNameScope(owner));
            body.Children.Add(page);
            foreach (UIElement item in page.Children)
                if (item is ScrollViewer viewer) viewer.IsTabStop = false;
            TextBox search = page == owner.panelKeyword ? owner.txtKeywordInput :
                page == owner.panelRules ? owner.ruleSearch : null;
            if (search != null)
            {
                // Scope Ctrl+F to the visible form. Do not move focus out of Word
                // when a pane is shown, re-docked or moved to another monitor.
                AutomationProperties.SetAcceleratorKey(search, "Ctrl+F");
                CommandBindings.Add(new CommandBinding(ApplicationCommands.Find, (sender, args) =>
                {
                    if (!search.Focus()) return;
                    search.SelectAll();
                    args.Handled = true;
                }, (sender, args) => args.CanExecute = search.IsVisible && search.IsEnabled && !owner.BusyForBackup));
            }
            // The transient scan result must not cover the fixed approval
            // button or its warning when the preview is scrolled.
            if (page == owner.panelRepairs)
                owner.repairActionHost.SizeChanged += (s, e) =>
                    notice.Margin = new Thickness(12, 0, 12, System.Math.Max(20, e.NewSize.Height + 8));
            cancel.Click += cancelOperation;
            Link(status, VisibilityProperty, owner.btnCancelOperation, "Visibility");
            Link(cancel, IsEnabledProperty, owner.btnCancelOperation, "IsEnabled");
            Link(description, TextBlock.TextProperty, owner.txtFooterStatus, "Text");
            Link(progress, ProgressBar.ValueProperty, owner.progressAudit, "Value");
            Link(progress, ProgressBar.IsIndeterminateProperty, owner.progressAudit, "IsIndeterminate");
            Link(message, TextBlock.TextProperty, owner.txtToastMessage, "Text");
            notice.IsVisibleChanged += (sender, args) =>
            {
                if (notice.IsVisible && AutomationPeer.ListenerExists(AutomationEvents.LiveRegionChanged))
                    UIElementAutomationPeer.CreatePeerForElement(message)?.RaiseAutomationEvent(AutomationEvents.LiveRegionChanged);
            };
            Link(results, VisibilityProperty, owner.btnResume, "Visibility");
            Link(results, IsEnabledProperty, owner.btnQuickResults, "IsEnabled");
            results.Click += (sender, args) => owner.ShowReviewPanel();
        }

        private static void Link(FrameworkElement target, DependencyProperty property, object source, string path)
        {
            target.SetBinding(property, new Binding(path) { Source = source, Mode = BindingMode.OneWay });
        }
    }
}
