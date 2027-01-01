using System.Windows;
using System.Windows.Automation;
using System.Windows.Automation.Peers;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;

namespace Manuscript_guide.UI
{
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
