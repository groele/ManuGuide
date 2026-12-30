using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;

namespace Manuscript_guide.UI
{
    // Each module is a separate WPF tree. Only status values, styles and the
    // operation coordinator are shared with the review pane for this Word window.
    public partial class ModulePane : UserControl
    {
        internal ModulePane(TaskPaneWPFControl owner, Grid page, RoutedEventHandler cancelOperation)
        {
            InitializeComponent();
            Resources.MergedDictionaries.Add(owner.Resources);
            NameScope.SetNameScope(page, NameScope.GetNameScope(owner));
            body.Children.Add(page);
            cancel.Click += cancelOperation;
            Link(status, VisibilityProperty, owner.btnCancelOperation, "Visibility");
            Link(cancel, IsEnabledProperty, owner.btnCancelOperation, "IsEnabled");
            Link(description, TextBlock.TextProperty, owner.txtFooterStatus, "Text");
            Link(progress, ProgressBar.ValueProperty, owner.progressAudit, "Value");
            Link(progress, ProgressBar.IsIndeterminateProperty, owner.progressAudit, "IsIndeterminate");
            Link(message, TextBlock.TextProperty, owner.txtToastMessage, "Text");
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
