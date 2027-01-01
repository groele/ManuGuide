using System;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;

namespace Manuscript_guide.UI
{
    internal static class JournalEditorWindow
    {
        internal static string Show(DependencyObject owner, string title, double width, double height,
            StackPanel form, Control initial, TextBlock warning, Func<string> editedSource)
        {
            var window = new Window
            {
                Title = title, Width = width, MinWidth = 318, Height = height, MinHeight = 320,
                MaxHeight = Math.Max(320, SystemParameters.WorkArea.Height - 30),
                ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.CenterOwner,
                FontFamily = new FontFamily("Segoe UI, Microsoft YaHei UI"), FontSize = 13,
                Background = SystemColors.WindowBrush, Foreground = SystemColors.WindowTextBrush,
                UseLayoutRounding = true
            };
            var host = PresentationSource.FromDependencyObject(owner) as HwndSource;
            if (host != null) new WindowInteropHelper(window).Owner = host.Handle;
            var layout = new DockPanel();
            var actions = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                Margin = new Thickness(12, 8, 18, 14) };
            var save = new Button { Content = "写入脚本", IsDefault = true, MinWidth = 90, Padding = new Thickness(10, 5, 10, 5) };
            var cancel = new Button { Content = "取消", IsCancel = true, MinWidth = 72, Margin = new Thickness(8, 0, 0, 0) };
            VersionAppearance.Surface(window);
            VersionAppearance.Apply(layout, save);
            string edited = null;
            save.Click += (sender, args) =>
            {
                try { edited = editedSource(); window.DialogResult = true; }
                catch (InvalidDataException ex)
                {
                    warning.Text = ex.Message;
                    warning.Visibility = Visibility.Visible;
                    warning.BringIntoView();
                }
            };
            actions.Children.Add(save);
            actions.Children.Add(cancel);
            DockPanel.SetDock(actions, Dock.Bottom);
            layout.Children.Add(actions);
            layout.Children.Add(new ScrollViewer { Content = form, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled });
            window.Content = layout;
            window.ContentRendered += (sender, args) => initial.Focus();
            return window.ShowDialog() == true ? edited : null;
        }
    }
}
