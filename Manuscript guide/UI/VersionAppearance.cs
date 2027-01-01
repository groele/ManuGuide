using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Documents;
using System.Windows.Media;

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
}
