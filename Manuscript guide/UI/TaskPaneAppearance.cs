using System.ComponentModel;
using System.Windows;
using System.Windows.Media;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        // Keep manuscript shading colors independent from control colors.
        // WPF receives these notifications when the Windows contrast theme changes.
        private void OnSystemAppearanceChanged(object sender, PropertyChangedEventArgs args)
        {
            if (operations.IsClosed) return;
            if (args.PropertyName != nameof(SystemParameters.HighContrast) && !string.IsNullOrEmpty(args.PropertyName)) return;
            if (Dispatcher.CheckAccess()) ApplyPanePalette(SystemParameters.HighContrast);
            else if (!Dispatcher.HasShutdownStarted)
                Dispatcher.BeginInvoke(new System.Action(() => { if (!operations.IsClosed) ApplyPanePalette(SystemParameters.HighContrast); }));
        }

        internal void ApplyPanePalette(bool highContrast)
        {
            void Set(string key, byte red, byte green, byte blue, Brush contrast)
            {
                if (highContrast) { Resources[key] = contrast; return; }
                var brush = new SolidColorBrush(Color.FromRgb(red, green, blue));
                brush.Freeze();
                Resources[key] = brush;
            }

            Set("PaneSurface", 255, 255, 255, SystemColors.WindowBrush);
            Set("PaneText", 32, 31, 30, SystemColors.WindowTextBrush);
            Set("PaneSecondary", 80, 79, 78, SystemColors.WindowTextBrush);
            Set("PaneLine", 225, 223, 221, SystemColors.WindowTextBrush);
            Set("PaneOutline", 164, 163, 162, SystemColors.WindowTextBrush);
            Set("PaneAccent", 24, 90, 189, SystemColors.HotTrackBrush);
            Set("PanePrimary", 24, 90, 189, SystemColors.HighlightBrush);
            Set("PaneOnAccent", 255, 255, 255, SystemColors.HighlightTextBrush);
            Set("PaneHover", 245, 245, 245, SystemColors.WindowBrush);
            Set("PaneSelection", 240, 246, 255, SystemColors.WindowBrush);
            Set("PaneWarning", 134, 76, 0, SystemColors.WindowTextBrush);
            Set("PaneStatus", 50, 49, 48, SystemColors.HighlightBrush);
            Set("PaneHighlight", 124, 177, 221, SystemColors.HighlightBrush);
        }
    }
}
