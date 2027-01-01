using System.Windows;
using System.Windows.Media;

namespace Manuscript_guide.UI
{
    // The preference is scoped to this add-in session. Only local WPF resources
    // are replaced; the Office host and manuscript swatches keep their colors.
    internal static class FluentPalette
    {
        private static volatile int mode;
        private static volatile WordTheme automatic = WordAppearance.Read();
        private static volatile bool contrast = SystemParameters.HighContrast;

        internal static int Mode => mode;
        internal static bool HighContrast => contrast || SystemParameters.HighContrast;
        internal static WordTheme Current => mode == 1 ? WordTheme.White :
            mode == 2 ? WordTheme.Black : automatic;
        internal static bool Dark => !HighContrast &&
            (Current == WordTheme.Black || Current == WordTheme.DarkGray);

        internal static void Follow(WordTheme value)
        {
            if (mode == 0 && !HighContrast) automatic = value;
        }

        internal static void RefreshWord()
        {
            if (mode == 0 && !HighContrast) Follow(WordAppearance.Read());
        }

        internal static void Configure(int selection, bool highContrast)
        {
            mode = selection;
            contrast = highContrast || SystemParameters.HighContrast;
            RefreshWord();
        }

        internal static void Apply(FrameworkElement host)
        {
            bool high = contrast || SystemParameters.HighContrast;
            bool dark = Dark;
            bool gray = Current == WordTheme.DarkGray;
            bool colorful = Current == WordTheme.Colorful;
            void Set(string key, int light, int night, Brush system)
            {
                if (high) { host.Resources[key] = system; return; }
                int rgb = dark ? night : light;
                var brush = new SolidColorBrush(Color.FromRgb((byte)(rgb >> 16), (byte)((rgb >> 8) & 255), (byte)(rgb & 255)));
                brush.Freeze();
                host.Resources[key] = brush;
            }

            Set("PaneSurface",        0xFFFFFF, gray ? 0x363636 : 0x1F1F1F, SystemColors.WindowBrush);
            Set("PaneField",          0xFFFFFF, gray ? 0x404040 : 0x292929, SystemColors.WindowBrush);
            Set("PaneQuiet",          0xF5F5F5, gray ? 0x404040 : 0x292929, SystemColors.WindowBrush);
            Set("PaneSubtle",         0xFAFAFA, gray ? 0x3B3B3B : 0x242424, SystemColors.WindowBrush);
            Set("PaneHover",          0xF0F0F0, gray ? 0x464646 : 0x333333, SystemColors.WindowBrush);
            Set("PanePressed",        0xE5E5E5, gray ? 0x4A4A4A : 0x3D3D3D, SystemColors.WindowBrush);
            Set("PaneSelection",      0xEAF3FC, gray ? 0x24445B : 0x163951, SystemColors.WindowBrush);
            Set("PaneText",           0x242424, 0xF5F5F5, SystemColors.WindowTextBrush);
            Set("PaneSecondary",      0x525252, gray ? 0xDADADA : 0xC7C7C7, SystemColors.WindowTextBrush);
            Set("PaneDisabled",       0x707070, gray ? 0xB0B0B0 : 0xA0A0A0, SystemColors.GrayTextBrush);
            Set("PaneLine",           0xE0E0E0, gray ? 0x5F5F5F : 0x454545, SystemColors.WindowTextBrush);
            Set("PaneOutline",        0x818181, gray ? 0xAFAFAF : 0x909090, SystemColors.WindowTextBrush);
            Set("PaneFocus",          0x242424, 0xFFFFFF, SystemColors.WindowTextBrush);
            Set("PanePriority",       0xB10E1C, gray ? 0xFFC1C3 : 0xFFAAAE, SystemColors.WindowTextBrush);
            Set("PaneWarning",        0x824300, 0xFFCA80, SystemColors.WindowTextBrush);
            Set("PaneSuccess",        0x0E6B0E, 0x9AD99A, SystemColors.WindowTextBrush);
            Set("PaneAccent",         colorful ? 0x185ABD : 0x075EA8, gray ? 0xA7DBFF : 0x8FCEFF, SystemColors.HotTrackBrush);
            Set("PanePrimary",        colorful ? 0x185ABD : 0x0F6CBD, 0x75B6E7, SystemColors.HighlightBrush);
            Set("PanePrimaryHover",   colorful ? 0x164C9D : 0x115EA3, 0x95CDF5, SystemColors.HighlightBrush);
            Set("PanePrimaryPressed", colorful ? 0x103C7B : 0x0C3B5E, 0x54A5E1, SystemColors.HighlightBrush);
            Set("PaneOnAccent",       0xFFFFFF, 0x071D2E, SystemColors.HighlightTextBrush);
            Set("PaneStatus",         0x292929, 0xEBEBEB, SystemColors.HighlightBrush);
            Set("PaneHighlight",      0x76B7EA, 0x276397, SystemColors.HighlightBrush);
        }
    }
}
