using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Microsoft.Win32;
using System.Windows.Threading;

namespace Manuscript_guide.UI
{
    // Office 16 desktop stores the shared application chrome separately
    // from the color scheme in the document and Word's page-mode toggle.
    internal enum WordTheme { White, Colorful, DarkGray, Black }

    internal static class WordAppearance
    {
        private const string Office = @"Software\Microsoft\Office\16.0\Common";
        private const string Windows = @"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize";

        private static int? ReadNumber(string path, string name)
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(path, false))
                    return key?.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames) as int?;
            }
            catch (UnauthorizedAccessException) { }
            catch (System.Security.SecurityException) { }
            catch (System.IO.IOException) { }
            catch (InvalidOperationException) { }
            return null;
        }

        internal static WordTheme Resolve(int? office, int? appsUseLightTheme)
        {
            switch (office)
            {
                case 3: return WordTheme.DarkGray;
                case 4: return WordTheme.Black;
                case 5: return WordTheme.White;
                case 7: return WordTheme.Colorful;
                // 6 means "Use system setting". Missing or unfamiliar values
                // use the same fallback instead of probing document content.
                default: return appsUseLightTheme == 0 ? WordTheme.Black : WordTheme.White;
            }
        }

        internal static WordTheme Read()
        {
            int? office = ReadNumber(Office, "UI Theme");
            bool useWindows = office != 3 && office != 4 && office != 5 && office != 7;
            return Resolve(office, useWindows ? ReadNumber(Windows, "AppsUseLightTheme") : null);
        }
    }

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

    public partial class TaskPaneWPFControl
    {
        private static readonly List<WeakReference<TaskPaneWPFControl>> ThemePanes =
            new List<WeakReference<TaskPaneWPFControl>>();
        private bool paletteReady, updatingTheme;
        private DispatcherTimer wordThemeTimer;
        private WordTheme? displayedTheme;
        private bool displayedContrast;

        // Word can change its own theme without sending a Windows color event.
        // Only visible, automatically themed panes check, at idle dispatcher priority.
        private void UpdateWordWatch()
        {
            bool needed = !operations.IsClosed && HasVisiblePane &&
                FluentPalette.Mode == 0 && !FluentPalette.HighContrast;
            if (!needed)
            {
                if (wordThemeTimer != null)
                {
                    wordThemeTimer.Stop();
                    wordThemeTimer.Tick -= CheckWordTheme;
                    wordThemeTimer = null;
                }
                return;
            }
            if (wordThemeTimer != null) return;
            wordThemeTimer = new DispatcherTimer(DispatcherPriority.Background, Dispatcher)
                { Interval = TimeSpan.FromSeconds(2) };
            wordThemeTimer.Tick += CheckWordTheme;
            wordThemeTimer.Start();
        }

        private void CheckWordTheme(object sender, EventArgs args)
        {
            if (operations.IsClosed || !HasVisiblePane || FluentPalette.Mode != 0)
            {
                UpdateWordWatch();
                return;
            }
            RefreshFromWord(WordAppearance.Read());
        }

        internal void RefreshFromWord(WordTheme value)
        {
            if (operations.IsClosed || FluentPalette.Mode != 0 || FluentPalette.HighContrast) return;
            FluentPalette.Follow(value);
            if (displayedTheme != value) RequestPalette(false);
        }

        private void StopAppearanceWatch()
        {
            UpdateWordWatch();
            WatchAppearance(false);
            lock (ThemePanes)
                ThemePanes.RemoveAll(item => !item.TryGetTarget(out var pane) || ReferenceEquals(pane, this));
        }
        private UserPreferenceChangedEventHandler preferenceHandler;

        private void PaneTheme_Changed(object sender, SelectionChangedEventArgs args)
        {
            // Ignore the XAML default during InitializeComponent on subsequent panes.
            if (!paletteReady || updatingTheme || operations.IsClosed || paneTheme.SelectedIndex < 0) return;
            FluentPalette.Configure(paneTheme.SelectedIndex, SystemParameters.HighContrast);
            WeakReference<TaskPaneWPFControl>[] panes;
            lock (ThemePanes) panes = ThemePanes.ToArray();
            foreach (var weak in panes)
                if (weak.TryGetTarget(out var pane)) pane.RequestPalette(false);
        }

        private void OnSystemAppearanceChanged(object sender, PropertyChangedEventArgs args)
        {
            if (args.PropertyName == nameof(SystemParameters.HighContrast) || string.IsNullOrEmpty(args.PropertyName))
                RequestPalette(true);
        }

        private void RequestPalette(bool refresh)
        {
            void Update()
            {
                if (operations.IsClosed) return;
                if (refresh) FluentPalette.Configure(FluentPalette.Mode, SystemParameters.HighContrast);
                updatingTheme = true;
                try
                {
                    paneTheme.SelectedIndex = FluentPalette.Mode;
                    UpdateWordWatch();
                    bool high = FluentPalette.HighContrast;
                    WordTheme theme = FluentPalette.Current;
                    if (!high && !displayedContrast && displayedTheme == theme) return;
                    FluentPalette.Apply(this);
                    displayedTheme = theme;
                    displayedContrast = high;
                    foreach (var icon in tileIcons) icon.Source = TileSource((string)icon.Tag);
                }
                finally { updatingTheme = false; }
            }
            if (Dispatcher.HasShutdownStarted) return;
            if (Dispatcher.CheckAccess()) Update();
            else Dispatcher.BeginInvoke((Action)Update);
        }

        // Build the callback outside instance closures so the event publisher can
        // never keep a closed task pane (and its Word application) alive.
        private static UserPreferenceChangedEventHandler PreferenceListener(WeakReference<TaskPaneWPFControl> weak)
        {
            return (sender, e) =>
            {
                if (e.Category != UserPreferenceCategory.General && e.Category != UserPreferenceCategory.Color &&
                    e.Category != UserPreferenceCategory.VisualStyle && e.Category != UserPreferenceCategory.Accessibility) return;
                if (weak.TryGetTarget(out var pane)) pane.RequestPalette(true);
            };
        }

        private void WatchAppearance(bool listen)
        {
            try
            {
                SystemEvents.UserPreferenceChanged -= preferenceHandler;
                if (listen) SystemEvents.UserPreferenceChanged += preferenceHandler;
            }
            // On non-interactive or restricted desktops, keep WPF notifications.
            catch (InvalidOperationException) { }
            catch (System.Security.SecurityException) { }
            catch (System.Runtime.InteropServices.ExternalException) { }
        }

        private void WatchPane(FrameworkElement surface)
        {
            void Refresh()
            {
                if (operations.IsClosed) return;
                WatchAppearance(HasVisiblePane);
                if (HasVisiblePane) RequestPalette(true);
                else UpdateWordWatch();
            }
            surface.Loaded += (sender, e) => Refresh();
            surface.IsVisibleChanged += (sender, e) => Refresh();
            surface.Unloaded += (sender, e) => Refresh();
            surface.PreviewMouseDown += (sender, e) => lastModule = surface as ModulePane;
            surface.PreviewGotKeyboardFocus += (sender, e) => lastModule = surface as ModulePane;
        }

        internal void ApplyPanePalette(bool highContrast)
        {
            if (!paletteReady)
            {
                paletteReady = true;
                var weak = new WeakReference<TaskPaneWPFControl>(this);
                lock (ThemePanes)
                {
                    ThemePanes.RemoveAll(item => !item.TryGetTarget(out var pane) || pane.operations.IsClosed);
                    ThemePanes.Add(weak);
                }
                // The Windows app color choice can change without a high contrast
                // transition. Listen only while hosted and never root a Word pane.
                preferenceHandler = PreferenceListener(weak);
                WatchPane(this);
            }
            FluentPalette.Configure(FluentPalette.Mode, highContrast);
            RequestPalette(false);
        }
    }
}
