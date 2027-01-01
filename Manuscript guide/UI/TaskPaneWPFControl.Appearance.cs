using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Threading;
using Microsoft.Win32;

namespace Manuscript_guide.UI
{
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
