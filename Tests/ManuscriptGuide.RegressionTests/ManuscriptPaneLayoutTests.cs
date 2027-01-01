using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        internal static void RenderManuscriptPages()
        {
            if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") != "1" || !Directory.Exists("work")) return;
            const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
            using (SettingsManager.UseReadSnapshot(CleanupOptions(true, true)))
            {
                foreach (string module in new[] { "cleanup", "consistency" })
                {
                    var pane = new TaskPaneWPFControl();
                    try
                    {
                        var type = pane.GetType();
                        string raw = module == "cleanup" ? "The  sample was measured at 300 K in Fig. 2." :
                            "Error! Reference source not found.\rThe data (Figure 2 show the shift.\rFigure 1. Measured spectra.\rFigure 3. Control sample.\r[REF]";
                        var rows = IssueMetadataService.EnrichAll(ScanText(module, raw)).ToList();
                        AssertTrue(rows.Count > 1 && rows.All(row => row.CanAutoFix == (module == "cleanup")), "incorrect rendered rule policy");
                        type.GetField("currentIssues", flags).SetValue(pane, rows);
                        type.GetField("currentModuleType", flags).SetValue(pane, module);
                        type.GetField("currentSnapshot", flags).SetValue(pane, new DocumentSnapshot());
                        type.GetField("scanComplete", flags).SetValue(pane, true);
                        type.GetMethod("ShowPanel", flags).Invoke(pane, new object[] { "active" });
                        type.GetMethod("PopulateModuleConfigPanel", flags).Invoke(pane, new object[] { module });
                        type.GetMethod("RebuildRuleChoices", flags).Invoke(pane, new object[] { false });
                        type.GetMethod("RefreshReview", flags).Invoke(pane, null);
                        ((TextBlock)pane.FindName("txtTitleText")).Text = DiagnosticModuleRegistry.GetDisplayName(module);
                        ((TextBlock)pane.FindName("txtFooterStatus")).Text = $"共发现 {rows.Count} 处建议。";
                        foreach (int width in new[] { 280, 320, 376, 460 })
                        {
                            pane.Measure(new Size(width, 780));
                            pane.Arrange(new Rect(0, 0, width, 780));
                            pane.UpdateLayout();
                            var image = new RenderTargetBitmap(width, 780, 96, 96, PixelFormats.Pbgra32);
                            image.Render(pane);
                            var encoder = new PngBitmapEncoder();
                            encoder.Frames.Add(BitmapFrame.Create(image));
                            using (var stream = File.Create("work/" + module + "-" + width + ".png")) encoder.Save(stream);
                        }
                    }
                    finally { pane.Shutdown(); }
                }
            }
        }

        private static void TestFloatingPaneInput()
        {
            var grid = new Grid();
            grid.RowDefinitions.Add(new RowDefinition());
            grid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            var field = new TextBlock { Text = "Page", Height = 850 };
            var inner = new ScrollViewer { Content = field };
            var action = new Button { Width = 68, Height = 32, HorizontalAlignment = HorizontalAlignment.Right };
            grid.Children.Add(inner);
            grid.Children.Add(action);
            Grid.SetRow(action, 1);
            var host = new PaneViewport(grid);
            try
            {
                foreach (double scale in new[] { 1.0, 1.25, 1.5, 2.0 })
                {
                    VisualTreeHelper.SetRootDpi(host, new DpiScale(scale, scale));
                    host.Measure(new Size(170, 125));
                    host.Arrange(new Rect(0, 0, 170, 125));
                    host.ScrollToHome();
                    host.UpdateLayout();
                    AssertTrue(!host.ScrollAtEdge(field, -120, ModifierKeys.None) &&
                        !host.ScrollAtEdge(field, -120, ModifierKeys.Control), "stole scrolling or zoom");
                    inner.ScrollToBottom();
                    host.UpdateLayout();
                    AssertTrue(host.ScrollAtEdge(field, -120, ModifierKeys.None) &&
                        host.ScrollAtEdge(field, -120, ModifierKeys.Shift), "could not reach the footer");
                    host.UpdateLayout();
                    AssertTrue(host.HorizontalOffset > 0 && host.VerticalOffset > 0 &&
                        !host.ScrollAtEdge(field, 120, ModifierKeys.None), "outer scroll took precedence");
                    inner.ScrollToHome();
                    host.UpdateLayout();
                    AssertTrue(host.ScrollAtEdge(field, 120, ModifierKeys.None) &&
                        host.ScrollAtEdge(field, 120, ModifierKeys.Shift), "could not scroll back");
                    host.UpdateLayout();
                    AssertTrue(host.HorizontalOffset == 0 && host.VerticalOffset == 0, "lost start position");
                    // Simulate WPF's routed event without activating a window or taking OS focus.
                    action.RaiseEvent(new KeyboardFocusChangedEventArgs(Keyboard.PrimaryDevice, 0, null, action)
                        { RoutedEvent = Keyboard.GotKeyboardFocusEvent });
                    host.UpdateLayout();
                    var point = action.TranslatePoint(new Point(), host);
                    AssertTrue(point.X >= -1 && point.Y >= -1 &&
                        point.X + action.ActualWidth <= host.ViewportWidth + 1 &&
                        point.Y + action.ActualHeight <= host.ViewportHeight + 1, "keyboard target clipped at " + scale);
                }
            }
            finally { host.Release(); }
        }

        private static void TestDockedReviewWidth()
        {
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            {
                PaneViewport view = null;
                var pane = new TaskPaneWPFControl(null, _ => { }, (name, title, content) =>
                {
                    if (view == null) view = new PaneViewport(content);
                }, () => true);
                try
                {
                    const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
                    var type = pane.GetType();
                    type.GetField("currentModuleType", flags).SetValue(pane, "data");
                    type.GetField("currentSnapshot", flags).SetValue(pane, CreateSnapshot("\r"));
                    type.GetField("scanComplete", flags).SetValue(pane, true);
                    type.GetMethod("ShowPanel", flags).Invoke(pane, new object[] { "active" });
                    type.GetMethod("RebuildRuleChoices", flags).Invoke(pane, new object[] { false });
                    type.GetMethod("RefreshReview", flags).Invoke(pane, null);
                    ((TextBlock)pane.FindName("txtTitleText")).Text = "数值与单位";
                    ((ProgressBar)pane.FindName("progressAudit")).Value = 100;
                    ((TextBlock)pane.FindName("txtFooterStatus")).Text = "共发现 0 处建议，扫描耗时 110 ms。点击建议可定位原文。";
                    var sizes = new PaneWidthPreferences("test");
                    foreach (int dpi in new[] { 96, 120, 144, 168, 192 })
                    {
                        double scale = dpi / 96.0;
                        VisualTreeHelper.SetRootDpi(view, new DpiScale(scale, scale));
                        // Word's two borders used 16 physical pixels at 150%.
                        int pixels = sizes.InitialWidth(1440, dpi).Value - (int)Math.Round(16 * dpi / 144.0);
                        int height = (int)Math.Round(1010 * dpi / 144.0);
                        var size = new Size(pixels / scale, height / scale);
                        view.Measure(size);
                        view.Arrange(new Rect(size));
                        view.UpdateLayout();
                        AssertTrue(view.ScrollableWidth == 0 && view.ComputedHorizontalScrollBarVisibility != Visibility.Visible &&
                            ((FrameworkElement)pane.FindName("panelReviewNotes")).Visibility == Visibility.Collapsed,
                            "horizontal scrolling at " + dpi);
                        foreach (string name in new[] { "btnReviewOptions", "tabDone", "chkDocumentOrder", "txtIssueFilter",
                            "cmbIssueRule", "btnFixAllModule", "btnRescan", "rescanLabel", "btnExportReview", "exportLabel", "txtFooterStatus" })
                        {
                            var field = (FrameworkElement)pane.FindName(name);
                            var point = field.TranslatePoint(new Point(), view);
                            AssertTrue(field.Visibility == Visibility.Visible && field.ActualWidth > 0 && point.X >= 0 &&
                                point.X + field.ActualWidth <= size.Width + 1, "clipped " + name + " at " + dpi);
                        }
                        if (dpi == 144 && Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1")
                        {
                            var image = new RenderTargetBitmap(pixels, height, dpi, dpi, PixelFormats.Pbgra32);
                            image.Render(view);
                            var encoder = new PngBitmapEncoder();
                            encoder.Frames.Add(BitmapFrame.Create(image));
                            using (var file = File.Create("work/review-docked-150.png")) encoder.Save(file);
                        }
                    }
                }
                finally { view?.Release(); pane.Shutdown(); }
            }
        }

        private static void MeasureWorkspace(Word.Application app, string root)
        {
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            {
                var views = new Dictionary<string, PaneViewport>();
                var modules = new Dictionary<string, FrameworkElement>();
                var commands = new[] { ReviewCommand.OpenReview, ReviewCommand.OpenManuscript,
                    ReviewCommand.OpenLanguage, ReviewCommand.OpenScience, ReviewCommand.OpenSearch,
                    ReviewCommand.OpenRepairs, ReviewCommand.OpenTools, ReviewCommand.OpenStatistics, ReviewCommand.OpenFigures };
                int theme = FluentPalette.Mode;
                bool high = FluentPalette.HighContrast;
                var watch = System.Diagnostics.Stopwatch.StartNew();
                void Open(string name, string title, FrameworkElement content)
                {
                    if (!views.TryGetValue(name, out var view))
                    {
                        views.Add(name, view = new PaneViewport(content));
                        modules.Add(name, content);
                    }
                    AssertTrue(ReferenceEquals(modules[name], content), "recreated " + name);
                    Layout(view, 340, 700);
                }
                void Layout(PaneViewport view, double width, double height)
                {
                    view.Measure(new Size(width, height));
                    view.Arrange(new Rect(0, 0, width, height));
                    view.UpdateLayout();
                }
                var pane = new TaskPaneWPFControl(app, _ => { }, Open, () => true) { TimelineDirectory = root };
                try
                {
                    pane.RunReviewCommandAsync(commands[0]).GetAwaiter().GetResult();
                    double first = watch.Elapsed.TotalMilliseconds;
                    var latin = (ComboBox)pane.FindName("fmtLatin");
                    AssertTrue(latin.ItemsSource == null, "opening the review pane enumerated formatting fonts");
                    foreach (var command in commands.Skip(1)) pane.RunReviewCommandAsync(command).GetAwaiter().GetResult();
                    double all = watch.Elapsed.TotalMilliseconds;
                    var installed = latin.ItemsSource;
                    AssertTrue(installed != null && latin.Items.Count > 0 &&
                        ReferenceEquals(installed, ((ComboBox)pane.FindName("fmtEastAsian")).ItemsSource),
                        "format pane did not initialize installed fonts");
                    var input = (TextBox)pane.FindName("txtKeywordInput");
                    input.Text = "MoS₂";
                    input.Select(1, 2);
                    var warm = new List<double>();
                    for (int i = 0; i < 5; i++)
                        foreach (var command in commands)
                        {
                            watch.Restart();
                            pane.RunReviewCommandAsync(command).GetAwaiter().GetResult();
                            warm.Add(watch.Elapsed.TotalMilliseconds);
                        }
                    warm.Sort();
                    AssertTrue(ReferenceEquals(installed, latin.ItemsSource), "rebuilt installed fonts on module switch");
                    Console.WriteLine($"WORKSPACE {(app == null ? "WPF" : "Word+WPF")} first={first:F1}ms " +
                        $"all9={all:F1}ms switches={warm.Count} median={warm[warm.Count / 2]:F2}ms " +
                        $"p95={warm[(int)Math.Ceiling(warm.Count * 0.95) - 1]:F2}ms hosts={views.Count}");
                    AssertTrue(views.Count == 9 && views.Values.Distinct().Count() == 9, "host churn during switches");
                    if (app != null) return;

                    foreach (var field in new[] { input, (TextBox)pane.FindName("ruleSearch") })
                        AssertTrue(AutomationProperties.GetAcceleratorKey(field) == "Ctrl+F", "unannounced search shortcut");
                    foreach (var view in modules.Values.OfType<ModulePane>())
                    {
                        var page = ((Grid)view.FindName("body")).Children.OfType<Grid>().Single();
                        AssertTrue(!page.Children.OfType<ScrollViewer>().Any(v => v.IsTabStop), "extra scroll tab stop");
                    }
                    var status = (TextBlock)pane.FindName("txtFooterStatus");
                    status.Text = "正在核对稿件中的格式、标点和单位。按 Esc 可在当前 Word 操作结束后停止检查，已完成的修改会保留。";
                    ((Button)pane.FindName("btnCancelOperation")).Visibility = Visibility.Visible;
                    foreach (double scale in new[] { 1.0, 1.25, 1.5, 1.75, 2.0, 1.0 })
                    {
                        bool contrast = scale == 2;
                        FluentPalette.Configure(scale == 1 ? 1 : 2, contrast);
                        pane.ApplyPanePalette(contrast);
                        foreach (var pair in views)
                        {
                            var view = pair.Value;
                            var module = (UserControl)modules[pair.Key];
                            VisualTreeHelper.SetRootDpi(view, new DpiScale(scale, scale));
                            double clientWidth = PaneWidthPreferences.Default - 16 / 1.5;
                            Layout(view, clientWidth, 673);
                            AssertTrue(view.ScrollableWidth == 0 && Math.Abs(module.ActualWidth - clientWidth) < 1,
                                "default side pane width clipped " + pair.Key + " at " + scale);
                            Layout(view, 188, 520);
                            AssertTrue(!view.IsTabStop && view.ScrollableWidth > 0 && view.ScrollableHeight == 0 &&
                                module.ActualWidth >= 259 && module.ActualWidth <= view.ViewportWidth + view.ScrollableWidth + 1,
                                "inaccessible side pane " + pair.Key);
                            Layout(view, 640, 140);
                            AssertTrue(view.ScrollableWidth == 0 && view.ScrollableHeight > 0 &&
                                module.ActualHeight >= 299 && module.ActualHeight <= view.ViewportHeight + view.ScrollableHeight + 1,
                                "unreachable footer " + pair.Key);
                            Layout(view, 180, 135);
                            AssertTrue(view.ScrollableWidth > 0 && view.ScrollableHeight > 0, "floating pane clipped " + pair.Key);
                            AssertTrue(AutomationProperties.GetHelpText(view).Contains("Shift"), "missing wheel hint");
                            foreach (var part in new[] { "PART_HorizontalScrollBar", "PART_VerticalScrollBar" })
                            {
                                var bar = (ScrollBar)view.Template.FindName(part, view);
                                var thumb = (Thumb)bar.Template.FindName("handle", bar);
                                AssertTrue(thumb != null && ReferenceEquals(thumb.Background, pane.FindResource("PaneOutline")),
                                    "detached scroll bar palette " + pair.Key);
                            }
                            if (module is ModulePane native)
                            {
                                var cancel = (Button)native.FindName("cancel");
                                var description = (TextBlock)native.FindName("description");
                                AssertTrue(description.ActualHeight <= 55 && AutomationProperties.GetHelpText(cancel) == status.Text,
                                    "clipped progress not accessible " + pair.Key);
                            }
                            if (pair.Key == "format" && (scale == 1.5 || contrast))
                                RenderProfileElement(view, 234, 285, contrast ? "pane-contrast" : "pane-dark");
                            Layout(view, 340, 700);
                            AssertTrue(view.ScrollableWidth == 0 && view.ScrollableHeight == 0 &&
                                string.IsNullOrEmpty(AutomationProperties.GetHelpText(view)) &&
                                Math.Abs(module.ActualWidth - 340) < 1 && Math.Abs(module.ActualHeight - 700) < 1 &&
                                ReferenceEquals(module.Background, pane.FindResource("PaneSurface")) &&
                                ReferenceEquals(module.Foreground, pane.FindResource("PaneText")), "stale layout or theme " + pair.Key);
                            if (contrast)
                                AssertTrue(ReferenceEquals(module.Foreground, SystemColors.WindowTextBrush) &&
                                    ReferenceEquals(module.Background, SystemColors.WindowBrush), "high contrast " + pair.Key);
                        }
                    }
                    AssertTrue(input.Text == "MoS₂" && input.SelectionStart == 1 && input.SelectionLength == 2,
                        "window resize moved the caret or lost the draft");
                }
                finally
                {
                    pane.Shutdown();
                    foreach (var view in views.Values) view.Release();
                    FluentPalette.Configure(theme, high);
                }
            }
        }
    }
}
