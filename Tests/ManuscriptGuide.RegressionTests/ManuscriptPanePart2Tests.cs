using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunManuscriptPanePart2Tests()
        {
            Run("Review pane fits the measured Word client at 100 to 200 percent", TestDockedReviewWidth);

            RunBackupTest("Workspace first open, repeated switching, DPI transitions and accessible small hosts", root =>
            {
                MeasureWorkspace(null, root);
                return System.Threading.Tasks.Task.CompletedTask;
            });

            Run("Floating pane passes wheel input at form edges and reveals keyboard targets", TestFloatingPaneInput);

            Run("Manuscript page render fixtures", RenderManuscriptPages);

            Run("Nine independent module roots switch one at a time and retain drafts", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var views = new Dictionary<string, FrameworkElement>();
                    var hosts = new Dictionary<string, TestWindowPane>();
                    var selection = new WindowPaneSelection(hosts.Values);
                    var titles = new HashSet<string>();
                    bool active = true;
                    int opens = 0;
                    var pane = new TaskPaneWPFControl(null, _ => { }, (key, title, root) =>
                    {
                        if (views.TryGetValue(key, out var old))
                            AssertTrue(ReferenceEquals(old, root), "replaced host " + key);
                        views[key] = root;
                        if (!hosts.TryGetValue(key, out var host)) hosts[key] = host = new TestWindowPane();
                        selection.Show(host);
                        AssertTrue(host.Visible && hosts.Values.Count(p => p.Visible) == 1, "multiple visible panes at " + key);
                        titles.Add(title);
                        opens++;
                    }, () => active);
                    var other = new TaskPaneWPFControl(null, _ => { }, (key, title, root) => opens++, () => !active);
                    try
                    {
                        AssertTrue(views.Count == 0, "created hidden hosts eagerly");
                        foreach (var command in new[] { ReviewCommand.OpenSearch, ReviewCommand.OpenLanguage,
                            ReviewCommand.OpenManuscript, ReviewCommand.OpenScience, ReviewCommand.OpenStatistics, ReviewCommand.OpenFigures, ReviewCommand.OpenTools,
                            ReviewCommand.OpenRepairs, ReviewCommand.OpenReview })
                            pane.RunReviewCommandAsync(command).GetAwaiter().GetResult();
                        AssertTrue(views.Count == 9 && titles.Count == 9 && views.Values.Distinct().Count() == 9 &&
                            views["overview"] == pane && views.Values.OfType<ModulePane>().Count() == 8,
                            "module host collision");
                        var panels = new[] { "Overview", "Format", "Language", "Science", "Keyword", "Repairs", "Rules", "Statistics", "Figures" };
                        foreach (var name in panels)
                        {
                            var page = (Grid)pane.FindName("panel" + name);
                            var root = views[(string)page.Tag];
                            root.Measure(new Size(340, 700));
                            root.Arrange(new Rect(0, 0, 340, 700));
                            root.UpdateLayout();
                            AssertTrue(page.Visibility == Visibility.Visible && root.IsAncestorOf(page) &&
                                page.ActualWidth > 250 && page.ActualHeight > 300, "missing content " + name);
                            AssertTrue(ReferenceEquals(page.FindResource("PaneSurface"), pane.FindResource("PaneSurface")),
                                "incorrect theme " + name);
                            if (root is ModulePane view)
                            {
                                AssertTrue(AutomationProperties.GetName(view) == AutomationProperties.GetName(page) &&
                                    AutomationProperties.GetAutomationId(view) == "ManuCheck." + page.Tag &&
                                    AutomationProperties.GetName((Button)view.FindName("results")) == "查看校对结果" &&
                                    AutomationProperties.GetAcceleratorKey((Button)view.FindName("cancel")) == "Esc" &&
                                    AutomationProperties.GetLabeledBy((ProgressBar)view.FindName("progress")) == view.FindName("description"),
                                    "missing module status or keyboard accessibility " + name);
                            }
                            if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" && Directory.Exists("work"))
                            {
                                var image = new RenderTargetBitmap(340, 700, 96, 96, PixelFormats.Pbgra32);
                                image.Render(root);
                                var encoder = new PngBitmapEncoder();
                                encoder.Frames.Add(BitmapFrame.Create(image));
                                using (var output = File.Create("work/pane-" + name + ".png")) encoder.Save(output);
                            }
                        }
                        var latin = (CheckBox)pane.FindName("useLatin");
                        var font = (ComboBox)pane.FindName("fmtLatin");
                        latin.IsChecked = false;
                        AssertTrue(font.IsEnabled, "font picker requires an extra click");
                        font.SelectedIndex = font.SelectedIndex == 0 ? 1 : 0;
                        AssertTrue(latin.IsChecked == true, "font change did not enable its own field");
                        var input = (TextBox)pane.FindName("txtKeywordInput");
                        var draft = (TextBox)pane.FindName("txtWhitelistCasing");
                        input.Text = "MoS2";
                        draft.Text = "draft";
                        pane.RunReviewCommandAsync(ReviewCommand.OpenSearch).GetAwaiter().GetResult();
                        pane.RunReviewCommandAsync(ReviewCommand.OpenTools).GetAwaiter().GetResult();
                        AssertTrue(opens == 11 && input.Text == "MoS2" && draft.Text == "draft" &&
                            ((TextBox)other.FindName("txtKeywordInput")).Text != input.Text, "lost or leaked draft");
                        var status = (TextBlock)pane.FindName("txtFooterStatus");
                        status.Text = "working";
                        AssertTrue(views.Values.OfType<ModulePane>().All(v =>
                            ((TextBlock)v.FindName("description")).Text == status.Text), "detached progress");
                        active = false;
                        var state = EventBus.CurrentReviewState;
                        pane.RunReviewCommandAsync(ReviewCommand.OpenSearch).GetAwaiter().GetResult();
                        EventBus.TriggerReview(ReviewCommand.OpenSearch);
                        pane.Shutdown();
                        AssertTrue(opens == 11 && ReferenceEquals(EventBus.CurrentReviewState, state),
                            "inactive window handled a command or reset the ribbon");
                    }
                    finally { pane.Shutdown(); other.Shutdown(); }
                }
            });

            RunBackupTest("Ribbon opens nine pages directly, preserves drafts and respects busy state", async root =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var pane = new TaskPaneWPFControl(null, _ => { });
                    try
                    {
                        T Find<T>(string name) where T : FrameworkElement => (T)pane.FindName(name);
                        string[] names = { "Overview", "Format", "Language", "Science", "Keyword", "Repairs", "Rules", "Statistics", "Figures" };
                        ReviewCommand[] commands = { ReviewCommand.OpenReview, ReviewCommand.OpenManuscript,
                            ReviewCommand.OpenLanguage, ReviewCommand.OpenScience, ReviewCommand.OpenSearch,
                            ReviewCommand.OpenRepairs, ReviewCommand.OpenTools, ReviewCommand.OpenStatistics, ReviewCommand.OpenFigures };
                        string[] titles = { "全文校对", "稿件调整", "文字规范", "科学排版", "检索与定位", "修复与清理", "备份与设置", "文档统计", "图表与引用" };
                        CheckBackup(pane.FindName("functionMenu") == null && pane.FindName("paneNavigation") == null,
                            "duplicate sidebar menu");
                        var gate = (OperationCoordinator)pane.GetType().GetField("operations", BindingFlags.Instance |
                            BindingFlags.NonPublic).GetValue(pane);
                        for (int i = 0; i < commands.Length; ++i)
                        {
                            pane.Visibility = Visibility.Collapsed;
                            EventBus.TriggerReview(commands[i]);
                            EventBus.TriggerReview(commands[i]);
                            CheckBackup(pane.Visibility == Visibility.Visible && !gate.Busy &&
                                names.Where(n => Find<Grid>("panel" + n).Visibility == Visibility.Visible).Single() == names[i],
                                "incorrect destination " + commands[i]);
                            CheckBackup(Find<TextBlock>("currentFunction").Text == titles[i], "incorrect pane title " + names[i]);
                            if (i == 2 || i == 3)
                            {
                                var list = Find<StackPanel>(i == 2 ? "languageList" : "scienceList");
                                var modules = list.Children.OfType<Button>().Select(b => b.Tag as string);
                                CheckBackup(modules.SequenceEqual(i == 2 ? new[] { "punc","cap","dash","word" } :
                                    new[] { "data","sub","ital" }), "misrouted diagnostic");
                                RenderProfilePage(pane, names[i].ToLowerInvariant(), list.Name);
                            }
                            if (i == 4)
                            {
                                Find<TextBox>("txtKeywordInput").Text = "MoS₂";
                                Find<RadioButton>("radColorGreen").IsChecked = true;
                            }
                            if (i == 5)
                            {
                                RenderProfilePage(pane, "repairs", "btnTextCleanup", "btnInspectReview", "btnClearReviewMarks");
                                CheckBackup(Find<Button>("btnInspectReview").Content.ToString() == "开始全文检测" &&
                                    !Find<Button>("btnShowFixable").IsEnabled &&
                                    !Find<Button>("btnRestoreReview").IsEnabled, "empty review arms corrections");
                            }
                        }
                        Find<TextBox>("txtWhitelistCasing").Text = "Moire";
                        EventBus.TriggerReview(ReviewCommand.OpenSearch);
                        CheckBackup(Find<TextBox>("txtKeywordInput").Text == "MoS₂" && Find<RadioButton>("radColorGreen").IsChecked == true,
                            "search draft reset");
                        using (var active = await gate.StartAsync("synthetic", OperationKind.Repair))
                        {
                            foreach (var cmd in commands)
                            {
                                pane.Visibility = Visibility.Collapsed;
                                EventBus.TriggerReview(cmd);
                                CheckBackup(Find<Grid>("panelKeyword").Visibility == Visibility.Visible &&
                                    pane.Visibility == Visibility.Visible && !active.Token.IsCancellationRequested && gate.Active == active, "interrupted active task");
                            }
                        }
                        EventBus.TriggerReview(ReviewCommand.OpenTools);
                        CheckBackup(!gate.Busy && Find<TextBox>("txtWhitelistCasing").Text == "Moire", "lost unsaved preferences");
                    }
                    finally { pane.Shutdown(); }
                }
            });

            RunBackupTest("Home compares two local files without a Word document, preserves bytes and recovers from identical paths", async root =>
            {
                string a = VersionDoc(Directory.CreateDirectory(Path.Combine(root, "a")).FullName, "正文", "Original.");
                string b = VersionDoc(Directory.CreateDirectory(Path.Combine(root, "b")).FullName, "正文", "Revision.");
                var old = File.ReadAllBytes(a);
                var current = File.ReadAllBytes(b);
                var pane = new TaskPaneWPFControl(null, _ => { });
                var other = new TaskPaneWPFControl(null, _ => { });
                try
                {
                    ImageSource Icon(TaskPaneWPFControl target) => ((DockPanel)((Button)((StackPanel)target.FindName("toolList"))
                        .Children[0]).Content).Children.OfType<Image>().First().Source;
                    CheckBackup(Icon(pane).IsFrozen && ReferenceEquals(Icon(pane), Icon(other)), "duplicate or mutable ribbon bitmap");
                    var button = (Button)pane.FindName("btnCompareFiles");
                    var status = (TextBlock)pane.FindName("txtFooterStatus");
                    var original = status.Text;
                    TaskPaneWPFControl.ComparisonCaptions(a, b, out string left, out string right);
                    CheckBackup(left != right, "same-name files have ambiguous labels");
                    bool blocked = false;
                    try { await pane.ComparePairAsync(a, a); }
                    catch (InvalidOperationException error) { blocked = error.Message.Contains("不同"); }
                    CheckBackup(blocked && button.IsEnabled && original == status.Text, "failure left busy controls");
                    var result = await pane.ComparePairAsync(a, b);
                    CheckBackup(result != null && result.Complete && result.Rows.Any(r => r.Left == "Original.") &&
                        result.Rows.Any(r => r.Right == "Revision.") && button.IsEnabled && original == status.Text,
                        "incorrect direction or footer");
                    CheckBackup(old.SequenceEqual(File.ReadAllBytes(a)) && current.SequenceEqual(File.ReadAllBytes(b)) &&
                        !Directory.EnumerateDirectories(root, ".git", SearchOption.AllDirectories).Any(), "modified the source directory");
                }
                finally { pane.Shutdown(); other.Shutdown(); }
            });

            Run("Both font pickers list installed families only and resolve Word aliases", () =>
            {
                var pane = new TaskPaneWPFControl(null, _ => { });
                try
                {
                    var latin = (ComboBox)pane.FindName("fmtLatin");
                    var chinese = (ComboBox)pane.FindName("fmtEastAsian");
                    var local = Fonts.SystemFontFamilies.Where(f => f.FamilyMaps.Count == 0).ToList();
                    var installed = new HashSet<string>(local.SelectMany(f => f.FamilyNames.Values), StringComparer.OrdinalIgnoreCase);
                    foreach (var picker in new[] { latin, chinese })
                    {
                        var options = picker.Items.Cast<string>().ToList();
                        AssertTrue(!picker.IsEditable && options.Count > 0 && options.All(installed.Contains) &&
                            options.Distinct(StringComparer.OrdinalIgnoreCase).Count() == options.Count, "invalid local font list");
                        AssertTrue(local.All(f => f.FamilyNames.Values.Any(options.Contains)), "missing installed family");
                    }
                    var initial = chinese.SelectedItem;
                    latin.SelectedIndex = 0;
                    AssertTrue(Equals(chinese.SelectedItem, initial), "font choices are coupled");
                    if (installed.Contains("SimSun") && installed.Contains("宋体"))
                        AssertTrue(LocalFontFamilies.Current.Resolve("SimSun") == "宋体", "unresolved Word font alias");
                    ((CheckBox)pane.FindName("useLatin")).IsChecked = true;
                    latin.SelectedIndex = -1;
                    try { pane.ReadFormatOptions(); }
                    catch (InvalidOperationException) { return; }
                    throw new InvalidOperationException("empty selection silently replaced a font");
                }
                finally { pane.Shutdown(); }
            });

            Run("Navigation, format presets and independently switchable manuscript rules", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var pane = new TaskPaneWPFControl();
                    try
                    {
                        var list = (StackPanel)pane.FindName("toolList");
                        var presets = (ComboBox)pane.FindName("formatPreset");
                        var apply = (Button)pane.FindName("btnFormatApply");
                        AssertTrue(list.Children.Count == 3 && !apply.IsEnabled, "tool entry points");
                        EventBus.TriggerReview(ReviewCommand.OpenManuscript);
                        AssertTrue(((Grid)pane.FindName("panelFormat")).Visibility == Visibility.Visible, "format page");
                        foreach (int n in new[] { 1, 2, 3, 4, 5 })
                        {
                            presets.SelectedIndex = n;
                            var choice = pane.ReadFormatOptions();
                            AssertTrue(!pane.HasFormattingPreview && apply.IsEnabled && (choice.HasFont || choice.HasParagraph), "empty or armed preset");
                            if (n == 1) AssertTrue(choice.LineSpacing == 2 && choice.LatinFont == "Times New Roman", "body preset");
                            if (n == 2) AssertTrue(choice.FirstLineChars == 2 && choice.EastAsianFont == "宋体", "Chinese preset");
                            if (n == 3) AssertTrue(choice.KeepWithNext == true && choice.KeepTogether == null, "heading preset");
                            if (n == 4) AssertTrue(choice.KeepTogether == true && choice.LineSpacing == 1, "caption preset");
                            if (n == 5) AssertTrue(!choice.HasFont && choice.SpaceAfter == 0 && choice.SpaceBefore == 0 &&
                                !choice.LineSpacing.HasValue && !choice.FirstLineChars.HasValue, "reset spacing preset");
                        }
                        ((CheckBox)pane.FindName("useAfter")).IsChecked = false;
                        AssertTrue(presets.SelectedIndex == 0 && !pane.ReadFormatOptions().SpaceAfter.HasValue, "custom override");
                        EventBus.TriggerReview(ReviewCommand.OpenTools);
                        var checks = (List<CheckBox>)pane.GetType().GetField("ruleCheckBoxes", BindingFlags.Instance | BindingFlags.NonPublic).GetValue(pane);
                        var rules = checks.Where(c => ((string)c.Tag).StartsWith("cleanup.") || ((string)c.Tag).StartsWith("consistency.")).ToList();
                        AssertTrue(rules.Count == 21 && rules.Count(c => c.IsChecked == true) == 19 &&
                            rules.All(c => (c.IsChecked == false) == ((string)c.Tag).EndsWith("_nbsp")), "wrong optional rule defaults");
                        foreach (var key in new[] { "btnFormatting", "btnConsistency", "btnCleanup" })
                        using (var icon = RibbonIcons.Create(key, 16))
                            AssertTrue(Enumerable.Range(0, 256).Count(i => icon.GetPixel(i % 16, i / 16).A > 16) > 18, "missing glyph " + key);
                    }
                    finally { pane.Shutdown(); }
                }
            });

            Run("Space previews and exported lists keep invisible changes legible", () =>
            {
                var gap = new IssueItem { OriginalText = "e  ", Context = "Th【e  】sample was recorded", Type = "cleanup", Subtype = "repeated_spaces" };
                AssertEqual("The··sample", gap.ReviewOriginal, "one-letter anchor needs context");
                AssertEqual("The·sample", gap.ShowSpacing("e "), "conserve adjacent words");
                AssertEqual("e  ", gap.OriginalText, "comparison widened Word source");
                var item = Row(0, "300 K", "300\u00a0K");
                item.Type = "cleanup";
                item.Subtype = "unit_nbsp";
                item.RuleId = "cleanup.unit_nbsp";
                var label = new TextBlock();
                SuggestionPreview.SetIssue(label, item);
                string html = ReviewPlan.Create(new[] { item }, "", ReviewFilter.All, null).ExportHtml("检查", "已完成");
                AssertEqual("300·K", item.ReviewOriginal, "visible source");
                AssertEqual("300⍽K", string.Concat(label.Inlines.Cast<System.Windows.Documents.Run>().Select(run => run.Text)), "visible runs");
                AssertTrue(System.Net.WebUtility.HtmlDecode(html).Contains("300⍽K"), "HTML should mark the non-breaking space");
                AssertEqual("300\u00a0K", item.RecommendFix, "preview must not change raw text");
            });
        }
    }
}
