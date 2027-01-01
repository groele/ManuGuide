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
        private sealed class TestWindowPane : IWindowPane
        {
            private bool visible;
            internal Action<TestWindowPane> Changed;
            public bool Visible
            {
                get => visible;
                set
                {
                    if (visible == value) throw new Exception("redundant native visibility write");
                    visible = value;
                    Changed?.Invoke(this);
                }
            }
        }

        private static void RunManuscriptPaneTests()
        {
            Run("Science uses exactly three scanners, honours settings and opens only its own rules", () =>
            {
                var settings = new PluginSettings();
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    const string scope = DiagnosticModuleRegistry.Science;
                    var modules = DiagnosticModuleRegistry.FullScanModules.Where(m =>
                        DiagnosticModuleRegistry.Includes(scope, m.ModuleType)).Select(m => m.ModuleType).ToArray();
                    CheckBackup(modules.OrderBy(x => x).SequenceEqual(new[] { "data", "ital", "sub" }) &&
                        DiagnosticModuleRegistry.Find(scope) == null, "duplicate scanner or wrong scope");
                    var features = DiagnosticModuleRegistry.GetRequiredSnapshotFeatures(scope);
                    CheckBackup(features.HasFlag(SnapshotFeatures.Subscripts) && features.HasFlag(SnapshotFeatures.Italics),
                        "science missing font queries");
                    var pane = new TaskPaneWPFControl(null, _ => { });
                    try
                    {
                        T Find<T>(string name) where T : FrameworkElement => (T)pane.FindName(name);
                        pane.OnReviewRequested(ReviewCommand.OpenScience);
                        CheckBackup(Find<Button>("btnScienceFull").IsEnabled && Find<Button>("btnScienceSelection").IsEnabled &&
                            Find<TextBlock>("scienceSummary").Text.Contains("17 / 18"), "rule count");
                        Find<Button>("btnScienceRules").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        var groups = Find<StackPanel>("panelRuleToggles").Children.OfType<Expander>()
                            .Where(g => g.Visibility == Visibility.Visible && g.IsExpanded).Select(g => (string)g.Tag);
                        CheckBackup(Find<Grid>("panelRules").Visibility == Visibility.Visible &&
                            groups.OrderBy(x => x).SequenceEqual(modules.OrderBy(x => x)), "incorrect science filter");
                        foreach (string module in modules)
                            foreach (var rule in DiagnosticRuleRegistry.GetRulesForModule(module))
                                settings.EnabledRules[rule.Key] = false;
                        pane.OnScanTriggered(scope);
                        CheckBackup(Find<Grid>("panelScience").Visibility == Visibility.Visible &&
                            !Find<Button>("btnScienceFull").IsEnabled && !Find<Button>("btnScienceSelection").IsEnabled &&
                            DiagnosticModuleRegistry.GetRequiredSnapshotFeatures(scope) == SnapshotFeatures.StandardText,
                            "empty science rules should lead to settings");
                    }
                    finally { pane.Shutdown(); }
                }
            });
            Run("Document statistics share word rules and recognise sections without counting headings twice", () =>
            {
                var token = System.Threading.CancellationToken.None;
                var data = ManuscriptInsights.Read("1. Introduction\rHigh-quality samples 123.\r方法\r测试样品\rReferences\r[1] Smith.\r", false, false, token);
                AssertTrue(data.Sections.Count == 3 && data.Words == 5 && data.Han == 6 &&
                    data.Sections[0].Detail.Contains("英文词 2") && data.Sections[1].Detail.Contains("汉字 4"), "count or section scope");
                data = ManuscriptInsights.Read("A B\t图\u3000😀\r", false, false, token);
                AssertTrue(data.Characters == 4 && data.Words == 2 && data.Han == 1, "spaces or surrogate pairs");
                using (var stop = new System.Threading.CancellationTokenSource())
                {
                    stop.Cancel();
                    try { ManuscriptInsights.Read("Body", false, false, stop.Token); throw new Exception("ignored cancellation"); }
                    catch (OperationCanceledException) { }
                }
            });
            Run("Submission counts separate title, structured abstract, late methods, tables and end matter", () =>
            {
                const string cells = "Study goal\rSecond paragraph\r\aValue\r\a\r\a";
                string text = "Manuscript Title\rAbstract: First sentence.\rMethods\rAbstract method\rResults\rTwo more.\r" +
                    "Keywords: light, dark\r1. Introduction\rA high-quality study.\r" +
                    "2. Results and discussion\rFigure 1 shows data.\rFigure 1. Sample plot.\r" +
                    cells + "Conclusions\rFinal words.\rMETHODS\rSample preparation.\r" +
                    "Data availability\rUpon request.\rReferences\r[1] Smith A.\rSupplementary Information\rMethods\rNot main.\r";
                var data = ManuscriptInsights.Read(text, false, false, default, new[] { cells });
                AssertTrue(data.Total(ManuscriptInsights.Part.Main).Words == 8 &&
                    data.Total(ManuscriptInsights.Part.Abstract).Words == 6 &&
                    data.Total(ManuscriptInsights.Part.Methods).Words == 2 &&
                    data.Total(ManuscriptInsights.Part.Legends).Words == 3 &&
                    data.Total(ManuscriptInsights.Part.TableText).Words == 5 &&
                    data.Total(ManuscriptInsights.Part.References).Words == 2 &&
                    data.HasIntroduction && data.HasEnd && !data.TableUncertain && !data.Ambiguous,
                    "incorrect article totals " + string.Join("/", Enum.GetValues(typeof(ManuscriptInsights.Part))
                        .Cast<ManuscriptInsights.Part>().Select(p => p + "=" + data.Total(p).Words)));
                var chinese = ManuscriptInsights.Read("题名\r摘要：三四\r关键词：甲\r一、引言\r甲乙\r方法\r丙丁\r结果与讨论\r戊己\r图 1. 图片\r致谢\r其他\r", false, false, default);
                AssertTrue(chinese.Total(ManuscriptInsights.Part.Main).Han == 4 &&
                    chinese.Total(ManuscriptInsights.Part.Methods).Han == 2 &&
                    chinese.Total(ManuscriptInsights.Part.Abstract).Han == 2, "Chinese heading or caption");
                var none = ManuscriptInsights.Read("No headings in this selection.\r", false, false, default);
                AssertTrue(!none.HasBody && none.Words == 5, "substituted full text for unidentified body");
            });
            Run("Keywords close a structured abstract even when the main text starts without Introduction", () =>
            {
                var data = ManuscriptInsights.Read("Abstract\rMethods\rSummary methods.\rResults\rSummary results.\r" +
                    "  Keywords: light, dark\rMethods\rReal procedure.\rResults\rReal findings.\rReferences\rSmith.\r", false, false, default);
                AssertTrue(data.Total(ManuscriptInsights.Part.Abstract).Words == 4 &&
                    data.Total(ManuscriptInsights.Part.Main).Words == 2 && data.Total(ManuscriptInsights.Part.Methods).Words == 2 &&
                    !data.HasIntroduction, "structured abstract inflated body or method count");
                var chinese = ManuscriptInsights.Read("摘要\r方法\r样本\r结果\r显著\r关键词：分析\r结果\r正文内容\r参考文献\r", false, false, default);
                AssertTrue(chinese.Total(ManuscriptInsights.Part.Abstract).Han == 4 &&
                    chinese.Total(ManuscriptInsights.Part.Main).Han == 4 &&
                    chinese.Total(ManuscriptInsights.Part.Methods).Empty, "abstract headings leaked into Chinese article");
                var plain = ManuscriptInsights.Read("Abstract\rShort text.\rResults\rNo keywords here.\rReferences\rSmith.\r", false, false, default);
                AssertTrue(plain.Total(ManuscriptInsights.Part.Main).Words == 3 && plain.Ambiguous,
                    "a sentence mentioning keywords suppressed a possible real chapter");
            });
            Run("Figure inventory separates supplementary series, pairs bilingual captions and flags missing references", () =>
            {
                const string text = "See Figs. 1–3 and Table S1. See also [1].\rFigure 1. Data\r图 1. 数据\rFigure 3. More\r" +
                    "Figure 3. Duplicate\rTable S1. Supplement\rTable 1. No callout\rError! Reference source not found.\r" +
                    "References\r[1] Smith A. 2020. Title. Journal.\r[2] Other A. 2010. Study. Journal.\r";
                var data = ManuscriptInsights.Read(text, true, false, System.Threading.CancellationToken.None);
                AssertTrue(data.Figures == 2 && data.Tables == 2 && data.CitedFigures == 3 && data.CitedTables == 1 &&
                    data.Inventory.Count == 4, "wrong series totals or bilingual duplication");
                foreach (string term in new[] { "编号重复", "编号跳跃", "图 2 · 未找到对应题注", "表 1 · 未识别到正文引用", "交叉引用报错" })
                    AssertTrue(data.Problems.Any(row => row.Title.Contains(term)), "missing " + term);
                AssertTrue(!data.Problems.Any(row => row.Title.Contains("表 S1")) &&
                    data.Citations.Any(row => row.RuleId.StartsWith("numbered.")), "lost unambiguous reference");
                var legends = ManuscriptInsights.Read("See Fig. 1.\rReferences\r[1] The role of Figure 99.\rFigure Legends\rFigure 1. Summary.\r",
                    true, false, System.Threading.CancellationToken.None);
                AssertTrue(legends.Figures == 1 && legends.CitedFigures == 1 && legends.Problems.Count == 0,
                    "reference title leaked or trailing caption section omitted");
                var alternate = ManuscriptInsights.Read(text, true, true, System.Threading.CancellationToken.None);
                AssertTrue(alternate.Citations.Count > 0 && alternate.Citations.All(c => !c.RuleId.StartsWith("numbered.")), "wrong citation format");
            });
            Run("Switching modules hides every previous pane only in the requested Word window", () =>
            {
                var panes = new List<TestWindowPane>();
                var selection = new WindowPaneSelection(panes);
                var other = new TestWindowPane();
                new WindowPaneSelection(new[] { other }).Show(other);
                var format = new TestWindowPane();
                var repairs = new TestWindowPane();
                panes.AddRange(new[] { format, repairs });
                foreach (var pane in panes)
                    pane.Changed = changed =>
                    {
                        AssertTrue(panes.Count(p => p.Visible) <= 1, "old and new pane shown together");
                        selection.VisibilityChanged(changed);
                    };
                selection.Show(format);
                selection.Show(repairs);
                selection.Show(repairs);
                AssertTrue(!format.Visible && repairs.Visible && other.Visible, "wrong pane after repeated request");
                repairs.Visible = false;
                AssertTrue(!panes.Any(p => p.Visible), "close reopened a pane");
                selection.Show(format);
                repairs.Changed = selection.VisibilityChanged;
                repairs.Visible = true;
                AssertTrue(repairs.Visible && !format.Visible && other.Visible, "native reveal bypassed selection");
                var tools = new TestWindowPane();
                panes.Add(tools);
                repairs.Changed = changed =>
                {
                    selection.VisibilityChanged(changed);
                    if (!changed.Visible) selection.Show(tools);
                };
                selection.Show(format);
                AssertTrue(tools.Visible && !repairs.Visible && !format.Visible, "newest nested command lost");
            });
            RunBackupTest("Explicit rule settings keep existing switches and default only the new recovery points", root =>
            {
                string path = Path.Combine(root, "settings.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    const string legacy = "{\"OpenPaneOnStartup\":false,\"CompactReview\":true," +
                        "\"WhitelistCasing\":\"MoS₂, 稿件\",\"Colors\":{\"cap\":\"#315AB3\"}," +
                        "\"EnabledRules\":{\"global.auto_backup_before_bulk_fix\":false," +
                        "\"punc.fullwidth_punctuation\":false,\"cleanup.unit_nbsp\":true}}";
                    File.WriteAllText(path, legacy);
                    var original = File.ReadAllBytes(path);
                    void CheckSettings(bool points)
                    {
                        var value = SettingsManager.Current;
                        var rules = value.EnabledRules;
                        CheckBackup(string.IsNullOrEmpty(SettingsManager.LoadWarning) && !value.OpenPaneOnStartup &&
                            value.CompactReview && !rules["global.auto_backup_before_bulk_fix"] &&
                            !rules["punc.fullwidth_punctuation"] && rules["cleanup.unit_nbsp"] &&
                            value.WhitelistCasing == "MoS₂, 稿件" && value.Colors["cap"] == "#315AB3",
                            "upgrade changed the stored review, backup or rule preferences");
                        CheckBackup(rules["global.point_before_format"] == points &&
                            rules["global.point_before_restore"] == points, "recovery point defaults overrode a choice");
                    }
                    SettingsManager.Load();
                    CheckSettings(true);
                    CheckBackup(original.SequenceEqual(File.ReadAllBytes(path)), "loading rewrote the 3.10 settings file");
                    var edited = SettingsManager.CreateReadSnapshot();
                    edited.EnabledRules["global.point_before_format"] = false;
                    edited.EnabledRules["global.point_before_restore"] = false;
                    CheckBackup(SettingsManager.TrySave(edited, out var error), error);
                    SettingsManager.Load();
                    CheckSettings(false);
                }
                return System.Threading.Tasks.Task.CompletedTask;
            });
            RunBackupTest("Pane widths persist independently without replaying window reflows or untrusted values", root =>
            {
                string folder = Path.Combine(root, "layout");
                PaneWidthPreferences Open(string module) => new PaneWidthPreferences(module, folder);
                var older = Open("rules");
                var newer = Open("rules");
                CheckBackup(older.InitialWidth(1400) == 400 && !Directory.Exists(folder), "opening created a preference");
                older.Observe(1400, 400);
                older.Observe(1000, 350);
                older.Reset();
                older.Observe(1000, 410);
                CheckBackup(!Directory.Exists(folder), "initial layout, frame resize or redock wrote a preference");
                newer.Observe(1400, 400);
                newer.Observe(1400, 460);
                older.Observe(1000, 410);
                CheckBackup(Open("rules").InitialWidth(1400) == 460 && Open("rules").InitialWidth(720) == 360 &&
                    Open("rules").InitialWidth(440) == null && Open("rules").InitialWidth(1400) == 460,
                    "stale frame or narrow window replaced the saved width");
                older.Observe(1400, 460, 96, "A");
                older.Observe(1400, 310, 144, "A");
                older.Observe(1400, 352, 144, "B");
                older.Observe(1400, 0, 144, "B");
                older.Observe(1400, 360, 144, "B");
                older.Reset(); // floating, then docked again
                older.Observe(1400, 600, 144, "B");
                CheckBackup(Open("rules").InitialWidth(1400) == 460, "monitor or scale change replaced the saved width");
                older.Observe(1400, 630, 144, "B");
                CheckBackup(Open("rules").InitialWidth(1400) == 420, "failed to resume tracking after redock");
                older.Observe(1400, 690, 144, "B");
                foreach (var module in new[] { "overview", "keyword", "format", "language", "science", "repairs", "statistics", "figures" })
                {
                    var view = Open(module);
                    CheckBackup(view.InitialWidth(1400) == 400, "leaked another module's width");
                    view.Observe(1400, 400);
                    view.Observe(1400, 328);
                    CheckBackup(Open(module).InitialWidth(1400) == 328, "missing module width " + module);
                }
                var unknown = Open(@"..\unexpected");
                unknown.Observe(1400, 400);
                unknown.Observe(1400, 430);
                newer.Observe(1400, 32);
                newer.Observe(1400, 400);
                newer.Observe(1400, 760);
                newer.Observe(1400, 398);
                newer.Observe(820, 420);
                newer.Observe(820, 360);
                CheckBackup(Directory.GetFiles(root, "*", SearchOption.AllDirectories).Length == 9 &&
                    Open("rules").InitialWidth(1400) == 460, "unexpected layout files or unsafe width");
                string file = Path.Combine(folder, "rules.dip");
                newer.Observe(1400, 460);
                using (File.Open(file, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                {
                    CheckBackup(Open("rules").InitialWidth(1400) == 400, "busy preference blocked pane");
                    newer.Observe(1400, 402);
                }
                CheckBackup(Open("rules").InitialWidth(1400) == 460 &&
                    !Directory.GetFiles(folder, "*.tmp").Any(), "failed save left partial settings");
                foreach (var invalid in new[] { "", "001", "999", "3x2", new string('4', 1024) })
                {
                    File.WriteAllText(file, invalid);
                    CheckBackup(Open("rules").InitialWidth(1400) == 400, "unsafe width accepted");
                }
                return System.Threading.Tasks.Task.CompletedTask;
            });
            RunBackupTest("Restore all pane widths clears only known preferences, reapplies DPI and keeps drafts", root =>
            {
                var narrow = new PaneWidthPreferences("overview", root);
                narrow.Observe(1400, 400);
                narrow.Observe(1400, 280);
                File.WriteAllText(Path.Combine(root, "format.dip"), "526");
                File.WriteAllText(Path.Combine(root, "other.dip"), "640");
                int resets = 0;
                var pane = new TaskPaneWPFControl(null, _ => { }, null, () => true, () =>
                {
                    resets++;
                    narrow.RestoreSessionDefault();
                    return PaneWidthPreferences.RestoreDefaults(root);
                });
                try
                {
                    var button = (Button)pane.FindName("btnRestoreWidths");
                    var search = (TextBox)pane.FindName("ruleSearch");
                    search.Text = "单位";
                    CheckBackup(button.IsEnabled && narrow.InitialWidth(1400, 144) == 420, "fixture width");
                    button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    CheckBackup(resets == 1 && search.Text == "单位" && narrow.InitialWidth(1400, 144) == 600 &&
                        narrow.InitialWidth(680, 144) == 510 && new PaneWidthPreferences("format", root).InitialWidth(1400) == 400 &&
                        File.ReadAllText(Path.Combine(root, "other.dip")) == "640", "reset changed unrelated data or lost clamp");
                    narrow.Observe(1400, 600, 144);
                    narrow.Observe(1400, 675, 144);
                    CheckBackup(new PaneWidthPreferences("overview", root).InitialWidth(1400, 144) == 675,
                        "manual resizing no longer works after restoring defaults");
                }
                finally { pane.Shutdown(); }
                return System.Threading.Tasks.Task.CompletedTask;
            });
            RunBackupTest("Docked widths scale with the monitor and keep the user size through a temporary clamp", root =>
            {
                var width = new PaneWidthPreferences("overview", root);
                var frame = PaneWidthPreferences.FrameDips(1091);
                CheckBackup(frame == 1454 && width.InitialWidth(frame, 144) == 600, "2160 px Word frame at 150%");
                CheckBackup(PaneWidthPreferences.WidthUnits(144, 376, 361 / 1.5) == 144 &&
                    PaneWidthPreferences.WidthUnits(144, 400, 389) == 96 &&
                    PaneWidthPreferences.WidthUnits(144, 300, 389) == 72 &&
                    PaneWidthPreferences.WidthUnits(144, 0, 0) == 144, "mounted pane unit calibration");
                File.WriteAllText(Path.Combine(root, "overview.width"), "531");
                CheckBackup(new PaneWidthPreferences("overview", root).InitialWidth(frame, 144) == 600,
                    "treated raw pixels as logical units");
                foreach (int dpi in new[] { 96, 120, 144, 168, 192 })
                {
                    int target = width.InitialWidth(frame, dpi).Value;
                    CheckBackup(target == 400 * dpi / 96 && width.NeedsLayout(frame, dpi, "A"), "missed DPI transition");
                    width.Observe(frame, target, dpi, "A");
                    CheckBackup(!width.NeedsLayout(frame, dpi, "A"), "would override a splitter drag");
                }
                width.Observe(frame, 350, 192, "A");
                CheckBackup(!width.NeedsLayout(frame, 192, "A"), "narrow drag reset the frame baseline");
                width.Observe(frame, 800, 192, "A");
                width.Observe(frame, 910, 192, "A");
                CheckBackup(width.InitialWidth(frame, 96) == 455 && width.InitialWidth(frame, 192) == 910 &&
                    width.Constrained(720) && width.InitialWidth(720, 144) == 540, "clamp or round-trip failed");
                width.Observe(720, 540, 144, "B");
                width.Reset();
                CheckBackup(!width.Constrained(frame) && width.InitialWidth(frame, 192) == 910 &&
                    new PaneWidthPreferences("overview", root).InitialWidth(frame, 96) == 455,
                    "monitor change or Word resize overwrote user width");
                return System.Threading.Tasks.Task.CompletedTask;
            });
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

        private static void RunWordInsightsTests()
        {
            RunBackupTest("Word statistics, figure navigation and science checks preserve edits and isolate the selection", async root =>
            {
                // Word may reject the first automation call while opening a blank
                // document. Only retry rejected fixture operations, never assertions.
                void WordFixture(Action action)
                {
                    for (int attempt = 0; ; attempt++)
                    {
                        try { action(); return; }
                        catch (System.Runtime.InteropServices.COMException ex) when (attempt < 15 &&
                            (ex.ErrorCode == unchecked((int)0x80010001) || ex.ErrorCode == unchecked((int)0x8001010A)))
                        { System.Threading.Thread.Sleep(200); }
                    }
                }
                var app = new Word.Application();
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    {
                        WordFixture(() => app.Visible = false);
                        WordFixture(() => app.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone);
                        WordFixture(() => app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable);
                        WordFixture(() => doc = app.Documents.Add());
                        WordFixture(() => doc.Content.Text = "Introduction\rAlpha beta. See Fig. 1 and Fig. 2 [1].\rMethods\rMethods text.\rFigure 1. Sample\rReferences\r[1] Smith. Example.\r");
                        string original = null;
                        WordFixture(() => original = doc.Content.Text);
                        int at = original.IndexOf("Alpha beta", StringComparison.Ordinal);
                        WordFixture(() => doc.Range(at, at + 10).Select());
                        pane = new TaskPaneWPFControl(app, _ => { });
                        T Find<T>(string name) where T : FrameworkElement => (T)pane.FindName(name);
                        await pane.RunReviewCommandAsync(ReviewCommand.SelectionStats);
                        RenderProfilePage(pane, "stats-selection", "statisticsTotal");
                        CheckBackup(Find<TextBlock>("statisticsTotal").Text.Contains("英文词 2") && app.Selection.Start == at &&
                            app.Selection.End == at + 10, "selection changed or wrong scope " + Find<TextBlock>("statisticsStatus").Text);
                        await pane.RunReviewCommandAsync(ReviewCommand.LengthGoal);
                        var limit = Find<TextBox>("lengthLimit");
                        limit.Text = "20";
                        var bodyCount = Find<TextBlock>("bodyTotal");
                        var status = Find<TextBlock>("lengthStatus");
                        CheckBackup(bodyCount.Text == "8 词" && status.Text.Contains("剩余 12"), "wrong body goal " + status.Text + bodyCount.Text);
                        var methods = Find<CheckBox>("includeMethods");
                        methods.IsChecked = false;
                        methods.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(bodyCount.Text == "6 词" && status.Text.Contains("剩余 14"), "method switch " + status.Text);
                        var target = Find<ComboBox>("lengthScope");
                        target.SelectedIndex = 1;
                        CheckBackup(status.Text.Contains("未识别") && Find<ProgressBar>("lengthProgress").Visibility == Visibility.Collapsed,
                            "missing abstract treated as zero");
                        target.SelectedIndex = 2;
                        CheckBackup(status.Text.Contains("剩余 5"), "wrong whole goal");
                        limit.Text = "10";
                        CheckBackup(Find<TextBlock>("lengthStatus").Text.Contains("超出 5"), "expected over-limit hint");
                        limit.Text = "0";
                        CheckBackup(Find<ProgressBar>("lengthProgress").Visibility == Visibility.Collapsed, "invalid limit");
                        limit.Text = "20";
                        RenderProfilePage(pane, "stats-goal", "lengthLimit");
                        await pane.RunReviewCommandAsync(ReviewCommand.ChapterStats);
                        CheckBackup(Find<StackPanel>("statisticsRows").Children.OfType<ProgressBar>().Count() == 3,
                            "missing chapter proportions");
                        CheckBackup(Find<StackPanel>("statisticsRows").Children.Count >= 4, "no sections");
                        RenderProfilePage(pane, "stats-live", "statisticsRows");
                        await pane.RunReviewCommandAsync(ReviewCommand.RefreshFigures);
                        CheckBackup(Find<TextBlock>("figuresTotal").Text.Contains("图题 1") &&
                            Find<StackPanel>("figuresRows").Children.Count >= 2, "no figures " + Find<TextBlock>("figuresStatus").Text);
                        RenderProfilePage(pane, "figures-live", "figuresRows");
                        await pane.RunReviewCommandAsync(ReviewCommand.CaptionIndex);
                        CheckBackup(Find<ComboBox>("figureFilter").SelectedIndex == 1, "directory route");
                        RenderProfilePage(pane, "figures-index", "figureFilter");
                        await pane.RunReviewCommandAsync(ReviewCommand.Literature);
                        CheckBackup(Find<ComboBox>("figureFilter").SelectedIndex == 2, "literature route");
                        RenderProfilePage(pane, "figures-citations", "figureFilter");
                        await pane.RunReviewCommandAsync(ReviewCommand.CrossLinks);
                        CheckBackup(Find<ComboBox>("figureFilter").SelectedIndex == 3, "cross-link route");
                        RenderProfilePage(pane, "figures-links", "figureFilter");
                        var links = Find<StackPanel>("figuresRows").Children.OfType<DockPanel>().First()
                            .Children.OfType<Button>().ToList();
                        links.Single(b => (string)b.Content == "原文").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(app.Selection.Text.Contains("Fig. 1 and Fig. 2"), "wrong reference destination");
                        links.Single(b => (string)b.Content == "题注").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(app.Selection.Text == "Figure 1. Sample", "wrong caption destination");
                        CheckBackup(pane.TryLocateInsight(true, "Figure 1. Sample") && app.Selection.Text == "Figure 1. Sample" &&
                            doc.Content.Text == original && !doc.Saved, "failed to locate or changed live text");
                        doc.Range(0, 1).Text = "X";
                        CheckBackup(!pane.TryLocateInsight(true, "Figure 1. Sample"), "accepted stale coordinates");
                        Find<ComboBox>("citationFormat").SelectedIndex = 1;
                        for (int n = 0; pane.BusyForBackup && n < 500; n++) await System.Threading.Tasks.Task.Delay(20);
                        CheckBackup(Find<StackPanel>("figuresResult").Visibility == Visibility.Visible &&
                            Find<TextBlock>("figuresStatus").Text.Contains("作者年份制"), "outdated citation format");
                        doc.Content.Text = "Title\rAbstract: Summary text.\rIntroduction\rSample project.\rResults\rData point.\rMethods\rFast scans.\rReferences\rSmith.\r";
                        int insert = doc.Content.Text.IndexOf("Results", StringComparison.Ordinal);
                        var table = doc.Tables.Add(doc.Range(insert, insert), 1, 1);
                        table.Cell(1, 1).Range.Text = "Cell text\rsecond paragraph";
                        var before = doc.Content.Text;
                        methods.IsChecked = true;
                        target.SelectedIndex = 0;
                        await pane.RunReviewCommandAsync(ReviewCommand.RefreshStatistics);
                        CheckBackup(bodyCount.Text == "6 词" && Find<TextBlock>("bodyParts").Text.Contains("摘要 2 词") &&
                            Find<TextBlock>("statisticsDetail").Text.Contains("表格 4 词") && doc.Content.Text == before,
                            "Word table leaked into body " + bodyCount.Text + Find<TextBlock>("statisticsDetail").Text);
                        RenderProfilePage(pane, "stats-body", "bodyTotal");
                        const string segment = "At 300K, x = 5 in MoS2.";
                        const string body = segment + " Another 600K.  Extra space. $800K$\rReferences\r900K\r";
                        doc.Content.Text = body;
                        doc.Content.Font.Italic = 0;
                        doc.Content.Font.Subscript = 0;
                        // Word supplies its own terminal paragraph mark when assigning a story.
                        string baseline = doc.Content.Text;
                        CheckBackup(baseline.TrimEnd('\r') == body.TrimEnd('\r'), "science fixture mismatch");
                        var results = Find<ListBox>("itemsIssueList");
                        async System.Threading.Tasks.Task ClickAndWait(string name)
                        {
                            Find<Button>(name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                            for (int n = 0; pane.BusyForBackup && n < 500; n++)
                                await System.Threading.Tasks.Task.Delay(20);
                            CheckBackup(!pane.BusyForBackup, "science timed out " + name);
                        }
                        await pane.RunReviewCommandAsync(ReviewCommand.OpenScience);
                        doc.Range(0, segment.Length).Select();
                        await ClickAndWait("btnScienceSelection");
                        var selected = results.Items.Cast<IssueItem>().ToArray();
                        CheckBackup(selected.Select(i => i.Type).Distinct().OrderBy(x => x)
                            .SequenceEqual(new[] { "data", "ital", "sub" }) &&
                            selected.All(i => i.End <= segment.Length) && Find<TextBlock>("txtTitleText").Text.Contains("选区"),
                            "science selection " + string.Join(",", selected.Select(i => i.Type)) + Find<TextBlock>("txtFooterStatus").Text);
                        await pane.RunReviewCommandAsync(ReviewCommand.OpenScience);
                        await ClickAndWait("btnScienceFull");
                        var full = results.Items.Cast<IssueItem>().ToArray();
                        CheckBackup(full.Length == selected.Length + 1 && full.Any(i => i.Start >= segment.Length) &&
                            full.All(i => DiagnosticModuleRegistry.IsScienceModule(i.Type) && i.End < body.IndexOf('$')) &&
                            doc.Content.Text == baseline, "full science leaked scopes or edited text " + string.Join(",", full.Select(i => i.Type + i.Start)));
                        RenderProfilePage(pane, "science-full", "itemsIssueList");
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { WordFixture(() => doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges)); }
                    finally { WordFixture(() => app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges)); }
                }
            });
        }

        private static void RunWordPaneTests()
        {
            RunWordInsightsTests();
            RunBackupTest("Word large manuscript workspace startup and warm module switches", root =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                try
                {
                    app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                    doc = app.Documents.Add();
                    doc.Content.Text = string.Concat(Enumerable.Repeat("Research manuscript. 稿件中的正文段落。\r", 5000));
                    int length = doc.Content.End;
                    Console.WriteLine("WORKSPACE Word manuscript length=" + length);
                    MeasureWorkspace(app, root);
                    AssertTrue(length > 100000 && doc.Content.End == length && !doc.Saved, "altered Word manuscript");
                    return System.Threading.Tasks.Task.CompletedTask;
                }
                finally
                {
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
            RunBackupTest("Word pane previews, invalidates, applies, undoes and clears outdated results", async root =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    {
                        app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = app.Documents.Add();
                        doc.Content.Text = "Alpha  beta.\rSecond paragraph.\rTODO";
                        doc.Content.Font.Size = 11;
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(app, notices.Add);
                        var presets = (ComboBox)pane.FindName("formatPreset");
                        var apply = (Button)pane.FindName("btnFormatApply");
                        var message = (TextBlock)pane.FindName("formatMessage");
                        CheckBackup(await pane.RunScanAsync("cleanup") && EventBus.CurrentReviewState.CanFix, "cleanup entry");
                        CheckBackup(await pane.RunScanAsync("consistency") && EventBus.CurrentReviewState.CanNavigate &&
                            !EventBus.CurrentReviewState.CanFix, "manual only entry");
                        await pane.RunReviewCommandAsync(ReviewCommand.Formatting);
                        doc.Range(0, 5).Select();
                        ((Button)pane.FindName("btnSample")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(pane.ReadFormatOptions().FontSize == 11 && !pane.HasFormattingPreview && apply.IsEnabled &&
                            message.Text.Contains("已读取"), "sampling did not populate fields " + message.Text);
                        presets.SelectedIndex = 3;
                        await pane.RunFormattingAsync(false);
                        CheckBackup(apply.IsEnabled && message.Text.Contains("14") && doc.Range(0, 5).Font.Size == 11,
                            "preview changed or missed the selection " + message.Text);
                        ((CheckBox)pane.FindName("useBefore")).IsChecked = false;
                        CheckBackup(!pane.HasFormattingPreview && apply.IsEnabled && presets.SelectedIndex == 0, "stale preset");
                        await pane.RunFormattingAsync(false);
                        doc.Range(7, 11).Select();
                        await pane.RunFormattingAsync(true);
                        CheckBackup(!pane.HasFormattingPreview && doc.Content.Font.Size == 11 &&
                            EventBus.CurrentReviewState.CanNavigate, "stale selection wrote or discarded results");
                        doc.Range(0, 5).Select();
                        await pane.RunFormattingAsync(false);
                        await pane.RunFormattingAsync(true);
                        CheckBackup(!pane.HasFormattingPreview && doc.Range(0, 5).Font.Size == 14 &&
                            doc.Range(7, 11).Font.Size == 11 && !EventBus.CurrentReviewState.CanNavigate,
                            "apply failed " + message.Text);
                        CheckBackup(doc.Undo(1) && doc.Content.Font.Size == 11 && notices.Count == 0, "undo");
                        // The preceding custom edit already selected "Custom". Selecting
                        // index zero again leaves the 14 pt and paragraph options checked.
                        CheckBackup(presets.SelectedIndex == 0 && pane.ReadFormatOptions().FontSize == 14,
                            "Word undo should not silently clear other selected formatting options");
                        ((DockPanel)presets.Parent).Children.OfType<Button>().Single(b => (string)b.Content == "重置")
                            .RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(!apply.IsEnabled, "reset did not clear the previous formatting options");
                        doc.Range(0, 5).Select();
                        var fonts = (ComboBox)pane.FindName("fmtLatin");
                        var oldLatin = doc.Range(0, 5).Font.NameAscii;
                        var oldEastAsian = doc.Range(0, 5).Font.NameFarEast;
                        var adjacent = doc.Range(7, 11).Font.NameAscii;
                        fonts.SelectedItem = "Arial";
                        CheckBackup(apply.IsEnabled && !pane.HasFormattingPreview && fonts.SelectedIndex >= 0 &&
                            ((CheckBox)pane.FindName("useLatin")).IsChecked == true, "direct font disabled");
                        await pane.RunFormattingAsync(true);
                        CheckBackup(doc.Range(0, 5).Font.NameAscii == "Arial", "direct Latin font " + message.Text);
                        CheckBackup(doc.Range(0, 5).Font.NameFarEast == oldEastAsian, "changed East Asian font");
                        CheckBackup(doc.Range(0, 5).Font.Size == 11, "changed unrelated size");
                        CheckBackup(doc.Range(7, 11).Font.NameAscii == adjacent, "changed adjacent text");
                        CheckBackup(doc.Undo(1) && doc.Range(0, 5).Font.NameAscii == oldLatin,
                            "direct font undo failed " + message.Text);
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }
    }
}
