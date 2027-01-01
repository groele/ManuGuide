using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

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
            RunManuscriptPanePart2Tests();
        }
    }
}
