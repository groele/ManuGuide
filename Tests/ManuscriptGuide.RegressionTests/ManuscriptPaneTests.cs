using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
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
        private static void RunManuscriptPaneTests()
        {
            Run("Manuscript page render fixtures", RenderManuscriptPages);
            Run("Native module roots coexist, retain drafts and share only their window's commands", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var views = new Dictionary<string, FrameworkElement>();
                    var titles = new HashSet<string>();
                    bool active = true;
                    int opens = 0;
                    var pane = new TaskPaneWPFControl(null, _ => { }, (key, title, root) =>
                    {
                        if (views.TryGetValue(key, out var old))
                            AssertTrue(ReferenceEquals(old, root), "replaced host " + key);
                        views[key] = root;
                        titles.Add(title);
                        opens++;
                    }, () => active);
                    var other = new TaskPaneWPFControl(null, _ => { }, (key, title, root) => opens++, () => !active);
                    try
                    {
                        AssertTrue(views.Count == 0, "created hidden hosts eagerly");
                        foreach (var command in new[] { ReviewCommand.OpenSearch, ReviewCommand.OpenLanguage,
                            ReviewCommand.OpenManuscript, ReviewCommand.OpenScience, ReviewCommand.OpenTools,
                            ReviewCommand.OpenRepairs, ReviewCommand.OpenReview })
                            pane.RunReviewCommandAsync(command).GetAwaiter().GetResult();
                        AssertTrue(views.Count == 7 && titles.Count == 7 && views.Values.Distinct().Count() == 7 &&
                            views["overview"] == pane && views.Values.OfType<ModulePane>().Count() == 6,
                            "module host collision");
                        var panels = new[] { "Overview", "Format", "Language", "Science", "Keyword", "Repairs", "Rules" };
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
                        AssertTrue(!font.IsEnabled, "detached format binding");
                        latin.IsChecked = true;
                        AssertTrue(font.IsEnabled, "broken format options");
                        var input = (TextBox)pane.FindName("txtKeywordInput");
                        var draft = (TextBox)pane.FindName("txtWhitelistCasing");
                        input.Text = "MoS2";
                        draft.Text = "draft";
                        pane.RunReviewCommandAsync(ReviewCommand.OpenSearch).GetAwaiter().GetResult();
                        pane.RunReviewCommandAsync(ReviewCommand.OpenTools).GetAwaiter().GetResult();
                        AssertTrue(opens == 9 && input.Text == "MoS2" && draft.Text == "draft" &&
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
                        AssertTrue(opens == 9 && ReferenceEquals(EventBus.CurrentReviewState, state),
                            "inactive window handled a command or reset the ribbon");
                    }
                    finally { pane.Shutdown(); other.Shutdown(); }
                }
            });
            RunBackupTest("Ribbon opens seven pages directly, preserves drafts and respects busy state", async root =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var pane = new TaskPaneWPFControl(null, _ => { });
                    try
                    {
                        T Find<T>(string name) where T : FrameworkElement => (T)pane.FindName(name);
                        string[] names = { "Overview", "Format", "Language", "Science", "Keyword", "Repairs", "Rules" };
                        ReviewCommand[] commands = { ReviewCommand.OpenReview, ReviewCommand.OpenManuscript,
                            ReviewCommand.OpenLanguage, ReviewCommand.OpenScience, ReviewCommand.OpenSearch,
                            ReviewCommand.OpenRepairs, ReviewCommand.OpenTools };
                        string[] titles = { "全文校对", "稿件调整", "文字规范", "科学排版", "检索与定位", "修复与清理", "备份与设置" };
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
                            AssertTrue(!apply.IsEnabled && (choice.HasFont || choice.HasParagraph), "empty or armed preset");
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
                        AssertTrue(rules.Count == 11 && rules.Count(c => c.IsChecked == true) == 9 &&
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

        private static void RunWordPaneTests()
        {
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
                        CheckBackup(pane.ReadFormatOptions().FontSize == 11 && !apply.IsEnabled &&
                            message.Text.Contains("已读取"), "sampling did not populate fields " + message.Text);
                        presets.SelectedIndex = 3;
                        await pane.RunFormattingAsync(false);
                        CheckBackup(apply.IsEnabled && message.Text.Contains("14") && doc.Range(0, 5).Font.Size == 11,
                            "preview changed or missed the selection " + message.Text);
                        ((CheckBox)pane.FindName("useBefore")).IsChecked = false;
                        CheckBackup(!apply.IsEnabled && presets.SelectedIndex == 0, "stale preset");
                        await pane.RunFormattingAsync(false);
                        doc.Range(7, 11).Select();
                        await pane.RunFormattingAsync(true);
                        CheckBackup(!apply.IsEnabled && doc.Content.Font.Size == 11 &&
                            EventBus.CurrentReviewState.CanNavigate, "stale selection wrote or discarded results");
                        doc.Range(0, 5).Select();
                        await pane.RunFormattingAsync(false);
                        await pane.RunFormattingAsync(true);
                        CheckBackup(!apply.IsEnabled && doc.Range(0, 5).Font.Size == 14 &&
                            doc.Range(7, 11).Font.Size == 11 && !EventBus.CurrentReviewState.CanNavigate,
                            "apply failed " + message.Text);
                        CheckBackup(doc.Undo(1) && doc.Content.Font.Size == 11 && notices.Count == 0, "undo");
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
