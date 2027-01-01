using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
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
