using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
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
        private static void RunWordTitleProtectionTests()
        {
            Run("Plain text headings are recognized without promoting ordinary sentences or later title-case lines", () =>
            {
                bool Candidate(string line, string prefix = "") =>
                    WordTitleProtection.LooksLikeHeading(prefix + line + "\r", prefix.Length, prefix.Length + line.Length);
                AssertTrue(Candidate("Thermal Effects In Materials") && Candidate("2. Methods", "Body.\r") &&
                    Candidate("Results", "Body.\r"), "missing unstyled heading");
                AssertTrue(!Candidate("Thermal Effects In Materials.") &&
                    !Candidate("Thermal Effects In Materials", "Body.\r") &&
                    !Candidate("Results were recorded at 300K.") && !Candidate("300K") &&
                    !Candidate("Thermal Effects In Materials " + new string('x', 256)), "ordinary text was classified as a heading");
            });

            RunBackupTest("Word rejects style-only changes to a dirty scan and reclassifies the same text snapshot", async root =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                try
                {
                    doc = app.Documents.Add();
                    doc.Content.Text = "Thermal Effects In Materials\rMethods\rThermal Effects In Materials\rMethods are described.";
                    for (int i = 1; i <= 4; i++) SetTitleTestStyle(doc, i, Word.WdBuiltinStyle.wdStyleNormal);
                    var snapshot = CreateSnapshot(doc.Content.Text);
                    var rows = Enumerable.Range(1, 4).Select(i =>
                    {
                        int start = doc.Paragraphs[i].Range.Start;
                        return new IssueItem { Start = start, End = start + 7, OriginalText = snapshot.FullText.Substring(start, 7) };
                    }).ToArray();
                    await WordTitleProtection.MarkAsync(doc, snapshot, rows, CancellationToken.None);
                    CheckBackup(!doc.Saved && rows.All(row => !row.TitleUnknown) &&
                        rows.Select(row => row.IsHeading).SequenceEqual(new[] { true, true, false, false }),
                        "unstyled first line, section or ordinary body classification");
                    WordTitleProtection.Validate(doc, snapshot, rows);
                    void ExpectStale()
                    {
                        CheckBackup(!doc.Saved && doc.Content.Text == snapshot.FullText, "fixture changed text or saved");
                        try { WordTitleProtection.Validate(doc, snapshot, rows); }
                        catch (InvalidOperationException) { return; }
                        throw new InvalidOperationException("style-only change silently reused old permissions");
                    }
                    SetTitleTestStyle(doc, 3, Word.WdBuiltinStyle.wdStyleHeading1);
                    ExpectStale();
                    await WordTitleProtection.MarkAsync(doc, snapshot, rows, CancellationToken.None);
                    CheckBackup(rows[2].IsHeading && !rows[2].TitleUnknown, "cached text suppressed the new outline style");
                    WordTitleProtection.Validate(doc, snapshot, rows);
                    SetTitleTestStyle(doc, 3, Word.WdBuiltinStyle.wdStyleNormal);
                    ExpectStale();
                    await WordTitleProtection.MarkAsync(doc, snapshot, rows, CancellationToken.None);
                    CheckBackup(!rows[2].IsHeading && !rows[2].TitleUnknown, "normal style did not restore body eligibility");
                    var bold = doc.Paragraphs[3].Range;
                    bold.End--;
                    bold.Bold = -1;
                    ExpectStale();
                    await WordTitleProtection.MarkAsync(doc, snapshot, rows, CancellationToken.None);
                    CheckBackup(rows[2].IsHeading, "manually bold heading was eligible for automatic edits");
                    bold.Bold = 0;
                    var journal = new JournalStandard { Id = Guid.NewGuid().ToString("N"), Name = "Scope",
                        ScriptEnabled = true, RuleScript = "section \"物性\" [\"Thermal Effects In Materials\"]" };
                    var profile = new PluginSettings { ActiveJournalId = journal.Id };
                    profile.JournalStandards.Add(journal);
                    using (SettingsManager.UseReadSnapshot(profile))
                    {
                        await WordTitleProtection.MarkAsync(doc, snapshot, rows, CancellationToken.None);
                        CheckBackup(rows[2].IsHeading, "active journal alias was ignored");
                    }
                    await WordTitleProtection.MarkAsync(doc, snapshot, rows, CancellationToken.None);
                    CheckBackup(!rows[2].IsHeading, "journal alias leaked across profiles");
                    rows[0].End = rows[1].Start + 1;
                    await WordTitleProtection.MarkAsync(doc, snapshot, rows, CancellationToken.None);
                    CheckBackup(rows[0].TitleUnknown, "a cross-paragraph match received write permission");
                    ExpectStale();
                }
                finally
                {
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });

            RunBackupTest("Word full repair and result buttons share one non-writing grouped preview", async root =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    var settings = new PluginSettings();
                    settings.EnabledRules["global.auto_backup_before_bulk_fix"] = false;
                    using (SettingsManager.UseReadSnapshot(settings))
                    {
                        app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = app.Documents.Add();
                        doc.Content.Text = "300K\rSamples at 300K.";
                        SetTitleTestStyle(doc, 1, Word.WdBuiltinStyle.wdStyleHeading1);
                        SetTitleTestStyle(doc, 2, Word.WdBuiltinStyle.wdStyleNormal);
                        var original = doc.Content.Text;
                        var alerts = new System.Collections.Generic.List<string>();
                        pane = new TaskPaneWPFControl(app, alerts.Add) { TimelineDirectory = Path.Combine(root, "Backups") };
                        pane.OnFullFixRequested();
                        for (int i = 0; pane.BusyForBackup && i < 1500; i++)
                            await System.Threading.Tasks.Task.Delay(20);
                        var picker = (BatchRulePicker)pane.FindName("batchPicker");
                        var panel = (Grid)pane.FindName("panelRepairs");
                        var apply = (Button)picker.FindName("applyRules");
                        CheckBackup(!pane.BusyForBackup && panel.Visibility == Visibility.Visible &&
                            picker.Visibility == Visibility.Visible && alerts.Count == 0 &&
                            doc.Content.Text == original && doc.Bookmarks.Count == 0 &&
                            apply.IsEnabled && apply.Content.ToString().Contains("1 处"),
                            "full repair must show only the body as selected and keep the document unchanged");
                        pane.ShowReviewPanel();
                        ((Button)pane.FindName("btnFixAllModule")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(panel.Visibility == Visibility.Visible && doc.Content.Text == original &&
                            doc.Bookmarks.Count == 0 && apply.IsEnabled && alerts.Count == 0, "top action bypassed preview");
                        apply.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        for (int i = 0; pane.BusyForBackup && i < 1500; i++)
                            await System.Threading.Tasks.Task.Delay(20);
                        CheckBackup(!pane.BusyForBackup && doc.Content.Text == "300K\rSamples at 300 K.\r" &&
                            alerts.Count == 0 && doc.Undo(1) && doc.Content.Text == original,
                            "the fixed footer did not apply exactly the approved body group in one edit");
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { if (app.Documents.Count == 0) app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });

            RunBackupTest("Word narrows the visible repairs without changing a hidden group or a matching title", async root =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    var settings = new PluginSettings();
                    settings.EnabledRules["global.auto_backup_before_bulk_fix"] = false;
                    using (SettingsManager.UseReadSnapshot(settings))
                    {
                        app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = app.Documents.Add();
                        doc.Content.Text = "300K\rSamples at 300K 300K 300K 400K 400K 400K 400K 400K.";
                        SetTitleTestStyle(doc, 1, Word.WdBuiltinStyle.wdStyleHeading1);
                        SetTitleTestStyle(doc, 2, Word.WdBuiltinStyle.wdStyleNormal);
                        string original = doc.Content.Text;
                        var alerts = new System.Collections.Generic.List<string>();
                        pane = new TaskPaneWPFControl(app, alerts.Add) { TimelineDirectory = Path.Combine(root, "Backups") };
                        CheckBackup(await pane.RunScanAsync("data"), "scan failed");
                        await pane.RunReviewCommandAsync(ReviewCommand.OpenRepairs);
                        var picker = (BatchRulePicker)pane.FindName("batchPicker");
                        var search = (TextBox)picker.FindName("previewSearch");
                        var limit = (Button)picker.FindName("limitToShown");
                        var apply = (Button)picker.FindName("applyRules");
                        ((Expander)picker.FindName("preview")).IsExpanded = true;
                        search.Text = "300K";
                        RenderProfileElement(pane, 400, 1020, "batch-word-matches");
                        CheckBackup(limit.Visibility == Visibility.Visible && limit.Content.ToString().Contains("3 处") &&
                            apply.Content.ToString().Contains("8 处") && doc.Content.Text == original, "wrong filtered scope");
                        limit.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        search.Clear();
                        RenderProfileElement(pane, 400, 1020, "batch-word-limited");
                        CheckBackup(apply.Content.ToString().Contains("3 处") && doc.Content.Text == original &&
                            limit.Visibility == Visibility.Collapsed, "clearing the query expanded the narrowed scope");
                        await pane.ApplySelectedBatchAsync();
                        string Status() => ((TextBlock)pane.FindName("txtFooterStatus")).Text + " " + string.Join("/", alerts);
                        CheckBackup(doc.Content.Text == "300K\rSamples at 300 K 300 K 300 K 400K 400K 400K 400K 400K.\r" &&
                            alerts.Count == 0, "changed title, hidden rows or wrong count " + Status() + " text=" + doc.Content.Text.Replace("\r", "|"));
                        // Word commits one undo record per UI slice. The 32 ms budget
                        // can split even three changes when COM calls are slow.
                        int undos = 0;
                        while (doc.Content.Text != original && undos < 3)
                        {
                            var prior = doc.Content.Text;
                            CheckBackup(doc.Undo(1), "missing native undo record");
                            ++undos;
                            var current = doc.Content.Text;
                            CheckBackup(current.Replace("300 K", "300K") == original && current.Length < prior.Length &&
                                current.StartsWith("300K\r", StringComparison.Ordinal), "undo escaped the approved group");
                        }
                        CheckBackup(doc.Content.Text == original, "incomplete undo");
                        Console.WriteLine("      Filtered batch: 3 matching body edits, untouched title and 5 hidden matches, undo records=" + undos);

                        const string sentence = "We study signal signal signal signal signal signal signal signal Signal Signal.";
                        doc.Content.Text = sentence;
                        SetTitleTestStyle(doc, 1, Word.WdBuiltinStyle.wdStyleNormal);
                        CheckBackup(await pane.RunScanAsync("cap"), "casing scan failed");
                        await pane.RunReviewCommandAsync(ReviewCommand.OpenRepairs);
                        RenderProfileElement(pane, 400, 940, "batch-word-one-pending");
                        var first = BatchToggle((ListBox)picker.FindName("previewList"), "仅加入此处");
                        CheckBackup(first != null && !apply.IsEnabled, "missing explicit per-location opt-in");
                        first.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        RenderProfileElement(pane, 400, 940, "batch-word-one-added");
                        CheckBackup(apply.Content.ToString().Contains("1 处") && doc.Content.Text == sentence + "\r",
                            "single opt-in applied or selected the whole group");
                        await pane.ApplySelectedBatchAsync();
                        CheckBackup(doc.Content.Text == sentence.Replace("Signal Signal.", "signal Signal.") + "\r" &&
                            alerts.Count == 0, "individual opt-in changed a second match " + Status() + doc.Content.Text);
                        CheckBackup(doc.Undo(1) && doc.Content.Text == sentence + "\r", "individual opt-in failed to undo");
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { if (app.Documents.Count == 0) app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });

            foreach (bool includeTitle in new[] { false, true })
                RunBackupTest(includeTitle ? "Word explicitly includes only one selected title and undoes it" :
                    "Word automatic repair changes the body only and preserves title and heading styles", async root =>
                {
                    var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                    Word.Document doc = null;
                    TaskPaneWPFControl pane = null;
                    try
                    {
                        var settings = new PluginSettings();
                        settings.EnabledRules["global.auto_backup_before_bulk_fix"] = false;
                        using (SettingsManager.UseReadSnapshot(settings))
                        {
                            doc = app.Documents.Add();
                            doc.Content.Text = "300K\r300K\r300K";
                            SetTitleTestStyle(doc, 1, Word.WdBuiltinStyle.wdStyleTitle);
                            SetTitleTestStyle(doc, 2, Word.WdBuiltinStyle.wdStyleHeading1);
                            SetTitleTestStyle(doc, 3, Word.WdBuiltinStyle.wdStyleNormal);
                            string original = doc.Content.Text;
                            pane = new TaskPaneWPFControl(app, _ => { }) { TimelineDirectory = Path.Combine(root, "Backups") };
                            CheckBackup(await pane.RunScanAsync("data"), "unit scan failed");
                            var rows = ((ListBox)pane.FindName("itemsIssueList")).Items.Cast<IssueItem>()
                                .Where(i => i.OriginalText == "300K").OrderBy(i => i.Start).ToArray();
                            CheckBackup(rows.Length == 3 && rows.All(i => i.CanAutoFix && !i.TitleUnknown) &&
                                rows[0].IsHeading && rows[1].IsHeading && !rows[2].IsHeading, "identical matches lost paragraph identity");
                            var plan = ReviewPlan.Create(rows, "", ReviewFilter.All);
                            CheckBackup(plan.Changes.Single() == rows[2] && plan.Confirmable.Count == 2,
                                "automatic plan included a title or omitted the body");
                            if (includeTitle)
                            {
                                await pane.RunReviewCommandAsync(ReviewCommand.OpenRepairs);
                                var picker = (BatchRulePicker)pane.FindName("batchPicker");
                                ((Button)picker.FindName("clearRules")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                                ((Expander)picker.FindName("preview")).IsExpanded = true;
                                ((ComboBox)picker.FindName("previewFilter")).SelectedIndex = 4;
                                pane.Measure(new Size(360, 1200));
                                pane.Arrange(new Rect(0, 0, 360, 1200));
                                pane.UpdateLayout();
                                var list = (ListBox)picker.FindName("previewList");
                                var include = BatchToggle(list, "加入标题");
                                CheckBackup(list.Items.Count == 2 && include != null, "missing per-title approval");
                                include.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                                CheckBackup(doc.Content.Text == original, "preview wrote to Word");
                                await pane.ApplySelectedBatchAsync();
                            }
                            else await pane.FixCurrentIssuesAsync(true);
                            string expected = includeTitle ? "300 K\r300K\r300K\r" : "300K\r300K\r300 K\r";
                            CheckBackup(doc.Content.Text == expected && !doc.Saved, "wrong repair scope: " + doc.Content.Text);
                            CheckBackup((doc.Paragraphs[1].get_Style() as Word.Style)?.NameLocal ==
                                doc.Styles[Word.WdBuiltinStyle.wdStyleTitle].NameLocal &&
                                doc.Paragraphs[2].OutlineLevel == Word.WdOutlineLevel.wdOutlineLevel1,
                                "repair changed the title or chapter style");
                            bool undone = doc.Undo(1);
                            string afterUndo = doc.Content.Text;
                            CheckBackup(undone && afterUndo == original, "one Word Undo did not restore the manuscript. returned=" +
                                undone + ", text=" + afterUndo.Replace('\r', '|') + ", original=" + original.Replace('\r', '|'));
                        }
                    }
                    finally
                    {
                        try
                        {
                            pane?.Shutdown();
                            if (doc != null)
                            {
                                CorrectionTracker.Instance.Clear(doc);
                                DocumentStateManager.InvalidateDocument(doc);
                            }
                        }
                        finally
                        {
                            try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                            finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                        }
                    }
                });
        }

        private static void SetTitleTestStyle(Word.Document doc, int index, Word.WdBuiltinStyle key)
        {
            object style = doc.Styles[key];
            doc.Paragraphs[index].Range.set_Style(ref style);
        }
    }
}
