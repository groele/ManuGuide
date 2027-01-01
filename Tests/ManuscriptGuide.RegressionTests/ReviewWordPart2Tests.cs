using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunWordReviewPart2Tests()
        {
            RunBackupTest("Word pane filters, backs up, applies, rescans and rejects stale results", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    {
                        word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = word.Documents.Add();
                        const string original = "MoSe₂ and CuInP₂S₆. MoSe₂.";
                        doc.Content.Text = original;
                        doc.SaveAs2(Path.Combine(root, "pane.docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add) { TimelineDirectory = Path.Combine(root, "Backups") };
                        var query = (TextBox)pane.FindName("txtIssueFilter");
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        var button = (Button)pane.FindName("btnFixAllModule");
                        var status = (TextBlock)pane.FindName("txtFooterStatus");
                        CheckBackup(await pane.RunScanAsync("sub") && list.Items.Count == 3, "initial scan failed " + status.Text);
                        var rules = (ComboBox)pane.FindName("cmbIssueRule");
                        CheckBackup(rules.Items.Count == 2, "rule summary");
                        rules.SelectedIndex = 1;
                        await pane.RunReviewCommandAsync(ReviewCommand.AutoOnly);
                        CheckBackup(EventBus.CurrentReviewState.AutoOnly, "auto-only did not propagate");
                        await pane.RunReviewCommandAsync(ReviewCommand.AutoOnly);
                        query.Text = "MoSe";
                        CheckBackup(button.IsEnabled && list.Items.Count == 2, "scope");
                        var resume = (Button)pane.FindName("btnResume");
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        CheckBackup(resume.Visibility == Visibility.Visible &&
                            ((Grid)pane.FindName("panelOverview")).Visibility == Visibility.Visible, "home or resume unavailable");
                        resume.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(((Grid)pane.FindName("panelActiveScan")).Visibility == Visibility.Visible &&
                            query.Text == "MoSe" && rules.SelectedIndex == 1 && list.Items.Count == 2, "home lost scope");
                        await pane.RunReviewCommandAsync(ReviewCommand.Next);
                        CheckBackup(list.SelectedIndex == 0 && word.Selection.Start == 0, "next navigation");
                        await pane.RunReviewCommandAsync(ReviewCommand.Previous);
                        CheckBackup(list.SelectedIndex == 1 && word.Selection.Start == original.LastIndexOf("MoSe", StringComparison.Ordinal), "previous wrap");
                        var ignored = (IssueItem)list.Items[0];
                        typeof(TaskPaneWPFControl).GetMethod("IgnoreIssue_Click", BindingFlags.Instance | BindingFlags.NonPublic)
                            .Invoke(pane, new object[] { new Button { Tag = ignored.IssueId }, null });
                        CheckBackup(list.Items.Count == 1 && EventBus.CurrentReviewState.CanRestoreIgnored, "ignored row still available");
                        await pane.RunReviewCommandAsync(ReviewCommand.RestoreIgnored);
                        CheckBackup(list.Items.Count == 2 && !EventBus.CurrentReviewState.CanRestoreIgnored, "restore");
                        var originalUpdates = word.ScreenUpdating;
                        await PreviewAndApplyBatchAsync(pane, doc);
                        CheckBackup(notices.Count == 0, "unexpected refusal " + notices.FirstOrDefault());
                        CheckBackup(doc.Content.Text.TrimEnd('\r') == "MoSe2 and CuInP₂S₆. MoSe2.", "filtered edit failed " + status.Text);
                        CheckBackup(word.ScreenUpdating == originalUpdates && !button.IsEnabled, "Word or control state not restored");
                        var open = (Button)pane.FindName("btnOpenBackup");
                        CheckBackup(open.Visibility == Visibility.Visible && File.Exists((string)open.Tag), "backup missing");
                        string backup = (string)open.Tag;
                        var folders = CheckBackupHome(doc.FullName, pane.TimelineDirectory);
                        CheckBackup(Path.GetDirectoryName(backup) == folders.Points, "filtered repair did not create an operation point");
                        await pane.RunReviewCommandAsync(ReviewCommand.Rescan);
                        CheckBackup(list.Items.Count == 0 && rules.SelectedIndex == 1 &&
                            query.Text == "MoSe" && !button.IsEnabled, "successful rescan changed filter or re-reported fixed items");
                        query.Clear();
                        CheckBackup(list.Items.Count == 1 && button.IsEnabled, "remaining item");
                        doc.Range(0, 1).Text = "X";
                        string edited = doc.Content.Text;
                        await pane.FixCurrentIssuesAsync(false);
                        int backupCount = Directory.GetFiles(pane.TimelineDirectory, "*.docx", SearchOption.AllDirectories).Length;
                        CheckBackup(doc.Content.Text == edited && notices.Count == 1 && backupCount == 1 && !button.IsEnabled,
                            $"stale guard: unchanged={doc.Content.Text == edited}, notices={notices.Count}, backups={backupCount}, button={button.IsEnabled}");
                        await pane.RunReviewCommandAsync(ReviewCommand.Backup);
                        string manual = (string)open.Tag;
                        CheckBackup(doc.Content.Text == edited && !doc.Saved && File.Exists(manual) && manual != backup,
                            "manual backup changed or saved open source " + status.Text);
                        CheckBackup(Path.GetDirectoryName(manual) == folders.Manual &&
                            Directory.GetFiles(pane.TimelineDirectory, "*.docx", SearchOption.AllDirectories).Length == 2 &&
                            !Directory.EnumerateFiles(root, "*.part", SearchOption.AllDirectories).Any() &&
                            !Directory.EnumerateFiles(root, "*_backup_*.docx").Any(),
                            "repair and manual snapshots did not stay in separate folders under one manuscript home");
                        var dirtyCopy = word.Documents.Open(manual, ConfirmConversions: false, ReadOnly: true, AddToRecentFiles: false, Visible: false);
                        try { CheckBackup(dirtyCopy.Content.Text == edited, "manual snapshot missing dirty contents"); }
                        finally { dirtyCopy.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                        var saved = word.Documents.Open(backup, ConfirmConversions: false, ReadOnly: true, AddToRecentFiles: false, Visible: false);
                        try { CheckBackup(saved.Content.Text.TrimEnd('\r') == original, "wrong backup payload"); }
                        finally { saved.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }

                        // Five inserted spaces put the sixth token at the seventh
                        // token's old anchor. Matching literal text alone is unsafe.
                        doc.Content.Text = string.Join(" ", Enumerable.Repeat("300K", 7));
                        CheckBackup(await pane.RunScanAsync("data") && list.Items.Count == 7, "repeated unit fixture");
                        var units = list.Items.Cast<IssueItem>().ToArray();
                        void ClickIssue(string method, IssueItem row) =>
                            typeof(TaskPaneWPFControl).GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic)
                                .Invoke(pane, new object[] { new Button { Tag = row.IssueId }, null });
                        ClickIssue("IgnoreIssue_Click", units[6]);
                        for (int i = 0; i < 5; i++) ClickIssue("AcceptIssue_Click", units[i]);
                        await pane.RunReviewCommandAsync(ReviewCommand.RestoreIgnored);
                        CheckBackup(!units[6].IsIgnored && units[5].Start == 30 && units[6].Start == 35,
                            "restored issue points at the preceding identical token");
                        ClickIssue("AcceptIssue_Click", units[6]);
                        CheckBackup(doc.Content.Text.TrimEnd('\r') == "300 K 300 K 300 K 300 K 300 K 300K 300 K" &&
                            !units[5].IsFixed && units[6].IsFixed, "wrong repeated token was changed");

                        var settingsHost = new Window { Content = pane, Width = 320, Height = 780,
                            Opacity = 0, ShowInTaskbar = false, ShowActivated = false };
                        try
                        {
                            settingsHost.Show();
                            // A suggestion must not save settings, dismiss the row or edit the manuscript.
                            doc.Content.Text = "We measured QRS in the sample.";
                            CheckBackup(await pane.RunScanAsync("cap"), "cannot scan exception sample");
                            var abbreviation = list.Items.Cast<IssueItem>().Single(i => i.Subtype == "UndefinedAcronym" && i.OriginalText == "QRS");
                            var casing = (TextBox)pane.FindName("txtWhitelistCasing");
                            var acronyms = (TextBox)pane.FindName("txtWhitelistAcronyms");
                            var lag = (TextBox)pane.FindName("txtAcronymLag");
                            var settings = (FrameworkElement)pane.FindName("panelRules");
                            void ReturnToResults() => ((Button)pane.FindName("btnQuickResults")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                            void Exclude(IssueItem row) =>
                                typeof(TaskPaneWPFControl).GetMethod("AddExclusion_Click", BindingFlags.Instance | BindingFlags.NonPublic)
                                    .Invoke(pane, new object[] { new Button { DataContext = row, Tag = row }, null });
                            EventBus.TriggerReview(ReviewCommand.OpenTools);
                            casing.Text = "provisional";
                            acronyms.Text = "ABC";
                            lag.Text = "1250";
                            ReturnToResults();
                            string before = doc.Content.Text, published = SettingsManager.Current.WhitelistAcronyms;
                            Exclude(abbreviation);
                            CheckBackup(settings.Visibility == Visibility.Visible && acronyms.Text == "ABC, QRS" &&
                                acronyms.SelectedText == "QRS" && lag.Text == "1250" && casing.Text == "provisional" &&
                                SettingsManager.Current.WhitelistAcronyms == published && !abbreviation.IsIgnored && !abbreviation.IsFixed &&
                                doc.Content.Text == before, "exception did not preserve draft, issue or document");
                            ReturnToResults();
                            Exclude(abbreviation);
                            CheckBackup(acronyms.Text == "ABC, QRS", "duplicate exception");
                            bool undoReady = acronyms.CanUndo;
                            acronyms.Undo();
                            CheckBackup(undoReady && acronyms.Text == "ABC" && lag.Text == "1250",
                                $"cancel changed older drafts (undo={undoReady}, length={acronyms.Text.Length}, loaded={acronyms.IsLoaded}, visible={acronyms.IsVisible})");
                            ReturnToResults();
                            doc.Range(0, 1).Text = "Z";
                            Exclude(abbreviation);
                            CheckBackup(acronyms.Text == "ABC" && settings.Visibility != Visibility.Visible,
                                "stale Word suggestion changed settings");
                        }
                        finally { settingsHost.Close(); }
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });

            RunBackupTest("Word keywords preserve old marks and respect temporary colors", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    var settings = new PluginSettings();
                    const string color = "#ADD8E6";
                    settings.Colors["keyword"] = color;
                    using (SettingsManager.UseReadSnapshot(settings))
                    {
                        doc = word.Documents.Add();
                        doc.Content.Text = "alpha beta";
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add) { TimelineDirectory = Path.Combine(root, "Backups") };
                        var input = (TextBox)pane.FindName("txtKeywordInput");
                        var output = (TextBlock)pane.FindName("txtSearchStatsResult");
                        ((RadioButton)pane.FindName("radColorPink")).IsChecked = true;
                        input.Text = "alpha";
                        await pane.StartKeywordSearchAsync();
                        var pink = SettingsManager.HexToWdColor(ShadingManager.KeywordPink);
                        CheckBackup(doc.Range(0, 5).Shading.BackgroundPatternColor == pink && doc.Bookmarks.Count == 1 &&
                            settings.Colors["keyword"] == color, "temporary color " + output.Text + notices.FirstOrDefault());
                        foreach (var term in new[] { "  , ;  ", new string('x', 5000), "absent" })
                        {
                            input.Text = term;
                            await pane.StartKeywordSearchAsync();
                            CheckBackup(doc.Bookmarks.Count == 1 && doc.Range(0, 5).Shading.BackgroundPatternColor == pink &&
                                output.Text.Contains("保留原标记"), "old mark removed " + output.Text);
                        }
                        input.Text = "beta";
                        await pane.StartKeywordSearchAsync();
                        CheckBackup(doc.Range(0, 5).Shading.BackgroundPatternColor != pink && doc.Bookmarks.Count == 1 &&
                            doc.Range(6, 10).Shading.BackgroundPatternColor == SettingsManager.HexToWdColor(color) &&
                            notices.Count == 0, "default color not restored " + output.Text + notices.FirstOrDefault());
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });

            RunBackupTest("Word pane cancellation and external edit between batches", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                var notices = new List<string>();
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    {
                        doc = word.Documents.Add();
                        pane = new TaskPaneWPFControl(word, notices.Add) { TimelineDirectory = Path.Combine(root, "Backups") };
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        var status = (TextBlock)pane.FindName("txtFooterStatus");
                        for (int mode = 0; mode < 2; mode++)
                        {
                            int total = mode == 0 ? 400 : 27;
                            doc.Content.Text = "X " + string.Concat(Enumerable.Repeat("MoSe₂. ", total));
                            doc.SaveAs2(Path.Combine(root, "interrupt" + mode + ".docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                            CheckBackup(await pane.RunScanAsync("sub") && list.Items.Count == total, "cannot scan interrupt fixture");
                            bool triggered = false;
                            var items = list.Items.Cast<IssueItem>().ToList();
                            foreach (var item in items)
                            {
                                item.PropertyChanged += (sender, args) =>
                                {
                                    if (triggered || args.PropertyName != "IsFixed") return;
                                    triggered = true;
                                    pane.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Input, new Action(() =>
                                    {
                                        if (mode == 0) EventBus.TriggerReview(ReviewCommand.Cancel);
                                        else doc.Range(0, 1).Text = "Y";
                                    }));
                                };
                            }
                            await PreviewAndApplyBatchAsync(pane, doc);
                            int done = items.Count(i => i.IsFixed);
                            CheckBackup(triggered && done > 0 && done <= 8 && !EventBus.CurrentReviewState.Busy &&
                                !EventBus.CurrentReviewState.CanFix, "partial write controls " + mode + " done=" + done + " " + status.Text);
                            CheckBackup(doc.Content.Text.StartsWith(mode == 0 ? "X " : "Y ") &&
                                doc.Content.Text.Count(c => c == '₂') == total - done, "external edit or pending rows overwritten");
                            CheckBackup(status.Text.Contains(mode == 0 ? "取消" : "改动") &&
                                status.Text.Contains($"已修复 {done} 处") && status.Text.Contains($"未处理 {total - done} 处"),
                                "wrong stop reason or count " + status.Text);
                            CheckBackup(File.Exists((string)((Button)pane.FindName("btnOpenBackup")).Tag), "verified backup lost after interrupt");
                        }
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });

            Run("Word cleanup preserves user bookmarks, comments and custom shading", () =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                try
                {
                    doc = word.Documents.Add(Visible: false);
                    doc.Content.Text = "MoSe2 and CuInP2S6.";
                    doc.Bookmarks.Add("mg_sub_keep", doc.Range(0, 5));
                    doc.Bookmarks.Add("mg_note", doc.Range(0, 2));
                    string owned = CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString(), "sub");
                    doc.Bookmarks.Add(owned, doc.Range(10, 18));
                    doc.Range(10, 18).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                    AssertTrue(!ShadingManager.CanMarkRange(doc.Range(10, 18)), "marker would overwrite red shading");
                    doc.Comments.Add(doc.Range(0, 5), "Manuscript Guide is the topic of this review.");
                    // A hidden comment reference can shift all subsequent story offsets.
                    // Follow the original characters even after the owned bookmark is removed.
                    var shaded = doc.Bookmarks[owned].Range.Duplicate;
                    AssertTrue(shaded.Text == "CuInP2S6" && shaded.Shading.BackgroundPatternColor == Word.WdColor.wdColorRed,
                        "comment moved the test fixture away from the user's shading");
                    RunDispatcherOperation(() => ShadingManager.ClearPluginTracesAsync(doc, "all", System.Threading.CancellationToken.None));
                    AssertTrue(doc.Bookmarks.Exists("mg_sub_keep") && doc.Bookmarks.Exists("mg_note") && !doc.Bookmarks.Exists(owned), "bookmark identity");
                    AssertTrue(doc.Comments.Count == 1 && shaded.Text == "CuInP2S6" &&
                        shaded.Shading.BackgroundPatternColor == Word.WdColor.wdColorRed, "user formatting removed");
                }
                finally
                {
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }
    }
}
