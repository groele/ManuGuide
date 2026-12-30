using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.IO;
using System.Linq;
using System.Windows.Controls;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunContinuousReviewTests()
        {
            Run("Continuous review keeps row identity across filters and wraps only to pending rows", () =>
            {
                var rows = Enumerable.Range(0, 5).Select(i => Row(5 * i, "300K", "300 K")).ToArray();
                var before = ReviewPlan.Create(rows, "", ReviewFilter.Automatic);
                rows[1].IsFixed = true;
                rows[2].IsIgnored = true;
                rows[3].CanAutoFix = false;
                var after = ReviewPlan.Create(rows, "", ReviewFilter.Automatic);
                AssertTrue(after.Visible.SequenceEqual(new[] { rows[0], rows[4] }), "automatic fixture");
                AssertTrue(TaskPaneWPFControl.FindNextPending(before, after, rows[1]) == rows[4], "skipped surviving row");
                AssertTrue(TaskPaneWPFControl.FindNextPending(after, after, rows[4]) == rows[0], "wrap");
                AssertTrue(TaskPaneWPFControl.FindNextPending(before, after, null) == rows[0], "initial selection");
                var duplicate = Row(5, "300K", "300 K");
                AssertTrue(TaskPaneWPFControl.FindNextPending(before, after, duplicate) == null, "accepted a stale anchor");
                var replacement = ReviewPlan.Create(new[] { duplicate }, "", ReviewFilter.All);
                AssertTrue(TaskPaneWPFControl.FindNextPending(before, replacement, rows[1]) == duplicate, "newly visible row");
                AssertTrue(TaskPaneWPFControl.FindNextPending(replacement, replacement, duplicate) == null, "self-loop");
                var fixedOnly = ReviewPlan.Create(rows, "", ReviewFilter.Fixed);
                AssertTrue(TaskPaneWPFControl.FindNextPending(before, fixedOnly, rows[4]) == null, "returned a fixed item");
                var empty = ReviewPlan.Create(Array.Empty<IssueItem>(), "", ReviewFilter.All);
                AssertTrue(TaskPaneWPFControl.FindNextPending(before, empty, rows[0]) == null &&
                    TaskPaneWPFControl.FindNextPending(null, after, null) == null &&
                    TaskPaneWPFControl.FindNextPending(before, null, rows[1]) == null, "cleared review");
            });

            Run("Visible review rows emit exactly one insert or remove and never partially apply other changes", () =>
            {
                var rows = Enumerable.Range(0, 3).Select(i => Row(5 * i, "300K", "300 K")).ToArray();
                var current = new ObservableCollection<IssueItem>(rows);
                var events = new List<NotifyCollectionChangedEventArgs>();
                current.CollectionChanged += (sender, args) => events.Add(args);
                AssertTrue(TaskPaneWPFControl.UpdateVisibleRows(current, rows) && events.Count == 0, "unnecessary reset");
                for (int index = 0; index < rows.Length; index++)
                {
                    var missing = rows.Where((item, i) => i != index).ToArray();
                    events.Clear();
                    AssertTrue(TaskPaneWPFControl.UpdateVisibleRows(current, missing) && current.SequenceEqual(missing) &&
                        events.Count == 1 && events[0].Action == NotifyCollectionChangedAction.Remove &&
                        events[0].OldStartingIndex == index && ReferenceEquals(events[0].OldItems[0], rows[index]), "remove " + index);
                    events.Clear();
                    AssertTrue(TaskPaneWPFControl.UpdateVisibleRows(current, rows) && current.SequenceEqual(rows) &&
                        events.Count == 1 && events[0].Action == NotifyCollectionChangedAction.Add &&
                        events[0].NewStartingIndex == index && ReferenceEquals(events[0].NewItems[0], rows[index]), "insert " + index);
                }
                events.Clear();
                foreach (var next in new[]
                {
                    new[] { rows[1], rows[0], rows[2] },
                    new[] { rows[0], Row(5, "300K", "300 K"), rows[2] },
                    new[] { rows[2], rows[0] },
                    new[] { rows[0], rows[2], rows[1], rows[0] },
                    new[] { rows[1] }
                })
                    AssertTrue(!TaskPaneWPFControl.UpdateVisibleRows(current, next) && current.SequenceEqual(rows) &&
                        events.Count == 0, "unsupported update mutated the bound collection");
                var empty = new ObservableCollection<IssueItem>();
                AssertTrue(!TaskPaneWPFControl.UpdateVisibleRows(null, rows) &&
                    TaskPaneWPFControl.UpdateVisibleRows(empty, new[] { rows[0] }) && empty.Single() == rows[0] &&
                    TaskPaneWPFControl.UpdateVisibleRows(empty, Array.Empty<IssueItem>()) && empty.Count == 0, "empty view");
            });
        }

        private static void RunWordContinuousReviewTests()
        {
            RunBackupTest("Word continuous review advances through identical matches and clears only owned marks", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings { AdvanceReview = false }))
                    {
                        word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = word.Documents.Add();
                        const string tail = "\r$300K$\rReferences\r300K";
                        const string original = "300K 300K 300K" + tail;
                        const string authorMark = "mg_dat_userkeep";
                        doc.Content.Text = original;
                        int formula = original.IndexOf('$');
                        Word.Range marked = doc.Range(formula, formula + 6);
                        marked.Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                        marked.HighlightColorIndex = Word.WdColorIndex.wdYellow;
                        doc.Bookmarks.Add(authorMark, marked);
                        doc.SaveAs2(Path.Combine(root, "continuous.docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add);
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        var state = (ListBox)pane.FindName("cmbIssueState");
                        var status = (TextBlock)pane.FindName("txtFooterStatus");
                        int CountPluginMarks()
                        {
                            int count = 0;
                            foreach (Word.Bookmark bookmark in doc.Bookmarks)
                                if (ShadingManager.IsPluginBookmark(bookmark.Name)) count++;
                            return count;
                        }
                        CheckBackup(await pane.RunScanAsync("data") && list.Items.Count == 3, "protected matches " + status.Text);
                        await pane.RunReviewCommandAsync(ReviewCommand.AutoOnly);
                        var rows = list.Items.Cast<IssueItem>().ToArray();
                        var source = list.ItemsSource;
                        CheckBackup(state.SelectedIndex == (int)ReviewFilter.Automatic &&
                            rows.Select(row => row.Start).SequenceEqual(new[] { 0, 5, 10 }), "automatic rows");
                        void CheckNext(IssueItem expected, int start, int count)
                        {
                            CheckBackup(ReferenceEquals(source, list.ItemsSource) && list.Items.Count == count &&
                                ReferenceEquals(list.SelectedItem, expected) && expected.Start == start &&
                                word.Selection.Start == start && word.Selection.Text == "300K", "next row at " + start + " " + status.Text);
                        }
                        list.SelectedItem = rows[0];
                        pane.ProcessSelectedIssue(false);
                        CheckBackup(rows[0].IsFixed && doc.Content.Text == "300 K 300K 300K" + tail + "\r", "first edit");
                        CheckNext(rows[1], 6, 2);
                        pane.ProcessSelectedIssue(true);
                        CheckBackup(rows[1].IsIgnored && doc.Content.Text == "300 K 300K 300K" + tail + "\r", "ignore changed text");
                        CheckNext(rows[2], 11, 1);
                        pane.MoveToPending();
                        CheckNext(rows[2], 11, 1);
                        await pane.RunReviewCommandAsync(ReviewCommand.RestoreIgnored);
                        CheckBackup(!rows[1].IsIgnored && list.Items.Count == 2, "restore ignored under automatic filter");
                        list.SelectedItem = rows[2];
                        pane.MoveToPending();
                        CheckNext(rows[1], 6, 2);
                        pane.ProcessSelectedIssue(false);
                        const string expectedText = "300 K 300 K 300K" + tail + "\r";
                        CheckBackup(rows[1].IsFixed && doc.Content.Text == expectedText, "restored edit hit a different token");
                        CheckNext(rows[2], 12, 1);

                        int owned = CountPluginMarks();
                        CheckBackup(owned > 0, "no correction bookmarks to clear");
                        await pane.RunReviewCommandAsync(ReviewCommand.OpenSearch);
                        var keywords = (TextBox)pane.FindName("txtKeywordInput");
                        keywords.Text = "300K";
                        await pane.ClearReviewMarksAsync("all");
                        CheckBackup(((System.Windows.FrameworkElement)pane.FindName("panelKeyword")).Visibility ==
                            System.Windows.Visibility.Visible && keywords.Text == "300K", "cleanup navigated away from keyword draft");
                        CheckBackup(CountPluginMarks() == 0 && status.Text.Contains("已移除 " + owned + " 个书签") &&
                            list.Items.Count == 0 && !((Button)pane.FindName("btnFixAllModule")).IsEnabled,
                            "cleanup count or stale review " + status.Text);
                        CheckBackup(doc.Bookmarks.Exists(authorMark), "author bookmark removed");
                        Word.Range kept = doc.Bookmarks[authorMark].Range;
                        CheckBackup(kept.Text == "$300K$" && kept.HighlightColorIndex == Word.WdColorIndex.wdYellow &&
                            kept.Shading.BackgroundPatternColor == Word.WdColor.wdColorRed, "author formatting changed");
                        pane.ProcessSelectedIssue(false);
                        CheckBackup(doc.Content.Text == expectedText && !rows[2].IsFixed && notices.Count == 0,
                            "stale action after cleanup " + string.Join(" | ", notices));
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }
    }
}
