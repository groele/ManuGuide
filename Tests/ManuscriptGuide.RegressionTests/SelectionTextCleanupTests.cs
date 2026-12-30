using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading;
using System.Windows.Controls;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSelectionTextCleanupTests()
        {
            DocumentSnapshot Snapshot(string text) => CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
            ScanResult Scan(string text) => SelectionTextCleanup.Scan(Snapshot(text), new ReviewScope(0, text.Length), CancellationToken.None);

            Run("Selection cleanup previews three distinct groups with nonoverlapping reversible edits", () =>
            {
                const string text = "  The  sample   works.\r样 品表面 ， 结果 表明。";
                var rows = Scan(text).Issues;
                AssertTrue(rows.Count == 6 && rows.Select(x => x.RuleId).Distinct().Count() == 3, "missing group");
                string corrected = text;
                foreach (var row in rows.AsEnumerable().Reverse())
                {
                    AssertTrue(IssueMetadataService.Enrich(row).CanAutoFix &&
                        corrected.Substring(row.Start, row.End - row.Start) == row.OriginalText, "unsafe or overlapping row");
                    corrected = corrected.Remove(row.Start, row.End - row.Start).Insert(row.Start, row.RecommendFix);
                }
                AssertTrue(corrected == "  The sample works.\r样品表面，结果表明。" && Scan(corrected).Issues.Count == 0, "not idempotent");
                rows[0].RecommendFix = "changed";
                AssertTrue(!IssueMetadataService.Enrich(rows[0]).CanAutoFix, "unverified replacement");
            });
            Run("Selection cleanup protects layout, boundary context, equations and mixed scripts", () =>
            {
                const string safe = "  Title    aligned\r基 于\r数据  Word  中文\r图  2\r30  K\rA  B\rfirst\u00a0 second\r" +
                    "值　结果\rTable\tfirst  second\rfield  value\r\ahttps://example.org  text\rx = first  second\r" +
                    "line  \v  break\rSHG ， English";
                AssertTrue(Scan(safe).Issues.Count == 0, "unsafe layout edit");
                const string text = "first  second";
                var snap = Snapshot(text);
                var scope = new ReviewScope(0, text.Length);
                AssertTrue(SelectionTextCleanup.Scan(snap, new ReviewScope(0, 7), CancellationToken.None).Issues.Count == 0 &&
                    SelectionTextCleanup.Scan(snap, new ReviewScope(5, text.Length), CancellationToken.None).Issues.Count == 0, "partial selection");
                snap.OMaths = new FormattingIndex();
                snap.OMaths.AddRange(7, 9);
                snap.OMaths.SortAndMerge();
                AssertTrue(!SelectionTextCleanup.Scan(snap, scope, CancellationToken.None).Issues.Any(), "equation neighbor");
                snap.OMaths = FormattingIndex.Empty;
                snap.ScannableRanges = new[] { new SnapshotTextSpan { End = 6 }, new SnapshotTextSpan { Start = 7, End = text.Length } };
                AssertTrue(!SelectionTextCleanup.Scan(snap, scope, CancellationToken.None).Issues.Any(), "protected gap");
                snap.IsComplete = false;
                AssertTrue(!SelectionTextCleanup.Scan(snap, scope, CancellationToken.None).IsComplete, "incomplete structure");
            });
            Run("Selection cleanup has a bounded preview and honors cancellation", () =>
            {
                var result = Scan(string.Join("\r", Enumerable.Repeat("first  second", 502)));
                AssertTrue(result.WasTruncated && result.Issues.Count == 500 && result.SuppressedIssueCount == 2, "preview cap");
                bool cancelled = false;
                try { SelectionTextCleanup.Scan(Snapshot("first  second"), new ReviewScope(0, 13), new CancellationToken(true)); }
                catch (OperationCanceledException) { cancelled = true; }
                AssertTrue(cancelled, "cancellation");
            });
        }

        private static void RunSelectionTextCleanupWordTests()
        {
            RunBackupTest("Word cleanup is opt-in, undoable and pinned through navigation and rescan", async root =>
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
                        const string prefix = "outside  text\r", inside = "样 品表面 ， 结果表明。\rfirst  second", suffix = "\routside  text";
                        const string original = prefix + inside + suffix;
                        doc.Content.Text = original;
                        doc.SaveAs2(Path.Combine(root, "selection-cleanup.docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add);
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        void Edit(string method, IssueItem row) =>
                            typeof(TaskPaneWPFControl).GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic)
                                .Invoke(pane, new object[] { new Button { Tag = row.IssueId }, null });
                        doc.Range(0, 0).Select();
                        CheckBackup(!await pane.RunTextCleanupAsync(), "accepted insertion point");
                        doc.Range(prefix.Length, prefix.Length + inside.Length).Select();
                        CheckBackup(await pane.RunTextCleanupAsync() && list.Items.Count == 4 &&
                            doc.Content.Text.TrimEnd('\r') == original, "preview modified manuscript or missed rows");
                        await pane.ChangeReviewScopeAsync();
                        await pane.RunReviewCommandAsync(ReviewCommand.Next);
                        await pane.RunReviewCommandAsync(ReviewCommand.Rescan);
                        CheckBackup(list.Items.Count == 4, "rescan widened scope");
                        var first = (IssueItem)list.Items[0];
                        Edit("AcceptIssue_Click", first);
                        CheckBackup(first.IsFixed && doc.Content.Text.TrimEnd('\r') != original, "single fix failed");
                        Edit("UndoIssue_Click", first);
                        CheckBackup(!first.IsFixed && doc.Content.Text.TrimEnd('\r') == original, "undo failed");
                        await pane.RunReviewCommandAsync(ReviewCommand.Rescan);
                        await pane.FixCurrentIssuesAsync(false, new HashSet<string> { "cleanup.selection_english" });
                        CheckBackup(doc.Content.Text.TrimEnd('\r') == prefix + "样 品表面 ， 结果表明。\rfirst second" + suffix,
                            "selected rule changed other rules or text outside the selection");
                        await pane.RunReviewCommandAsync(ReviewCommand.Rescan);
                        CheckBackup(list.Items.Count == 3, "unselected corrections lost after partial batch");
                        await pane.RunReviewCommandAsync(ReviewCommand.FixVisible);
                        CheckBackup(doc.Content.Text.TrimEnd('\r') == prefix + "样品表面，结果表明。\rfirst second" + suffix, "batch scope");
                        await pane.RunReviewCommandAsync(ReviewCommand.Rescan);
                        CheckBackup(list.Items.Count == 0, "rescan widened after batch");
                        doc.Range(0, 1).Text = "X";
                        await pane.RunReviewCommandAsync(ReviewCommand.Rescan);
                        CheckBackup(list.Items.Count == 0 && !((Button)pane.FindName("btnFixAllModule")).IsEnabled &&
                            ((TextBlock)pane.FindName("txtFooterStatus")).Text.Contains("重新选择"), "stale selection fell back to full scan");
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
