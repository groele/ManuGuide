using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Collections.Generic;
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
        private static async System.Threading.Tasks.Task PreviewAndApplyBatchAsync(
            TaskPaneWPFControl pane, Word.Document doc, bool verifySelection = false)
        {
            var original = doc.Content.Text;
            await pane.RunReviewCommandAsync(ReviewCommand.FixVisible);
            var picker = (BatchRulePicker)pane.FindName("batchPicker");
            CheckBackup(doc.Content.Text == original && ((Grid)pane.FindName("panelRepairs")).Visibility == Visibility.Visible &&
                picker.Visibility == Visibility.Visible, "expected batch preview without document changes");
            if (verifySelection)
                CheckBackup(((TextBlock)picker.FindName("scopeSummary")).Text.Contains("选区"),
                    "batch preview lost the selection indicator");
            await pane.ApplySelectedBatchAsync();
        }

        private static void RunScopedReviewTests()
        {
            Run("Review scope excludes partial matches but keeps cross-boundary conflicts", () =>
            {
                var left = Row(1, "AABC", "xxxx");
                var item = Row(3, "BC", "xx");
                var after = Row(8, "DE", "de");
                var right = Row(12, "OUT", "out");
                var scope = new ReviewScope(3, 13);
                var plan = ReviewPlan.Create(new[] { right, after, left, item }, "", ReviewFilter.All, null, scope, true);
                AssertTrue(plan.Visible.SequenceEqual(new[] { item, after }) && plan.Changes.Single() == after &&
                    plan.PendingCount == 2 && plan.ConflictCount == 1 && plan.ScopeCount == 2, "crossing conflict or ordering");
                var html = plan.ExportHtml("选区", "测试");
                AssertTrue(!html.Contains("OUT") && !html.Contains("AABC") && html.Contains("仅选区") &&
                    html.IndexOf(">BC<", StringComparison.Ordinal) < html.IndexOf(">DE<", StringComparison.Ordinal), "export escaped scope");
                var hidden = ReviewPlan.Create(new[] { item, left }, "BC", ReviewFilter.Automatic, null, scope);
                AssertTrue(hidden.Changes.Count == 0 && hidden.Visible.Count == 0, "filter exposed unsafe row");
            });
            Run("Scoped whitespace export does not expand into adjacent words", () =>
            {
                var row = Row(5, "  ", " ");
                row.Type = "cleanup";
                row.Subtype = "repeated_spaces";
                row.Context = "alpha【  】beta";
                var plan = ReviewPlan.Create(new[] { row }, "", ReviewFilter.All, null, new ReviewScope(5, 7));
                string html = plan.ExportHtml("空格", "测试");
                var acronym = Row(5, "SHG", "outside-definition (SHG)", false);
                acronym.Subtype = "DefinitionLag";
                acronym.Desc = "outside-definition";
                var partial = ReviewPlan.Create(new[] { acronym }, "", ReviewFilter.All, null, new ReviewScope(5, 8));
                AssertTrue(!partial.ExportHtml("缩写", "测试").Contains("outside-definition"), "late definition escaped scope");
                AssertTrue(!html.Contains("alpha") && !html.Contains("beta") && System.Net.WebUtility.HtmlDecode(html).Contains("··"), "context expanded beyond selection");
            });
        }

        private static void RunWordScopedReviewTests()
        {
            RunBackupTest("Word selection survives navigation, filtering, edits, undo and rescan without widening", async root =>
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
                        const string original = "300K 300K 300K 300K";
                        doc.Content.Text = original;
                        doc.SaveAs2(Path.Combine(root, "scope.docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add);
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        var status = (TextBlock)pane.FindName("txtFooterStatus");
                        var query = (TextBox)pane.FindName("txtIssueFilter");
                        var fix = (Button)pane.FindName("btnFixAllModule");
                        void Click(string name) => ((Button)pane.FindName(name)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        void Edit(string method, IssueItem row) =>
                            typeof(TaskPaneWPFControl).GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic)
                                .Invoke(pane, new object[] { new Button { Tag = row.IssueId }, null });
                        doc.Range(0, 0).Select();
                        CheckBackup(!await pane.RunSelectionScanAsync(), "empty selection accepted");
                        doc.Range(5, 14).Select();
                        CheckBackup(await pane.RunSelectionScanAsync() && list.Items.Count >= 2 &&
                            list.Items.Cast<IssueItem>().All(i => i.Start >= 5 && i.End <= 14), "home selection " + status.Text);
                        if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" && Directory.Exists("work"))
                        {
                            var order = (CheckBox)pane.FindName("chkDocumentOrder");
                            order.IsChecked = true;
                            order.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                            foreach (int width in new[] { 280, 320, 376, 460 })
                            {
                                pane.Measure(new Size(width, 780));
                                pane.Arrange(new Rect(0, 0, width, 780));
                                pane.UpdateLayout();
                                foreach (string id in new[] { "btnReviewScope", "chkDocumentOrder", "btnFixAllModule", "btnExportReview" })
                                {
                                    var control = (FrameworkElement)pane.FindName(id);
                                    var left = control.TranslatePoint(new Point(), pane);
                                    CheckBackup(left.X >= 0 && left.X + control.ActualWidth <= width + 1 &&
                                        control.ActualWidth > 22 && control.ActualHeight > 10, "clipped " + id + " at " + width);
                                }
                                var image = new System.Windows.Media.Imaging.RenderTargetBitmap(width, 780, 96, 96, System.Windows.Media.PixelFormats.Pbgra32);
                                image.Render(pane);
                                var encoder = new System.Windows.Media.Imaging.PngBitmapEncoder();
                                encoder.Frames.Add(System.Windows.Media.Imaging.BitmapFrame.Create(image));
                                using (var stream = File.Create("work/scope-" + width + ".png")) encoder.Save(stream);
                            }
                        }
                        CheckBackup(await pane.RunScanAsync("data") && list.Items.Count == 4, "full data scan");
                        var outside = (IssueItem)list.Items[0];
                        Edit("IgnoreIssue_Click", outside);
                        doc.Range(5, 14).Select();
                        Click("btnReviewScope");
                        await pane.RunReviewCommandAsync(ReviewCommand.RestoreIgnored);
                        CheckBackup(outside.IsIgnored && !EventBus.CurrentReviewState.CanRestoreIgnored, "restored an outside item");
                        var scopeButton = (Button)pane.FindName("btnReviewScope");
                        CheckBackup(list.Items.Count == 2 && list.Items.Cast<IssueItem>().All(i => i.Start >= 5 && i.End <= 14) &&
                            scopeButton.Content.ToString().Contains("仅选区") && fix.IsEnabled &&
                            fix.Content.ToString().Contains("批量修复 (2)"), "wrong scope or batch count " + scopeButton.Content + " " + fix.Content);
                        query.Text = "absent";
                        CheckBackup(list.Items.Count == 0 && !fix.IsEnabled, "filter empty");
                        Click("btnResetFilters");
                        CheckBackup(list.Items.Count == 2, "filter reset lost scope");
                        Edit("AcceptIssue_Click", outside);
                        CheckBackup(doc.Content.Text.TrimEnd('\r') == original, "stale button escaped selection");
                        await pane.RunReviewCommandAsync(ReviewCommand.Next);
                        CheckBackup(word.Selection.Start >= 5 && word.Selection.End <= 14, "jump outside");
                        await pane.RunReviewCommandAsync(ReviewCommand.Rescan);
                        CheckBackup(list.Items.Count == 2, "jump changed pinned scope");
                        var first = (IssueItem)list.Items[0];
                        Edit("AcceptIssue_Click", first);
                        CheckBackup(first.IsFixed && doc.Content.Text.TrimEnd('\r') == "300K 300 K 300K 300K", "single edit");
                        Edit("UndoIssue_Click", first);
                        CheckBackup(doc.Content.Text.TrimEnd('\r') == original && !first.IsFixed, "undo");
                        await pane.RunReviewCommandAsync(ReviewCommand.Rescan);
                        CheckBackup(list.Items.Count == 2 && fix.IsEnabled, "scope not reusable");
                        await PreviewAndApplyBatchAsync(pane, doc, verifySelection: true);
                        CheckBackup(doc.Content.Text.TrimEnd('\r') == "300K 300 K 300 K 300K", "batch escaped scope " + status.Text);
                        await pane.RunReviewCommandAsync(ReviewCommand.Rescan);
                        CheckBackup(list.Items.Count == 0 && !fix.IsEnabled && status.Text.Contains("选区"), "rescan widened " + status.Text);
                        await pane.ChangeReviewScopeAsync();
                        CheckBackup(list.Items.Count == 2 && fix.IsEnabled, "explicit reset");
                        doc.Range(0, 4).Select();
                        Click("btnReviewScope");
                        doc.Range(0, 1).Text = "4";
                        CheckBackup(!await pane.RunScanAsync("data", true) && !fix.IsEnabled && status.Text.Contains("重新选择"),
                            "external edit silently moved scope");
                        // Cancel between edits, then continue within the live bounds, including length changes.
                        doc.Content.Text = string.Join(" ", Enumerable.Repeat("300K", 20));
                        CheckBackup(await pane.RunScanAsync("data") && list.Items.Count == 20, "cancel fixture");
                        doc.Range(5, 94).Select();
                        await pane.ChangeReviewScopeAsync();
                        var before = list.Items.Cast<IssueItem>().ToList();
                        bool cancelled = false;
                        foreach (var row in before)
                            row.PropertyChanged += (s, args) =>
                            {
                                if (!cancelled && args.PropertyName == "IsFixed")
                                {
                                    cancelled = true;
                                    EventBus.TriggerReview(ReviewCommand.Cancel);
                                }
                            };
                        await PreviewAndApplyBatchAsync(pane, doc, verifySelection: true);
                        int done = before.Count(row => row.IsFixed);
                        CheckBackup(before.Count == 18 && cancelled && done >= 1 && done <= 8 && status.Text.Contains("取消"),
                            "unbounded cancel " + done + " " + status.Text);
                        CheckBackup(await pane.RunScanAsync("data", true) && list.Items.Count == 18 - done &&
                            list.Items.Cast<IssueItem>().All(row => row.Start >= 5 && row.End <= 94 + done), "cancel lost bounds " + status.Text);
                        doc.Content.Text = string.Join(" ", Enumerable.Repeat("300K", 513));
                        CheckBackup(!await pane.RunScanAsync("data") && list.Items.Count == 500 && !fix.IsEnabled,
                            "full scan not bounded");
                        doc.Range(2560, 2564).Select();
                        await pane.ChangeReviewScopeAsync();
                        CheckBackup(list.Items.Count == 1 && ((IssueItem)list.Items[0]).Start == 2560 && fix.IsEnabled,
                            "last selected row suppressed by earlier matches " + status.Text);
                        await pane.ChangeReviewScopeAsync();
                        CheckBackup(list.Items.Count == 500 && !fix.IsEnabled, "scoped scan poisoned full scan cache");
                        CheckBackup(notices.Count == 0, string.Join(" / ", notices));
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
