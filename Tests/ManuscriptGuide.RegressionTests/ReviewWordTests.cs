using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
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
        private static void RunWordReviewTests()
        {
            RunBackupTest("Word rechecks a single unit fix, then applies only checked casing groups and explicit headings", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings { CasingRatioThreshold = 70 }))
                    {
                        word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = word.Documents.Add();
                        doc.Content.Text = "300K and 300K and 300K.";
                        doc.SaveAs2(Path.Combine(root, "batch.docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add) { TimelineDirectory = Path.Combine(root, "Backups") };
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        var query = (TextBox)pane.FindName("txtIssueFilter");
                        var picker = (BatchRulePicker)pane.FindName("batchPicker");
                        var status = (TextBlock)pane.FindName("txtFooterStatus");
                        var apply = (Button)picker.FindName("applyRules");
                        string Body() => doc.Content.Text.TrimEnd('\r');
                        CheckBackup(await pane.RunScanAsync("data") && list.Items.Count == 3, "initial unit scan " + status.Text);
                        pane.ShowReviewPanel();
                        query.Text = "300K";
                        var first = list.Items.Cast<IssueItem>().OrderBy(i => i.Start).First();
                        typeof(TaskPaneWPFControl).GetMethod("AcceptIssue_Click", BindingFlags.Instance | BindingFlags.NonPublic)
                            .Invoke(pane, new object[] { new Button { Tag = first.IssueId }, null });
                        const string once = "300 K and 300K and 300K.";
                        CheckBackup(Body() == once && first.IsFixed && ((Button)pane.FindName("btnRefreshBatch")).IsEnabled,
                            "single acceptance did not offer recheck " + status.Text);
                        await pane.PrepareBatchAsync();
                        CheckBackup(Body() == once && query.Text == "300K" && list.Items.Count == 2 &&
                            picker.Preview?.Changes.Length == 2 && picker.Preview.Changes.Last().Start == "300 K and ".Length &&
                            apply.IsEnabled, "recheck widened scope, wrote changes or used stale offsets " + status.Text);
                        await pane.ApplySelectedBatchAsync();
                        CheckBackup(Body() == "300 K and 300 K and 300 K." && notices.Count == 0,
                            "unit batch failed " + status.Text + string.Join(" ", notices));

                        // One accepted negative voltage must not strand the remaining twelve matches.
                        string voltages = string.Join(" and ", Enumerable.Repeat("-5 V", 13)) + ".";
                        doc.Content.Text = voltages;
                        CheckBackup(await pane.RunScanAsync("data"), "voltage scan " + status.Text);
                        pane.ShowReviewPanel();
                        query.Text = "-5";
                        var negatives = list.Items.Cast<IssueItem>().OrderBy(i => i.Start).ToArray();
                        CheckBackup(negatives.Length == 13 && negatives.All(i => i.RecommendFix == "−5"), "voltage count " + negatives.Length);
                        typeof(TaskPaneWPFControl).GetMethod("AcceptIssue_Click", BindingFlags.Instance | BindingFlags.NonPublic)
                            .Invoke(pane, new object[] { new Button { Tag = negatives[0].IssueId }, null });
                        string firstVoltage = "−" + voltages.Substring(1);
                        CheckBackup(Body() == firstVoltage && ((Button)pane.FindName("btnRefreshBatch")).IsEnabled,
                            "voltage refresh missing " + status.Text);
                        await pane.PrepareBatchAsync();
                        CheckBackup(Body() == firstVoltage && picker.Preview?.Changes.Length == 12 && apply.IsEnabled &&
                            query.Text == "-5", "did not preserve remaining 12 negatives " + status.Text);
                        RenderProfileElement(pane, 400, 820, "batch-word-voltage");
                        await pane.ApplySelectedBatchAsync();
                        CheckBackup(Body() == voltages.Replace("-5", "−5") && notices.Count == 0, "voltage batch " + status.Text);

                        const string body = "We study signal signal signal signal signal signal signal signal Signal Signal.";
                        const string title = "Strong Signal";
                        doc.Content.Text = body + "\r" + title;
                        doc.Paragraphs[2].OutlineLevel = Word.WdOutlineLevel.wdOutlineLevel1;
                        doc.Save();
                        CheckBackup(await pane.RunScanAsync("cap") && list.Items.Count == 3 &&
                            list.Items.Cast<IssueItem>().Count(i => i.IsHeading) == 1, "Word heading not isolated " + status.Text);
                        await pane.RunReviewCommandAsync(ReviewCommand.OpenRepairs);
                        RenderProfileElement(pane, 340, 920, "batch-word-confirm");
                        CheckBackup(!apply.IsEnabled && GroupControl<CheckBox>(picker, 0).IsChecked == false,
                            "Word preselected a manual replacement");
                        CheckGroup(picker, 0, true);
                        CheckBackup(apply.IsEnabled && apply.Content.ToString().Contains("2 处") && Body() == body + "\r" + title,
                            "checking a group wrote to Word or included the heading");
                        await pane.ApplySelectedBatchAsync();
                        string corrected = body.Replace("Signal", "signal");
                        CheckBackup(Body() == corrected + "\r" + title && !doc.Saved && notices.Count == 0 &&
                            File.Exists((string)((Button)pane.FindName("btnOpenBackup")).Tag),
                            "Word failed to apply confirmed group or changed the heading " + status.Text + string.Join(" ", notices));
                        await pane.PrepareBatchAsync();
                        RenderProfileElement(pane, 340, 920, "batch-word-heading");
                        CheckBackup(!apply.IsEnabled && picker.Preview?.Changes.Length == 1 &&
                            picker.Preview.Changes[0].IsHeading, "title-only recheck granted a write");
                        BatchToggle((ListBox)picker.FindName("previewList"), "加入标题").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        await pane.ApplySelectedBatchAsync();
                        CheckBackup(Body() == corrected + "\rStrong signal" && notices.Count == 0,
                            "explicit heading not applied " + status.Text + string.Join(" ", notices));
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });

            RunBackupTest("Two Word windows isolate reviews and share filters with their own repairs pane", async root =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document first = null, second = null;
                TaskPaneWPFControl a = null, b = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    {
                        app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        first = app.Documents.Add();
                        first.Content.Text = "MoSe₂ and CuInP₂S₆.";
                        int id = app.ActiveWindow.Hwnd;
                        var views = new Dictionary<string, FrameworkElement>();
                        a = new TaskPaneWPFControl(app, _ => { }, (key, title, view) => views[key] = view,
                            () => TaskPaneWPFControl.IsActiveFrame(app, id, first))
                            { TimelineDirectory = Path.Combine(root, "Backups") };
                        await a.RunReviewCommandAsync(ReviewCommand.OpenRepairs);
                        await a.RunReviewCommandAsync(ReviewCommand.OpenSearch);
                        await a.RunReviewCommandAsync(ReviewCommand.OpenReview);
                        CheckBackup(await a.RunScanAsync("sub"), "first window scan");
                        await a.RunReviewCommandAsync(ReviewCommand.Panel);
                        ((TextBox)a.FindName("txtIssueFilter")).Text = "MoSe";
                        var picker = (BatchRulePicker)a.FindName("batchPicker");
                        var repairs = views["repairs"];
                        repairs.Measure(new Size(340, 700));
                        repairs.Arrange(new Rect(0, 0, 340, 700));
                        repairs.UpdateLayout();
                        CheckBackup(views.Count == 3 && repairs.IsAncestorOf(picker), "missing repair window");
                        CheckBackup(picker.Visibility == Visibility.Visible &&
                            ((TextBlock)picker.FindName("scopeSummary")).Text.Contains("MoSe"), "repair filter mismatch");
                        a.DeactivateWindow();
                        second = app.Documents.Add();
                        second.Content.Text = "Second document.";
                        int secondId = app.ActiveWindow.Hwnd;
                        CheckBackup(id != secondId && !TaskPaneWPFControl.IsActiveFrame(app, secondId, first),
                            "incorrect frame or document association");
                        b = new TaskPaneWPFControl(app, _ => { }, (key, title, view) => { },
                            () => TaskPaneWPFControl.IsActiveFrame(app, secondId, second))
                            { TimelineDirectory = Path.Combine(root, "Backups") };
                        CheckBackup(!EventBus.CurrentReviewState.CanFix && !await a.RunScanAsync("sub"),
                            "inactive window read a different document");
                        await a.FixCurrentIssuesAsync(false);
                        CheckBackup(second.Content.Text.TrimEnd('\r') == "Second document." &&
                            first.Content.Text.TrimEnd('\r') == "MoSe₂ and CuInP₂S₆.", "inactive window wrote to Word");
                        b.DeactivateWindow();
                        first.Activate();
                        a.RefreshWindow();
                        CheckBackup(EventBus.CurrentReviewState.CanFix &&
                            ((ListBox)a.FindName("itemsIssueList")).Items.Count == 1, "lost original review");
                    }
                }
                finally
                {
                    a?.Shutdown();
                    b?.Shutdown();
                    app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
                }
            });
            RunWordReviewPart2Tests();
        }
    }
}
