using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Threading.Tasks;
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
        private static void RunArchitectureTests()
        {
            Run("Operation coordinator admits only the latest scan and never preempts a writer", () =>
            {
                var gate = new OperationCoordinator();
                var first = gate.StartAsync("A", OperationKind.Scan).Result;
                first.Token.Register(() => { throw new InvalidOperationException("detached"); });
                var second = gate.StartAsync("B", OperationKind.Scan);
                var last = gate.StartAsync("C", OperationKind.Scan);
                AssertTrue(first.IsCancellationRequested && !first.CanReport && second.IsCanceled &&
                    !last.IsCompleted && gate.Active == first, "scan started before its predecessor exited");
                first.Dispose();
                first.Dispose();
                AssertTrue(last.IsCompleted && gate.Active == last.Result && last.Result.DocumentId == "C",
                    "wrong promotion");
                gate.DocumentChanged("a", true);
                gate.DocumentChanged("c", false);
                AssertTrue(!last.Result.IsCancellationRequested, "unrelated close retired active job");
                gate.DocumentChanged("A", false);
                AssertTrue(last.Result.IsCancellationRequested && !last.Result.CanReport, "late result allowed");
                last.Result.Dispose();
                foreach (OperationKind kind in new[] { OperationKind.FormatApply, OperationKind.Repair,
                    OperationKind.Backup, OperationKind.Keywords, OperationKind.Cleanup })
                using (var write = gate.StartAsync("A", kind).Result)
                {
                    AssertTrue(!gate.CanStartScan && gate.StartAsync("B", OperationKind.Scan).IsCanceled &&
                        !write.IsCancellationRequested, "writer preempted");
                    gate.Cancel(false);
                    AssertTrue(write.IsCancellationRequested && write.CanReport, "explicit cancellation lost progress");
                }
                using (var preview = gate.StartAsync("A", OperationKind.FormatPreview).Result)
                {
                    var queued = gate.StartAsync("B", OperationKind.Scan);
                    gate.DocumentChanged("B", true);
                    AssertTrue(queued.IsCanceled, "closing document left queued work");
                }
                using (var read = gate.StartAsync("A", OperationKind.Scan).Result)
                {
                    var queued = gate.StartAsync("A", OperationKind.Scan);
                    gate.Shutdown();
                    gate.Shutdown();
                    AssertTrue(queued.IsCanceled && !read.CanReport, "shutdown published work");
                }
                AssertTrue(!gate.Busy && gate.StartAsync("B", OperationKind.Scan).IsCanceled, "closed gate reopened");
            });
            Run("Host cleanup and events continue past detached Word receivers", () =>
            {
                int delivered = 0;
                Action broken = () => { throw new InvalidOperationException("detached"); };
                Action valid = () => delivered++;
                EventBus.SettingsChanged += broken;
                EventBus.SettingsChanged += valid;
                try { EventBus.TriggerSettingsChanged(); }
                finally { EventBus.SettingsChanged -= broken; EventBus.SettingsChanged -= valid; }
                HostCleanup.Run(broken, valid, broken, valid);
                AssertEqual(3, delivered, "skipped receiver");
            });
            Run("Preview memory stays bounded and ignores protected scope edges", () =>
            {
                var preview = new ScanPreview(new ReviewScope(10, 5000));
                var rows = Enumerable.Range(0, 5100).Select(i => Row(i, "aa", "bb")).ToList();
                rows[20].IsIgnored = true;
                for (int i = 0; i < rows.Count; i += 100)
                    AssertEqual(i == 0, preview.Add(rows.GetRange(i, 100), true), "redundant UI refresh");
                AssertEqual(4988, preview.Count, "out of scope or ignored");
                AssertEqual(64, preview.Rows.Count, "unbounded rows");
                var filtered = new ScanPreview(null);
                AssertTrue(!filtered.Add(rows, false) && filtered.Count == 5099 && filtered.Rows.Count == 0,
                    "filtered preview leaked unfiltered rows");
            });
            RunBackupTest("Keyword command keeps multiline terms and reserves Ctrl+Enter for search", root =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var pane = new TaskPaneWPFControl(null, _ => { });
                    try
                    {
                        var input = (TextBox)pane.FindName("txtKeywordInput");
                        string terms = "分析" + Environment.NewLine + "Analysis";
                        input.Text = terms;
                        pane.OnScanTriggered("keyword");
                        CheckBackup(((FrameworkElement)pane.FindName("panelKeyword")).Visibility == Visibility.Visible &&
                            input.AcceptsReturn && input.Text == terms, "keyword command lost existing input");
                        const System.Windows.Input.Key enter = System.Windows.Input.Key.Enter;
                        const System.Windows.Input.ModifierKeys control = System.Windows.Input.ModifierKeys.Control;
                        CheckBackup(TaskPaneWPFControl.IsKeywordSearchGesture(enter, control) &&
                            !TaskPaneWPFControl.IsKeywordSearchGesture(enter, System.Windows.Input.ModifierKeys.None) &&
                            !TaskPaneWPFControl.IsKeywordSearchGesture(enter, control | System.Windows.Input.ModifierKeys.Shift) &&
                            !TaskPaneWPFControl.IsKeywordSearchGesture(System.Windows.Input.Key.ImeProcessed, control),
                            "keyword command stole a newline, IME input or a modified shortcut");
                    }
                    finally { pane.Shutdown(); }
                }
                return Task.CompletedTask;
            });
            RunBackupTest("Rules open lazily, filter without losing state and refuse stale settings drafts", root =>
            {
                string path = Path.Combine(root, "rules.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    var notices = new List<string>();
                    var pane = new TaskPaneWPFControl(null, notices.Add);
                    try
                    {
                        var groups = (StackPanel)pane.FindName("panelRuleToggles");
                        CheckBackup(groups.Children.Count == 0, "eager rule initialization");
                        EventBus.TriggerReview(ReviewCommand.OpenTools);
                        var search = (TextBox)pane.FindName("ruleSearch");
                        var summary = (TextBlock)pane.FindName("ruleSearchSummary");
                        var expanded = (Expander)groups.Children[2];
                        expanded.IsExpanded = true;
                        search.Text = "cleanup.unit_nbsp";
                        CheckBackup(summary.Text == "匹配 1 项" &&
                            groups.Children.Cast<Expander>().Count(g => g.Visibility == Visibility.Visible) == 1, "rule key search");
                        search.Text = "no_such_rule_key";
                        CheckBackup(summary.Text.Contains("未找到"), "zero results");
                        search.Clear();
                        CheckBackup(expanded.IsExpanded && summary.Visibility == Visibility.Collapsed &&
                            groups.Children.Cast<Expander>().All(g => g.Visibility == Visibility.Visible), "collapsed on clear");
                        var unicode = (RadioButton)pane.GetType().GetField("radUseUnicodeSubscript",
                            BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pane);
                        unicode.IsChecked = true;
                        CheckBackup(SettingsManager.Current.UseNativeSubscript && !File.Exists(path), "premature preference write");
                        var other = SettingsManager.CreateReadSnapshot();
                        other.WhitelistAcronyms = "AFM";
                        CheckBackup(SettingsManager.TrySave(other, out _), "concurrent update");
                        ((Button)pane.FindName("btnSaveSettings")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        var warning = (TextBlock)pane.FindName("settingsWarning");
                        CheckBackup(notices.Count == 0 && warning.Visibility == Visibility.Visible && warning.Text.Contains("已更新") &&
                            unicode.IsChecked == true &&
                            SettingsManager.Current.WhitelistAcronyms == "AFM" && SettingsManager.Current.UseNativeSubscript,
                            "stale form overwrote newer preferences");
                        pane.ReloadSettings();
                        CheckBackup(((TextBox)pane.FindName("txtWhitelistAcronyms")).Text == "AFM", "reload ignored disk");
                        var fresh = (RadioButton)pane.GetType().GetField("radUseUnicodeSubscript",
                            BindingFlags.NonPublic | BindingFlags.Instance).GetValue(pane);
                        fresh.IsChecked = true;
                        ((Button)pane.FindName("btnSaveSettings")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(notices.Count == 0 && !SettingsManager.Current.UseNativeSubscript &&
                            SettingsManager.Current.WhitelistAcronyms == "AFM", "fresh form did not persist both choices");
                    }
                    finally { pane.Shutdown(); }
                }
                return Task.CompletedTask;
            });
            RunCodebaseConventionTests();
        }

        private static void RunArchitectureWordTests()
        {
            RunBackupTest("Word accepts the latest scan only, keeps valid results and retires queued scans on shutdown", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseIsolatedFile(Path.Combine(root, "settings.json")))
                    {
                        word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = word.Documents.Add();
                        doc.Content.Text = "300K and 300K.";
                        doc.SaveAs2(Path.Combine(root, "arch.docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add);
                        var items = (ListBox)pane.FindName("itemsIssueList");
                        var first = pane.RunScanAsync("all");
                        var middle = pane.RunScanAsync("sub");
                        var last = pane.RunScanAsync("data");
                        await Task.WhenAll(first, middle, last);
                        CheckBackup(!first.Result && !middle.Result && last.Result && items.Items.Count == 2,
                            "wrong scan published " + first.Result + "/" + middle.Result + "/" + last.Result + "/" + items.Items.Count);
                        var candidate = SettingsManager.CreateReadSnapshot();
                        candidate.JournalStandards.Add(new JournalStandard { Name = "Inactive" });
                        CheckBackup(SettingsManager.TrySave(candidate, out _) && items.Items.Count == 2,
                            "unused journal discarded current view");
                        candidate = SettingsManager.CreateReadSnapshot();
                        candidate.UseNativeSubscript = !candidate.UseNativeSubscript;
                        CheckBackup(SettingsManager.TrySave(candidate, out _) && items.Items.Count == 0 &&
                            !EventBus.CurrentReviewState.CanFix, "old view remained actionable");
                        var running = pane.RunScanAsync("all");
                        var pending = pane.RunScanAsync("sub");
                        pane.Shutdown();
                        pane.Shutdown();
                        await Task.WhenAll(running, pending);
                        CheckBackup(!running.Result && !pending.Result && notices.Count == 0 &&
                            !EventBus.CurrentReviewState.Busy && !EventBus.CurrentReviewState.CanFix, "shutdown race");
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
