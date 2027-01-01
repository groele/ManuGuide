using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSubmissionWordTests()
        {
            RunSubmissionHostWordTests();
            RunProfileWordTests();
            RunSubmissionSnapshotWordTests();
        }

        private static Process IdentifySubmissionWord(Word.Document sample, HashSet<int> existing)
        {
            // A hidden Word application may have no MainWindowHandle. Resolve
            // the document's own native frame without showing or activating it.
            int FromWindow(Func<Word.Window> getWindow)
            {
                try
                {
                    int hwnd = getWindow()?.Hwnd ?? 0;
                    if (hwnd != 0 && SubmissionWindowProcessId(new IntPtr(hwnd), out int pid) != 0) return pid;
                }
                catch (COMException) { }
                return 0;
            }
            int id = FromWindow(() => sample.Windows[1]);
            if (id == 0) id = FromWindow(() => sample.ActiveWindow);
            CheckBackup(id > 0 && !existing.Contains(id),
                "[submission-word] No independent Word frame identified. Quit withheld.");
            var process = Process.GetProcessById(id);
            try
            {
                // Keep the handle through Quit. Never reattach by PID after exit.
                CheckBackup(process.Handle != IntPtr.Zero && !process.HasExited &&
                    string.Equals(process.ProcessName, "WINWORD", StringComparison.OrdinalIgnoreCase),
                    "[submission-word] Unexpected owner of the test frame. Quit withheld.");
                return process;
            }
            catch { process.Dispose(); throw; }
        }

        private static async Task ObserveSubmissionQuit(Word.Application word, Process process, Action<string> log)
        {
            int? failure = null;
            try
            {
                int count = word.Documents.Count;
                log("Documents.Count=" + count);
                CheckBackup(count == 0, "[submission-word] Documents remain open. Quit withheld.");
                log("Quit begin");
                word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
                log("Quit returned");
            }
            catch (COMException error)
            {
                failure = error.HResult;
                log($"shutdown COM error 0x{error.HResult:X8}");
            }
            // Keep the STA pumping. Only the process wait runs off-thread.
            const int timeout = 15000;
            bool exited = await Task.Run(() => process.WaitForExit(timeout));
            if (!exited) log($"exit timeout after {timeout} ms");
            CheckBackup(exited, "[submission-word] Word did not exit within 15 seconds.");
            int code = process.ExitCode;
            log($"exit code=0x{code:X8}");
            CheckBackup(code == 0, $"[submission-word] Abnormal Word exit 0x{code:X8}.");
            CheckBackup(!failure.HasValue, $"[submission-word] Shutdown COM error 0x{failure:X8}.");
        }

        private static void RunSubmissionSnapshotWordTests()
        {
            RunBackupTest("Word submission snapshot leaves text and selection intact, locates unique text and expires on document switch", async root =>
            {
                var existing = new HashSet<int>();
                foreach (var prior in Process.GetProcessesByName("WINWORD"))
                    using (prior) existing.Add(prior.Id);
                var word = new Word.Application();
                Process owned = null;
                void Log(string stage) => Console.WriteLine($"[submission-word] {DateTime.UtcNow:O} pid={owned?.Id.ToString() ?? "unverified"} {stage}");
                void CloseSample(Word.Document sample, string role)
                {
                    if (sample == null) return;
                    Log(role + ".Close begin");
                    try { sample.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    catch (COMException error) { Log($"{role}.Close error 0x{error.HResult:X8}"); throw; }
                    Log(role + ".Close returned");
                }
                Word.Document doc = null, other = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    CheckBackup(word.Documents.Count == 0, "[submission-word] Expected a new empty Word instance. Quit withheld.");
                    word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                    doc = word.Documents.Add();
                    owned = IdentifySubmissionWord(doc, existing);
                    Log("independent test host");
                    word.Visible = false;
                    word.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
                    doc.Content.Text = SubmissionSample;
                    doc.Range(0, 7).Select();
                    var messages = new List<string>();
                    pane = new TaskPaneWPFControl(word, messages.Add);
                    var footer = (TextBlock)pane.FindName("txtFooterStatus");
                    var backup = (Button)pane.FindName("btnOpenBackup");
                    footer.Text = "保留之前的校对状态";
                    backup.Tag = "prior-backup";
                    backup.Visibility = Visibility.Visible;
                    string original = doc.Content.Text;
                    CheckBackup(await pane.RunSubmissionAsync() && word.Selection.Start == 0 && word.Selection.End == 7 &&
                        original == doc.Content.Text && doc.Bookmarks.Count == 0, "read changed selection or text " + string.Join(" ", messages));
                    CheckBackup(footer.Text == "保留之前的校对状态" && (string)backup.Tag == "prior-backup" &&
                        backup.Visibility == Visibility.Visible, "backup link or previous status disappeared");
                    CheckBackup(pane.TryLocateSubmission("References") && word.Selection.Text == "References", "unique heading");
                    CheckBackup(!pane.TryLocateSubmission("entry") && word.Selection.Text == "References", "ambiguous location");
                    string path = Path.Combine(root, "review.html");
                    CheckBackup(await pane.ExportCurrentSubmissionAsync(path) && File.ReadAllText(path).Contains("投稿核验清单"),
                        "fresh snapshot did not export");
                    File.WriteAllText(path, "preserved");
                    doc.Range(0, 7).Text = "Stacked";
                    CheckBackup(!await pane.ExportCurrentSubmissionAsync(path) && File.ReadAllText(path) == "preserved",
                        "same-length edit allowed stale export");
                    CheckBackup(await pane.ExportCurrentSubmissionAsync(path) && File.ReadAllText(path).Contains("投稿核验清单"),
                        "reviewed snapshot did not export");
                    // Fire an edit during presentation, after the async snapshot and before export.
                    var group = (ComboBox)pane.FindName("submissionGroup");
                    bool injected = false;
                    DependencyPropertyChangedEventHandler editDuringExport = (sender, args) =>
                    {
                        if (injected || !(bool)args.NewValue) return;
                        injected = true;
                        doc.Range(0, 7).Text = "Layered";
                    };
                    File.WriteAllText(path, "retain-on-race");
                    group.IsEnabledChanged += editDuringExport;
                    try
                    {
                        CheckBackup(!await pane.ExportCurrentSubmissionAsync(path) && injected &&
                            File.ReadAllText(path) == "retain-on-race", "an edit during revalidation overwrote the export");
                    }
                    finally { group.IsEnabledChanged -= editDuringExport; }
                    CheckBackup(await pane.RunSubmissionAsync(), "new check after concurrent edit failed");
                    // A status-only edit leaves both the text and unsaved flag unchanged.
                    // The last export gate must still retain the previous file.
                    bool tracking = doc.TrackRevisions;
                    bool toggled = false;
                    DependencyPropertyChangedEventHandler changeTracking = (sender, args) =>
                    {
                        if (toggled || !(bool)args.NewValue) return;
                        toggled = true;
                        doc.TrackRevisions = !tracking;
                    };
                    group.IsEnabledChanged += changeTracking;
                    try
                    {
                        CheckBackup(!await pane.ExportCurrentSubmissionAsync(path) && toggled &&
                            File.ReadAllText(path) == "retain-on-race", "a changed tracking flag overwrote the export");
                    }
                    finally
                    {
                        group.IsEnabledChanged -= changeTracking;
                        doc.TrackRevisions = tracking;
                    }
                    doc.SaveAs2(Path.Combine(root, "saved-submission.docx"),
                        Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                    var toggle = (CheckBox)pane.FindName("submissionBlind");
                    toggle.IsChecked = true;
                    CheckBackup(await pane.RunSubmissionAsync() && doc.Saved &&
                        ((ComboBox)pane.FindName("submissionGroup")).Items.Count == 6, "blind pane dirtied the file");
                    CheckBackup(await pane.ExportCurrentSubmissionAsync(path) && doc.Saved &&
                        File.ReadAllText(path).Contains("双盲核验"), "blind revalidation failed");
                    doc.Range(0, 7).Font.Hidden = -1;
                    var field = doc.Fields.Add(doc.Range(9, 9), Word.WdFieldType.wdFieldQuote, "\"Quoted text\"", false);
                    field.Update();
                    CheckBackup(pane.TryLocateSubmission("References") && word.Selection.Text == "References",
                        "visible target after hidden text and a field");
                    // The preceding range is hidden. Word can inherit that style on insertion.
                    doc.Range(0, 0).Text = "References\r";
                    doc.Range(0, "References".Length).Font.Hidden = 0;
                    CheckBackup(!pane.TryLocateSubmission("References"), "stale location");
                    other = word.Documents.Add();
                    pane.HandleActiveDocumentChanged(other);
                    CheckBackup(!((Button)pane.FindName("btnSubmissionExport")).IsEnabled &&
                        !pane.TryLocateSubmission("Abstract"), "cross-document submission disclosure");
                }
                finally
                {
                    try { pane?.Shutdown(); }
                    finally
                    {
                        // Close the field-bearing document while the blank
                        // document still owns focus, avoiding reactivation.
                        try { CloseSample(doc, "main"); }
                        finally
                        {
                            try { CloseSample(other, "blank"); }
                            finally
                            {
                                if (owned != null)
                                    using (owned) await ObserveSubmissionQuit(word, owned, Log);
                            }
                        }
                    }
                }
            });
        }
    }
}
