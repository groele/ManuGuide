using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunParagraphRestoreWordTests()
        {
            RunBackupTest("Word paragraph recovery confirms exact text, requires a recovery point and undoes in one step",
                TestParagraphRestoreWord);
            RunBackupTest("Word restores a long multilingual excerpt in place with intact neighbours and a complete recovery point",
                TestLongParagraphRestoreWord);
        }

        private static async Task TestLongParagraphRestoreWord(string root)
        {
            var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
            Word.Document doc = null;
            TaskPaneWPFControl pane = null;
            var ct = CancellationToken.None;
            try
            {
                app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                doc = app.Documents.Add();
                string path = Path.Combine(root, "混合文字.docx"), recovery = Path.Combine(root, "B");
                const string left = "前文 · ", right = " · 后文\rKeep this paragraph.";
                string shared = new string('甲', 2999) + "e\u0301 · ΔT = 20 K\t";
                string original = shared + new string('文', 4100) + "   旧稿";
                string replacement = shared + new string('乙', 31000) + " 中文 · Ελληνικά · العربية · 😀  ";
                doc.Content.Text = "保存时的正文。";
                doc.SaveAs2(path, Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                var store = new ManuscriptVersionStore(path);
                var disk = store.ReadSource(ct);
                doc.Content.Text = left + original + right;
                doc.Range(left.Length, left.Length + original.Length).Select();
                string before = doc.Content.Text;
                int handle = app.ActiveWindow.Hwnd;
                pane = new TaskPaneWPFControl(app, text => { }, (key, title, view) => { },
                    () => TaskPaneWPFControl.IsActiveFrame(app, handle, doc)) { TimelineDirectory = recovery };
                int confirmations = 0;
                bool Confirm(ManuscriptParagraphRestore preview)
                {
                    confirmations++;
                    CheckBackup(preview.Original == original && preview.Candidate == replacement && preview.DocumentPath == path,
                        "long paragraph preview lost content or included neighbours");
                    return true;
                }
                using (var cancellation = new CancellationTokenSource())
                {
                    try
                    {
                        await ManuscriptParagraphRestore.RestoreAsync(doc, path, replacement, Confirm, async token =>
                        {
                            await Task.Yield();
                            cancellation.Cancel();
                            return true;
                        }, cancellation.Token);
                        throw new BackupCheckException("late cancellation was ignored");
                    }
                    catch (OperationCanceledException) { }
                    CheckBackup(doc.Content.Text == before && confirmations == 1, "cancelled write changed the long paragraph");
                }
                CheckBackup(await pane.RestoreParagraphAsync(doc, path, replacement, Confirm, ct) && confirmations == 2,
                    "long paragraph recovery did not complete");
                var point = BackupTimeline.List(path, recovery, ct).Single();
                CheckBackup(point.Kind == "恢复前" && PackageReader.VersionText(point.Read(ct), ct) == before &&
                    doc.Content.Text == left + replacement + right + "\r" && store.ReadSource(ct).SequenceEqual(disk),
                    "long replacement was truncated, normalised or changed adjacent text");
                CheckBackup(doc.Undo() && doc.Content.Text == before, "long replacement needed more than one undo");
            }
            finally
            {
                try { pane?.Shutdown(); doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
            }
        }

        private static async Task TestParagraphRestoreWord(string root)
        {
            var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
            Word.Document doc = null;
            TaskPaneWPFControl pane = null;
            var ct = CancellationToken.None;
            try
            {
                app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                string path = Path.Combine(root, "稿件.docx"), recovery = Path.Combine(root, "B");
                doc = app.Documents.Add();
                doc.Content.Text = "Saved copy.";
                doc.SaveAs2(path, Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                var store = new ManuscriptVersionStore(path);
                var disk = store.ReadSource(ct);
                const string before = "Draft\rDraft\rKeep this paragraph.";
                const string candidate = "恢复后的段落\t保留空格 ";
                doc.Content.Text = before;
                doc.Range(0, 5).Select();
                var settings = new PluginSettings();
                settings.EnabledRules["global.point_before_restore"] = false;
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    int handle = app.ActiveWindow.Hwnd;
                    pane = new TaskPaneWPFControl(app, text => { }, (key, title, view) => { },
                        () => TaskPaneWPFControl.IsActiveFrame(app, handle, doc)) { TimelineDirectory = recovery };
                    int previews = 0;
                    bool Confirm(ManuscriptParagraphRestore preview)
                    {
                        previews++;
                        CheckBackup(preview.DocumentPath == path && preview.Original == "Draft" && preview.Candidate == candidate &&
                            BackupTimeline.List(path, recovery, ct).Count == 0, "preview omitted text or created a premature point");
                        return true;
                    }
                    CheckBackup(!await pane.RestoreParagraphAsync(doc, path, candidate, preview =>
                    {
                        Confirm(preview);
                        var prompt = new ManuscriptParagraphPreview("初稿 · 第 2 段", preview);
                        try { RenderProfileElement((FrameworkElement)prompt.Content, 580, 420, "paragraph-confirm"); }
                        finally { prompt.Close(); }
                        return false;
                    }, ct) && previews == 1 && doc.Content.Text == before + "\r" && BackupTimeline.List(path, recovery, ct).Count == 0,
                        "cancelled preview changed the document or wrote a backup");

                    async Task Refuse(Func<Task> operation, string scenario)
                    {
                        try { await operation(); }
                        catch (InvalidOperationException) { return; }
                        throw new BackupCheckException("unexpected replacement for " + scenario);
                    }
                    Task Attempt(Func<CancellationToken, Task<bool>> point) =>
                        ManuscriptParagraphRestore.RestoreAsync(doc, path, candidate, Confirm, point, ct);
                    await Refuse(() => Attempt(t => Task.FromResult(false)), "missing recovery point");
                    await Refuse(() => Attempt(t =>
                    {
                        doc.Range(6, 11).Select();
                        return Task.FromResult(true);
                    }), "same text in a different selection");
                    doc.Range(0, 5).Select();
                    await Refuse(() => Attempt(t =>
                    {
                        doc.Range(0, 5).Text = "Other";
                        doc.Range(0, 5).Select();
                        return Task.FromResult(true);
                    }), "same offsets with different text");
                    CheckBackup(doc.Content.Text == "Other" + before.Substring(5) + "\r", "rejection changed the intervening edit");
                    doc.Content.Text = before;
                    doc.Range(0, 5).Select();
                    Word.Document other = null;
                    try
                    {
                        await Refuse(() => Attempt(t =>
                        {
                            other = app.Documents.Add();
                            other.Content.Text = before;
                            other.Range(0, 5).Select();
                            return Task.FromResult(true);
                        }), "different active document");
                        CheckBackup(other.Content.Text == before + "\r", "edited the wrong document");
                    }
                    finally { other?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    doc.Activate();
                    Task Blocked() => ManuscriptParagraphRestore.RestoreAsync(doc, path, candidate,
                        p => throw new BackupCheckException("unsafe preview offered"),
                        t => throw new BackupCheckException("unexpected backup"), ct);
                    doc.Range(0, 0).Select();
                    await Refuse(Blocked, "no text");
                    doc.Range(1, 8).Select();
                    await Refuse(Blocked, "multiple paragraphs");
                    doc.Range(0, 5).Select();
                    doc.TrackRevisions = true;
                    try { await Refuse(Blocked, "tracked document"); }
                    finally { doc.TrackRevisions = false; }
                    var table = doc.Tables.Add(doc.Range(0, 0), 1, 1);
                    table.Cell(1, 1).Range.Text = "Table";
                    doc.Range(0, 3).Select();
                    await Refuse(Blocked, "table cell");
                    table.Delete();
                    doc.Content.Text = before;
                    var comment = doc.Comments.Add(doc.Range(0, 5), "Keep me");
                    doc.Range(0, 5).Select();
                    await Refuse(Blocked, "comment");
                    comment.Delete();
                    var marks = doc.Bookmarks;
                    bool initialHidden = marks.ShowHidden;
                    var hidden = marks.Add("_Ref987654321", doc.Range(1, 4));
                    try
                    {
                        foreach (bool show in new[] { false, true })
                        {
                            marks.ShowHidden = show;
                            doc.Range(0, 5).Select();
                            await Refuse(Blocked, "hidden cross-reference bookmark");
                            CheckBackup(marks.ShowHidden == show && hidden.Range.Text == "raf",
                                "bookmark inspection changed visibility or cross-reference text");
                        }
                    }
                    finally { marks.ShowHidden = initialHidden; hidden.Delete(); }
                    doc.Range(0, 6).Select();
                    CheckBackup(await pane.RestoreParagraphAsync(doc, path, candidate, Confirm, ct),
                        "confirmed paragraph was not restored");
                    var point = BackupTimeline.List(path, recovery, ct).Single();
                    CheckBackup(point.Kind == "恢复前" && PackageReader.VersionText(point.Read(ct), ct) == before + "\r" &&
                        doc.Content.Text == candidate + before.Substring(5) + "\r" && !doc.Saved &&
                        store.ReadSource(ct).SequenceEqual(disk), "lost paragraph mark, pending edits or original disk file");
                    CheckBackup(doc.Undo() && doc.Content.Text == before + "\r", "single Word undo failed");
                    const string live = "Draft\rOnly in memory.";
                    doc.Content.Text = live;
                    doc.Saved = true;
                    doc.Range(0, 5).Select();
                    CheckBackup(await pane.RestoreParagraphAsync(doc, path, candidate, p =>
                        p.Original == "Draft" && p.Candidate == candidate && doc.Saved, ct),
                        "saved flag prevented recovery of an in-memory change");
                    var latest = BackupTimeline.List(path, recovery, ct).Single(e => e.FileName != point.FileName);
                    CheckBackup(latest.Kind == "恢复前" && PackageReader.VersionText(latest.Read(ct), ct) == live + "\r" &&
                        store.ReadSource(ct).SequenceEqual(disk) && doc.Undo() && doc.Content.Text == live + "\r",
                        "saved flag caused the recovery point to use stale disk text");
                }
            }
            finally
            {
                try { pane?.Shutdown(); doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
            }
        }
    }
}
