using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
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

        private static void RunComparisonTests()
        {
            var ct = CancellationToken.None;
            RunBackupTest("Accessible confirmation keeps long multilingual sections intact, starts on the change and never defaults to replace", root =>
            {
                string path = Path.Combine(root, "科技论文.docx"), source = "原稿 · 第 42 段";
                string prefix = new string('甲', 2999) + "e\u0301" + new string('乙', 2997);
                const string joined = "👩🏽‍🔬";
                string original = prefix + joined + " 原文", candidate = prefix + joined + " 金属\tΔT = 20 K · العربية" + new string('文', 27000) + "  ";
                var dialog = new ManuscriptParagraphPreview(source, path, original, candidate);
                try
                {
                    RenderProfileElement((FrameworkElement)dialog.Content, 442, 382, "paragraph-long-confirm");
                    var a = dialog.Original;
                    var b = dialog.Candidate;
                    CheckBackup(a.Box.IsReadOnly && b.Box.IsReadOnly && a.Box.ActualHeight >= 40 && b.Box.ActualHeight >= 40 &&
                        a.Box.Text.StartsWith(joined, StringComparison.Ordinal) && b.Box.Text.StartsWith(joined, StringComparison.Ordinal) &&
                        b.Box.CaretIndex == joined.Length + 1, "wrong first change, clipped pane or broken emoji");
                    CheckBackup(FocusManager.GetFocusedElement(dialog) == a.Box && !dialog.Confirm.IsDefault &&
                        dialog.Cancel.IsCancel && a.Box.TabIndex < b.Box.TabIndex && b.Box.TabIndex < dialog.Cancel.TabIndex &&
                        dialog.Cancel.TabIndex < dialog.Confirm.TabIndex, "unsafe first focus or keyboard order");
                    CheckBackup(AutomationProperties.GetName(a.Box).Contains(path) && AutomationProperties.GetName(b.Box).Contains(source) &&
                        AutomationProperties.GetName(dialog.Confirm).Contains("恢复点") && AutomationProperties.GetHelpText(dialog.Confirm).Contains(path) &&
                        AutomationProperties.GetLiveSetting(b.Position) == AutomationLiveSetting.Polite, "confirmation lacks accessible context");
                    void Click(Button button) => button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    Click(b.Previous);
                    CheckBackup(b.Box.Text.StartsWith("e\u0301", StringComparison.Ordinal), "diacritic separated from its base");
                    Click(b.Previous);
                    CheckBackup(!b.Previous.IsEnabled && b.Box.Text.Length == 2999, "wrong first section boundary");
                    var all = new StringBuilder(b.Box.Text);
                    for (int i = 0; i < 20 && b.Next.IsEnabled; i++)
                    {
                        Click(b.Next);
                        all.Append(b.Box.Text);
                    }
                    CheckBackup(all.ToString() == candidate && !b.Next.IsEnabled && a.Box.Text.EndsWith(" 原文"),
                        "navigation lost text, repeated a section or moved the other pane");
                    Click(b.Difference);
                    CheckBackup(b.Box.CaretIndex == joined.Length + 1 && b.Box.Text.StartsWith(joined, StringComparison.Ordinal),
                        "first change was not reachable");
                }
                finally { dialog.Close(); }
                CheckBackup(ManuscriptParagraphRestore.ExpectedParagraph("文A\tB后\r", 1, "A\tB", candidate) ==
                    "文" + candidate + "后\r", "modified text outside the selected range");
                VersionDenied(() => ManuscriptParagraphRestore.ExpectedParagraph("Cafe\u0301\r", 3, "e", "a"));
                VersionDenied(() => ManuscriptParagraphRestore.ExpectedParagraph("ab\r", 1, "b", "\u0301c"));
                VersionDenied(() => ManuscriptParagraphRestore.ExpectedParagraph("a" + joined + "b\r", 1, "👩", "x"));
                return Task.CompletedTask;
            });
            Run("Side by side reconstructs both manuscripts, distinguishes gaps and blank paragraphs, and retains all changes", () =>
            {
                var random = new Random(326);
                Func<string[]> sample = () => Enumerable.Range(0, random.Next(1, 35))
                    .Select(i => random.Next(6) == 0 ? "" : "段" + random.Next(7)).ToArray();
                for (int n = 0; n < 300; n++)
                {
                    var a = sample(); var b = sample();
                    var result = ManuscriptVersionDiff.Detailed(string.Join("\r",a)+"\r",string.Join("\r",b)+"\r",ct);
                    var left = result.Rows.Where(r => r.Left != null).ToArray();
                    var right = result.Rows.Where(r => r.Right != null).ToArray();
                    AssertTrue(result.Complete && left.Select(r=>r.Left).SequenceEqual(a) && right.Select(r=>r.Right).SequenceEqual(b)
                        && left.Select(r=>r.LeftNumber).SequenceEqual(Enumerable.Range(1,a.Length))
                        && right.Select(r=>r.RightNumber).SequenceEqual(Enumerable.Range(1,b.Length))
                        && result.Changes.All(r=>r.Changed && r.Left!=r.Right), "misaligned version " + n);
                }
                var many = ManuscriptVersionDiff.Detailed("", string.Concat(Enumerable.Repeat("新增内容\r", 15000)), ct);
                AssertTrue(many.Summary.Contains("仅显示前 80 条") && many.Changes.Count == 15000 &&
                    many.Changes.Last().RightNumber == 15000 && many.Changes.Last().Left == null, "summary clipped the main view");
                var incomplete = ManuscriptVersionDiff.Detailed(new string('a',2000001),"",ct);
                AssertTrue(!incomplete.Complete && !incomplete.Changes.Any(), "invented an alignment");
            });
            Run("Side by side separates independent edits and preserves combining characters and astral symbols", () =>
            {
                var row = new ComparisonRow(1,"T = 20 K，图 1a 😀",1,"T = 27 K，图 1b 😁");
                row.Highlights(out var a, out var b);
                AssertTrue(a.Count == 3 && b.Count == 3 && row.Left.Substring(a[2].Start,a[2].End-a[2].Start)=="😀" &&
                    row.Right.Substring(b[0].Start,b[0].End-b[0].Start)=="27","character diff");
                row = new ComparisonRow(1,"T = 250.2 K，12 例",1,"T = 295.2 K，18 例");
                row.Highlights(out a, out b);
                AssertTrue(a.Count == 2 && b.Count == 2 && row.Left.Substring(a[0].Start,a[0].End-a[0].Start) == "250.2"
                    && row.Right.Substring(b[0].Start,b[0].End-b[0].Start) == "295.2", "measurement fragment");
                row = new ComparisonRow(1,"e\u0301",1,"e\u0302");
                row.Highlights(out a, out b);
                AssertTrue(a.Single().Start==0 && b.Single().End==2,"splitting an accent");
                row = new ComparisonRow(1, new string('a',500000),1,new string('c',500000));
                row.Highlights(out a, out b);
                AssertTrue(a.Single().End==500000 && b.Single().End==500000,"long rewrite");
            });
            RunBackupTest("Compare both checkpoints in a single native view with previous, next, filtering and a narrow layout", root =>
            {
                string a = "层状薄膜的光学响应\r摘要\r我们在 250 K 下测量了 12 个样品的偏振光谱。\r" +
                    "实验方法\r测量前，样品在氮气环境中静置 15 分钟。\r本节参数有待核实。\r" +
                    "结果与讨论\r图 2a 给出了代表性样品的光谱。\r对照组未观察到明显的峰位变化。\r结论";
                string b = "层状薄膜的光学响应\r摘要\r我们在 295 K 下测量了 18 个样品的偏振光谱。\r" +
                    "实验方法\r测量前，样品在氮气环境中静置 15 分钟。\r" +
                    "结果与讨论\r图 2b 给出了代表性样品的偏振光谱。\r对照组未观察到明显的峰位变化。\r" +
                    "重复测量的原始数据见补充图 S3。\r结论";
                var comparison = ManuscriptVersionDiff.Detailed(a,b,ct);
                var view = new ComparisonView(comparison,"首次投稿  ·  4c62e1df", "返修第二稿  ·  b5a93c86");
                view.Body.SelectedItem = comparison.Changes[0];
                RenderProfileElement(view, 1040, 648, "comparison-form");
                CheckBackup(comparison.Changes.Count == 4 && view.Body.Items.Count == 11 &&
                    view.Body.ItemContainerGenerator.ContainerFromIndex(0) != null, "no pairs");
                void Click(Button button) => button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                Click(view.Next);
                CheckBackup(view.Body.SelectedItem == comparison.Changes[1], "next");
                view.Filter.IsChecked = true;
                view.Filter.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                RenderProfileElement(view, 640, 440, "comparison-narrow");
                CheckBackup(view.Body.Items.Count == 4 && view.Body.SelectedItem == comparison.Changes[1] &&
                    view.Body.ActualWidth <= 640 && view.Body.ActualHeight > 240, "filter changed focus or clipped content");
                Click(view.Previous); Click(view.Previous);
                CheckBackup(view.Body.SelectedItem == comparison.Changes.Last(),"wrap backwards");
                var same = new ComparisonView(ManuscriptVersionDiff.Detailed(a,a,ct),"原稿","对照稿");
                CheckBackup(!same.Next.IsEnabled && !same.Filter.IsEnabled && same.Body.Items.Count==10, "unchanged view");
                var huge = new string('x', 2999) + "😀" + new string('y',90000);
                var longText = new ComparisonCells();
                longText.SetValue(ComparisonCells.RowProperty, new ComparisonRow(1, huge+"a", 1, huge+"b"));
                var longPanel = (DockPanel)longText.Child;
                var nav = (StackPanel)longPanel.Children[0];
                CheckBackup(((TextBlock)nav.Children[1]).Text.Contains("32 / 32"),"long paragraph did not focus near the change");
                Click((Button)nav.Children[0]);
                CheckBackup(((TextBlock)nav.Children[1]).Text.Contains("31 / 32"),"long paragraph did not navigate");
                return Task.CompletedTask;
            });
            RunBackupTest("Recover a selected paragraph as plain text across swaps, gaps, search and long pages without overwriting files", async root =>
            {
                string original = "  原稿 \t<样本>& 😀 " + new string('甲', 8100) + "\t  ";
                string revision = "替代文本";
                var pair = new ComparisonRow(5, original, 7, revision);
                var gap = new ComparisonRow(0, null, 8, "仅有右栏");
                var blank = new ComparisonRow(6, "", 0, null);
                var data = new ManuscriptComparison("", new System.Collections.Generic.List<ComparisonRow> { pair, gap, blank });
                var view = new ComparisonView(data, "初稿", "返修稿");
                CheckBackup(!view.CopyLeft.IsEnabled && !view.SaveRight.IsEnabled, "no selection enabled recovery");
                view.Body.SelectedItem = pair;
                CheckBackup(view.ParagraphText(true, out int left) == original && left == 5 &&
                    view.ParagraphText(false, out int right) == revision && right == 7, "long text was clipped or decorated");
                view.Swap.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(view.ParagraphText(false, out right) == original && right == 5 &&
                    view.ParagraphText(true, out left) == revision && left == 7, "swapped recovery points at wrong source");
                view.HandleKey(System.Windows.Input.Key.F7, ModifierKeys.None);
                CheckBackup(view.Body.SelectedItem == gap && view.CopyLeft.IsEnabled && view.SaveLeft.IsEnabled &&
                    !view.CopyRight.IsEnabled && !view.SaveRight.IsEnabled && view.ParagraphText(false, out _) == null,
                    "a missing side was treated as recoverable text");
                view.Body.SelectedItem = blank;
                CheckBackup(!view.CopyLeft.IsEnabled && !view.SaveRight.IsEnabled, "blank paragraph offered a placeholder");
                view.HandleKey(System.Windows.Input.Key.F, ModifierKeys.Control);
                view.Query.Text = "样本";
                await view.SearchPending;
                CheckBackup(view.Body.SelectedItem == pair && view.ParagraphText(false, out right) == original && right == 5,
                    "recovery used a search fragment");
                var details = new ComparisonView(data, "初稿", "返修稿", "图片");
                details.Body.SelectedItem = pair;
                CheckBackup(details.CopyLeft == null && details.SaveRight == null && details.ParagraphText(true, out _) == null,
                    "picture metadata offered as manuscript text");
                string path = Path.Combine(root, "段落摘录.docx");
                ManuscriptVersionStore.SaveParagraph(view.ParagraphText(false, out _), path, ct);
                byte[] bytes = File.ReadAllBytes(path);
                CheckBackup(PackageReader.VersionText(bytes, ct) == original + "\r", "single paragraph DOCX did not round trip");
                VersionDenied(() => ManuscriptVersionStore.SaveParagraph(revision, path, ct));
                VersionDenied(() => ManuscriptVersionStore.SaveParagraph(revision, path + ".txt", ct));
                VersionDenied(() => ManuscriptVersionStore.SaveParagraph("A\rB", path + ".docx", ct));
                try
                {
                    ManuscriptVersionStore.SaveParagraph(revision, path + ".docx", new CancellationToken(true));
                    throw new BackupCheckException("cancel ignored");
                }
                catch (OperationCanceledException) { }
                CheckBackup(bytes.SequenceEqual(File.ReadAllBytes(path)) && Directory.GetFiles(root).Length == 1,
                    "partial recovery overwrote an existing file or leaked a partial write");
            });
            RunBackupTest("Only bound history comparisons can preview the complete selected side for Word recovery", async root =>
            {
                string original = new string('甲', 8100) + "\t 样本 😀 ", revised = "修改后的文字";
                var pair = new ComparisonRow(4, original, 5, revised);
                var gap = new ComparisonRow(0, null, 6, "仅右侧有文字");
                var model = new ManuscriptComparison("", new System.Collections.Generic.List<ComparisonRow> { pair, gap });
                string actual = null, label = null;
                int calls = 0;
                Task<bool> Preview(Window owner, string source, string candidate, CancellationToken ct)
                {
                    calls++;
                    actual = candidate;
                    label = source;
                    return Task.FromResult(false);
                }
                var unbound = new ComparisonView(model, "初稿", "终稿");
                var detail = new ComparisonView(model, "初稿", "终稿", "格式", Preview);
                CheckBackup(unbound.RestoreLeft == null && unbound.RestoreRight == null &&
                    detail.RestoreLeft == null && detail.RestoreRight == null, "unbound or metadata view allowed Word edits");
                var view = new ComparisonView(model, "初稿", "终稿", restoreParagraph: Preview);
                CheckBackup(!view.RestoreLeft.IsEnabled && !view.RestoreRight.IsEnabled, "empty selection offered Word recovery");
                view.Body.SelectedItem = pair;
                RenderProfileElement(view, 640, 440, "paragraph-recovery");
                CheckBackup(view.RestoreLeft.ActualWidth > 45 && view.RestoreRight.ActualWidth > 45 &&
                    view.Body.ActualHeight > 210, "narrow history comparison clipped recovery");
                await view.RestoreToWordAsync(true);
                CheckBackup(calls == 1 && actual == original && label.Contains("初稿") && label.Contains("第 4 段"),
                    "only a fragment of the left paragraph reached preview");
                view.Swap.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                await view.RestoreToWordAsync(true);
                CheckBackup(calls == 2 && actual == revised && label.Contains("终稿") && label.Contains("第 5 段"),
                    "swapping sides did not swap the restored source");
                await view.RestoreToWordAsync(false);
                CheckBackup(calls == 3 && actual == original && label.Contains("右栏"), "right recovery used a stale row");
                view.Body.SelectedItem = gap;
                await view.RestoreToWordAsync(false);
                CheckBackup(calls == 3 && !view.RestoreRight.IsEnabled && view.RestoreLeft.IsEnabled, "recovered a gap");
                CheckBackup(ManuscriptParagraphRestore.IsPlainText(original) &&
                    new[] { "", " ", "a\rb", "a\nb", "a\ab", "a\vb", "a\u2028b", "a\u0013b", "\uD801", "a\uFFFC" }
                        .All(t => !ManuscriptParagraphRestore.IsPlainText(t)), "structural characters permitted");
            });
            Run("Comparison search indexes individual occurrences, preserves source positions and cancels dense queries", () =>
            {
                var model = ManuscriptVersionDiff.Detailed(new string('x', 16382) + "aFM" + new string('z', 132000),
                    "AFM afm AFM" + new string('z', 130000), ct);
                var both = new ComparisonSearch(model.Rows, "AfM", false, ct);
                AssertTrue(both.Count == 4 && both.At(0).Left && both.At(0).Start == 16382 && both.At(3).Start == 8,
                    "lost a hit across the 16 KiB search seam or a repeated occurrence");
                var reversed = new ComparisonSearch(model.Rows, "AfM", true, ct);
                AssertTrue(reversed.Locate(both.At(0)) == 3 && reversed.Locate(both.At(2)) == 1,
                    "lost the source position after reversing reading order");
                var dense = new ComparisonSearch(model.Rows, "Z", false, ct);
                AssertTrue(dense.Count == 262000 && dense.At(131999).Start == 16385 + 131999 &&
                    !dense.At(132000).Left && dense.Locate(dense.At(261999)) == 261999, "dense hit indexing");
                try { new ComparisonSearch(model.Rows, "z", false, new CancellationToken(true)); throw new Exception("not cancelled"); }
                catch (OperationCanceledException) { }
            });
            RunBackupTest("Find and swap preserve source paragraph, filter scope, reading order, keyboard navigation and compact controls", root =>
            {
                const string first = "层状薄膜的光学响应\r摘要\r我们在 250 K 下测量了 12 个样品的偏振光谱。\r实验方法\r" +
                    "测量前，样品在氮气环境中静置 15 分钟。\r本节参数有待核实。\r结果与讨论\r图 2a 给出了代表性样品的光谱。\r" +
                    "对照组未观察到明显的峰位变化。\r结论";
                const string second = "层状薄膜的光学响应\r摘要\r我们在 295 K 下测量了 18 个样品的偏振光谱。\r实验方法\r" +
                    "测量前，样品在氮气环境中静置 15 分钟。\r结果与讨论\r图 2b 给出了代表性样品的偏振光谱。\r" +
                    "对照组未观察到明显的峰位变化。\r重复测量的原始数据见补充图 S3。\r结论";
                var data = ManuscriptVersionDiff.Detailed(first, second, ct);
                var view = new ComparisonView(data, "首次投稿  ·  4c62e1df", "返修第二稿  ·  b5a93c86");
                void Click(Button button) => button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(view.HandleKey(System.Windows.Input.Key.F, ModifierKeys.Control), "Ctrl+F ignored");
                view.Query.Text = "光谱";
                Click(view.FindNext);
                CheckBackup(view.MatchCount.Text.Contains("2 / 4") && view.MatchCount.Text.Contains("右栏") &&
                    view.CurrentHit.Row.RightNumber == 3 && !view.CurrentHit.Left, "cross-pane search");
                RenderProfileElement(view, 1040, 648, "comparison-search");
                var selected = view.Body.SelectedItem;
                Click(view.Swap);
                CheckBackup(view.Body.SelectedItem == selected && view.MatchCount.Text.Contains("1 / 4") &&
                    view.MatchCount.Text.Contains("左栏") && !view.CurrentHit.Left, "swap moved to a different occurrence");
                view.HandleKey(System.Windows.Input.Key.F3, ModifierKeys.Shift);
                CheckBackup(view.CurrentHit.Row.LeftNumber == 8 && view.MatchCount.Text.Contains("4 / 4"), "backward wrap");
                view.HandleKey(System.Windows.Input.Key.F3, ModifierKeys.None);
                CheckBackup(view.Body.SelectedItem == selected, "forward wrap");
                view.Query.Text = "静置";
                view.Filter.IsChecked = true;
                CheckBackup(view.CurrentHit == null && view.MatchCount.Text.Contains("未找到") &&
                    !view.FindNext.IsEnabled && !view.FindPrevious.IsEnabled, "unfiltered stale result");
                view.Filter.IsChecked = false;
                CheckBackup(view.MatchCount.Text.Contains("1 / 2"), "scope did not widen");
                view.Query.Text = "补充图";
                CheckBackup(view.MatchCount.Text.Contains("左栏") && view.CurrentHit.Row.Left == null, "one-sided search");
                view.Measure(new Size(640,440));
                view.Arrange(new Rect(0,0,640,440));
                view.UpdateLayout();
                CheckBackup(view.Body.ActualHeight > 210 && view.Query.ActualWidth > 135 &&
                    view.Swap.ActualWidth >= 62, "narrow search crowded out body or fields");
                CheckBackup(view.HandleKey(System.Windows.Input.Key.Escape, ModifierKeys.None) && view.Query.Text == "" &&
                    view.CurrentHit == null && !view.HandleKey(System.Windows.Input.Key.Escape, ModifierKeys.None), "Esc should clear search only once");
                CheckBackup(view.HandleKey(System.Windows.Input.Key.F7, ModifierKeys.None) && view.Body.SelectedItem == data.Changes.First(),
                    "F7 after closing search");
                return Task.CompletedTask;
            });
            RunBackupTest("Long paragraph search reaches a boundary-spanning match, flips numbering and rejects stale work", async root =>
            {
                var row = new ComparisonRow(2, "原文", 4, new string('甲', 2999) + "😀图谱" + new string('乙', 72000));
                var model = new ManuscriptComparison("", new System.Collections.Generic.List<ComparisonRow> { row });
                var view = new ComparisonView(model, "旧", "新");
                view.HandleKey(System.Windows.Input.Key.F, ModifierKeys.Control);
                view.Query.Text = "乙";
                var abandoned = view.SearchPending;
                view.Query.Text = "😀图谱";
                await Task.WhenAll(abandoned, view.SearchPending);
                CheckBackup(view.CurrentHit?.Start == 2999 && view.MatchCount.Text.Contains("1 / 1"), "stale worker result");
                var cells = new ComparisonCells();
                cells.SetValue(ComparisonCells.RowProperty, row);
                cells.SetValue(ComparisonCells.MarkerProperty, new ComparisonMarker { Hit = view.CurrentHit, Reversed = true });
                var panel = (DockPanel)cells.Child;
                var label = (TextBlock)((StackPanel)panel.Children[0]).Children[1];
                var pair = (Grid)((Decorator)panel.Children[1]).Child;
                var cell = (DockPanel)((Border)pair.Children[0]).Child;
                var text = (TextBlock)cell.Children[1];
                // Detached WPF TextBlocks can defer their Text property until layout.
                // Inspect the actual rendered runs, including the applied emphasis.
                string Runs(TextBlock block) => string.Concat(block.Inlines.OfType<System.Windows.Documents.Run>().Select(r => r.Text));
                CheckBackup(label.Text.Contains("2 / 26"), "surrogate at section boundary opened the wrong page");
                CheckBackup(((TextBlock)cell.Children[0]).Text == "− 4", "swapped source paragraph number");
                CheckBackup(Runs(text).StartsWith("😀图谱", StringComparison.Ordinal), "swapped section text was clipped");
                CheckBackup(text.Inlines.OfType<System.Windows.Documents.Run>().Any(r =>
                    r.FontWeight == FontWeights.Bold && r.Text.Contains("图谱")), "missing active hit emphasis");
                var across = new ComparisonRow(1, new string('x', 2998) + "middle" + new string('y', 80), 0, null);
                cells.SetValue(ComparisonCells.RowProperty, across);
                cells.SetValue(ComparisonCells.MarkerProperty, new ComparisonMarker {
                    Hit = new ComparisonHit { Row = across, Left = true, Start = 2998, End = 3004 } });
                panel = (DockPanel)cells.Child;
                string Visible()
                {
                    var g = (Grid)((Decorator)panel.Children[1]).Child;
                    return Runs((TextBlock)((DockPanel)((Border)g.Children[0]).Child).Children[1]);
                }
                string first = Visible();
                ((Button)((StackPanel)panel.Children[0]).Children[2]).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(first.EndsWith("middle", StringComparison.Ordinal) && first + Visible() == across.Left,
                    "cross-page match was clipped or duplicated");
            });
            RunBackupTest("Compare two arbitrary disk manuscripts without creating a Git history or requiring the active document", async root =>
            {
                string first = VersionDoc(root,"初稿","Original");
                string second = VersionDoc(root,"终稿","Final");
                var bytes = File.ReadAllBytes(first);
                var store = new ManuscriptVersionStore(first,Path.Combine(root,"unused"));
                var panel = new ManuscriptVersionDialog(first, () => false, store);
                await panel.CompareSavedFilesAsync(first,second);
                var text = ((TextBox)panel.FindName("VersionPreview")).Text;
                CheckBackup(text.Contains("Original") && text.Contains("Final") && text.Contains("初稿") && text.Contains("终稿") &&
                    !Directory.Exists(store.Repository) && bytes.SequenceEqual(File.ReadAllBytes(first)), "disconnected comparison");
                VersionDenied(() => ManuscriptVersionStore.CompareFiles(first, first, ct));
                string sameA = VersionDoc(Directory.CreateDirectory(Path.Combine(root,"A","稿件")).FullName,"正文","Left");
                string sameB = VersionDoc(Directory.CreateDirectory(Path.Combine(root,"B","稿件")).FullName,"正文","Right");
                await panel.CompareSavedFilesAsync(sameA,sameB);
                text = ((TextBox)panel.FindName("VersionPreview")).Text;
                CheckBackup(text.Contains(sameA) && text.Contains(sameB), "ambiguous source captions");
            });
            RunBackupTest("A fork starts at the chosen ancestor, never inherits the cloud profile or overwrites a hidden history", root =>
            {
                string home = Path.Combine(root,"versions");
                string src = VersionDoc(root,"原稿","A");
                var store = new ManuscriptVersionStore(src, home);
                var a = store.Commit("A",ct);
                var bytes = File.ReadAllBytes(src);
                store.SaveProfile(new VersionProfile(VersionMode.Folder,root,"alpha"));
                VersionDoc(root,"原稿","B");
                var b = store.Commit("B",ct);
                string path = Path.Combine(root,"另起一稿.docx");
                VersionDenied(()=>store.ContinueAt(b.Id,src,ct));
                try { store.ContinueAt(b.Id,path,new CancellationToken(true)); throw new Exception("cancel"); }
                catch (OperationCanceledException) { }
                var fork = new ManuscriptVersionStore(path,home);
                CheckBackup(!File.Exists(path)&&!Directory.Exists(fork.Repository),"cancelled copy persisted");
                fork.SaveProfile(new VersionProfile(VersionMode.Folder,root,"x"));
                VersionDenied(()=>store.ContinueAt(a.Id,path,ct));
                fork.SaveProfile(new VersionProfile(VersionMode.Local,"",""));
                store.ContinueAt(a.Id,path,ct);
                CheckBackup(fork.History(ct).Single().Id == a.Id && fork.LoadProfile().Mode == VersionMode.Local &&
                    bytes.SequenceEqual(File.ReadAllBytes(path)) && store.Head(ct) == b.Id,"fork tip or source changed");
                File.Move(path,path+".bak");
                VersionDenied(()=>store.ContinueAt(b.Id,path,ct));
                CheckBackup(!File.Exists(path) && fork.Head(ct)==a.Id,"lost history replaced");
                return Task.CompletedTask;
            });
        }
    }
}
