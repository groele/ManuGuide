using System;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        // Freeze the exact on-disk bytes before the generation switch, then
        // replay those interrupted states without killing Word or the runner.
        private static void StageInterrupted(BackupIdentity.Transfer transfer, string recovery, bool both)
        {
            string folder = Path.Combine(recovery, "Identity");
            var before = Directory.GetFiles(folder, "*.xml");
            string[] files = null;
            byte[][] data = null;
            try
            {
                transfer.Commit(CancellationToken.None, () =>
                {
                    files = Directory.GetFiles(folder, "*.xml").Except(before).OrderBy(f => f).ToArray();
                    data = files.Select(File.ReadAllBytes).ToArray();
                    throw new OperationCanceledException();
                });
            }
            catch (OperationCanceledException) { }
            CheckBackup(files?.Length == 2 && files.All(f => !File.Exists(f)), "ordinary cancellation leaked registrations");
            for (int i = 0; i < files.Length; i++)
                if (both || Path.GetFileName(files[i]).StartsWith("f-")) File.WriteAllBytes(files[i], data[i]);
        }

        private static async Task InterruptedTransfer(string root, bool both)
        {
            var ct = CancellationToken.None;
            string original = Path.Combine(root, "a.docx"), target = Path.Combine(root, "b.docx"),
                recovery = Path.Combine(root, "B"), other = Path.Combine(root, "other.docx");
            string proof = await RegisterOriginal(original, recovery);
            File.Copy(original, target);
            File.Delete(original);
            BackupInspection Scan() => BackupInspection.Scan(original, recovery, target, ct);
            var initial = Scan().Transfer;
            StageInterrupted(initial, recovery, both);
            string[] Snapshot() => Directory.GetFiles(recovery, "*", SearchOption.AllDirectories).OrderBy(f => f)
                .Select(f => f + File.GetLastWriteTimeUtc(f).Ticks + Convert.ToBase64String(File.ReadAllBytes(f))).ToArray();
            var before = Snapshot();
            var pending = BackupIdentity.Resolve(target, recovery);
            CheckBackup(BackupIdentity.Transfer.InterruptedSource(pending) == original, "missing diagnostic");
            ExpectNoTransfer(() => BackupTimeline.List(target, recovery, ct), "staged records exposed history");
            ExpectNoTransfer(() => initial.Commit(ct), "stale initial approval accepted");
            var report = Scan();
            CheckBackup(report.Transfer?.Resuming == true && report.Explanation.Contains("中断") &&
                before.SequenceEqual(Snapshot()) && BackupTimeline.List(original, recovery, ct).Single().FileName == proof,
                "read-only detection lost the original history");
            string late = Path.Combine(root, "b_backup_20240201_090000_111_00112233.docx");
            File.Copy(proof, late);
            ExpectNoTransfer(() => report.Transfer.Commit(ct), "a new independent legacy history was taken over");
            File.Delete(late);
            File.Copy(target, other);
            File.Copy(other, original);
            CheckBackup(Scan().Transfer == null, "reappearing original was ignored");
            File.Delete(original);
            using (var stop = new CancellationTokenSource())
            {
                try { Scan().Transfer.Commit(stop.Token, stop.Cancel); throw new BackupCheckException("late cancel ignored"); }
                catch (OperationCanceledException) { }
            }
            CheckBackup(before.SequenceEqual(Snapshot()), "retry cancellation damaged existing metadata");
            Scan().Transfer.Commit(ct);
            var connected = BackupIdentity.Resolve(target, recovery);
            CheckBackup(BackupIdentity.Transfer.InterruptedSource(connected) == null &&
                BackupTimeline.List(target, recovery, ct).Single().FileName == proof &&
                BackupTimeline.List(other, recovery, ct).Count == 0 && File.ReadAllBytes(target).SequenceEqual(File.ReadAllBytes(other)),
                "resumed transfer changed or merged files");
            ExpectNoTransfer(() => report.Transfer.Commit(ct), "stale resume was replayed");
        }

        private static async Task CheckWordTransfer(Word.Application app, Word.Document doc, string file, string recovery)
        {
            var ct = CancellationToken.None;
            string original = Path.Combine(Path.GetDirectoryName(file), "before-move.docx");
            var bytes = new ManuscriptVersionStore(file).ReadSource(ct);
            File.WriteAllBytes(original, bytes);
            var source = new BackupSource { Name = Path.GetFileName(original), FullName = original, Saved = true };
            string point = await DocumentBackupService.CreateAsync(source, recovery, ct, true);
            new TimedBackupPlan(original, Path.Combine(recovery, "Timed"), DateTime.UtcNow).Configure(15, DateTime.UtcNow);
            File.Delete(original);
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            {
                int hwnd = app.ActiveWindow.Hwnd;
                string notice = null;
                var pane = new TaskPaneWPFControl(app, s => notice = s, (key, title, view) => { },
                    () => TaskPaneWPFControl.IsActiveFrame(app, hwnd, doc)) { TimelineDirectory = recovery };
                try
                {
                    await pane.RunReviewCommandAsync(ReviewCommand.Backups);
                    await pane.OpenTimelineAsync(original);
                    await pane.InspectHistoryAsync();
                    var transfer = pane.PendingTransfer;
                    CheckBackup(transfer != null && transfer.ExactMatch, "no saved transfer candidate");
                    ((Button)pane.FindName("applyManagement")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    CheckBackup(notice != null && notice.Contains("接续") && !BackupIdentity.Resolve(file, recovery).Registered,
                        "declining the dialog committed the transfer");
                    StageInterrupted(transfer, recovery, true);
                    ((Button)pane.FindName("cancelManagement")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    await pane.OpenTimelineAsync();
                    CheckBackup(((TextBlock)pane.FindName("historyEmptyTitle")).Text == "上次接续未完成" &&
                        !((Button)pane.FindName("saveFromHistory")).IsEnabled && pane.PendingTransfer == null,
                        "Word did not display a safe interrupted transfer state");
                    await pane.OpenTimelineAsync(original);
                    await pane.InspectHistoryAsync();
                    transfer = pane.PendingTransfer;
                    CheckBackup(transfer?.Resuming == true, "resume preview not bound");
                    await pane.CommitTransferAsync(transfer);
                    CheckBackup(doc.Saved && doc.FullName == file && new ManuscriptVersionStore(file).ReadSource(ct).SequenceEqual(bytes)
                        && TimedBackupPlan.ForDocument(doc, recovery).Minutes == 15
                        && BackupTimeline.List(file, recovery, ct).Single().FileName == point && pane.PendingTransfer == null,
                        "Word failed to continue history or changed source: " + ((TextBlock)pane.FindName("historyStatus")).Text);
                }
                finally { pane.Shutdown(); }
            }
        }

        private static async Task TransferHistory(string root)
        {
            string original = Path.Combine(root, "薄膜光谱测量", "Manuscript.docx"), recovery = Path.Combine(root, "B");
            var ct = CancellationToken.None;
            var manual = await RegisterOriginal(original, recovery);
            var prior = BackupTimeline.List(original, recovery, ct).Single();
            prior.Details.Save(prior, "送审", "保留", true, ct);
            string parent = Environment.GetEnvironmentVariable("MANUGUIDE_TEST_VOLUME") ?? root;
            string project = Path.Combine(Path.GetFullPath(parent), "mg-" + Guid.NewGuid().ToString("N"));
            string moved = Path.Combine(project, "Manuscript.docx");
            if (Directory.Exists(project)) throw new IOException("test folder exists");
            Directory.CreateDirectory(project);
            try
            {
                File.Copy(original, moved);
                var contents = File.ReadAllBytes(moved);
                var previous = BackupIdentity.Resolve(original, recovery);
                string saved = Path.Combine(root, "offline.docx");
                File.Move(original, saved);
                var report = BackupInspection.Scan(original, recovery, moved, ct);
                CheckBackup(report.Transfer != null && report.Transfer.ExactMatch && report.Transfer.Policy.Contains("智能") &&
                    !BackupIdentity.Resolve(moved, recovery).Registered && BackupTimeline.List(moved, recovery, ct).Count == 0,
                    "automatic association or missing transfer preview: " + report.Explanation);
                report.Transfer.Commit(ct);
                var connected = BackupIdentity.Resolve(moved, recovery);
                var entry = BackupTimeline.List(moved, recovery, ct).Single();
                var plan = new TimedBackupPlan(moved, Path.Combine(recovery, "Timed"), DateTime.UtcNow);
                CheckBackup(connected.Key == previous.Key && connected.Folders.Home == previous.Folders.Home &&
                    connected.PreviousPath == original && entry.FileName == manual && entry.Pinned && entry.Title == "送审" &&
                    plan.Adaptive && plan.Tiered && contents.SequenceEqual(File.ReadAllBytes(moved)), "lost transfer state");
                ExpectNoTransfer(() => prior.Read(ct), "old timeline could read the transferred home");
                ExpectNoTransfer(() => report.Transfer.Commit(ct), "transfer replay succeeded");
                var live = new BackupSource { FullName = moved, Saved = false, Xml = FlatOpc };
                CheckBackup(await plan.RunIfDueAsync(live, plan.DueUtc, ct) && BackupTimeline.List(moved, recovery, ct).Count == 2,
                    "plan could not continue under new identity");
                File.Move(saved, original);
                ExpectNoTransfer(() => BackupTimeline.List(original, recovery, ct), "reappearing file reclaimed history");
                CheckBackup(BackupTimeline.List(moved, recovery, ct).Count == 2, "old path invalidated transferred history");
            }
            finally
            {
                if (File.Exists(moved)) File.Delete(moved);
                Directory.Delete(project);
            }
        }

        private static async Task BlockUnsafeTransfer(string root)
        {
            string original = Path.Combine(root, "a.docx"), target = Path.Combine(root, "b.docx"),
                recovery = Path.Combine(root, "B"), saved = Path.Combine(root, "saved.docx");
            var ct = CancellationToken.None;
            string proof = await RegisterOriginal(original, recovery);
            File.Copy(original, target);
            BackupInspection Scan() => BackupInspection.Scan(original, recovery, target, ct);
            CheckBackup(Scan().Transfer == null, "live original could be taken over");
            File.Move(original, saved);
            var transfer = Scan().Transfer;
            try { transfer.Commit(new CancellationToken(true)); throw new BackupCheckException("cancel ignored"); }
            catch (OperationCanceledException) { }
            using (var stop = new CancellationTokenSource())
            {
                try { transfer.Commit(stop.Token, stop.Cancel); throw new BackupCheckException("late cancel ignored"); }
                catch (OperationCanceledException) { }
            }
            CheckBackup(!BackupIdentity.Resolve(target, recovery).Registered && Scan().Transfer != null, "staged records survived cancellation");
            using (var writer = new FileStream(target, FileMode.Open, FileAccess.Write, FileShare.ReadWrite))
            {
                ExpectNoTransfer(() => transfer.Commit(ct, () => { writer.WriteByte(0); writer.Flush(true); }),
                    "in-place edit during registration was not detected");
            }
            File.Copy(saved, target, true);
            transfer = Scan().Transfer;
            File.Move(saved, original);
            ExpectNoTransfer(() => transfer.Commit(ct), "original returned during confirmation");
            File.Move(original, saved);
            File.AppendAllText(proof, "altered");
            ExpectNoTransfer(() => transfer.Commit(ct), "damaged proof accepted");
            CheckBackup(Scan().Transfer == null && !BackupIdentity.Resolve(target, recovery).Registered, "unsafe transfer wrote metadata");
            File.Copy(saved, proof, true);
            await DocumentBackupService.CreateAsync(new BackupSource { FullName = target }, recovery, ct, true);
            CheckBackup(Scan().Transfer == null && BackupTimeline.List(target, recovery, ct).Count == 1 &&
                BackupTimeline.List(original, recovery, ct).Count == 1, "independent histories could merge");
        }

        private static async Task CheckTransferChanges(string root)
        {
            string original = Path.Combine(root, "光谱研究", "Manuscript.docx"), target = Path.Combine(root, "新稿.docx"),
                recovery = Path.Combine(root, "B");
            var ct = CancellationToken.None;
            await RegisterOriginal(original, recovery);
            var id = BackupIdentity.Resolve(original, recovery);
            File.WriteAllBytes(target, TransferDocument("other"));
            File.Delete(original);
            BackupInspection Scan() => BackupInspection.Scan(original, recovery, target, ct);
            var report = Scan();
            CheckBackup(report.Transfer != null && !report.Transfer.ExactMatch, "different manuscript labeled as identical");
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            {
                var pane = new TaskPaneWPFControl(null, _ => { });
                try
                {
                    await pane.RunReviewCommandAsync(ReviewCommand.Backups);
                    pane.ShowHistorySource("Manuscript.docx", original, null, id.Folders);
                    pane.BindHistory(BackupTimeline.List(original, recovery, ct), null);
                    pane.ShowInspection(report);
                    var apply = (Button)pane.FindName("applyManagement");
                    var confirm = (CheckBox)pane.FindName("confirmDifferent");
                    CheckBackup(!apply.IsEnabled && confirm.Visibility == Visibility.Visible, "mismatch not gated");
                    if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" && Directory.Exists("work"))
                    {
                        ((TextBlock)pane.FindName("originalLocation")).Text = @"E:\光谱研究\Manuscript.docx";
                        ((TextBlock)pane.FindName("targetLocation")).Text = @"D:\返修\光谱研究\Manuscript.docx";
                        pane.Measure(new Size(340, 700));
                        pane.Arrange(new Rect(0, 0, 340, 700));
                        pane.UpdateLayout();
                        var image = new RenderTargetBitmap(340, 700, 96, 96, PixelFormats.Pbgra32);
                        image.Render(pane);
                        var encoder = new PngBitmapEncoder();
                        encoder.Frames.Add(BitmapFrame.Create(image));
                        using (var output = File.Create("work/transfer.png")) encoder.Save(output);
                    }
                    confirm.IsChecked = true;
                    confirm.RaiseEvent(new RoutedEventArgs(CheckBox.ClickEvent));
                    CheckBackup(apply.IsEnabled, "manual review did not enable confirmation");
                }
                finally { pane.Shutdown(); }
            }
            File.WriteAllBytes(target, TransferDocument("changed"));
            ExpectNoTransfer(() => report.Transfer.Commit(ct), "target changed");
            report = Scan();
            File.WriteAllText(Path.Combine(id.Folders.Timed, "interval.txt"), "60");
            ExpectNoTransfer(() => report.Transfer.Commit(ct), "policy changed");
            report = Scan();
            File.Move(Path.Combine(id.Folders.Home, ".mg-id"), Path.Combine(root, "moved-owner"));
            ExpectNoTransfer(() => report.Transfer.Commit(ct), "directory owner changed");
            CheckBackup(!BackupIdentity.Resolve(target, recovery).Registered, "stale check created registration");
        }
    }
}
