using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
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
        private static void RunBackupTransferTests()
        {
            RunBackupTest("Inspection verifies owned copies and excludes unowned files", InspectMixedHistory);
            RunBackupTest("Manual transfer retains timeline, pins and plan and retires stale handles", TransferHistory);
            RunBackupTest("Transfer blocks independent histories, old path reuse, changed proof and cancellation", BlockUnsafeTransfer);
            RunBackupTest("Transfer refuses stale content, stale policy and mismatched owner", CheckTransferChanges);
            RunBackupTest("Transfer interruption after one record is diagnosed without writing and resumes on confirmation",
                root => InterruptedTransfer(root, false));
            RunBackupTest("Transfer interruption before activation preserves both records and refuses unrelated copies",
                root => InterruptedTransfer(root, true));
            RunBackupTest("A transfer worker exiting while locked leaves a read-only, explicitly resumable handoff",
                TransferWorkerExit);
            RunBackupTest("An unavailable original disk cannot be treated as a deleted file", CheckOfflineDisk);
            RunBackupTest("Transfer rechecks original volume, proof and independent history at activation", CheckTransferRace);
            RunBackupTest("Backup inspection can reach every warning without binding the entire history", CheckInspectionPages);
        }

        private static byte[] TransferDocument(string value = "first") =>
            DocumentBackupService.ComparisonSnapshot(FlatOpc.Replace("fixture123", value), CancellationToken.None);

        private static async Task<string> RegisterOriginal(string path, string recovery)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            File.WriteAllBytes(path, TransferDocument());
            var source = new BackupSource { Name = Path.GetFileName(path), FullName = path, Saved = true };
            var result = await DocumentBackupService.CreateAsync(source, recovery, CancellationToken.None, true);
            var plan = new TimedBackupPlan(path, Path.Combine(recovery, "Timed"), DateTime.UtcNow);
            plan.Configure(TimedBackupPlan.Smart, DateTime.UtcNow);
            return result;
        }

        private static void ExpectNoTransfer(Action action, string reason)
        {
            try { action(); }
            catch (IOException) { return; }
            catch (InvalidOperationException) { return; }
            throw new BackupCheckException(reason);
        }

        private static async Task InspectMixedHistory(string root)
        {
            string path = Path.Combine(root, "draft.docx"), recovery = Path.Combine(root, "B");
            string original = await RegisterOriginal(path, recovery);
            var ct = CancellationToken.None;
            var copy = await DocumentBackupService.CreateAsync(new BackupSource { FullName = path }, recovery, ct, true);
            File.Copy(original, Path.Combine(root, "draft_backup_20240201_090000_111_00112233.docx"));
            File.AppendAllText(copy, "edited");
            string[] Snapshot() => Directory.GetFiles(root, "*", SearchOption.AllDirectories).OrderBy(s => s)
                .Select(f => f + File.GetLastWriteTimeUtc(f).Ticks + Convert.ToBase64String(File.ReadAllBytes(f))).ToArray();
            var before = Snapshot();
            var report = BackupInspection.Scan(path, recovery, null, ct);
            CheckBackup(report.Count == 2 && report.Verified == 1 && report.Failed == 1 &&
                report.Transfer == null && report.Issues.Length == 1 && before.SequenceEqual(Snapshot()),
                "incorrect integrity counts or inspection wrote to disk");
        }

        private static async Task CheckTransferRace(string root)
        {
            var ct = CancellationToken.None;
            string original = Path.Combine(root, "a.docx"), target = Path.Combine(root, "b.docx"),
                recovery = Path.Combine(root, "B"), late = Path.Combine(root, "b_backup_20240201_090000_111_00112233.docx");
            string proof = await RegisterOriginal(original, recovery);
            File.Copy(original, target);
            File.Delete(original);
            BackupInspection Scan() => BackupInspection.Scan(original, recovery, target, ct);
            var pending = Scan().Transfer;
            ExpectNoTransfer(() => pending.Commit(ct, () => File.Copy(proof, late)), "history added during commit was hidden");
            File.Delete(late);
            ExpectNoTransfer(() => pending.Commit(ct, () => File.Move(proof, late)), "missing proof during commit was accepted");
            File.Move(late, proof);
            foreach (string path in Directory.GetFiles(Path.Combine(recovery, "Identity"), "*.xml"))
            {
                var record = System.Xml.Linq.XElement.Load(path);
                record.SetAttributeValue("volume", "different-disk");
                record.Save(path);
            }
            var report = Scan();
            CheckBackup(report.Transfer == null && report.Explanation.Contains("磁盘不同") &&
                !BackupIdentity.Resolve(target, recovery).Registered && File.Exists(proof),
                "a replacement volume at the same drive letter was treated as the original");
        }

        private static Task CheckOfflineDisk(string root)
        {
            var volumes = DriveInfo.GetDrives().Select(d => char.ToUpperInvariant(d.Name[0])).ToArray();
            char missing = Enumerable.Range('D', 23).Select(n => (char)n).FirstOrDefault(c => !volumes.Contains(c));
            CheckBackup(missing != default(char), "no unused drive letter available for this fixture");
            try { BackupIdentity.Transfer.CheckOriginalDisk(missing + @":\sample\Manuscript.docx"); }
            catch (IOException ex) when (ex.Message.Contains("离线")) { return Task.CompletedTask; }
            throw new BackupCheckException("an absent drive was accepted");
        }

        private static async Task CheckInspectionPages(string root)
        {
            string path = Path.Combine(root, "draft.docx"), recovery = Path.Combine(root, "B");
            string original = await RegisterOriginal(path, recovery);
            for (int i = 0; i < 53; i++)
                File.WriteAllText(Path.Combine(Path.GetDirectoryName(original), $"draft_backup_20240201_090000_{i:000}_00112233_M_" +
                    TimedBackupPlan.SourceKey(path) + "_0123456789ABCDEF01234567.docx"), "damaged");
            var report = BackupInspection.Scan(path, recovery, null, CancellationToken.None);
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            {
                var pane = new TaskPaneWPFControl(null, _ => { });
                try
                {
                    await pane.RunReviewCommandAsync(ReviewCommand.Backups);
                    pane.ShowInspection(report);
                    var prior = (Button)pane.FindName("priorIssuePage");
                    var next = (Button)pane.FindName("nextIssuePage");
                    var issues = (ItemsControl)pane.FindName("inspectionIssues");
                    CheckBackup(!prior.IsEnabled && next.IsEnabled && issues.Items.Count == 25, "first page");
                    next.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    next.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    CheckBackup(!next.IsEnabled && prior.IsEnabled && issues.Items.Cast<string>().SequenceEqual(report.Issues.Skip(50))
                        && issues.Items.Count == 3, "last page was unreachable");
                    prior.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    CheckBackup(((TextBlock)pane.FindName("issuePageRange")).Text == "26–50 / 53", "page range");
                    pane.ShowInspection(report);
                    CheckBackup(!prior.IsEnabled && next.IsEnabled, "page leaked between inspections");
                }
                finally { pane.Shutdown(); }
            }
        }

        private const string TransferExitCommand = "--transfer-exit-child";
        private const string TransferExitToken = "MANUGUIDE_TRANSFER_EXIT_TOKEN";
        private const int StagedExit = 73;

        // Only the dedicated child can enter this branch. No filesystem paths or
        // process IDs are accepted as parameters. Returning normally from Commit
        // or throwing an exception would exercise cleanup instead of process exit.
        private static int RunTransferExitChild(string[] args)
        {
            string root = Directory.GetCurrentDirectory();
            if (args.Length != 2 || !Guid.TryParseExact(args[1], "N", out _) ||
                Environment.GetEnvironmentVariable(TransferExitToken) != args[1] ||
                Path.GetFileName(root) != "mg-backup-" + args[1] ||
                (File.GetAttributes(root) & FileAttributes.ReparsePoint) != 0) return 70;
            try
            {
                using (var timeout = new Timer(_ => Environment.Exit(74), null, 30000, Timeout.Infinite))
                {
                    string recovery = Path.Combine(root, "B");
                    var pending = BackupInspection.Scan(Path.Combine(root, "a.docx"), recovery,
                        Path.Combine(root, "b.docx"), CancellationToken.None).Transfer;
                    if (pending == null || pending.Resuming || !pending.ExactMatch) return 71;
                    pending.Commit(CancellationToken.None, () =>
                    {
                        // Exit before publishing the new owner. No managed unwind,
                        // crash dialog, system dump, or termination of another process.
                        Environment.Exit(StagedExit);
                        throw new OperationCanceledException();
                    });
                    return 72;
                }
            }
            catch (Exception) { return 75; }
        }

        private static async Task TransferWorkerExit(string root)
        {
            string original = Path.Combine(root, "a.docx"), target = Path.Combine(root, "b.docx");
            string recovery = Path.Combine(root, "B"), records = Path.Combine(recovery, "Identity");
            var ct = CancellationToken.None;
            // Exercise a handoff from a previously confirmed generation, not
            // only the initial marker used by the single-record fixtures.
            string seed = Path.Combine(root, "seed.docx");
            string proof = await RegisterOriginal(seed, recovery);
            File.Copy(seed, original);
            File.Move(seed, Path.Combine(root, "seed-offline.docx"));
            var firstMove = BackupInspection.Scan(seed, recovery, original, ct).Transfer;
            CheckBackup(firstMove?.ExactMatch == true, "missing first-generation preview");
            firstMove.Commit(ct);
            var prior = BackupTimeline.List(original, recovery, ct).Single();
            prior.Details.Save(prior, "送审", "保留", true, ct);
            var owner = BackupIdentity.Resolve(original, recovery).Folders;
            byte[] bytes = File.ReadAllBytes(original);
            File.Copy(original, target);
            File.Move(original, Path.Combine(root, "offline.docx"));
            var oldRecords = Directory.GetFiles(records, "*.xml");
            var token = Path.GetFileName(root).Substring("mg-backup-".Length);
            var start = new ProcessStartInfo(typeof(Program).Assembly.Location, TransferExitCommand + " " + token)
            {
                WorkingDirectory = root,
                UseShellExecute = false,
                CreateNoWindow = true
            };
            start.EnvironmentVariables[TransferExitToken] = token;
            using (var child = Process.Start(start))
            {
                CheckBackup(child != null && child.WaitForExit(45000), "transfer worker did not exit");
                CheckBackup(child.ExitCode == StagedExit, "transfer worker did not reach activation: " + child.ExitCode);
            }
            var staged = Directory.GetFiles(records, "*.xml").Except(oldRecords).ToArray();
            CheckBackup(staged.Length == 2 && staged.Any(f => Path.GetFileName(f).StartsWith("f-")) &&
                staged.Any(f => Path.GetFileName(f).StartsWith("p-")) &&
                File.ReadAllBytes(staged[0]).SequenceEqual(File.ReadAllBytes(staged[1])) &&
                !File.Exists(Path.Combine(records, "write.lock")) && owner.MatchesOwner(),
                "unexpected staged records, retained lock or premature activation");
            string[] Snapshot() => Directory.GetFiles(recovery, "*", SearchOption.AllDirectories).OrderBy(f => f)
                .Select(f => f + File.GetLastWriteTimeUtc(f).Ticks + Convert.ToBase64String(File.ReadAllBytes(f))).ToArray();
            var before = Snapshot();
            ExpectNoTransfer(() => BackupTimeline.List(target, recovery, ct), "worker exit exposed unconfirmed history");
            var retry = BackupInspection.Scan(original, recovery, target, ct).Transfer;
            CheckBackup(retry?.Resuming == true && retry.ExactMatch &&
                BackupIdentity.Transfer.InterruptedSource(BackupIdentity.Resolve(target, recovery)) == original &&
                BackupTimeline.List(original, recovery, ct).Single().FileName == proof && before.SequenceEqual(Snapshot()),
                "inspection committed an interrupted transfer or lost the old timeline");
            retry.Commit(ct);
            var restored = BackupTimeline.List(target, recovery, ct).Single();
            var plan = new TimedBackupPlan(target, Path.Combine(recovery, "Timed"), DateTime.UtcNow);
            CheckBackup(!owner.MatchesOwner() && restored.FileName == proof && restored.Pinned && restored.Title == "送审" &&
                plan.Adaptive && plan.Tiered && File.ReadAllBytes(target).SequenceEqual(bytes) &&
                File.ReadAllBytes(proof).SequenceEqual(bytes), "resuming after worker exit lost data or plan");
            ExpectNoTransfer(() => prior.Read(ct), "an earlier generation kept access after a second handoff");
            ExpectNoTransfer(() => retry.Commit(ct), "interrupted handoff replayed after activation");
        }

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
