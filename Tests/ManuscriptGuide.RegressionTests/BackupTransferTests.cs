using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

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
    }
}
