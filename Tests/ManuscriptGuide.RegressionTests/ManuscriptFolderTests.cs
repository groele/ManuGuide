using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunManuscriptFolderTests()
        {
            RunBackupTest("Identical manuscripts under identically named parents keep separate folders and timelines",
                root => TestManuscriptFolders(root, "项目"));
            RunBackupTest("Project names disambiguate equal manuscripts and stay stable after a move",
                root => TestManuscriptFolders(root, "另一项目"));
            RunBackupTest("Cloud snapshots and repair points stay within the owning manuscript", TestCloudManuscriptFolders);
            RunBackupTest("A mismatched full folder identity blocks stale reads, new backups and cleanup",
                root => TestDamagedFolder(root, false));
            RunBackupTest("A missing identity in a populated folder cannot be silently recreated",
                root => TestDamagedFolder(root, true));
        }

        private static void CheckManuscriptHome(BackupIdentity identity, string root, string label)
        {
            var folders = identity.Folders;
            string home = Path.Combine(root, "稿件", label + " [" + identity.Key.Substring(0, 10) + "]");
            CheckBackup(folders.Home == home && folders.Label == label && folders.IsAvailable() &&
                folders.Manual == Path.Combine(home, "手动备份") && folders.Points == Path.Combine(home, "操作恢复点") &&
                folders.Timed == Path.Combine(home, "定时备份"), "manuscript folder layout or label changed");
            folders.RequireOwner();
            string marker = Path.Combine(home, ".mg-id");
            CheckBackup(File.GetAttributes(marker).HasFlag(FileAttributes.Hidden) &&
                File.ReadAllBytes(marker).SequenceEqual(Encoding.ASCII.GetBytes(identity.Key)), "owner marker missing or truncated");
        }

        private static async Task TestManuscriptFolders(string root, string secondProject)
        {
            var ct = CancellationToken.None;
            var now = DateTime.UtcNow;
            string recovery = Path.Combine(root, "B"), timed = Path.Combine(recovery, "Timed");
            string Draft(string parent, string project) =>
                Path.Combine(Directory.CreateDirectory(Path.Combine(root, parent, project)).FullName, "Manuscript.docx");
            string a = Draft("A", "项目"), b = Draft("C", secondProject);
            var bytes = DocumentBackupService.ComparisonSnapshot(FlatOpc, ct);
            File.WriteAllBytes(a, bytes);
            File.Copy(a, b);
            File.SetLastWriteTimeUtc(b, File.GetLastWriteTimeUtc(a));
            async Task<string[]> Create(string path, int minutes)
            {
                var source = new BackupSource { FullName = path, Name = "Manuscript.docx" };
                string point = await DocumentBackupService.CreateAsync(source, recovery, ct);
                source.Saved = false;
                string manual = await DocumentBackupService.CreateAsync(source, recovery, ct, true);
                var plan = new TimedBackupPlan(path, timed, now);
                CheckBackup(!plan.Enabled, "copied another manuscript's schedule");
                plan.Configure(minutes, now);
                CheckBackup(await plan.RunIfDueAsync(source, plan.DueUtc, ct), "first scheduled backup missing");
                var id = BackupIdentity.Resolve(path, recovery);
                CheckManuscriptHome(id, recovery, Path.GetFileName(Path.GetDirectoryName(path)) + " · Manuscript");
                CheckBackup(plan.Folder == id.Folders.Timed && Path.GetDirectoryName(manual) == id.Folders.Manual &&
                    Path.GetDirectoryName(point) == id.Folders.Points && source.SaveCalls == 0, "backup assigned to wrong category");
                return new[] { manual, point, Directory.GetFiles(plan.Folder, "*.docx").Single() };
            }
            void Verify(string path, string[] expected, int minutes)
            {
                var plan = new TimedBackupPlan(path, timed, now);
                var entries = BackupTimeline.List(path, recovery, ct);
                CheckBackup(plan.Minutes == minutes && plan.Folder == Path.GetDirectoryName(expected[2]) &&
                    entries.Count == expected.Length && expected.All(p => entries.Any(e => e.FileName == p)) &&
                    entries.Single(e => e.IsRecoveryPoint).FileName == expected[1] &&
                    entries.All(e => e.HasDigest && PackageReader.VersionText(e.Read(ct), ct) == "fixture123\r") &&
                    File.ReadAllBytes(path).SequenceEqual(bytes), "reopened history mixed sources, lost copies or modified the original");
            }
            var first = await Create(a, 5);
            var second = await Create(b, 15);
            CheckBackup(Directory.GetDirectories(Path.Combine(recovery, "稿件")).Length == 2 &&
                BackupIdentity.Resolve(a, recovery).Key != BackupIdentity.Resolve(b, recovery).Key, "identical files merged");
            Verify(a, first, 5);
            Verify(b, second, 15);
            var foreign = BackupTimeline.List(b, recovery, ct).ToArray();
            var result = BackupSpace.Clean(a, recovery, foreign, ct);
            CheckBackup(result.Removed == 0 && result.Skipped == foreign.Length, "cleanup accepted a different manuscript's history");
            var entry = BackupTimeline.List(a, recovery, ct).Single(e => e.FileName == first[0]);
            entry.Details.Save(entry, "初稿", "保留", true, ct);
            string moved = Draft("D", "归档");
            File.Move(a, moved);
            Verify(moved, first, 5);
            Verify(b, second, 15);
            CheckManuscriptHome(BackupIdentity.Resolve(moved, recovery), recovery, "项目 · Manuscript");
            CheckBackup(BackupTimeline.List(moved, recovery, ct).Single(e => e.Pinned).Title == "初稿" &&
                !BackupTimeline.List(b, recovery, ct).Any(e => e.Pinned), "pin leaked or was lost after moving");
        }

        private static async Task TestCloudManuscriptFolders(string root)
        {
            var ct = CancellationToken.None;
            foreach (var path in new[] { OneDrivePath, SharePointPath })
            {
                var source = new BackupSource { FullName = path, Saved = false };
                string manual = await DocumentBackupService.CreateAsync(source, root, ct, true);
                string point = await DocumentBackupService.CreateAsync(source, root, ct);
                var id = BackupIdentity.Resolve(path, root);
                CheckManuscriptHome(id, root, (path == OneDrivePath ? "Papers" : "Shared Documents") + " · sample");
                var entries = BackupTimeline.List(path, root, ct);
                CheckBackup(source.SaveCalls == 0 && Path.GetDirectoryName(manual) == id.Folders.Manual &&
                    Path.GetDirectoryName(point) == id.Folders.Points && entries.Count == 2 &&
                    entries.Single(e => e.IsRecoveryPoint).FileName == point && entries.Single(e => !e.IsRecoveryPoint).FileName == manual,
                    "cloud storage fell back to a shared directory");
            }
            CheckBackup(Directory.GetDirectories(Path.Combine(root, "稿件")).Length == 2, "cloud addresses merged");
        }

        private static async Task TestDamagedFolder(string root, bool missing)
        {
            var ct = CancellationToken.None;
            string path = Path.Combine(root, "draft.docx"), recovery = Path.Combine(root, "B");
            var source = new BackupSource { FullName = path, Name = "draft.docx", Saved = false };
            File.WriteAllBytes(path, DocumentBackupService.ComparisonSnapshot(FlatOpc, ct));
            var plan = new TimedBackupPlan(path, Path.Combine(recovery, "Timed"), DateTime.UtcNow);
            plan.Configure(5, DateTime.UtcNow);
            await plan.RunIfDueAsync(source, plan.DueUtc, ct);
            await DocumentBackupService.CreateAsync(source, recovery, ct, true);
            await DocumentBackupService.CreateAsync(source, recovery, ct, operation: BackupOperation.Formatting);
            var id = BackupIdentity.Resolve(path, recovery);
            var before = BackupTimeline.List(path, recovery, ct).ToArray();
            CheckBackup(before.Length == 3 && new BackupSpace(before).Items.Count(i => i.CanRemove) == 2, "unexpected cleanup fixture");
            var snapshots = before.ToDictionary(e => e.FileName, e => e.Read(ct));
            string marker = Path.Combine(id.Folders.Home, ".mg-id");
            // Preserve the displayed ten-character prefix and total length, but change the actual key.
            string wrong = id.Key.Substring(0, id.Key.Length - 1) + (id.Key.EndsWith("A") ? "B" : "A");
            if (missing) File.Move(marker, Path.Combine(root, "marker"));
            else using (var file = File.Open(marker, FileMode.Open, FileAccess.Write))
                file.Write(Encoding.ASCII.GetBytes(wrong), 0, wrong.Length);
            void Blocked(Action action)
            {
                try { action(); }
                catch (IOException) { return; }
                catch (InvalidOperationException) { return; }
                throw new BackupCheckException("access to an unverified folder succeeded");
            }
            Blocked(id.Folders.RequireOwner);
            Blocked(() => BackupTimeline.List(path, recovery, ct));
            foreach (var entry in before)
            {
                Blocked(() => entry.Read(ct));
                Blocked(() => entry.Details.Save(entry, "更改", "", true, ct));
            }
            string copy = Path.Combine(root, "restored.docx");
            Blocked(() => before[0].Restore(path, copy, ct));
            Blocked(() => plan.Configure(15, DateTime.UtcNow));
            source.Xml = FlatOpc.Replace("fixture123", "changed");
            CheckBackup(!await plan.RunIfDueAsync(source, plan.DueUtc, ct), "stale plan wrote a snapshot");
            foreach (bool manual in new[] { true, false })
            {
                try
                {
                    await DocumentBackupService.CreateAsync(source, recovery, ct, manual,
                        operation: manual ? (BackupOperation?)null : BackupOperation.Repair);
                }
                catch (IOException) { continue; }
                catch (InvalidOperationException) { continue; }
                throw new BackupCheckException("replaced a missing or invalid marker");
            }
            Blocked(() => BackupSpace.Clean(path, recovery, before, ct));
            CheckBackup(!File.Exists(copy) && (missing ? !File.Exists(marker) : File.ReadAllText(marker) == wrong) &&
                snapshots.All(p => File.ReadAllBytes(p.Key).SequenceEqual(p.Value)) &&
                Directory.GetFiles(root, "*.docx", SearchOption.AllDirectories).Length == 4 &&
                Directory.GetFiles(root, "*.part", SearchOption.AllDirectories).Length == 0, "data changed after losing ownership");
        }
    }
}
