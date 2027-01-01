using System;
using System.IO;
using System.Linq;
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
        private static void RunBackupSafetyTests()
        {
            RunBackupTest("Backup permissions and sensitivity metadata", TestBackupPermissions);
            RunBackupTest("Embedded media survives streaming and verification", TestBackupMedia);
            RunBackupTest("Local long destination uses recovery directory", TestBackupLongDestination);
            RunBackupTest("Missing, locked and modified sources fail closed", TestBackupSourceChanges);
            RunBackupTest("Verified temporary file stays exclusive", TestBackupIsolation);
            RunBackupTest("Timed backups persist per path, skip duplicates and rotate only intact copies", TestTimedBackup);
            RunBackupTest("Timed backups reject unsafe state changes and cancellation", TestTimedFailure);
            RunBackupTest("Locked and edited copies never displace ten readable timed backups", TestLockedRotation);
            RunBackupTest("Backup timeline scopes, compares, navigates and restores validated copies", TestBackupTimeline);
            RunBackupTest("Pins survive rotation, stale writes and damaged annotation records", TestPinnedHistory);
            RunBackupTest("Cleanup rechecks pins, file integrity, newest copy and scope after confirmation", TestSpace);
            RunBackupTest("DOCX comparison distinguishes formatting, images, resized pictures and run splits", TestLayout);
            RunBackupTest("Smart timing reacts to edits, preserves retry deadlines and backs off without duplicate exports", TestSmartPlan);
            RunBackupTest("Retention buckets preserve the latest verified copy, pins and changed files across 30 days", TestTiered);
            RunBackupTest("Frequent rotation retains hourly and daily history for three days", TestRollingHistory);
            RunBackupTest("Local manuscript identity follows moves, isolates identical copies and reused paths", TestIdentity);
            RunBackupTest("An orphaned manuscript folder cannot be claimed through its file name", TestLostRegistration);
            RunBackupTest("Folder moves keep current pins and notes without claiming same-name loose copies", TestFolderMove);
            RunBackupTest("Unowned files and schedules remain untouched and excluded from the current timeline", TestUnownedSchedule);
            RunManuscriptFolderTests();
            RunBackupTransferTests();
            RunBackupTest("Operation points preserve pending changes without saving and separate all three operations", TestOperationPoints);
        }

        private static async Task TestSmartPlan(string root)
        {
            var token = CancellationToken.None;
            var now = DateTime.UtcNow;
            var source = new BackupSource { FullName = Path.Combine(root, "draft.docx"), Saved = false };
            File.WriteAllText(source.FullName, "on disk");
            string folder = Path.Combine(root, "Timed");
            var plan = new TimedBackupPlan(source.FullName, folder, now);
            plan.Configure(TimedBackupPlan.Smart, now);
            plan = new TimedBackupPlan(source.FullName, folder, now);
            CheckBackup(plan.Adaptive && plan.Tiered && plan.EffectiveMinutes == 10, "smart defaults");
            plan.Observe(now, 10, true);
            plan.Observe(now.AddMinutes(1), 510, false);
            CheckBackup(plan.DueUtc == now.AddMinutes(5), "large paste did not advance deadline");
            CheckBackup(await plan.RunIfDueAsync(source, plan.DueUtc, token), "missing initial snapshot");
            await plan.RunIfDueAsync(source, plan.DueUtc, token);
            await plan.RunIfDueAsync(source, plan.DueUtc, token);
            CheckBackup(plan.EffectiveMinutes == 30 && Directory.GetFiles(plan.Folder, "*.docx").Length == 1, "idle backoff");
            var last = plan.DueUtc.AddMinutes(-30);
            for (int i = 1; i <= 4; i++) plan.Observe(last.AddSeconds(i * 15), 510 + i, false);
            CheckBackup(plan.DueUtc == last.AddMinutes(5), "frequent edits missed");
            source.CanExportDocx = false;
            var due = plan.DueUtc;
            await plan.RunIfDueAsync(source, due, token);
            plan.Observe(due.AddSeconds(10), 6000, false);
            CheckBackup(plan.DueUtc == due.AddMinutes(1), "retry lost");
            plan.Configure(15, now, false);
            plan.Observe(now, 9999, true);
            CheckBackup(plan.DueUtc == now.AddMinutes(15) && !plan.Tiered, "fixed timing changed");
        }

        private static async Task TestTiered(string root)
        {
            var token = CancellationToken.None;
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx"), Saved = false };
            File.WriteAllText(source.FullName, "draft");
            var now = DateTime.UtcNow;
            var plan = new TimedBackupPlan(source.FullName, Path.Combine(root, "Timed"), now);
            plan.Configure(5, now, true);
            await plan.RunIfDueAsync(source, plan.DueUtc, token);
            string template = Directory.GetFiles(plan.Folder, "*.docx").Single();
            now = new DateTime(2032, 1, 30, 12, 59, 59, DateTimeKind.Utc);
            string Copy(int minutes)
            {
                string name = "mg_" + now.AddMinutes(-minutes).ToString("yyyyMMdd_HHmmss_fffffff",
                    System.Globalization.CultureInfo.InvariantCulture) + Path.GetFileName(template).Substring(26);
                string copy = Path.Combine(plan.Folder, name);
                File.Copy(template, copy);
                return copy;
            }
            string current = Copy(0);
            var keep = new[] { current, Copy(5), Copy(59), Copy(60), Copy(120), Copy(1440), Copy(1440 * 29) };
            var remove = new[] { Copy(3), Copy(6), Copy(105), Copy(1500), Copy(1440 * 30) };
            string pinned = Copy(1440 * 40), altered = Copy(1440 * 41);
            File.Delete(template);
            var entry = BackupTimeline.List(source.FullName, root, token).Single(x => x.FileName == pinned);
            entry.Details.Save(entry, "投稿", "", true, token);
            File.AppendAllText(altered, "changed");
            plan.Trim(current, now, token);
            CheckBackup(keep.All(File.Exists) && !remove.Any(File.Exists) && File.Exists(pinned) && File.Exists(altered),
                "tier retention boundary or safety failure");
        }

        private static Task TestRollingHistory(string root)
        {
            var start = new DateTime(2032, 1, 1, 0, 0, 0, DateTimeKind.Utc);
            var history = new System.Collections.Generic.List<DateTime>();
            for (int i = 0; i <= 72 * 12; i++)
            {
                var now = start.AddMinutes(i * 5);
                history.Insert(0, now);
                var buckets = new System.Collections.Generic.HashSet<long>();
                history.RemoveAll(created => !buckets.Add(TimedBackupPlan.Bucket(now, created)));
            }
            CheckBackup(history.Contains(start.AddDays(1).AddMinutes(-5)) &&
                history.Contains(start.AddDays(2).AddMinutes(-5)) && history.Contains(start.AddHours(60).AddMinutes(-5)),
                "a rolling boundary displaced hourly or daily history");
            return Task.CompletedTask;
        }

        private static async Task TestIdentity(string root)
        {
            var token = CancellationToken.None;
            var now = DateTime.UtcNow;
            string recovery = Path.Combine(root, "Backups"), folder = Path.Combine(recovery, "Timed");
            string original = Path.Combine(root, "first.docx");
            File.WriteAllText(original, "same content");
            var source = new BackupSource { FullName = original, Saved = false };
            var plan = new TimedBackupPlan(original, folder, now);
            plan.Configure(TimedBackupPlan.Smart, now);
            await plan.RunIfDueAsync(source, plan.DueUtc, token);
            var manual = await DocumentBackupService.CreateAsync(source, recovery, token, true);
            string moved = Path.Combine(Directory.CreateDirectory(Path.Combine(root, "new")).FullName, "renamed.docx");
            File.Move(original, moved);
            var renamed = new TimedBackupPlan(moved, folder, now);
            var history = BackupTimeline.List(moved, recovery, token);
            CheckBackup(renamed.Adaptive && renamed.Folder == plan.Folder && renamed.OriginalPath == original &&
                history.Count == 2 && history.Any(x => x.FileName == manual), "rename lost history");
            Directory.CreateDirectory(original);
            bool rejected = false;
            try { BackupTimeline.List(original, recovery, token); }
            catch (IOException) { rejected = true; }
            CheckBackup(rejected, "unidentifiable occupant inherited the previous file");
            Directory.Delete(original);
            File.Copy(moved, original);
            var clone = new TimedBackupPlan(original, folder, now);
            CheckBackup(!clone.Enabled && clone.Folder != plan.Folder && BackupTimeline.List(original, recovery, token).Count == 0,
                "same bytes at reused path inherited another manuscript");
            clone.Configure(5, now);
            CheckBackup(new TimedBackupPlan(moved, folder, now).Adaptive, "independent preferences lost");
            CheckBackup(!await plan.RunIfDueAsync(source, plan.DueUtc, token) && plan.Status.Contains("未完成"),
                "stale plan wrote into history of a different manuscript");
        }

        private static async Task TestLostRegistration(string root)
        {
            var token = CancellationToken.None;
            string recovery = Path.Combine(root, "Backups");
            var source = new BackupSource { FullName = Path.Combine(root, "Manuscript.docx"), Saved = false };
            File.WriteAllText(source.FullName, "saved");
            string point = await DocumentBackupService.CreateAsync(source, recovery, token, true);
            var plan = new TimedBackupPlan(source.FullName, Path.Combine(recovery, "Timed"), DateTime.UtcNow);
            plan.Configure(5, DateTime.UtcNow);
            Directory.Move(Path.Combine(recovery, "Identity"), Path.Combine(root, "missing-index"));
            CheckBackup(!await plan.RunIfDueAsync(source, plan.DueUtc, token), "stale plan accepted an orphaned home");
            File.Move(source.FullName, Path.Combine(root, "old.docx"));
            File.Copy(Path.Combine(root, "old.docx"), source.FullName);
            bool refused = false;
            try { await DocumentBackupService.CreateAsync(source, recovery, token, true); }
            catch (IOException) { refused = true; }
            CheckBackup(refused && File.Exists(point) && Directory.GetFiles(recovery, "*.docx", SearchOption.AllDirectories).Length == 1,
                "a replacement inherited backups through a missing index");
        }

        private static async Task TestFolderMove(string root)
        {
            var token = CancellationToken.None;
            string recovery = Path.Combine(root, "Backups"), moved = Path.Combine(root, "moved");
            string original = Directory.CreateDirectory(Path.Combine(root, "drafts")).FullName;
            var source = new BackupSource { FullName = Path.Combine(original, "sample.docx"), Saved = false };
            File.WriteAllText(source.FullName, "draft");
            string manual = await DocumentBackupService.CreateAsync(source, recovery, token, true);
            var entry = BackupTimeline.List(source.FullName, recovery, token).Single();
            entry.Details.Save(entry, "送审", "第一版", true, token);
            string other = await DocumentBackupService.CreateAsync(source, recovery, token, true);
            var second = BackupTimeline.List(source.FullName, recovery, token).Single(item => item.FileName == other);
            second.Details.Save(second, "校对", "第二版", true, token);
            // An exact copy, even with a real key and digest, is not a registered backup outside the home.
            string stray = Path.Combine(original, Path.GetFileName(other));
            File.Copy(other, stray);
            await DocumentBackupService.CreateAsync(source, recovery, token, true);
            Directory.Move(original, moved);
            source.FullName = Path.Combine(moved, "sample.docx");
            var history = BackupTimeline.List(source.FullName, recovery, token);
            var pins = new BackupSpace(history).Items.Where(i => i.Entry.Pinned).ToArray();
            string movedStray = Path.Combine(moved, Path.GetFileName(stray));
            CheckBackup(history.Count == 3 && pins.Length == 2 && pins.All(i => !i.CanRemove) &&
                File.ReadAllBytes(movedStray).SequenceEqual(File.ReadAllBytes(other)) &&
                history.All(item => item.FileName != movedStray) &&
                pins.Any(i => i.Entry.Notes == "第一版" && Path.GetFileName(i.Entry.FileName) == Path.GetFileName(manual)) &&
                pins.Any(i => i.Entry.Notes == "第二版"), "moving a folder lost pin or annotation");
        }

        private static async Task TestUnownedSchedule(string root)
        {
            var now = DateTime.UtcNow;
            var token = CancellationToken.None;
            string recovery = Path.Combine(root, "backups");
            string oldRoot = Path.Combine(recovery, "Timed");
            var source = new BackupSource { FullName = Path.Combine(root, "legacy.docx"), Saved = false };
            File.WriteAllText(source.FullName, "old");
            string old = Directory.CreateDirectory(Path.Combine(oldRoot, TimedBackupPlan.SourceKey(source.FullName))).FullName;
            string pref = Path.Combine(old, "interval.txt");
            File.WriteAllText(pref, "15");
            byte[] bytes = DocumentBackupService.ComparisonSnapshot(FlatOpc, token);
            string file;
            using (var stream = new MemoryStream(bytes, false))
                file = Path.Combine(old, "mg_20250101_012345_0000000_0123456789ABCDEF01234567_" + TimedBackupPlan.Digest(stream) + ".docx");
            File.WriteAllBytes(file, bytes);
            var plan = new TimedBackupPlan(source.FullName, oldRoot, now);
            CheckBackup(!plan.Enabled && plan.Folder != old &&
                BackupTimeline.List(source.FullName, recovery, token).Count == 0, "unowned copies or interval imported");
            plan.Configure(TimedBackupPlan.Smart, now);
            CheckBackup(await plan.RunIfDueAsync(source, plan.DueUtc, token), "first new-format backup failed");
            var list = BackupTimeline.List(source.FullName, recovery, token);
            CheckBackup(File.ReadAllText(pref) == "15" && File.ReadAllBytes(file).SequenceEqual(bytes) && list.Count == 1 &&
                list.Any(e => Path.GetDirectoryName(e.FileName) == plan.Folder) &&
                new TimedBackupPlan(source.FullName, oldRoot, now).Adaptive, "legacy settings or copies changed");
        }

        private static async Task TestOperationPoints(string root)
        {
            var token = CancellationToken.None;
            string recovery = Path.Combine(root, "copies");
            var source = new BackupSource { FullName = Path.Combine(root, "draft.docx"), Saved = false };
            File.WriteAllText(source.FullName, "saved");
            foreach (var kind in new[] { BackupOperation.Formatting, BackupOperation.Restore, BackupOperation.Repair })
                await DocumentBackupService.CreateAsync(source, recovery, token, operation: kind);
            var points = BackupTimeline.List(source.FullName, recovery, token);
            CheckBackup(points.Count == 3 && points.All(p => p.IsRecoveryPoint && p.HasDigest &&
                PackageReader.VersionText(p.Read(token), token).Contains("fixture123")) && points.Select(p => p.Kind).Distinct().Count() == 3 &&
                !source.Saved && source.SaveCalls == 0 && File.ReadAllText(source.FullName) == "saved", "point changed source");
            source.CanExportDocx = false;
            bool refused = false;
            try { await DocumentBackupService.CreateAsync(source, recovery, token, operation: BackupOperation.Formatting); }
            catch (IOException) { refused = true; }
            CheckBackup(refused && BackupTimeline.List(source.FullName, recovery, token).Count == 3, "unprotected point");
        }

        private static async Task TestPinnedHistory(string root)
        {
            string recovery = Path.Combine(root, "copies");
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx"), Saved = false };
            File.WriteAllText(source.FullName, "unchanged");
            var token = CancellationToken.None;
            var plan = new TimedBackupPlan(source.FullName, Path.Combine(recovery, "Timed"), DateTime.UtcNow);
            plan.Configure(5, DateTime.UtcNow);
            async Task Save(int i)
            {
                source.Xml = FlatOpc.Replace("fixture123", "edit" + i);
                CheckBackup(await plan.RunIfDueAsync(source, plan.DueUtc, token), "snapshot missing");
            }
            System.Collections.Generic.IReadOnlyList<BackupEntry> Load() =>
                BackupTimeline.List(source.FullName, recovery, token);
            await Save(0);
            var oldest = Load().Single();
            var bytes = oldest.Read(token);
            oldest.Details.Save(oldest, "投稿稿", "图 1 & 图 2\n注释 <新>", true, token);
            bool stale = false;
            try { oldest.Details.Save(oldest, "old window", "", false, token); }
            catch (InvalidOperationException) { stale = true; }
            CheckBackup(stale, "stale window changed pin");
            for (int i = 1; i <= 12; ++i) await Save(i);
            var pinned = Load().Single(x => x.Pinned);
            CheckBackup(Load().Count == 11 && pinned.FileName == oldest.FileName && pinned.Title == "投稿稿" &&
                pinned.Notes.Contains("注释 <新>") && bytes.SequenceEqual(pinned.Read(token)), "pinned snapshot lost");
            pinned.Details.Save(pinned, "", "", false, token);
            await Save(13);
            CheckBackup(Load().Count == 10 && !File.Exists(oldest.FileName), "unpin did not release rotation");
            var damaged = Load().Last();
            damaged.Details.Save(damaged, "稿件", "", true, token);
            File.WriteAllText(Directory.GetFiles(damaged.DetailsFolder, "*.xml").Single(), "<broken>");
            await Save(14);
            CheckBackup(Load().Single(x => x.FileName == damaged.FileName).Details.Unavailable, "unreadable pin ignored");
        }

        private static async Task TestSpace(string root)
        {
            var token = CancellationToken.None;
            string recovery = Path.Combine(root, "copies");
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx"), Saved = false };
            File.WriteAllText(source.FullName, "original");
            for (int i = 0; i < 4; i++)
            {
                source.Xml = FlatOpc.Replace("fixture123", "edit" + i);
                await DocumentBackupService.CreateAsync(source, recovery, token, true);
            }
            var entries = BackupTimeline.List(source.FullName, recovery, token);
            var space = new BackupSpace(entries);
            CheckBackup(space.Total == entries.Sum(e => new FileInfo(e.FileName).Length) &&
                !space.Items[0].CanRemove && space.Items.All(i => !i.Selected), "storage totals or defaults");
            var active = entries[3];
            CheckBackup(!new BackupSpace(entries, active.FileName).Items[3].CanRemove &&
                BackupSpace.Clean(source.FullName, recovery, new[] { active }, token, active.FileName).Skipped == 1 &&
                File.Exists(active.FileName), "active document offered for cleanup");
            entries[1].Details.Save(entries[1], "投稿稿", "", true, token);
            File.AppendAllText(entries[2].FileName, "changed");
            var result = BackupSpace.Clean(source.FullName, recovery, entries.ToArray(), token);
            CheckBackup(result.Removed == 1 && result.Skipped == 3 && result.Bytes == entries[3].Length &&
                !File.Exists(entries[3].FileName) && entries.Take(3).All(e => File.Exists(e.FileName)) &&
                File.ReadAllText(source.FullName) == "original", "cleanup did not respect protection");
        }

        private static byte[] LayoutDoc(string font, int size, int spacing, string image, int width, string file)
        {
            var xml = FlatOpc.Replace("<w:p><w:r>", "<w:p><w:pPr><w:spacing w:after='" + spacing +
                "'/></w:pPr><w:r><w:rPr><w:rFonts w:ascii='" + font + "'/><w:sz w:val='" + size + "'/></w:rPr>");
            if (image != null)
                xml = xml.Replace("</w:r>", "<w:drawing xmlns:wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'" +
                    " xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships'><wp:extent cx='" + width +
                    "' cy='360000'/><a:blip r:embed='id1'/></w:drawing></w:r>").Replace("</pkg:package>",
                    "<pkg:part pkg:name='/word/_rels/document.xml.rels' pkg:contentType='application/vnd.openxmlformats-package.relationships+xml'>" +
                    "<pkg:xmlData><Relationships xmlns='http://schemas.openxmlformats.org/package/2006/relationships'>" +
                    "<Relationship Id='id1' Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/image' Target='media/" + file + "'/>" +
                    "</Relationships></pkg:xmlData></pkg:part><pkg:part pkg:name='/word/media/" + file +
                    "' pkg:contentType='image/png'><pkg:binaryData>" + image + "</pkg:binaryData></pkg:part></pkg:package>");
            return DocumentBackupService.ComparisonSnapshot(xml, CancellationToken.None);
        }

        private static Task TestLayout(string root)
        {
            var token = CancellationToken.None;
            var a = LayoutDoc("Arial", 22, 120, "QUJD", 720000, "a.png");
            ManuscriptComparison Compare(byte[] b) => ManuscriptVersionStore.CompareBytes(a, b, token);
            var layout = Compare(LayoutDoc("Calibri", 24, 200, "REVG", 720000, "b.png"));
            var row = layout.Layout.Formats.Single();
            CheckBackup(layout.Changes.Count == 0 && row.Left.Contains("Arial") && row.Right.Contains("Calibri") &&
                row.Right.Contains("12 磅") && row.Right.Contains("10 磅") && layout.Layout.Pictures.Single().Right.Contains("内容变化"),
                "format-only comparison missed a property");
            CheckBackup(Compare(LayoutDoc("Arial", 22, 120, "QUJD", 720000, "renamed.png")).Layout.Pictures.Count == 0,
                "relationship rename counted as an image edit");
            CheckBackup(Compare(LayoutDoc("Arial", 22, 120, "QUJD", 360000, "a.png")).Layout.Pictures.Single().Right.Contains("尺寸变化"),
                "resized image not detected");
            CheckBackup(Compare(LayoutDoc("Arial", 22, 120, null, 0, "")).Layout.Pictures.Single().Left.Contains("删除图片"), "deleted image missing");
            var split = DocumentBackupService.ComparisonSnapshot(FlatOpc.Replace("fixture123", "fixture</w:t></w:r><w:r><w:t>123"), token);
            var original = DocumentBackupService.ComparisonSnapshot(FlatOpc, token);
            var same = ManuscriptVersionStore.CompareBytes(original, split, token);
            CheckBackup(same.Layout.Formats.Count == 0, "run split false positive");
            var plainDialog = new ManuscriptComparisonDialog(same, "原稿", "对照稿");
            CheckBackup(plainDialog.Content is ComparisonView, "text comparison should open directly");
            plainDialog.Close();
            var dialog = new ManuscriptComparisonDialog(layout, "原稿", "对照稿");
            CheckBackup(dialog.Content is TabControl tabs && tabs.Items.Count == 3 && tabs.SelectedIndex == 1 &&
                layout.Summary.Contains("格式变化 1 段，图片变化 1 处"), "comparison tabs or summary missing");
            var pages = (TabControl)dialog.Content;
            foreach (int index in new[] { 1, 2, 0 })
            {
                pages.SelectedIndex = index;
                pages.Measure(new Size(740, 460));
                pages.Arrange(new Rect(0, 0, 740, 460));
                pages.UpdateLayout();
                var page = (TabItem)pages.SelectedItem;
                CheckBackup(page.ActualWidth > 40 && ((ComparisonView)page.Content).Body.ActualHeight > 120,
                    "comparison page clipped");
            }
            dialog.Close();
            return Task.CompletedTask;
        }
    }
}
