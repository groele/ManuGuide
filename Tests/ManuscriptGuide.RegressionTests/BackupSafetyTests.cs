using System;
using System.IO;
using System.IO.Packaging;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;
using Manuscript_guide.Services;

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

        private static async Task TestBackupTimeline(string root)
        {
            var token = CancellationToken.None;
            string recovery = Path.Combine(root, "copies");
            string project = Directory.CreateDirectory(Path.Combine(root, "薄膜光谱测量")).FullName;
            var source = new BackupSource { FullName = Path.Combine(project, "Manuscript.docx"), Name = "Manuscript.docx" };
            var original = DocumentBackupService.ComparisonSnapshot(FlatOpc, token);
            File.WriteAllBytes(source.FullName, original);
            string batch = await DocumentBackupService.CreateAsync(source, recovery, token);
            source.Saved = false;
            source.Xml = FlatOpc.Replace("fixture123", "fixture456");
            string manual = await DocumentBackupService.CreateAsync(source, recovery, token, true);
            var plan = new TimedBackupPlan(source.FullName, Path.Combine(recovery, "Timed"), DateTime.UtcNow);
            plan.Configure(5, DateTime.UtcNow);
            await plan.RunIfDueAsync(source, plan.DueUtc, token);
            File.Copy(batch, Path.Combine(project, "Manuscript_backup_20251118_184352_342_0123abcd.docx"));
            Directory.CreateDirectory(recovery);
            File.Copy(batch, Path.Combine(recovery, "Manuscript_backup_20251119_184352_342_0123abcd.docx"));
            await DocumentBackupService.CreateAsync(new BackupSource(), recovery, token, true);
            var entries = BackupTimeline.List(source.FullName, recovery, token);
            CheckBackup(entries.Count == 3 && entries.Select(e => e.Kind).Distinct().Count() == 3 &&
                entries.First().Kind == "定时备份" && entries.All(e => e.HasDigest), "incorrect timeline order or scope");
            CheckBackup(BackupTimeline.List(OneDrivePath, recovery, token).Count == 1, "cloud history mixed with local");
            var first = entries.Single(x => x.FileName == batch);
            var second = entries.Single(x => x.FileName == manual);
            var diff = ManuscriptVersionStore.CompareBytes(first.Read(token), second.Read(token), token);
            CheckBackup(diff.Changes.Count == 1 && diff.Changes[0].Right.Contains("456"), "comparison missed edit");
            var destination = Path.Combine(root, "recovered.docx");
            second.Restore(source.FullName, destination, token);
            CheckBackup(File.ReadAllBytes(destination).SequenceEqual(File.ReadAllBytes(manual)), "restored bytes changed");
            foreach (string path in new[] { source.FullName, destination })
            {
                bool rejected = false;
                try { first.Restore(source.FullName, path, token); }
                catch (InvalidOperationException) { rejected = true; }
                CheckBackup(rejected, "overwrote a file");
            }
            CheckBackup(original.SequenceEqual(File.ReadAllBytes(source.FullName)), "original modified");
            using (SettingsManager.UseReadSnapshot(new PluginSettings()))
            {
                var pane = new TaskPaneWPFControl(null, _ => { });
                try
                {
                    await pane.RunReviewCommandAsync(ReviewCommand.Backups);
                    pane.ShowHistorySource(source.Name, source.FullName, null, plan.Folders);
                    pane.BindHistory(entries, null);
                    void Render(string name)
                    {
                        pane.Measure(new Size(340, 700));
                        pane.Arrange(new Rect(0, 0, 340, 700));
                        pane.UpdateLayout();
                        if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") != "1" || !Directory.Exists("work")) return;
                        var image = new RenderTargetBitmap(340, 700, 96, 96, PixelFormats.Pbgra32);
                        image.Render(pane);
                        var encoder = new PngBitmapEncoder();
                        encoder.Frames.Add(BitmapFrame.Create(image));
                        using (var output = File.Create("work/" + name + ".png")) encoder.Save(output);
                    }
                    Render("timeline");
                    CheckBackup(((ListBox)pane.FindName("historyList")).ActualHeight > 180 &&
                        ((ComboBox)pane.FindName("compareTarget")).Items.Count == entries.Count, "timeline did not fit");
                    pane.ShowInspection(BackupInspection.Scan(source.FullName, recovery, null, token));
                    Render("backup-inspection");
                    CheckBackup(((Button)pane.FindName("applyManagement")).Visibility == Visibility.Collapsed,
                        "inspection exposed a write command");
                    Click("timelineBack");
                    pane.ShowPreview("薄膜光谱测量\r\n\r\n在室温下，样品的吸收峰位于 520 nm。");
                    Render("preview");
                    CheckBackup(((TextBox)pane.FindName("previewBody")).IsReadOnly, "preview was editable");
                    pane.ShowComparison(ManuscriptVersionDiff.Detailed("在室温下，样品的吸收峰位于 520 nm。\n原有表述",
                        "在室温下，样品的吸收峰位于 535 nm。\n修改后的表述", token));
                    Render("difference");
                    void Click(string id) => ((Button)pane.FindName(id)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    Click("nextChange");
                    CheckBackup(((TextBlock)pane.FindName("afterText")).Text.Contains("修改后"), "change navigation failed");
                    pane.ShowComparison(ManuscriptVersionDiff.Detailed("before\nunchanged", "unchanged\nafter", token));
                    CheckBackup(((TextBlock)pane.FindName("historyStatus")).Text.Contains("新增 1 段 · 删除 1 段"),
                        "wrong added/deleted count");
                    Click("nextChange");
                    var added = ((TextBlock)pane.FindName("afterText")).Inlines.OfType<System.Windows.Documents.Run>();
                    CheckBackup(added.Any(run => run.Text == "after" && run.TextDecorations.Count > 0), "addition not marked");
                    Click("timelineBack");
                    CheckBackup(((ListBox)pane.FindName("historyList")).SelectedItem == entries.First(), "lost selection");
                    var list = (ListBox)pane.FindName("historyList");
                    var filter = (ComboBox)pane.FindName("historyFilter");
                    var target = (ComboBox)pane.FindName("compareTarget");
                    pane.BindHistory(entries, manual, batch, second.Kind);
                    CheckBackup(list.Items.Count == 1 && list.SelectedItem == second && target.SelectedItem == first &&
                        target.Items.Count == entries.Count, "filter lost the selected comparison pair");
                    filter.SelectedIndex = 0;
                    CheckBackup(list.Items.Count == entries.Count && list.SelectedItem == second && target.SelectedItem == first,
                        "clearing filter lost the pair");
                    pane.BindHistory(entries.Where(x => x != first).ToArray(), manual, batch);
                    CheckBackup(target.SelectedIndex == -1 && !((Button)pane.FindName("compareBackup")).IsEnabled,
                        "missing comparison target switched silently to current document");
                    pane.BindHistory(entries.Where(x => x != second).ToArray(), manual);
                    CheckBackup(list.SelectedIndex == -1 && !((Button)pane.FindName("restoreBackup")).IsEnabled,
                        "missing selection silently switched restore target");
                    second.Details.Save(second, "第一轮返修", "补充图 2 的测量条件，统一正文行距。", true, token);
                    var revised = BackupTimeline.List(source.FullName, recovery, token);
                    pane.BindHistory(revised, manual);
                    Render("timeline-pinned");
                    CheckBackup((string)((Button)pane.FindName("pinBackup")).Content == "取消固定", "pin not restored");
                    Click("editDetails");
                    Render("timeline-edit");
                    CheckBackup(((TextBox)pane.FindName("detailsName")).Text == "第一轮返修" &&
                        ((CheckBox)pane.FindName("detailsPin")).IsChecked == true, "editor lost metadata");
                    Click("timelineBack");
                    Click("manageSpace");
                    Render("timeline-space");
                    var files = (ListBox)pane.FindName("spaceList");
                    CheckBackup(files.Items.Count == entries.Count && !((Button)pane.FindName("applyManagement")).IsEnabled,
                        "unsafe cleanup defaults");
                    Click("timelineBack");
                    filter.SelectedIndex = 1;
                    CheckBackup(list.Items.Count == 1 && ((BackupEntry)list.SelectedItem).Pinned, "pinned filter");
                    var oldLayout = LayoutDoc("Arial", 22, 120, "QUJD", 720000, "a.png");
                    var newLayout = LayoutDoc("Calibri", 24, 200, "REVG", 1080000, "b.png");
                    pane.ShowComparison(ManuscriptVersionStore.CompareBytes(oldLayout, newLayout, token));
                    Render("timeline-format");
                    var category = (ListBox)pane.FindName("diffCategory");
                    CheckBackup(category.SelectedIndex == 1 && ((TextBlock)pane.FindName("beforeText")).Text.Contains("Arial"),
                        "format-only view did not open");
                    category.SelectedIndex = 2;
                    Render("timeline-images");
                    CheckBackup(((TextBlock)pane.FindName("afterText")).Text.Contains("内容和尺寸变化"), "missing picture changes");
                    Click("timelineBack");
                    await DocumentBackupService.CreateAsync(source, recovery, token, operation: BackupOperation.Formatting);
                    await DocumentBackupService.CreateAsync(source, recovery, token, operation: BackupOperation.Restore);
                    pane.BindHistory(BackupTimeline.List(source.FullName, recovery, token), null, kind: "操作恢复点");
                    CheckBackup(list.Items.Count == 3 && list.Items.OfType<BackupEntry>().All(e => e.IsRecoveryPoint),
                        "operation filter");
                    Render("recovery-points");
                    Click("timelineBack");
                    CheckBackup(((Grid)pane.FindName("timeline")).Visibility == Visibility.Collapsed, "settings not restored");
                    plan.Configure(TimedBackupPlan.Smart, DateTime.UtcNow);
                    pane.RefreshTimedBackup(plan);
                    CheckBackup(((TextBlock)pane.FindName("backupLocationName")).Text == Path.GetFileName(plan.Folders.Home) &&
                        (string)((Button)pane.FindName("openBackupLocation")).ToolTip == plan.Folders.Home, "wrong backup home");
                    CheckBackup(((ComboBox)pane.FindName("timedRetention")).SelectedIndex == 1 &&
                        ((TextBlock)pane.FindName("timedStatus")).Text.Contains("10 分钟"), "missing smart settings");
                    Render("smart-plan");
                }
                finally { pane.Shutdown(); }
            }
            File.WriteAllBytes(manual, original);
            var altered = BackupTimeline.List(source.FullName, recovery, token).Single(x => x.FileName == manual);
            bool refused = false;
            try { altered.Read(token); }
            catch (InvalidOperationException) { refused = true; }
            CheckBackup(refused, "modified backup accepted");
        }

        private static async Task TestWordTwins(string root)
        {
            var ct = CancellationToken.None;
            string recovery = Path.Combine(root, "copies");
            var files = new[] { "试验一", "试验二" }.Select(name =>
                Path.Combine(Directory.CreateDirectory(Path.Combine(root, name)).FullName, "Manuscript.docx")).ToArray();
            // Some Word editions disallow matching document names in one process.
            // Create independent automation instances. Never attach to an existing document.
            var apps = new Word.Application[2];
            var docs = new Word.Document[2];
            var plans = new TimedBackupPlan[2];
            try
            {
                for (int i = 0; i < 2; i++)
                {
                    apps[i] = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                    apps[i].AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                }
                docs[0] = apps[0].Documents.Add();
                docs[0].Content.Text = "Shared draft.";
                docs[0].SaveAs2(files[0], Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                var bytes = new ManuscriptVersionStore(files[0]).ReadSource(ct);
                File.WriteAllBytes(files[1], bytes);
                docs[1] = apps[1].Documents.Open(files[1], AddToRecentFiles: false, ReadOnly: false);
                CheckBackup(docs[0].Name == docs[1].Name && docs[0].FullName != docs[1].FullName &&
                    apps[0].ActiveWindow.Hwnd != apps[1].ActiveWindow.Hwnd, "expected two distinct document windows");
                for (int i = 0; i < 2; i++)
                {
                    var doc = docs[i];
                    plans[i] = TimedBackupPlan.ForDocument(doc, recovery);
                    CheckBackup(!plans[i].Enabled, "schedule inherited from another project");
                    plans[i].Configure(i == 0 ? TimedBackupPlan.Smart : 15, DateTime.UtcNow);
                    doc.Range(0, 0).InsertBefore("Same unsaved text. ");
                    var source = new DocumentBackupService.WordSource(doc);
                    CheckBackup(await plans[i].RunIfDueAsync(source, plans[i].DueUtc, ct), "scheduled export failed");
                    await DocumentBackupService.CreateAsync(source, recovery, ct, true);
                    await DocumentBackupService.CreateAsync(source, recovery, ct);
                }
                var first = BackupTimeline.List(files[0], recovery, ct);
                var second = BackupTimeline.List(files[1], recovery, ct);
                var pin = first.Single(x => x.Kind == "手动备份");
                pin.Details.Save(pin, "仅试验一", "双窗口", true, ct);
                var blocked = BackupSpace.Clean(files[0], recovery, second.ToArray(), ct);
                CheckBackup(plans[0].Folder != plans[1].Folder && plans[0].Adaptive && !plans[1].Adaptive &&
                    plans[1].Minutes == 15 && blocked.Removed == 0 && blocked.Skipped == 3 &&
                    !first.Select(x => x.FileName).Intersect(second.Select(x => x.FileName)).Any(), "shared storage or cleanup");
                for (int i = 0; i < 2; i++)
                {
                    var history = BackupTimeline.List(files[i], recovery, ct);
                    CheckBackup(history.Count == 3 && history.Count(x => x.Pinned) == (i == 0 ? 1 : 0) &&
                        history.All(x => PackageReader.VersionText(x.Read(ct), ct).Contains("Same unsaved text.")) &&
                        !docs[i].Saved && bytes.SequenceEqual(new ManuscriptVersionStore(files[i]).ReadSource(ct)),
                        "one manuscript saved or changed the other's data");
                }
            }
            finally
            {
                void CloseTwin(int index)
                {
                    try { docs[index]?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { apps[index]?.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
                try { CloseTwin(1); }
                finally { CloseTwin(0); }
            }
        }

        private static async Task TestWordTimeline(string root)
        {
            var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
            Word.Document doc = null, copy = null;
            var token = CancellationToken.None;
            try
            {
                app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                doc = app.Documents.Add();
                doc.Content.Text = "Original manuscript.";
                string path = Path.Combine(root, "draft.docx");
                doc.SaveAs2(path, Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                doc.Content.Text = "Pending edit.";
                doc.Comments.Add(doc.Range(0, 7), "review");
                string recovery = Path.Combine(root, "copies");
                var live = new DocumentBackupService.WordSource(doc);
                await DocumentBackupService.CreateAsync(live, recovery, token, true);
                string before = doc.Content.Text;
                doc.Range(0, 0).InsertBefore("Later change. ");
                var entry = BackupTimeline.List(path, recovery, token).Single();
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    int handle = app.ActiveWindow.Hwnd;
                    FrameworkElement shown = null;
                    string question = null;
                    var pane = new TaskPaneWPFControl(app, text => question = text, (key, title, view) => shown = view,
                        () => TaskPaneWPFControl.IsActiveFrame(app, handle, doc)) { TimelineDirectory = recovery };
                    try
                    {
                        await pane.RunReviewCommandAsync(ReviewCommand.Backups);
                        CheckBackup(((ListBox)pane.FindName("historyList")).Items.Count == 1, "ribbon history not bound");
                        var folders = BackupIdentity.Resolve(path, recovery).Folders;
                        CheckBackup(((TextBlock)pane.FindName("historyProject")).Text == folders.ProjectCaption &&
                            (string)((TextBlock)pane.FindName("historyProject")).ToolTip == folders.Home, "wrong project label");
                        await pane.InspectHistoryAsync();
                        CheckBackup(((TextBlock)pane.FindName("inspectionSummary")).Text.Contains("1 / 1") &&
                            ((Button)pane.FindName("applyManagement")).Visibility == Visibility.Collapsed &&
                            !doc.Saved, "inspection changed the original or showed a transfer command");
                        Click("timelineBack");
                        await pane.PreviewBackupAsync();
                        CheckBackup(((TextBox)pane.FindName("previewBody")).Text.Contains("Pending edit"), "preview missing");
                        await pane.CompareBackupAsync();
                        shown.Measure(new Size(340, 700));
                        shown.Arrange(new Rect(0, 0, 340, 700));
                        shown.UpdateLayout();
                        var after = (TextBlock)pane.FindName("afterText");
                        var displayed = new System.Windows.Documents.TextRange(after.ContentStart, after.ContentEnd);
                        CheckBackup(after.ActualHeight > 0 && displayed.Text.Contains("Later change"), "missed live text");
                        doc.Range(0, 0).InsertBefore("Newest text. ");
                        await pane.RefreshTimelineAsync();
                        shown.UpdateLayout();
                        CheckBackup(new System.Windows.Documents.TextRange(after.ContentStart, after.ContentEnd)
                            .Text.Contains("Newest text"), "refresh did not compare live content");
                        await pane.OpenTimelineAsync();
                        await pane.SaveDetailsAsync("送审稿", "保留第一版", true);
                        await pane.RefreshTimelineAsync();
                        var milestone = (BackupEntry)((ListBox)pane.FindName("historyList")).SelectedItem;
                        CheckBackup(milestone.Pinned && milestone.Title == "送审稿" && milestone.Notes == "保留第一版",
                            "word metadata save did not persist");
                        doc.Content.Font.Size = 16;
                        doc.Content.ParagraphFormat.SpaceAfter = 20;
                        await pane.CompareBackupAsync();
                        ((ListBox)pane.FindName("diffCategory")).SelectedIndex = 1;
                        CheckBackup(after.Text.Contains("16 磅") && after.Text.Contains("20 磅"), "missing Word formatting");
                        await pane.OpenTimelineAsync();
                        await pane.SaveFromHistoryAsync();
                        var list = (ListBox)pane.FindName("historyList");
                        CheckBackup(list.Items.Count == 2 && ((BackupEntry)list.SelectedItem).FileName != entry.FileName &&
                            !doc.Saved, "in-pane save did not select a fresh copy");
                        await pane.SaveFromHistoryAsync();
                        void Click(string id) => ((Button)pane.FindName(id)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        Click("manageSpace");
                        var files = (ListBox)pane.FindName("spaceList");
                        var candidate = files.Items.OfType<BackupSpace.Item>().Single(i => i.CanRemove);
                        candidate.Selected = true;
                        Click("applyManagement");
                        CheckBackup(question != null && question.Contains("永久删除") && question.Contains("无法撤销") &&
                            File.Exists(candidate.Entry.FileName) && files.Items.Count == 3, "cancelling cleanup removed a file");
                        Click("timelineBack");
                        CheckBackup(await pane.CreateOperationPointAsync(doc, BackupOperation.Formatting, token) &&
                            await pane.CreateOperationPointAsync(doc, BackupOperation.Restore, token), "operation point disabled");
                        await pane.OpenTimelineAsync(points: true);
                        CheckBackup(list.Items.Count == 2 && list.Items.OfType<BackupEntry>().All(e => e.IsRecoveryPoint) &&
                            !doc.Saved, "operation point changed document or filtering");
                        list.SelectedIndex = 1;
                        var selectedPoint = (BackupEntry)list.SelectedItem;
                        var filter = (ComboBox)pane.FindName("historyFilter");
                        var pointFilter = filter.SelectedItem;
                        await pane.RunReviewCommandAsync(ReviewCommand.OpenTools);
                        await pane.RunReviewCommandAsync(ReviewCommand.Backups);
                        CheckBackup(filter.SelectedItem == pointFilter && list.SelectedItem == selectedPoint,
                            "reopening the timeline reset the filter or selected recovery point");
                        Click("editDetails");
                        var notes = (TextBox)pane.FindName("detailsNotes");
                        notes.Text = "尚未保存的备注";
                        int count = BackupTimeline.List(path, recovery, token).Count;
                        question = null;
                        var save = pane.RunReviewCommandAsync(ReviewCommand.Backup);
                        bool busy = pane.BusyForBackup;
                        shown = null;
                        await pane.RunReviewCommandAsync(ReviewCommand.Panel);
                        bool revealed = ReferenceEquals(shown, pane);
                        await save;
                        CheckBackup(busy && revealed && !pane.BusyForBackup, "cannot reopen progress during backup");
                        await pane.RunReviewCommandAsync(ReviewCommand.Backups);
                        CheckBackup(BackupTimeline.List(path, recovery, token).Count == count + 1 &&
                            !doc.Saved && question == null && notes.Text == "尚未保存的备注" &&
                            ((FrameworkElement)pane.FindName("managementButtons")).Visibility == Visibility.Visible &&
                            list.SelectedItem == selectedPoint, "ribbon backup discarded a note draft or failed silently");
                        await pane.SaveDetailsAsync("恢复点", notes.Text, false);
                        CheckBackup(list.Items.Count == 2 && ((BackupEntry)list.SelectedItem).FileName == selectedPoint.FileName &&
                            ((BackupEntry)list.SelectedItem).Notes == "尚未保存的备注", "saving the draft changed the selected version");
                        var beforeClosing = list.SelectedItem;
                        Click("timelineBack");
                        await pane.RunReviewCommandAsync(ReviewCommand.Backups);
                        CheckBackup(list.Items.Count == 2 && ((BackupEntry)list.SelectedItem).FileName == selectedPoint.FileName &&
                            !ReferenceEquals(beforeClosing, list.SelectedItem), "returning from settings lost the filter or reused stale entries");
                        var lost = new BackupSource { FullName = Path.Combine(root, "lost.docx"), Name = "lost.docx" };
                        File.WriteAllBytes(lost.FullName, entry.Read(token));
                        await DocumentBackupService.CreateAsync(lost, recovery, token, true);
                        File.Delete(lost.FullName);
                        await pane.OpenTimelineAsync(lost.FullName);
                        CheckBackup(list.Items.Count == 1 && !((Button)pane.FindName("saveFromHistory")).IsEnabled &&
                            !((Button)pane.FindName("compareBackup")).IsEnabled &&
                            ((Button)pane.FindName("restoreBackup")).IsEnabled, "lost manuscript mixed with active document");
                        await pane.PreviewBackupAsync();
                        CheckBackup(((TextBox)pane.FindName("previewBody")).Text.Contains("Pending edit"), "lost file preview");
                        pane.CheckTimelineSource(Path.Combine(root, "another.docx"));
                        CheckBackup(list.Items.Count == 0 && !((Button)pane.FindName("restoreBackup")).IsEnabled,
                            "stale timeline survived path change");
                    }
                    finally { pane.Shutdown(); }
                }
                string destination = Path.Combine(root, "restored.docx");
                entry.Restore(path, destination, token);
                copy = app.Documents.Open(destination, ReadOnly: true, AddToRecentFiles: false, Visible: false);
                CheckBackup(copy.Content.Text == before && copy.Comments.Count == 1 && !doc.Saved &&
                    doc.FullName == path && doc.Content.Text.Contains("Later change"), "restore disrupted pending edits");
                var prior = BackupIdentity.Resolve(path, recovery);
                doc.Save();
                prior.AfterWordSave(doc.FullName);
                CheckBackup(BackupTimeline.List(path, recovery, token).Any(e => e.Pinned && e.Title == "送审稿"),
                    "ordinary Word save lost history");
                string next = Path.Combine(root, "save-as.docx");
                doc.SaveAs2(next, Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                CheckBackup(!prior.AfterWordSave(doc.FullName) && BackupTimeline.List(next, recovery, token).Count == 0,
                    "Save As unexpectedly inherited history");
                await CheckWordTransfer(app, doc, next, recovery);
            }
            finally
            {
                try { copy?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
            }
        }

        private static async Task TestLockedRotation(string root)
        {
            var token = CancellationToken.None;
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx"), Saved = false };
            File.WriteAllText(source.FullName, "unchanged");
            var plan = new TimedBackupPlan(source.FullName, Path.Combine(root, "timed"), DateTime.UtcNow);
            plan.Configure(5, DateTime.UtcNow);
            for (int i = 0; i < 10; i++)
            {
                source.Xml = FlatOpc.Replace("fixture123", "edit" + i);
                CheckBackup(await plan.RunIfDueAsync(source, plan.DueUtc, token), "setup snapshot missing");
            }
            string[] Copies() => Directory.GetFiles(plan.Folder, "mg_*.docx").OrderByDescending(p => p).ToArray();
            var originals = Copies();
            using (File.Open(originals.First(), FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                CheckBackup(await plan.RunIfDueAsync(source, plan.DueUtc, token), "locked latest snapshot blocked backup");
                CheckBackup(Copies().Length == 11 && File.Exists(originals.Last()), "locked snapshot counted as verified");
            }
            File.AppendAllText(Copies().First(), "edited by author");
            CheckBackup(await plan.RunIfDueAsync(source, plan.DueUtc, token), "modified latest snapshot blocked backup");
            CheckBackup(Copies().Length == 11 && File.Exists(originals.First()), "edited snapshot counted as verified");
        }

        private static async Task TestTimedBackup(string root)
        {
            var now = DateTime.UtcNow;
            var token = CancellationToken.None;
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx"), Saved = false };
            File.WriteAllText(source.FullName, "on disk");
            string folder = Path.Combine(root, "timed");
            var plan = new TimedBackupPlan(source.FullName, folder, now);
            await plan.RunIfDueAsync(source, now.AddDays(1), token);
            CheckBackup(!Directory.Exists(folder) && source.ExportCalls == 0, "enabled by default");
            plan.Configure(5, now);
            plan = new TimedBackupPlan(source.FullName, folder, now);
            var other = new TimedBackupPlan(Path.Combine(root, "other", "sample.docx"), folder, now);
            CheckBackup(plan.Minutes == 5 && other.Minutes == 0 && other.Folder != plan.Folder, "path isolation");
            await plan.RunIfDueAsync(source, now.AddMinutes(4), token);
            CheckBackup(source.ExportCalls == 0, "ran early");
            var first = plan.RunIfDueAsync(source, plan.DueUtc, token);
            await plan.RunIfDueAsync(source, plan.DueUtc, token);
            await first;
            CheckBackup(source.ExportCalls == 1, "overlapping jobs");
            await plan.RunIfDueAsync(source, plan.DueUtc, token);
            string[] Copies() => Directory.GetFiles(plan.Folder, "mg_*.docx");
            CheckBackup(Copies().Length == 1, "missing or duplicate snapshot: " + plan.Status);
            string edited = Copies().Single();
            File.AppendAllText(edited, "user changes");
            string manual = Path.Combine(plan.Folder, "sample_backup_001.docx");
            File.WriteAllText(manual, "unrelated");
            for (int i = 0; i < 12; i++)
            {
                source.Xml = FlatOpc.Replace("fixture123", "change" + i);
                await plan.RunIfDueAsync(source, plan.DueUtc, token);
            }
            CheckBackup(Copies().Length == 11 && File.Exists(edited) && File.Exists(manual), "unsafe rotation");
            CheckBackup(!source.Saved && source.SaveCalls == 0 && File.ReadAllText(source.FullName) == "on disk", "original changed");
            plan.Configure(0, now);
            CheckBackup(new TimedBackupPlan(source.FullName, folder, now).Minutes == 0, "disable not persisted");
        }

        private static async Task TestTimedFailure(string root)
        {
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx"), CanExportDocx = false };
            File.WriteAllText(source.FullName, "on disk");
            var plan = new TimedBackupPlan(source.FullName, Path.Combine(root, "timed"), DateTime.UtcNow);
            plan.Configure(10, DateTime.UtcNow);
            await plan.RunIfDueAsync(source, plan.DueUtc, CancellationToken.None);
            CheckBackup(source.ExportCalls == 0 && plan.Status != null, "protected saved document exported");
            source.CanExportDocx = true;
            source.OnExport = () => source.FullName = Path.Combine(root, "another.docx");
            await plan.RunIfDueAsync(source, plan.DueUtc, CancellationToken.None);
            CheckBackup(source.ExportCalls == 1, "path change fixture never ran");
            try { await plan.RunIfDueAsync(source, plan.DueUtc, new CancellationToken(true)); }
            catch (OperationCanceledException) { }
            CheckBackup(!plan.Running && Directory.GetFiles(plan.Folder).Length == 1 && source.SaveCalls == 0,
                "published cancelled or stale snapshot");
        }

        private static string WithBackupPart(string name, string type, string data)
        {
            return FlatOpc.Replace("</pkg:package>", "<pkg:part pkg:name=\"" + name +
                "\" pkg:contentType=\"" + type + "\">" + data + "</pkg:part></pkg:package>");
        }

        private static async Task TestBackupPermissions(string root)
        {
            CheckBackup(DocumentBackupService.AllowPermissionFallback(OneDrivePath), "personal OneDrive rejected");
            CheckBackup(DocumentBackupService.AllowPermissionFallback(Path.Combine(root, "sample.docx")),
                "local Word adapter rejected");
            foreach (var url in new[] { SharePointPath, "http://d.docs.live.net/a.docx",
                "https://d.docs.live.net.example.org/a.docx", "https://example.org@d.docs.live.net/a.docx",
                "https://d.docs.live.net:444/a.docx", @"\\server\share\sample.docx" })
                CheckBackup(!DocumentBackupService.AllowPermissionFallback(url), "ambiguous IRM authority accepted");

            const string w = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            await ExpectBackupFailure(root, "sensitivity label", new BackupSource {
                Xml = WithBackupPart("/docProps/custom.xml", "application/xml",
                    "<pkg:xmlData><Properties><property name=\"MSIP_Label_test_Enabled\"/></Properties></pkg:xmlData>")
            }, 1);
            await ExpectBackupFailure(root, "enforced protection", new BackupSource {
                Xml = WithBackupPart("/word/settings.xml", "application/xml",
                    "<pkg:xmlData><w:settings xmlns:w=\"" + w +
                    "\"><w:documentProtection w:enforcement=\"1\"/></w:settings></pkg:xmlData>")
            }, 1);
            await ExpectBackupFailure(root, "macro binary", new BackupSource {
                Xml = WithBackupPart("/word/vbaProject.bin", "application/octet-stream",
                    "<pkg:binaryData>QQ==</pkg:binaryData>")
            }, 1);
            var revoked = new BackupSource();
            revoked.OnExport = () => revoked.CanExportDocx = false;
            await ExpectBackupFailure(root, "permission revoked", revoked, 1);
        }

        private static async Task TestBackupMedia(string root)
        {
            const string name = "/word/media/fixture.bin";
            const string type = "application/octet-stream";
            await ExpectBackupFailure(root, "embedded picture without relationship", new BackupSource {
                Xml = FlatOpc.Replace("</w:r>", "<a:blip xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\" " +
                    "xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" " +
                    "r:embed=\"rId404\"/></w:r>")
            }, 1);
            await ExpectBackupFailure(root, "missing image payload", new BackupSource {
                Xml = WithBackupPart("/word/media/broken.png", "image/png", "<pkg:xmlData><x/></pkg:xmlData>")
            }, 1);
            foreach (string data in new[] { "", "  ", "not!base64" })
                await ExpectBackupFailure(root, "invalid binary", new BackupSource {
                    Xml = WithBackupPart(name, type, "<pkg:binaryData>" + data + "</pkg:binaryData>")
                }, 1);

            byte[] original = new byte[2 * 81920 + 37];
            new Random(42).NextBytes(original);
            var source = new BackupSource
            {
                Xml = WithBackupPart(name, type, "<pkg:binaryData>" +
                    Convert.ToBase64String(original, Base64FormattingOptions.InsertLineBreaks) + "</pkg:binaryData>")
            };
            string backup = await DocumentBackupService.CreateAsync(source, root, CancellationToken.None);
            using (var package = Package.Open(backup, FileMode.Open, FileAccess.Read))
            using (var input = package.GetPart(new Uri(name, UriKind.Relative)).GetStream(FileMode.Open, FileAccess.Read))
            using (var result = new MemoryStream())
            {
                input.CopyTo(result);
                CheckBackup(original.SequenceEqual(result.ToArray()), "embedded binary bytes changed");
            }
        }

        private static async Task TestBackupLongDestination(string root)
        {
            // Only the generated backup filename would exceed legacy MAX_PATH.
            string directory = Path.Combine(root, new string('b', Math.Max(1, 214 - root.Length)));
            Directory.CreateDirectory(directory);
            var source = new BackupSource { FullName = Path.Combine(directory, "sample.docx") };
            byte[] original = { 5, 6, 7 };
            File.WriteAllBytes(source.FullName, original);
            string recovery = Path.Combine(root, "recovery");
            string backup = await DocumentBackupService.CreateAsync(source, recovery, CancellationToken.None);
            CheckBackup(Path.GetDirectoryName(backup) == BackupIdentity.Resolve(source.FullName, recovery).Folders.Points &&
                File.ReadAllBytes(backup).SequenceEqual(original),
                "long destination did not fall back to an exact local copy");
            CheckBackup(source.SaveCalls == 0 && source.ExportCalls == 0, "unexpected long-path side effects");
            CheckBackupFiles(root, recovery, new[] { source.FullName, backup }, "long destination");
        }

        // Inject changes on the caller's synchronization context immediately
        // after the worker finishes writing and before publication.
        private sealed class VersionedBackupSource : IBackupSource
        {
            internal string PathOrUrl;
            internal Action OnVersionCheck;
            private int reads;
            public string FullName
            {
                get
                {
                    if (++reads == 2) OnVersionCheck?.Invoke();
                    return PathOrUrl;
                }
            }
            public string Name => "sample.docx";
            public bool Saved => true;
            public bool ReadOnly => false;
            public bool CanExportDocx => true;
            public void Save() => throw new BackupCheckException("unexpected save");
            public string ExportFlatOpc() => FlatOpc;
        }

        private static async Task TestBackupSourceChanges(string root)
        {
            string local = Path.Combine(root, "sample.docx");
            foreach (bool saved in new[] { false, true })
                await ExpectBackupFailure(root, "missing local source", new BackupSource {
                    FullName = local, Saved = saved
                }, 0);
            string recovery = Path.Combine(root, "recovery");
            var source = new VersionedBackupSource { PathOrUrl = local };
            File.WriteAllBytes(local, new byte[] { 1, 2, 3 });
            var stamp = File.GetLastWriteTimeUtc(local);
            bool changed = false;
            source.OnVersionCheck = () =>
            {
                File.WriteAllBytes(local, new byte[] { 3, 2, 1 });
                File.SetLastWriteTimeUtc(local, stamp.AddMinutes(-5));
                changed = true;
            };
            bool rejected = false;
            try { await DocumentBackupService.CreateAsync(source, recovery, CancellationToken.None); }
            catch (IOException) { rejected = true; }
            CheckBackup(changed && rejected, "changed source was published");
            rejected = false;
            using (new FileStream(local, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                try { await DocumentBackupService.CreateAsync(new BackupSource { FullName = local }, recovery, CancellationToken.None); }
                catch (IOException) { rejected = true; }
            }
            CheckBackup(rejected &&
                Directory.GetFiles(root, "*", SearchOption.AllDirectories).Length == 1, "source failure retried or left files");
        }

        private static async Task TestBackupIsolation(string root)
        {
            bool locked = false;
            var source = new VersionedBackupSource { PathOrUrl = OneDrivePath };
            source.OnVersionCheck = () =>
            {
                string temp = Directory.GetFiles(root, "*.part").Single();
                try
                {
                    using (new FileStream(temp, FileMode.Open, FileAccess.Write, FileShare.ReadWrite)) { }
                }
                catch (IOException) { locked = true; }
            };
            string backup = await DocumentBackupService.CreateAsync(source, root, CancellationToken.None);
            CheckBackup(locked && File.Exists(backup) && Directory.GetFiles(root).Length == 0,
                "verified temporary file was replaceable or not fully published");
            CheckBackupFiles(root, root, new[] { backup }, "exclusive publication");
        }
    }
}
