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
            var source = new BackupSource { FullName = Path.Combine(root, "sample.docx") };
            var original = DocumentBackupService.ComparisonSnapshot(FlatOpc, token);
            File.WriteAllBytes(source.FullName, original);
            string batch = await DocumentBackupService.CreateAsync(source, recovery, token);
            source.Saved = false;
            source.Xml = FlatOpc.Replace("fixture123", "fixture456");
            string manual = await DocumentBackupService.CreateAsync(source, recovery, token, true);
            var plan = new TimedBackupPlan(source.FullName, Path.Combine(recovery, "Timed"), DateTime.UtcNow);
            plan.Configure(5, DateTime.UtcNow);
            await plan.RunIfDueAsync(source, plan.DueUtc, token);
            File.Copy(batch, Path.Combine(root, "sample_backup_20251118_184352_342_0123abcd.docx"));
            Directory.CreateDirectory(recovery);
            File.Copy(batch, Path.Combine(recovery, "sample_backup_20251119_184352_342_0123abcd.docx"));
            await DocumentBackupService.CreateAsync(new BackupSource(), recovery, token, true);
            var entries = BackupTimeline.List(source.FullName, recovery, token);
            CheckBackup(entries.Count == 4 && entries.Select(e => e.Kind).Distinct().Count() == 4 &&
                entries.First().Kind == "定时备份" && entries.Last().Kind == "旧版备份", "incorrect timeline order or scope");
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
                    ((TextBlock)pane.FindName("historySource")).Text = "薄膜光谱测量.docx";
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
                        ((ComboBox)pane.FindName("compareTarget")).Items.Count == 4, "timeline did not fit");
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
                    CheckBackup(files.Items.Count == 4 && !((Button)pane.FindName("applyManagement")).IsEnabled,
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
                    Click("timelineBack");
                    CheckBackup(((Grid)pane.FindName("timeline")).Visibility == Visibility.Collapsed, "settings not restored");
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
            CheckBackup(Path.GetDirectoryName(backup) == recovery && File.ReadAllBytes(backup).SequenceEqual(original),
                "long destination did not fall back to an exact local copy");
            CheckBackup(source.SaveCalls == 0 && source.ExportCalls == 0 &&
                Directory.GetFiles(root, "*", SearchOption.AllDirectories).Length == 2, "unexpected long-path side effects");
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
            CheckBackup(rejected && !Directory.Exists(recovery) &&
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
            CheckBackup(locked && File.Exists(backup) && Directory.GetFiles(root).Length == 1,
                "verified temporary file was replaceable or not fully published");
        }
    }
}
