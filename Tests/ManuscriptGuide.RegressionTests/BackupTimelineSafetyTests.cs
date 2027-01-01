using System;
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
    }
}
