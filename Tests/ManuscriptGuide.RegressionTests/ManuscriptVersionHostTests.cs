using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Globalization;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Media;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunVersionDialogTests()
        {
            RunBackupTest("Cloud dialog keeps transports opt-in, offline on save, and invalidates a previous plan", async root =>
            {
                string folder = Directory.CreateDirectory(Path.Combine(root, "研究论文")).FullName;
                var store = new ManuscriptVersionStore(Path.Combine(folder, "光谱测量.docx"), Path.Combine(root, "prefs"));
                var controls = new ManuscriptCloudDialog(store);
                var panel = new Border { Background = SystemColors.WindowBrush, Child = controls };
                TextElement.SetFontFamily(panel, new FontFamily("Segoe UI, Microsoft YaHei UI"));
                TextElement.SetFontSize(panel, 13);
                var mode = (ComboBox)controls.FindName("CloudMode");
                var path = (TextBox)controls.FindName("CloudTarget");
                var project = (TextBox)controls.FindName("CloudProject");
                Button ActionButton(string id) => (Button)controls.FindName("Cloud" + id);
                CheckBackup(mode.SelectedIndex == 0 && !ActionButton("Upload").IsEnabled,"automatic online mode");
                mode.SelectedIndex = 1;
                path.Text = "https://git.example.org/team/manuscripts.git";
                CheckBackup(project.Text == "" && !ActionButton("Save").IsEnabled && !ActionButton("Inspect").IsEnabled &&
                    ((TextBlock)controls.FindName("CloudManuscript")).Text.Contains("光谱测量.docx") &&
                    ((TextBlock)controls.FindName("CloudManuscript")).Text.Contains("研究论文"), "ambiguous empty project or source");
                project.Text = "optics-paper";
                ActionButton("Save").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(store.LoadProfile().Mode == VersionMode.PrivateGit && !Directory.Exists(store.Repository),
                    "profile save performed transport");
                RenderProfileElement(panel, 648, 486, "cloud-form");
                mode.SelectedIndex = 2;
                path.Text = root;
                VersionDoc(folder, "光谱测量", "Test.");
                var draft = await Task.Run(() => store.Commit("Draft", CancellationToken.None));
                ActionButton("Inspect").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                var timer = Stopwatch.StartNew();
                while (!ActionButton("Inspect").IsEnabled && timer.Elapsed.TotalSeconds < 30) await Task.Delay(25);
                CheckBackup(ActionButton("Upload").IsEnabled && !ActionButton("Download").IsEnabled,"initial folder plan");
                var summary = (TextBox)controls.FindName("CloudSummary");
                CheckBackup(summary.Text.Contains("上传前"), "plan has no next step");
                string confirmation = controls.UploadNotice();
                CheckBackup(confirmation.Contains(store.SourcePath) && confirmation.Contains("optics-paper") &&
                    confirmation.Contains(draft.Id.Substring(0, 8)) && confirmation.Contains("Draft") &&
                    confirmation.Contains("全部历史") && confirmation.Contains("批注"), "missing source or history scope");
                project.Text = "another";
                CheckBackup(!ActionButton("Upload").IsEnabled && controls.UploadNotice() == null &&
                    !Directory.EnumerateFiles(root,"*.bundle").Any(),
                    "edited target kept previous authorization");
                mode.SelectedIndex = 1;
                path.Text = "https://sample-user@git.example.org/team/paper.git";
                CheckBackup(!ActionButton("Inspect").IsEnabled && !ActionButton("Save").IsEnabled &&
                    !((TextBlock)path.ToolTip).Text.Contains("sample-user") && !summary.Text.Contains("sample-user") &&
                    summary.Text.Contains("HTTPS"), "unsafe address shown in diagnostics or enabled");
                path.Text = "https://git.example.org/team/" + new string('a', 170) + ".git";
                panel.Measure(new Size(390, 330));
                panel.Arrange(new Rect(0, 0, 390, 330));
                panel.UpdateLayout();
                CheckBackup(panel.DesiredSize.Width <= 390 && path.ActualWidth >= 120 && summary.ActualWidth >= 220 &&
                    ActionButton("Inspect").IsEnabled && ((TextBlock)path.ToolTip).Text == path.Text,
                    "narrow cloud dialog or long target unavailable");
                mode.SelectedIndex = 0;
                ActionButton("Save").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(store.LoadProfile().Mode == VersionMode.Local && store.History(CancellationToken.None).Count == 1,
                    "detach changed local history");
            });
            RunBackupTest("Git version dialog saves checkpoints, respects active-document guards and compares both targets", async root =>
            {
                const string name = "层状薄膜的光学响应 · 投稿稿";
                string folder = Directory.CreateDirectory(Path.Combine(root, "论文修订")).FullName;
                string path = VersionDoc(folder, name, "图 2 记录了样品在室温下的光谱。");
                var store = new ManuscriptVersionStore(path, Path.Combine(root, "history"));
                bool saved = false;
                int owner = Thread.CurrentThread.ManagedThreadId;
                var dialog = new ManuscriptVersionDialog(path, () =>
                    saved && Thread.CurrentThread.ManagedThreadId == owner, store);
                var host = new Border { Child = dialog, Background = SystemColors.WindowBrush };
                TextElement.SetFontSize(host, 13);
                TextElement.SetFontFamily(host, new FontFamily("Segoe UI, Microsoft YaHei UI"));
                Button ButtonByName(string id) => (Button)dialog.FindName("Version" + id);
                var list = (ListBox)dialog.FindName("VersionHistory");
                var target = (ComboBox)dialog.FindName("VersionTarget");
                var message = (TextBox)dialog.FindName("VersionMessage");
                var result = (TextBox)dialog.FindName("VersionPreview");
                var status = (TextBlock)dialog.FindName("VersionStatus");

                async Task Click(string id)
                {
                    var item = ButtonByName(id);
                    CheckBackup(item.IsEnabled, "unexpected disabled action " + id);
                    item.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    var clock = Stopwatch.StartNew();
                    while (!ButtonByName("Refresh").IsEnabled)
                    {
                        CheckBackup(!ButtonByName("Cloud").IsEnabled && !ButtonByName("Commit").IsEnabled &&
                            !ButtonByName("Continue").IsEnabled,
                            "re-entry during Git operation");
                        CheckBackup(clock.Elapsed < TimeSpan.FromSeconds(40), "Git dialog did not return to idle");
                        await Task.Delay(20);
                    }
                }

                await Click("Refresh");
                CheckBackup(list.Items.Count == 0 && !ButtonByName("Commit").IsEnabled &&
                    !ButtonByName("Restore").IsEnabled && !ButtonByName("Continue").IsEnabled && !ButtonByName("Compare").IsEnabled &&
                    ButtonByName("Cloud").Content.ToString().Contains("本地模式"), "empty version dialog");
                message.Text = "首次投稿前校对";
                await Click("Commit");
                CheckBackup(!Directory.Exists(store.Repository) && message.Text.Length > 0 && status.Text.Contains("原稿"),
                    "unsaved Word document created a history or discarded the draft message");
                saved = true;
                await Click("Commit");
                CheckBackup(list.Items.Count == 1 && message.Text == "" && ButtonByName("Restore").IsEnabled,
                    "first checkpoint not selected");
                VersionDoc(folder, name, "图 2 记录了样品在 295 K 下的偏振分辨光谱。");
                var bytes = File.ReadAllBytes(path);
                await Click("Compare");
                string disk = result.Text;
                CheckBackup(disk.Contains("室温") && disk.Contains("295 K") && !disk.Contains(root), "disk comparison");
                message.Text = "补充图 2 的测量温度和偏振条件";
                await Click("Commit");
                await Click("Refresh");
                CheckBackup(list.Items.Count == 2 && target.Items.Count == 3 && list.SelectedIndex == 0, "refresh after save");
                target.SelectedIndex = 1;
                CheckBackup(!ButtonByName("Compare").IsEnabled && result.Text != disk, "stale preview or same-node compare");
                list.SelectedIndex = 1;
                saved = false;
                await Click("Compare");
                CheckBackup(result.Text == disk && bytes.SequenceEqual(File.ReadAllBytes(path)), "two historical versions");
                host.Measure(new Size(464, 409));
                host.Arrange(new Rect(0, 0, 464, 409));
                host.UpdateLayout();
                CheckBackup(host.DesiredSize.Width <= 464 && list.ActualHeight >= 48 && result.ActualHeight >= 55 &&
                    target.ActualWidth >= 150 && ButtonByName("Continue").ActualWidth >= 92 &&
                    ButtonByName("Restore").ActualWidth >= 85, "narrow version dialog overflow");
                RenderProfileElement(host, 728, 606, "versions-form");
                target.SelectedIndex = 0;
                await Click("Compare");
                CheckBackup(result.Text != disk && status.Text.Contains("原稿") && store.History(CancellationToken.None).Count == 2,
                    "disk target did not require the saved active source");
            });
            RunBackupTest("Version search spans all Git pages, preserves both sides and cancels without replacing the list", async root =>
            {
                var ct = CancellationToken.None;
                string path = VersionDoc(root, "光谱版本", "Original");
                var store = new ManuscriptVersionStore(path, Path.Combine(root, "h"));
                var first = store.Commit("原始节点", ct);
                string blobA = store.Run("hash-object --stdin -w", ct, File.ReadAllBytes(path));
                VersionDoc(root, "光谱版本", "Revision");
                string blobB = store.Run("hash-object --stdin -w", ct, File.ReadAllBytes(path));
                // Build a long real history with one Git process and two valid alternating DOCX blobs.
                var commands = new StringBuilder();
                for (int i = 1; i <= 205; i++)
                {
                    string text = "核对 optics " + i.ToString("000", CultureInfo.InvariantCulture);
                    commands.Append("commit refs/heads/main\ncommitter ManuGuide <manuguide@localhost> ")
                        .Append((1700000000 + i).ToString(CultureInfo.InvariantCulture)).Append(" +0000\ndata ")
                        .Append(Encoding.UTF8.GetByteCount(text)).Append('\n').Append(text).Append('\n');
                    if (i == 1) commands.Append("from ").Append(first.Id).Append('\n');
                    commands.Append("M 100644 ").Append(i % 2 == 0 ? blobA : blobB).Append(" manuscript.docx\n\n");
                }
                store.Run("fast-import --quiet", ct, Encoding.UTF8.GetBytes(commands.Append("done\n").ToString()));
                var tip = store.History(ct).First();
                var date = tip.Created.ToLocalTime().ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
                var found = store.SearchHistory("OPTICS " + date, ct);
                CheckBackup(found.Count == 205 && found.Select(r => r.Id).Distinct().Count() == 205 &&
                    found[0].Id == tip.Id && found.Last().Message.EndsWith("001"), "incomplete or repeated metadata");
                CheckBackup(store.SearchHistory(first.Id.Substring(0, 12).ToUpperInvariant(), ct).Single().Id == first.Id &&
                    store.SearchHistory("原始节点", ct).Single().Id == first.Id, "oldest node not found");
                try { store.SearchHistory("optics", new CancellationToken(true)); throw new BackupCheckException("canceled search"); }
                catch (OperationCanceledException) { }

                var dialog = new ManuscriptVersionDialog(path, () => false, store);
                var list = (ListBox)dialog.FindName("VersionHistory");
                var query = (TextBox)dialog.FindName("VersionQuery");
                var target = (ComboBox)dialog.FindName("VersionTarget");
                var preview = (TextBox)dialog.FindName("VersionPreview");
                Button ButtonFor(string id) => (Button)dialog.FindName("Version" + id);
                string SelectedId() => ((ManuscriptVersion)((ListBoxItem)list.SelectedItem).Tag).Id;
                string TargetId() => ((ManuscriptVersion)((ComboBoxItem)target.SelectedItem).Tag).Id;
                async Task Click(string id, bool cancel = false)
                {
                    var button = ButtonFor(id);
                    CheckBackup(button.IsEnabled, "disabled search control " + id);
                    button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    if (cancel) ButtonFor("Close").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    var timer = Stopwatch.StartNew();
                    while (!ButtonFor("Refresh").IsEnabled)
                    {
                        CheckBackup(timer.Elapsed.TotalSeconds < 40, "search never idle");
                        await Task.Delay(20);
                    }
                }
                await Click("Refresh");
                target.SelectedIndex = 1;
                await Click("Older");
                list.SelectedIndex = 3;
                string prior = SelectedId();
                CheckBackup(prior == found[103].Id && TargetId() == tip.Id, "original selection or pinned target");
                query.Text = "核对";
                CheckBackup(!ButtonFor("Restore").IsEnabled && !ButtonFor("Compare").IsEnabled, "stale query actions");
                await Click("Find", true);
                CheckBackup(SelectedId() == prior && TargetId() == tip.Id && list.Items.Count == 100, "cancel lost a selection");
                await Click("Find");
                await Click("Older");
                await Click("Older");
                CheckBackup(list.Items.Count == 5 && SelectedId() == found[200].Id && TargetId() == tip.Id &&
                    !ButtonFor("Older").IsEnabled && ButtonFor("Newer").IsEnabled, "incomplete search page");
                query.Text = "no-such-note";
                await Click("Find");
                CheckBackup(!ButtonFor("Continue").IsEnabled && !ButtonFor("Compare").IsEnabled &&
                    list.Items.Count == 0 && preview.Text.Length > 10 && TargetId() == tip.Id, "empty result reused a version");
                query.Text = "原始节点";
                await Click("Find");
                CheckBackup(SelectedId() == first.Id && TargetId() == tip.Id, "filtered target changed");
                await Click("Clear");
                CheckBackup(query.Text.Length == 0 && list.SelectedIndex == 3 && SelectedId() == prior &&
                    TargetId() == tip.Id && ButtonFor("Compare").IsEnabled, "clear did not return to the original page");
            });
            RunBackupTest("Receiving a saved history selects the incoming tip and continues writing only at a fresh path", async root =>
            {
                var ct = CancellationToken.None;
                string shared = Directory.CreateDirectory(Path.Combine(root, "shared")).FullName;
                var profile = new VersionProfile(VersionMode.Folder, shared, "optics-2026");
                string localRoot = Path.Combine(root, "r");
                string original = VersionDoc(root, "接收端", "First version.");
                byte[] before = File.ReadAllBytes(original);
                var receiver = new ManuscriptVersionStore(original, localRoot);
                receiver.SaveProfile(profile);
                var a = receiver.Commit("第一版", ct);
                receiver.Upload(receiver.Inspect(profile, null, ct), ct);
                var history = new ManuscriptVersionDialog(original, () => false, receiver);
                await history.RefreshAfterSyncAsync(null);
                var list = (ListBox)history.FindName("VersionHistory");
                CheckBackup(list.Items.Count == 1 && list.SelectedIndex == 0, "missing original selection");

                string remote = VersionDoc(root, "发送端", "Revised version.");
                var sender = new ManuscriptVersionStore(remote, Path.Combine(root, "s"));
                sender.Download(sender.Inspect(profile, null, ct), ct);
                var b = sender.Commit("第二版", ct);
                sender.Upload(sender.Inspect(profile, null, ct), ct);
                var sync = new ManuscriptCloudDialog(receiver);
                async Task SyncClick(string id)
                {
                    var button = (Button)sync.FindName("Cloud" + id);
                    CheckBackup(button.IsEnabled, "unavailable cloud action " + id);
                    button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    var timer = Stopwatch.StartNew();
                    while (!((Button)sync.FindName("CloudInspect")).IsEnabled)
                    {
                        CheckBackup(timer.Elapsed.TotalSeconds < 40, "cloud dialog did not return to idle");
                        await Task.Delay(20);
                    }
                }
                await SyncClick("Inspect");
                await SyncClick("Download");
                CheckBackup(sync.ReceivedId == b.Id && ((TextBlock)sync.FindName("CloudStatus")).Text.Contains("未更新") &&
                    ((TextBox)sync.FindName("CloudSummary")).Text.Contains("另存并接续") &&
                    ((Button)sync.FindName("CloudClose")).Content.ToString() == "返回版本",
                    "missing receipt or unclear Word status");
                await history.RefreshAfterSyncAsync(sync.ReceivedId);
                CheckBackup(list.Items.Count == 2 && list.SelectedIndex == 0 &&
                    ((TextBlock)history.FindName("VersionStatus")).Text.Contains(b.Id.Substring(0, 8)) &&
                    ((TextBox)history.FindName("VersionPreview")).Text.Contains("另存并接续") &&
                    ((Button)history.FindName("VersionContinue")).IsEnabled, "receipt selected older history");
                string copy = Path.Combine(root, "副本.docx");
                await history.SaveSelectedAsync(a.Id, copy, true);
                CheckBackup(!File.Exists(copy), "selection changed during save");
                await history.SaveSelectedAsync(b.Id, copy, false);
                CheckBackup(File.ReadAllBytes(copy).SequenceEqual(File.ReadAllBytes(remote)) &&
                    new ManuscriptVersionStore(copy, localRoot).History(ct).Count == 0, "plain copy acquired history");

                string path = Path.Combine(root, "续写.docx");
                await history.SaveSelectedAsync(b.Id, path, true);
                var next = new ManuscriptVersionStore(path, localRoot);
                CheckBackup(File.Exists(path) && File.ReadAllBytes(path).SequenceEqual(File.ReadAllBytes(remote)) &&
                    next.History(ct).Select(item => item.Id).SequenceEqual(new[] { b.Id, a.Id }) &&
                    next.LoadProfile().Mode == VersionMode.Local, "continuation lost its starting point or inherited sync");
                VersionDoc(root, "续写", "Independent revision.");
                var c = next.Commit("第三版", ct);
                CheckBackup(next.History(ct).Select(item => item.Id).SequenceEqual(new[] { c.Id, b.Id, a.Id }) &&
                    receiver.History(ct).Select(item => item.Id).SequenceEqual(new[] { b.Id, a.Id }) &&
                    before.SequenceEqual(File.ReadAllBytes(original)), "continuation rewrote the existing file or history");
            });
        }

        private static void RunVersionWordTests()
        {
            RunBackupTest("Word Git recovers an earlier DOCX byte for byte with comments and tracked changes intact", root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null, recovered = null;
                try
                {
                    word.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                    string path = Path.Combine(root, "光谱实验.docx");
                    string copy = Path.Combine(root, "恢复副本.docx");
                    var store = new ManuscriptVersionStore(path, Path.Combine(root, "history"));
                    var ct = CancellationToken.None;
                    byte[] Bytes(string file)
                    {
                        using (var source = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
                        using (var buffer = new MemoryStream())
                        {
                            source.CopyTo(buffer);
                            return buffer.ToArray();
                        }
                    }
                    doc = word.Documents.Add();
                    doc.TrackRevisions = false;
                    doc.Content.Text = "Optical response.\rThe measured sample had two layers.";
                    doc.Comments.Add(doc.Range(0, 7), "Review the calibration.");
                    doc.TrackRevisions = true;
                    doc.Range(0, 0).InsertBefore("Preliminary results. ");
                    CheckBackup(!TaskPaneWPFControl.SavedVersionSource(doc, path), "untitled source accepted");
                    doc.SaveAs2(path, Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                    CheckBackup(TaskPaneWPFControl.SavedVersionSource(doc, path) &&
                        !TaskPaneWPFControl.SavedVersionSource(doc, copy) && doc.Comments.Count == 1 &&
                        doc.Revisions.Count > 0, "Word checkpoint A state");
                    string text = doc.Content.Text, comment = doc.Comments[1].Range.Text, edit = doc.Revisions[1].Range.Text;
                    int revisions = doc.Revisions.Count;
                    byte[] original = Bytes(path);
                    var first = store.Commit("初审稿", ct);
                    int end = doc.Content.End - 1;
                    doc.Range(end, end).InsertBefore(" Additional measurements confirmed the result.");
                    CheckBackup(!TaskPaneWPFControl.SavedVersionSource(doc, path) && original.SequenceEqual(Bytes(path)),
                        "dirty document accepted or saved unexpectedly");
                    doc.Save();
                    string updated = doc.Content.Text;
                    byte[] second = Bytes(path);
                    var last = store.Commit("补充测量", ct);
                    string difference = store.Compare(first.Id, last.Id, ct);
                    CheckBackup(difference.Contains("Additional measurements") && !difference.Contains("Review the calibration") &&
                        store.Compare(first.Id, null, ct) == difference && store.History(ct).Count == 2,
                        "comparison did not use the saved main story");
                    store.Restore(first.Id, copy, ct);
                    CheckBackup(doc.Saved && doc.Content.Text == updated && second.SequenceEqual(Bytes(path)) &&
                        !original.SequenceEqual(second) && original.SequenceEqual(Bytes(copy)), "restore touched the source or lost bytes");
                    var pair = ManuscriptVersionStore.CompareFiles(copy, path, ct);
                    CheckBackup(pair.Complete && pair.Changes.Count == 1 && pair.Changes[0].Right.Contains("Additional measurements") &&
                        !pair.Changes[0].Left.Contains("Additional measurements") && pair.Summary == difference,
                        "disk and Git projections differ on Word tracked changes");
                    recovered = word.Documents.Open(copy, ReadOnly: true, AddToRecentFiles: false, Visible: false,
                        ConfirmConversions: false);
                    CheckBackup(recovered.Content.Text == text && recovered.Comments.Count == 1 &&
                        recovered.Comments[1].Range.Text == comment && recovered.Revisions.Count == revisions &&
                        recovered.Revisions[1].Range.Text == edit && recovered.TrackRevisions &&
                        doc.Content.Text == updated && second.SequenceEqual(Bytes(path)), "Word lost content or review metadata");
                    return Task.CompletedTask;
                }
                finally
                {
                    try { recovered?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally
                    {
                        try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                        finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    }
                }
            });
        }
    }
}
