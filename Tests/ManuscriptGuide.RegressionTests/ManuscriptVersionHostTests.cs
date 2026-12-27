using System;
using System.Diagnostics;
using System.IO;
using System.Linq;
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
                var store = new ManuscriptVersionStore(Path.Combine(root,"paper.docx"),Path.Combine(root,"prefs"));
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
                project.Text = "optics-paper";
                ActionButton("Save").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(store.LoadProfile().Mode == VersionMode.PrivateGit && !Directory.Exists(store.Repository),
                    "profile save performed transport");
                RenderProfileElement(panel, 648, 486, "cloud-form");
                mode.SelectedIndex = 2;
                path.Text = root;
                VersionDoc(root,"paper","Test.");
                await Task.Run(() => store.Commit("Draft", CancellationToken.None));
                ActionButton("Inspect").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                var timer = Stopwatch.StartNew();
                while (!ActionButton("Inspect").IsEnabled && timer.Elapsed.TotalSeconds < 30) await Task.Delay(25);
                CheckBackup(ActionButton("Upload").IsEnabled && !ActionButton("Download").IsEnabled,"initial folder plan");
                project.Text = "another";
                CheckBackup(!ActionButton("Upload").IsEnabled && !Directory.EnumerateFiles(root,"*.bundle").Any(),
                    "edited target kept previous authorization");
                mode.SelectedIndex = 0;
                ActionButton("Save").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                CheckBackup(store.LoadProfile().Mode == VersionMode.Local && store.History(CancellationToken.None).Count == 1,
                    "detach changed local history");
            });
            RunBackupTest("Git version dialog saves checkpoints, respects active-document guards and compares both targets", async root =>
            {
                const string name = "层状薄膜的光学响应 · 投稿稿";
                string path = VersionDoc(root, name, "图 2 记录了样品在室温下的光谱。");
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
                        CheckBackup(!ButtonByName("Cloud").IsEnabled && !ButtonByName("Commit").IsEnabled,
                            "re-entry during Git operation");
                        CheckBackup(clock.Elapsed < TimeSpan.FromSeconds(40), "Git dialog did not return to idle");
                        await Task.Delay(20);
                    }
                }

                await Click("Refresh");
                CheckBackup(list.Items.Count == 0 && !ButtonByName("Commit").IsEnabled &&
                    !ButtonByName("Restore").IsEnabled && !ButtonByName("Compare").IsEnabled &&
                    ButtonByName("Cloud").Content.ToString().Contains("本地模式"), "empty version dialog");
                message.Text = "首次投稿前校对";
                await Click("Commit");
                CheckBackup(!Directory.Exists(store.Repository) && message.Text.Length > 0 && status.Text.Contains("原稿"),
                    "unsaved Word document created a history or discarded the draft message");
                saved = true;
                await Click("Commit");
                CheckBackup(list.Items.Count == 1 && message.Text == "" && ButtonByName("Restore").IsEnabled,
                    "first checkpoint not selected");
                VersionDoc(root, name, "图 2 记录了样品在 295 K 下的偏振分辨光谱。");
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
                    target.ActualWidth >= 150, "narrow version dialog overflow");
                RenderProfileElement(host, 728, 606, "versions-form");
                target.SelectedIndex = 0;
                await Click("Compare");
                CheckBackup(result.Text != disk && status.Text.Contains("原稿") && store.History(CancellationToken.None).Count == 2,
                    "disk target did not require the saved active source");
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
