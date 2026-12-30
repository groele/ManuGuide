using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static PluginSettings JournalExample()
        {
            var j = new JournalStandard { Name = "材料物理 · 投稿稿" };
            j.Rules.Add(new JournalRule { Category = "术语", Source = "in situ", Italic = true, MatchCase = false,
                WholeWord = true, AllowFix = true, Note = "拉丁语短语使用斜体，保留原文大小写。" });
            j.Rules.Add(new JournalRule { Category = "缩略语", Source = "shg", Replacement = "SHG", MatchCase = false,
                WholeWord = true, AllowFix = true, Italic = false });
            j.Rules.Add(new JournalRule { Category = "图表引用", Source = "as shown in Fig.", Replacement = "as shown in Figure",
                MatchCase = true, AllowFix = true });
            j.Rules.Add(new JournalRule { Category = "术语", Source = "bulk", Italic = false, WholeWord = true, AllowFix = true });
            j.Rules.Add(new JournalRule { Category = "人工核对", Source = "novel", Note = "核对创新性表述。", WholeWord = true });
            FormattingProfiles.Save(j.Formats, "正文", new SelectionFormatOptions { FontSize = 11, LineSpacing = 1.5f, WidowControl = true }, false);
            FormattingProfiles.Save(j.Formats, "一级标题", new SelectionFormatOptions { FontSize = 14, KeepWithNext = true }, false);
            FormattingProfiles.Save(j.Formats, "图注", new SelectionFormatOptions { FontSize = 10, SpaceAfter = 6 }, false);
            return new PluginSettings { ActiveJournalId = j.Id, JournalStandards = { j } };
        }

        private static void RunJournalPaneTests()
        {
            Run("Journal search retains the selected rule and unsaved text", () =>
            {
                var settings = JournalExample();
                for (int i = 0; i < 15; ++i) settings.JournalStandards[0].Rules.Add(
                    new JournalRule { Category = "术语", Source = "term-" + i, Note = "check " + i });
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    var pane = new TaskPaneWPFControl();
                    try
                    {
                        void Click(string name) => ((Button)pane.FindName(name)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        Click("btnJournal");
                        var list = (ListBox)pane.FindName("journalRuleList");
                        var query = (TextBox)pane.FindName("journalSearch");
                        var note = (TextBox)pane.FindName("journalNote");
                        note.Text = "draft";
                        query.Text = "check 12";
                        AssertTrue(list.Items.Count == 1 && note.Text == "draft", "search discarded pending work");
                        query.Clear();
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        Click("btnJournal");
                        AssertTrue(list.Items.Count == 20 && list.SelectedIndex == 0 && note.Text == "draft", "lost draft on return");
                    }
                    finally { pane.Shutdown(); }
                }
            });
            Run("Journal pane pairs term styles with scoped profiles at four widths", () =>
            {
                using (SettingsManager.UseReadSnapshot(JournalExample()))
                {
                    if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" && Directory.Exists("work"))
                    {
                        var example = JournalExample().JournalStandards.Single();
                        example.Name = "示例 · 材料物理";
                        foreach (var rule in example.Rules) rule.AllowFix = false;
                        const string path = "work/example-journal.json";
                        JournalFile.Write(path, example);
                        var read = JournalFile.Read(path);
                        AssertTrue(read.Rules.Count == 5 && read.Formats.Count == 3 && read.Rules.All(x => !x.AllowFix),
                            "example must start in review-only mode");
                    }
                    var pane = new TaskPaneWPFControl(null, text => { throw new InvalidOperationException(text); });
                    try
                    {
                        var tabs = (ListBox)pane.FindName("journalTabs");
                        ((Button)pane.FindName("btnJournal")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        AssertTrue(((ListBox)pane.FindName("journalRuleList")).Items.Count == 5 &&
                            ((ComboBox)pane.FindName("journalItalic")).SelectedIndex == 1 &&
                            ((CheckBox)pane.FindName("journalAllowFix")).IsChecked == true &&
                            ((Button)pane.FindName("btnScanJournal")).IsEnabled, "journal fields");
                        foreach (string view in new[] { "journal", "journal-layout", "journal-format" })
                        {
                            if (view == "journal-layout") tabs.SelectedIndex = 1;
                            if (view == "journal-format")
                                AssertTrue(pane.OpenJournalFormat("图注") && pane.ReadFormatOptions().FontSize == 10 &&
                                    pane.ReadFormatOptions().SpaceAfter == 6, "caption profile");
                            foreach (int width in new[] { 280, 320, 376, 460 })
                            {
                                pane.Measure(new Size(width, 780));
                                pane.Arrange(new Rect(0, 0, width, 780));
                                pane.UpdateLayout();
                                string[] fields = view == "journal" ?
                                    new[] { "journalPicker", "journalSource", "journalReplacement", "journalCase", "journalItalic", "btnSaveRule" } :
                                    view == "journal-layout" ? new[] { "journalFormats", "btnOpenFormat" } :
                                    new[] { "profileDestination", "btnFormatPreview", "profileName" };
                                foreach (string key in fields)
                                {
                                    var item = (FrameworkElement)pane.FindName(key);
                                    double x = item.TranslatePoint(new Point(), pane).X;
                                    AssertTrue(item.ActualWidth >= 32 && x >= 0 && x + item.ActualWidth <= width + 1, "clipped " + key + " at " + width);
                                }
                                if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") != "1" || !Directory.Exists("work")) continue;
                                var image = new RenderTargetBitmap(width, 780, 96, 96, PixelFormats.Pbgra32);
                                image.Render(pane);
                                var encoder = new PngBitmapEncoder();
                                encoder.Frames.Add(BitmapFrame.Create(image));
                                using (var stream = File.Create("work/" + view + "-" + width + ".png")) encoder.Save(stream);
                            }
                        }
                        pane.BeginJournalFormat();
                        AssertTrue(((TextBox)pane.FindName("profileName")).Text == "" &&
                            ((ComboBox)pane.FindName("profileDestination")).SelectedIndex == 0, "new format could overwrite prior name");
                    }
                    finally { pane.Shutdown(); }
                }
            });
        }

        private static void RunWordJournalTests()
        {
            RunBackupTest("Word journal casing, italics, roman type, phrase, undo and idempotent rescan", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(JournalExample()))
                    {
                        word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = word.Documents.Add();
                        const string original = "In situ shg bulk, as shown in Fig. 1, is novel.\r$shg$\rReferences\rshg";
                        doc.Content.Text = original;
                        doc.Range(8, 16).Font.Italic = -1;
                        doc.SaveAs2(Path.Combine(root, "journal.docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add);
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        var status = (TextBlock)pane.FindName("txtFooterStatus");
                        var picker = (ComboBox)pane.FindName("cmbIssueRule");
                        void Click(string method, IssueItem issue) => typeof(TaskPaneWPFControl)
                            .GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic)
                            .Invoke(pane, new object[] { new Button { Tag = issue.IssueId }, null });
                        string State() => status.Text + " | " + string.Join(",", list.Items.Cast<IssueItem>()
                            .Select(i => i.OriginalText + "/" + i.RuleTitle + "/" + i.CanAutoFix)) + " | " + string.Join(",", notices);
                        ((Button)pane.FindName("btnJournal")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(await pane.RunJournalScanAsync() && list.Items.Count == 5 &&
                            ((Grid)pane.FindName("panelActiveScan")).Visibility == Visibility.Visible, "initial journal " + State());
                        if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" && Directory.Exists("work"))
                        {
                            ((Border)pane.FindName("borderToast")).Visibility = Visibility.Collapsed;
                            foreach (int width in new[] { 280, 320, 376, 460 })
                            {
                                pane.Measure(new Size(width, 780));
                                pane.Arrange(new Rect(0, 0, width, 780));
                                pane.UpdateLayout();
                                var image = new RenderTargetBitmap(width, 780, 96, 96, PixelFormats.Pbgra32);
                                image.Render(pane);
                                var encoder = new PngBitmapEncoder();
                                encoder.Frames.Add(BitmapFrame.Create(image));
                                using (var stream = File.Create("work/journal-review-" + width + ".png")) encoder.Save(stream);
                            }
                        }
                        CheckBackup(await pane.RunScanAsync("custom") && list.Items.Count == 5, "cached journal " + State());
                        CheckBackup(picker.Items.Count == 5, "journal category count " + picker.Items.Count);
                        var rows = list.Items.Cast<IssueItem>().ToArray();
                        CheckBackup(rows.Count(i => i.CanAutoFix) == 4 && rows.Single(i => i.IsJournalNote).OriginalText == "novel", "manual " + State());
                        foreach (var issue in rows.Where(i => i.OriginalText == "In situ" || i.OriginalText == "shg"))
                        {
                            Click("AcceptIssue_Click", issue);
                            CheckBackup(issue.IsFixed && (issue.OriginalText == "shg" ?
                                doc.Range(8, 11).Text == "SHG" && doc.Range(8, 11).Font.Italic == 0 :
                                doc.Range(0, 7).Text == "In situ" && doc.Range(0, 7).Font.Italic == -1), "single " + State());
                            Click("UndoIssue_Click", issue);
                            CheckBackup(!issue.IsFixed && doc.Content.Text == original + "\r" && doc.Range(0, 7).Font.Italic == 0 &&
                                doc.Range(8, 11).Font.Italic == -1, "journal undo " + State());
                        }
                        CheckBackup(await pane.RunScanAsync("all") && list.Items.Cast<IssueItem>().Count(i => i.Type == "custom") == 5,
                            "custom missing from full scan " + State());
                        CheckBackup(await pane.RunScanAsync("custom"), "rescan " + State());
                        await pane.RunReviewCommandAsync(ReviewCommand.FixVisible);
                        CheckBackup(doc.Content.Text == original.Replace("shg bulk", "SHG bulk").Replace("Fig.", "Figure") + "\r" &&
                            doc.Range(0, 7).Font.Italic == -1 && doc.Range(8, 11).Font.Italic == 0 && doc.Range(12, 16).Font.Italic == 0,
                            "batch " + State() + " / " + doc.Content.Text);
                        CheckBackup(await pane.RunScanAsync("custom") && list.Items.Count == 1 && ((IssueItem)list.Items[0]).IsJournalNote,
                            "non-idempotent " + State());
                        foreach (string module in new[] { "all", "ital" })
                            CheckBackup(await pane.RunScanAsync(module) && !list.Items.Cast<IssueItem>().Any(i =>
                                i.Type == "ital" && i.Subtype == "LatinUpright" && i.Start == 0),
                                "built-in style would undo journal choice " + State());
                        ((Button)pane.FindName("btnJournal")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        ((Button)pane.FindName("btnAddRule")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        doc.Range(0, 7).Select();
                        ((Button)pane.FindName("btnJournalSample")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(((TextBox)pane.FindName("journalSource")).Text == "In situ" &&
                            ((CheckBox)pane.FindName("journalAllowFix")).IsChecked == false, "selection sampling");
                        CheckBackup(notices.Count == 0, "notice " + State());
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }
    }
}
