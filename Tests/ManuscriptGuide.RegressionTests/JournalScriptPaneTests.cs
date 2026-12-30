using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunJournalScriptPaneTests()
        {
            RunBackupTest("Script editor previews without writes, authorizes per journal, rejects partial input and preserves manual rules", root =>
            {
                string path = Path.Combine(root, "editor.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    var seed = SettingsManager.CreateReadSnapshot();
                    var journal = new JournalStandard { Name = "材料物理 · 投稿稿" };
                    FormattingProfiles.Save(journal.Formats, "图注", new SelectionFormatOptions { FontSize = 10 }, false);
                    seed.JournalStandards.Add(journal);
                    seed.ActiveJournalId = journal.Id;
                    CheckBackup(SettingsManager.TrySave(seed, out _), "seed script-only journal");
                    byte[] before = File.ReadAllBytes(path);
                    var notices = new List<string>();
                    var pane = new TaskPaneWPFControl(null, notices.Add);
                    try
                    {
                        T Get<T>(string name) where T : FrameworkElement => (T)pane.FindName(name);
                        void Click(string name) => Get<Button>(name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        JournalStandard Disk() => JournalStandards.Active(
                            SettingsManager.ParseSettings(File.ReadAllText(path), new PluginSettings(), false));
                        Click("btnJournal");
                        var tabs = Get<ListBox>("journalTabs");
                        var source = Get<TextBox>("journalScriptSource");
                        var enabled = Get<CheckBox>("journalScriptEnabled");
                        var allow = Get<CheckBox>("journalScriptAllowFix");
                        var results = Get<ListBox>("journalScriptPreview");
                        var status = Get<TextBlock>("journalScriptStatus");
                        tabs.SelectedIndex = 2;
                        CheckBackup(tabs.Items.Count == 3 && Get<StackPanel>("journalScriptFields").Visibility == Visibility.Visible &&
                            source.AcceptsReturn && source.MaxLength == 0 && !Get<Button>("btnScanJournal").IsEnabled,
                            "script tab or initial eligibility");
                        Click("btnScriptExample");
                        int count = JournalScriptCompiler.Compile(JournalScriptCompiler.Example, false).Count;
                        CheckBackup(enabled.IsChecked == true && allow.IsChecked == false && results.Items.Count == count &&
                            count > 0 && results.Items.Cast<string>().All(item => item.Contains("仅提示")) &&
                            File.ReadAllBytes(path).SequenceEqual(before), "example granted permission or changed settings");
                        RenderScriptPane(pane);
                        Click("btnScriptSave");
                        var saved = Disk();
                        CheckBackup(saved.ScriptEnabled && !saved.ScriptAllowFix && saved.Rules.Count == 0 &&
                            JournalStandards.Effective(saved).Rules.Count == count && Get<Button>("btnScanJournal").IsEnabled,
                            "script-only journal did not become scannable");
                        allow.IsChecked = true;
                        Click("btnScriptPreview");
                        CheckBackup(results.Items.Cast<string>().Any(item => item.Contains("可修复")) && !Disk().ScriptAllowFix,
                            "preview persisted permission or suppressed fix");
                        Click("btnScriptSave");
                        CheckBackup(Disk().ScriptAllowFix, "explicit permission not saved");
                        CheckBackup(!JournalStandards.Active(SettingsManager.ReadImport(path, new PluginSettings())).ScriptAllowFix &&
                            Disk().ScriptAllowFix, "import inherited permission or changed the original");

                        const string external = "rule \"缩略语\" \"xrpd\" -> upper upright word nocase fix";
                        string file = Path.Combine(root, "外部脚本.mgs");
                        JournalScriptFile.Write(file, external);
                        CheckBackup(pane.OpenScriptFile(file) && source.Text == external &&
                            enabled.IsChecked == false && allow.IsChecked == false && results.Items.Count == 1 &&
                            Disk().ScriptAllowFix, "opening a file inherited permission or modified the journal");
                        tabs.SelectedIndex = 0;
                        Get<TextBox>("journalSource").Text = "manual";
                        Click("btnSaveRule");
                        tabs.SelectedIndex = 2;
                        CheckBackup(source.Text == external && !Disk().RuleScript.Contains("xrpd") && Disk().Rules.Count == 1,
                            "saving a manual rule submitted or cleared the script draft");
                        enabled.IsChecked = true;
                        Click("btnScriptSave");
                        saved = Disk();
                        CheckBackup(saved.RuleScript == external && !saved.ScriptAllowFix && saved.Rules.Single().Source == "manual" &&
                            saved.Formats.ContainsKey("图注"), "script replaced manual data");

                        before = File.ReadAllBytes(path);
                        source.Text = "rule \"循环\" \"red\" -> \"blue\" fix\nrule \"循环\" \"blue\" -> \"red\" fix";
                        allow.IsChecked = true;
                        Click("btnScriptPreview");
                        CheckBackup(results.Items.Count == 2 && results.Items.Cast<string>().All(item => item.Contains("冲突"))
                            && status.Text.Contains("允许修复 0 条"), "preview advertised cyclic replacements");
                        results.SelectedIndex = 1;
                        typeof(TaskPaneWPFControl).GetMethod("LocateScriptRule",
                            System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance).Invoke(pane, null);
                        CheckBackup(source.SelectedText.StartsWith("rule \"循环\" \"blue\""), "jump to expanded rule");
                        source.Text = external + "\r\nrule \"错误\"";
                        Click("btnScriptPreview");
                        CheckBackup(status.Text.Contains("第 2 行") && results.Items.Count == 0, "partial preview or missing error line");
                        CheckBackup(source.SelectedText == "rule \"错误\"", "syntax diagnostics must select the failed source line");
                        Click("btnScriptSave");
                        CheckBackup(File.ReadAllBytes(path).SequenceEqual(before), "invalid active script persisted");
                        enabled.IsChecked = false;
                        Click("btnScriptSave");
                        saved = Disk();
                        CheckBackup(!saved.ScriptEnabled && !saved.ScriptAllowFix && saved.RuleScript.Contains("错误") &&
                            JournalStandards.Effective(saved).Rules.Count == 1, "disabled unfinished script lost or executed");
                        before = File.ReadAllBytes(path);
                        source.Text = new string('a', JournalScriptFile.MaxLength + 1);
                        CheckBackup(source.Text.Length == JournalScriptFile.MaxLength + 1 &&
                            !Get<Button>("btnScriptSave").IsEnabled && status.Text.Contains("32768"), "oversized source silently truncated");
                        Click("btnScriptSave");
                        CheckBackup(File.ReadAllBytes(path).SequenceEqual(before), "oversized source was accepted");
                        source.Clear();
                        Click("btnScriptSave");
                        saved = Disk();
                        CheckBackup(saved.RuleScript == "" && !saved.ScriptEnabled && !saved.ScriptAllowFix &&
                            saved.Rules.Count == 1 && saved.Formats.Count == 1 && notices.Count == 0,
                            "clearing the script dropped independent data " + string.Join(" | ", notices));
                    }
                    finally { pane.Shutdown(); }
                }
                return Task.CompletedTask;
            });

            RunBackupTest("Script and manual drafts remain independent across tabs, page changes and concurrent edits", root =>
            {
                string path = Path.Combine(root, "conflict.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    var seed = SettingsManager.CreateReadSnapshot();
                    var journal = new JournalStandard { Name = "编辑中的期刊", RuleScript = JournalScriptCompiler.Example,
                        ScriptEnabled = true, ScriptAllowFix = true };
                    journal.Rules.Add(new JournalRule { Category = "术语", Source = "manual" });
                    seed.JournalStandards.Add(journal);
                    seed.JournalStandards.Add(new JournalStandard { Name = "另一期刊" });
                    seed.ActiveJournalId = journal.Id;
                    CheckBackup(SettingsManager.TrySave(seed, out _), "seed journals");
                    var notices = new List<string>();
                    var pane = new TaskPaneWPFControl(null, notices.Add);
                    try
                    {
                        void Click(string id) => ((Button)pane.FindName(id)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        Click("btnJournal");
                        var tabs = (ListBox)pane.FindName("journalTabs");
                        var source = (TextBox)pane.FindName("journalScriptSource");
                        var note = (TextBox)pane.FindName("journalNote");
                        var picker = (ComboBox)pane.FindName("journalPicker");
                        var discard = (Button)pane.FindName("btnDiscardJournalDraft");
                        note.Text = "保留手工草稿";
                        tabs.SelectedIndex = 2;
                        const string local = "rule \"术语\" \"a\" -> upper nocase fix";
                        const string remote = "rule \"术语\" \"b\" -> upper nocase fix";
                        source.Text = local;
                        CheckBackup(((CheckBox)pane.FindName("journalScriptAllowFix")).IsChecked == false, "editing preserved authorization");
                        Click("btnScriptSave");
                        tabs.SelectedIndex = 0;
                        CheckBackup(note.Text == "保留手工草稿" && JournalStandards.Active(SettingsManager.Current).Rules[0].Note == "",
                            "script save discarded or committed the manual draft");
                        Click("btnSaveRule");
                        tabs.SelectedIndex = 2;
                        source.Text = local + " word";
                        picker.SelectedIndex = 1;
                        CheckBackup(picker.SelectedIndex == 0 && notices.Count == 1 && source.Text == local + " word",
                            "declined switch leaked the draft");
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        CheckBackup(SettingsManager.TrySaveReviewPreferences(true, false, out _), "independent change");
                        Click("btnJournal");
                        CheckBackup(source.Text == local + " word" && tabs.SelectedIndex == 2, "navigation discarded script draft");
                        var updated = SettingsManager.CreateReadSnapshot();
                        JournalStandards.Active(updated).RuleScript = remote;
                        CheckBackup(SettingsManager.TrySave(updated, out _) && discard.Visibility == Visibility.Visible &&
                            source.Text == local + " word", "external script replaced draft");
                        Click("btnScriptSave");
                        CheckBackup(JournalStandards.Active(SettingsManager.ReadImport(path, new PluginSettings())).RuleScript == remote,
                            "external script was overwritten");
                        Click("btnDiscardJournalDraft");
                        CheckBackup(source.Text == remote, "current version not loaded");
                        picker.SelectedIndex = 1;
                        CheckBackup(source.Text.Length == 0 && !source.CanUndo &&
                            ((ListBox)pane.FindName("journalScriptPreview")).Items.Count == 0, "script crossed journal boundary");
                    }
                    finally { pane.Shutdown(); }
                }
                return Task.CompletedTask;
            });
        }

        private static void RenderScriptPane(TaskPaneWPFControl pane)
        {
            foreach (int width in new[] { 280, 320, 376, 460 })
            {
                pane.Measure(new Size(width, 780));
                pane.Arrange(new Rect(0, 0, width, 780));
                pane.UpdateLayout();
                foreach (string id in new[] { "journalScriptsHeading", "btnScriptExample", "btnScriptOpen", "btnScriptSaveAs",
                    "journalScriptSource", "journalScriptAllowFix", "btnScriptPreview", "btnScriptSave", "journalScriptPreview" })
                {
                    var field = (FrameworkElement)pane.FindName(id);
                    double x = field.TranslatePoint(new Point(), pane).X;
                    CheckBackup(field.ActualWidth > 35 && x >= 0 && x + field.ActualWidth <= width + 1,
                        "clipped script control " + id + " at " + width);
                }
                if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") != "1" || !Directory.Exists("work")) continue;
                var image = new RenderTargetBitmap(width, 780, 96, 96, PixelFormats.Pbgra32);
                image.Render(pane);
                var encoder = new PngBitmapEncoder();
                encoder.Frames.Add(BitmapFrame.Create(image));
                using (var stream = File.Create("work/scripts-" + width + ".png")) encoder.Save(stream);
            }
        }
    }
}
