using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunJournalSettingsPart2Tests()
        {
            RunBackupTest("Settings and journal drafts survive navigation, preference writes and independent saves", root =>
            {
                string path = Path.Combine(root, "drafts.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    var notices = new List<string>();
                    var pane = new TaskPaneWPFControl(null, notices.Add);
                    try
                    {
                        void Click(string id) => ((Button)pane.FindName(id)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        TextBox Field(string id) => (TextBox)pane.FindName(id);
                        Click("btnJournal");
                        Field("journalName").Text = "稿件用刊";
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        EventBus.TriggerReview(ReviewCommand.OpenTools);
                        var groups = (StackPanel)pane.FindName("panelRuleToggles");
                        var first = (Expander)groups.Children[0];
                        var lag = Field("txtAcronymLag");
                        var lagError = (FrameworkElement)pane.FindName("acronymLagError");
                        string originalLag = lag.Text;
                        lag.Text = "-1";
                        Click("btnSaveSettings");
                        CheckBackup(lagError.Visibility == Visibility.Visible && lag.SelectedText == "-1" &&
                            SettingsManager.Current.MaxAcronymLagCharacters.ToString() == originalLag &&
                            notices.Count == 0, "invalid settings must stay inline without publishing the draft");
                        lag.Text = originalLag;
                        CheckBackup(lagError.Visibility == Visibility.Collapsed, "valid interval left an old validation warning");
                        Field("ruleSearch").Text = "cleanup.unit_nbsp";
                        Field("txtWhitelistCasing").Text = "MoSe2";
                        CheckBackup(SettingsManager.TrySaveReviewPreferences(true, true, out _), "independent preference update");
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        Click("btnJournal");
                        CheckBackup(Field("journalName").Text == "稿件用刊", "unsaved journal name lost");
                        Click("btnSaveJournalName");
                        Field("journalSource").Text = "SNOM";
                        Field("journalNote").Text = "note draft";
                        pane.Visibility = Visibility.Collapsed;
                        EventBus.TriggerReview(ReviewCommand.RevealPane);
                        EventBus.TriggerReview(ReviewCommand.RevealPane);
                        CheckBackup(pane.Visibility == Visibility.Visible &&
                            ((FrameworkElement)pane.FindName("panelJournal")).Visibility == Visibility.Visible &&
                            Field("journalNote").Text == "note draft" && Field("journalSource").Text == "SNOM",
                            "group launcher must reopen the current view without resetting or saving a draft");
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        EventBus.TriggerReview(ReviewCommand.OpenTools);
                        CheckBackup(ReferenceEquals(first, groups.Children[0]) && Field("ruleSearch").Text == "cleanup.unit_nbsp" &&
                            Field("txtWhitelistCasing").Text == "MoSe2", "settings draft, filter or existing controls lost");
                        Click("btnSaveSettings");
                        CheckBackup(SettingsManager.Current.CompactReview && SettingsManager.Current.AdvanceReview &&
                            SettingsManager.Current.WhitelistCasing == "MoSe2" && SettingsManager.Current.JournalStandards.Count == 1,
                            "settings save replaced independent work");
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        Click("btnJournal");
                        CheckBackup(Field("journalSource").Text == "SNOM" && Field("journalNote").Text == "note draft",
                            "new rule lost when settings changed");
                        Click("btnSaveRule");
                        var reloaded = SettingsManager.ReadImport(path, new PluginSettings());
                        CheckBackup(JournalStandards.Active(reloaded).Rules.Single().Note == "note draft" &&
                            reloaded.WhitelistCasing == "MoSe2" && notices.Count == 0, "drafts did not both persist");
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        EventBus.TriggerReview(ReviewCommand.OpenTools);
                        var clean = SettingsManager.CreateReadSnapshot();
                        clean.WhitelistCasing = "new value";
                        CheckBackup(SettingsManager.TrySave(clean, out _) && Field("txtWhitelistCasing").Text == "new value" &&
                            ReferenceEquals(first, groups.Children[0]), "clean form failed to refresh in place");
                        Field("txtWhitelistCasing").Text = "keep";
                        Click("btnReloadSettings");
                        CheckBackup(notices.Count == 1 && Field("txtWhitelistCasing").Text == "keep", "declined reload discarded the draft");
                    }
                    finally { pane.Shutdown(); }
                }
                return Task.CompletedTask;
            });

            RunBackupTest("Journal editor blocks overwriting an externally changed rule or reviving one that was removed", root =>
            {
                string path = Path.Combine(root, "conflict.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    var seed = SettingsManager.CreateReadSnapshot();
                    var fixture = JournalSettingsFixture();
                    seed.JournalStandards = fixture.JournalStandards;
                    seed.ActiveJournalId = fixture.ActiveJournalId;
                    CheckBackup(SettingsManager.TrySave(seed, out _), "journal seed");
                    var notices = new List<string>();
                    var pane = new TaskPaneWPFControl(null, notices.Add);
                    try
                    {
                        void Click(string id) => ((Button)pane.FindName(id)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        Click("btnJournal");
                        var note = (TextBox)pane.FindName("journalNote");
                        var discard = (Button)pane.FindName("btnDiscardJournalDraft");
                        var picker = (ComboBox)pane.FindName("journalPicker");
                        note.Text = "my draft";
                        picker.SelectedIndex = 1;
                        CheckBackup(picker.SelectedIndex == 0 && note.Text == "my draft" && notices.Count == 1,
                            "declined journal switch lost draft");
                        var edit = SettingsManager.CreateReadSnapshot();
                        JournalStandards.Active(edit).Rules[0].Note = "their edit";
                        CheckBackup(SettingsManager.TrySave(edit, out _) && note.Text == "my draft" &&
                            discard.Visibility == Visibility.Visible, "external notification replaced draft or hid conflict");
                        Click("btnSaveRule");
                        CheckBackup(JournalStandards.Active(SettingsManager.Current).Rules[0].Note == "their edit" &&
                            note.Text == "my draft", "conflicting edit committed");
                        Click("btnDiscardJournalDraft");
                        CheckBackup(note.Text == "their edit" && discard.Visibility == Visibility.Collapsed, "refresh ignored current data");
                        note.Text = "draft 2";
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        var deletion = SettingsManager.CreateReadSnapshot();
                        JournalStandards.Active(deletion).Rules.RemoveAt(0);
                        CheckBackup(SettingsManager.TrySave(deletion, out _), "external deletion");
                        Click("btnJournal");
                        Click("btnSaveRule");
                        var disk = JournalStandards.Active(SettingsManager.ReadImport(path, new PluginSettings()));
                        CheckBackup(discard.Visibility == Visibility.Visible && note.Text == "draft 2" && disk.Rules.Count == 2 &&
                            disk.Rules.All(r => r.Source != "xrd"), "stale draft resurrected a removed rule");
                    }
                    finally { pane.Shutdown(); }
                }
                return Task.CompletedTask;
            });

            RunBackupTest("Isolated journal pane creates, edits, duplicates, switches and saves a journal-only format", root =>
            {
                string path = Path.Combine(root, "journal-settings.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    var notices = new List<string>();
                    var pane = new TaskPaneWPFControl(null, notices.Add);
                    try
                    {
                        T Control<T>(string name) where T : FrameworkElement => (T)pane.FindName(name);
                        void Click(string name)
                        {
                            var button = Control<Button>(name);
                            CheckBackup(button != null && button.IsEnabled, "missing or disabled " + name);
                            button.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        }
                        JournalStandard Active() => JournalStandards.Active(SettingsManager.Current);
                        PluginSettings Reload() => SettingsManager.ParseSettings(File.ReadAllText(path), new PluginSettings());
                        Click("btnJournal");
                        CheckBackup(Control<StackPanel>("journalNaming").Visibility == Visibility.Visible &&
                            Active() == null && SettingsManager.Current.JournalStandards.Count == 0, "nonempty isolated settings");
                        Control<TextBox>("journalName").Text = "  Test Materials  ";
                        Click("btnSaveJournalName");
                        CheckBackup(Active()?.Name == "Test Materials" && Reload().ActiveJournalId == Active().Id, "create and enable");
                        string firstId = Active().Id;
                        Click("btnAddRule");
                        Control<ComboBox>("journalCategory").Text = "大小写";
                        Control<TextBox>("journalSource").Text = "xrd";
                        Control<ComboBox>("journalCase").SelectedIndex = 2;
                        var replace = Control<TextBox>("journalReplacement");
                        var match = Control<CheckBox>("journalMatchCase");
                        CheckBackup(replace.Text == "XRD" && replace.IsReadOnly && !match.IsEnabled && match.IsChecked == false,
                            "case preview or matching policy");
                        Control<CheckBox>("journalWholeWord").IsChecked = true;
                        Control<CheckBox>("journalAllowFix").IsChecked = true;
                        Click("btnSaveRule");
                        var firstRule = Active().Rules.Single();
                        CheckBackup(firstRule.Replacement == "XRD" && !firstRule.MatchCase && firstRule.AllowFix &&
                            firstRule.WholeWord && firstRule.Italic == null, "new rule flags");
                        Control<TextBox>("journalNote").Text = "仅用于首处定义";
                        Control<ComboBox>("journalItalic").SelectedIndex = 2;
                        Click("btnSaveRule");
                        var edited = JournalStandards.Active(Reload()).Rules.Single();
                        CheckBackup(edited.Id == firstRule.Id && edited.Note == "仅用于首处定义" && edited.Italic == false,
                            "editing created another rule or lost the upright override");
                        Click("btnAddRule");
                        Control<TextBox>("journalSource").Text = "k";
                        Control<ComboBox>("journalItalic").SelectedIndex = 1;
                        var allow = Control<CheckBox>("journalAllowFix");
                        CheckBackup(allow.IsEnabled && replace.Text == "", "format-only rule disallowed");
                        allow.IsChecked = true;
                        Click("btnSaveRule");
                        CheckBackup(Active().Rules.Count == 2 && Active().Rules[1].Italic == true, "format-only rule");
                        Click("btnDuplicateJournal");
                        var copy = (JournalStandard)Control<ComboBox>("journalPicker").SelectedItem;
                        CheckBackup(copy.Id != firstId && copy.Name == "Test Materials (2)" && Active().Id == firstId &&
                            !Control<Button>("btnNewFormat").IsEnabled && !Control<Button>("btnScanJournal").IsEnabled,
                            "copy unexpectedly activated");
                        Click("btnSwitchJournal");
                        CheckBackup(Active().Id == copy.Id && Control<Button>("btnScanJournal").IsEnabled, "activate duplicate");
                        Control<ListBox>("journalTabs").SelectedIndex = 1;
                        Click("btnNewFormat");
                        CheckBackup(Control<ComboBox>("profileDestination").SelectedIndex == 0, "personal destination selected");
                        Control<CheckBox>("useSize").IsChecked = true;
                        Control<ComboBox>("fmtSize").Text = "11";
                        Control<TextBox>("profileName").Text = "正文";
                        Click("btnSaveProfile");
                        var saved = Reload();
                        var savedCopy = JournalStandards.Active(saved);
                        CheckBackup(savedCopy.Id == copy.Id && savedCopy.Formats.ContainsKey("正文") &&
                            FormattingProfiles.Read(savedCopy.Formats, "正文").FontSize == 11 &&
                            saved.JournalStandards.Single(j => j.Id == firstId).Formats.Count == 0 && saved.FormattingProfiles.Count == 0,
                            "format saved outside the selected journal");
                        byte[] bytes = File.ReadAllBytes(path);
                        CheckBackup(!SettingsManager.TrySaveJournalFormat(firstId, "错位版式",
                            new SelectionFormatOptions { FontSize = 13 }, false, out var error) && !string.IsNullOrEmpty(error) &&
                            File.ReadAllBytes(path).SequenceEqual(bytes), "stale editor wrote to the current journal");
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        Click("btnJournal");
                        Click("btnSwitchJournal");
                        var off = Reload();
                        CheckBackup(Active() == null && off.ActiveJournalId == "" && off.JournalStandards.Count == 2 &&
                            !Control<Button>("btnScanJournal").IsEnabled && !Control<Button>("btnNewFormat").IsEnabled &&
                            notices.Count == 0, "deactivation or unexpected dialog " + string.Join(" | ", notices));
                        // Legacy callers may still edit Current in place. A failed save must restore its nested data.
                        bytes = File.ReadAllBytes(path);
                        SettingsManager.Current.JournalStandards[0].Rules[0].Source = "";
                        SettingsManager.Current.JournalStandards[1].Formats.Clear();
                        CheckBackup(!SettingsManager.TrySave(out error) && !string.IsNullOrWhiteSpace(error) &&
                            SettingsManager.Current.JournalStandards[0].Rules[0].Source == "xrd" &&
                            SettingsManager.Current.JournalStandards[1].Formats.ContainsKey("正文") &&
                            File.ReadAllBytes(path).SequenceEqual(bytes), "failed direct save did not restore the last commit");
                    }
                    finally { pane.Shutdown(); }
                }
                return Task.CompletedTask;
            });
        }
    }
}
