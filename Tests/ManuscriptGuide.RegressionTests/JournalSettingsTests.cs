using System;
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
        private static PluginSettings JournalSettingsFixture()
        {
            var journal = new JournalStandard
            {
                Name = "Materials A",
                Rules = new List<JournalRule>
                {
                    new JournalRule { Category = "大小写", Source = "xrd", Replacement = "XRD",
                        AllowFix = true, MatchCase = false, WholeWord = true, Note = "使用大写" },
                    new JournalRule { Category = "变量", Source = "k", Italic = true, AllowFix = true },
                    new JournalRule { Category = "单位", Source = "nm", Italic = false, AllowFix = true, Enabled = false }
                }
            };
            FormattingProfiles.Save(journal.Formats, "Body", new SelectionFormatOptions
                { FontSize = 10.5f, SpaceAfter = 0, KeepTogether = false, Alignment = SelectionAlignment.Center }, false);
            var settings = new PluginSettings { ActiveJournalId = journal.Id, OpenPaneOnStartup = false };
            settings.JournalStandards.Add(journal);
            settings.JournalStandards.Add(new JournalStandard { Name = "Materials B" });
            return settings;
        }

        private static void RunJournalSettingsTests()
        {
            RunBackupTest("Journal details validate before save, fit narrow panes and protect concurrent edits", root =>
            {
                string path = Path.Combine(root, "journal-details.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    var notices = new List<string>();
                    var pane = new TaskPaneWPFControl(null, notices.Add);
                    try
                    {
                        T Find<T>(string name) where T : FrameworkElement => (T)pane.FindName(name);
                        void Click(string name) => Find<Button>(name).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        JournalStandard Active() => JournalStandards.Active(SettingsManager.Current);
                        Click("btnJournal");
                        Find<TextBox>("journalName").Text = "Manuscript A";
                        var source = Find<TextBox>("journalGuidelineSource");
                        var revision = Find<TextBox>("journalGuidelineRevision");
                        var reviewedOn = Find<TextBox>("journalReviewedOn");
                        var section = Find<Expander>("journalProvenance");
                        CheckBackup(!section.IsExpanded, "optional notes must start collapsed");
                        section.IsExpanded = true;
                        source.Text = "  Editors' guide  ";
                        revision.Text = "v3";
                        reviewedOn.Text = "2026-02-29";
                        Click("btnSaveJournalName");
                        CheckBackup(Active() == null && notices.Any(n => n.Contains("维护日期")) &&
                            source.Text.Contains("guide") && section.IsExpanded, "invalid date committed or erased draft");
                        reviewedOn.Text = "2026-02-28";
                        foreach (int width in new[] { 280, 320, 376, 460 })
                        {
                            pane.Measure(new Size(width, 780));
                            pane.Arrange(new Rect(0, 0, width, 780));
                            pane.UpdateLayout();
                            foreach (var field in new[] { source, revision, reviewedOn })
                            {
                                double x = field.TranslatePoint(new Point(), pane).X;
                                CheckBackup(x >= 0 && field.ActualWidth > 100 && x + field.ActualWidth <= width + 1,
                                    "clipped journal details at " + width);
                            }
                        }
                        Click("btnSaveJournalName");
                        CheckBackup(Active()?.GuidelineSource == "Editors' guide" && Active().ReviewedOn == "2026-02-28",
                            "creating a standard lost its provenance");
                        Click("btnJournalDetails");
                        CheckBackup(section.IsExpanded && revision.Text == "v3", "existing notes were not shown");
                        revision.Text = "local draft";
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        CheckBackup(SettingsManager.TrySaveReviewPreferences(true, true, out _), "save preferences");
                        Click("btnJournal");
                        CheckBackup(revision.Text == "local draft" && Active().GuidelineRevision == "v3",
                            "preference change discarded or committed a metadata-only draft");
                        var concurrent = SettingsManager.CreateReadSnapshot();
                        JournalStandards.Active(concurrent).GuidelineSource = "Other editor";
                        CheckBackup(SettingsManager.TrySave(concurrent, out _), "concurrent edit");
                        Click("btnSaveJournalName");
                        CheckBackup(Find<Button>("btnDiscardJournalDraft").Visibility == Visibility.Visible &&
                            revision.Text == "local draft" && Active().GuidelineSource == "Other editor" &&
                            Active().GuidelineRevision == "v3", "stale editor overwrote saved source");
                        Click("btnDiscardJournalDraft");
                        Click("btnJournalDetails");
                        CheckBackup(source.Text == "Other editor", "conflict refresh lost the new source");
                        source.Clear();
                        revision.Clear();
                        reviewedOn.Clear();
                        Click("btnSaveJournalName");
                        CheckBackup(!Active().HasProvenance && !File.ReadAllText(path).Contains("Provenance"),
                            "cleared notes persisted to the settings file");
                    }
                    finally { pane.Shutdown(); }
                }
                return Task.CompletedTask;
            });

            RunBackupTest("Journal settings preserve explicit flags, partial imports and independent snapshots", root =>
            {
                var candidate = JournalSettingsFixture();
                var current = new PluginSettings();
                string path = Path.Combine(root, "settings.json");
                CheckBackup(SettingsManager.TryCommit(path, candidate, ref current, out var error) && error == null, "initial commit");
                var original = JournalStandards.Active(candidate);
                var saved = JournalStandards.Active(current);
                string json = File.ReadAllText(path);
                var loaded = SettingsManager.ParseSettings(json, new PluginSettings());
                var journal = JournalStandards.Active(loaded);
                CheckBackup(journal != null && journal.Id == original.Id && loaded.JournalStandards.Count == 2 &&
                    journal.Rules.Select(r => r.Id).SequenceEqual(original.Rules.Select(r => r.Id)) &&
                    journal.Rules.Select(r => r.Italic).SequenceEqual(new bool?[] { null, true, false }) &&
                    journal.Rules[0].Replacement == "XRD" && !journal.Rules[0].MatchCase && journal.Rules[0].WholeWord &&
                    journal.Rules[1].MatchCase && journal.Rules[1].AllowFix && !journal.Rules[2].Enabled &&
                    FormattingProfiles.Read(journal.Formats, "body").Matches(FormattingProfiles.Read(original.Formats, "Body")),
                    "round trip lost an ID, rule flag or format");
                original.Rules[0].Replacement = "draft";
                original.Formats["Body"]["FontSize"] = 17;
                CheckBackup(saved.Rules[0].Replacement == "XRD" && FormattingProfiles.Read(saved.Formats, "Body").FontSize == 10.5f,
                    "commit aliased the editor draft");
                var legacy = SettingsManager.ParseSettings("{\"EnabledRules\":{\"global.auto_backup_before_bulk_fix\":false}}", loaded);
                var retained = JournalStandards.Active(legacy);
                CheckBackup(retained != null && retained.Id == journal.Id && legacy.JournalStandards.Count == 2 &&
                    !legacy.EnabledRules["global.auto_backup_before_bulk_fix"] && !legacy.OpenPaneOnStartup, "partial settings removed the active journal");
                retained.Rules[0].Source = "changed";
                retained.Formats["Body"]["KeepTogether"] = true;
                legacy.JournalStandards.RemoveAt(1);
                using (SettingsManager.UseReadSnapshot(loaded))
                {
                    var snapshot = SettingsManager.CreateReadSnapshot();
                    JournalStandards.Active(snapshot).Rules[1].Italic = false;
                    JournalStandards.Active(snapshot).Formats["Body"].Clear();
                    snapshot.JournalStandards.Clear();
                }
                CheckBackup(loaded.JournalStandards.Count == 2 && journal.Rules[0].Source == "xrd" &&
                    journal.Rules[1].Italic == true && FormattingProfiles.Read(journal.Formats, "Body").KeepTogether == false,
                    "partial import or scan snapshot shared a nested value");
                string oldRule = json.Replace(",\"Italic\":null", "");
                CheckBackup(oldRule != json, "missing field fixture");
                try
                {
                    SettingsManager.ParseSettings(oldRule, loaded);
                    throw new BackupCheckException("journal rule missing its italic field was accepted");
                }
                catch (System.IO.InvalidDataException) { }
                var off = SettingsManager.ParseSettings("{\"ActiveJournalId\":\"\"}", loaded);
                CheckBackup(JournalStandards.Active(off) == null && off.JournalStandards.Count == 2 &&
                    JournalStandards.Active(loaded) == journal, "explicit deactivation removed saved standards");
                return Task.CompletedTask;
            });

            RunBackupTest("Invalid journal fields and failed saves leave both previous settings and file untouched", root =>
            {
                string path = Path.Combine(root, "settings.json");
                var current = new PluginSettings();
                CheckBackup(SettingsManager.TryCommit(path, JournalSettingsFixture(), ref current, out var error), "initial commit");
                var committed = current;
                byte[] before = File.ReadAllBytes(path);
                string json = File.ReadAllText(path);
                foreach (string bad in new[]
                {
                    "{\"JournalStandards\":null}", "{\"JournalStandards\":{}}", "{\"JournalStandards\":[null]}",
                    "{\"ActiveJournalId\":true}", "{\"ActiveJournalId\":null}", "{\"ActiveJournalId\":\"missing\"}",
                    json.Replace("\"Italic\":false", "\"Italic\":\"false\""),
                    json.Replace("\"WholeWord\":true", "\"WholeWord\":1"),
                    json.Replace("\"MatchCase\":false", "\"matchCase\":false"),
                    json.Replace("\"AllowFix\":true", "\"Unsupported\":true"),
                    json.Replace("\"Source\":\"xrd\"", "\"Source\":null"),
                    json.Replace("\"FontSize\":10.5", "\"FontSize\":\"10.5\""),
                    json.Replace("\"Materials B\"", "\"MATERIALS A\"")
                })
                {
                    CheckBackup(bad != json, "invalid fixture did not modify the input");
                    try { SettingsManager.ParseSettings(bad, current); }
                    catch (InvalidDataException) { continue; }
                    throw new InvalidOperationException("invalid journal import accepted");
                }
                foreach (Action<PluginSettings> invalidate in new Action<PluginSettings>[]
                {
                    s => s.ActiveJournalId = Guid.NewGuid().ToString("N"),
                    s => s.JournalStandards[1].Name = "materials a",
                    s => s.JournalStandards[1].Id = s.JournalStandards[0].Id,
                    s => s.JournalStandards[0].Rules[1].Id = s.JournalStandards[0].Rules[0].Id,
                    s => s.JournalStandards[0].Rules[1].Italic = null,
                    s => s.JournalStandards[0].Formats["Body"]["KeepTogether"] = 1
                })
                {
                    var invalid = JournalSettingsFixture();
                    invalidate(invalid);
                    CheckBackup(!SettingsManager.TryCommit(path, invalid, ref current, out error) &&
                        !string.IsNullOrWhiteSpace(error) && ReferenceEquals(current, committed) &&
                        File.ReadAllBytes(path).SequenceEqual(before), "invalid settings replaced the last good commit");
                }
                CheckBackup(JournalStandards.Active(current).Rules[1].Italic == true &&
                    Directory.GetFiles(root).Length == 1, "corrupt settings leaked into memory or left a temporary file");
                return Task.CompletedTask;
            });

            Run("Journal copy resolves repeated names, regenerates IDs and isolates scan settings", () =>
            {
                var settings = JournalSettingsFixture();
                var journal = JournalStandards.Active(settings);
                string Hash() => DocumentStateManager.ComputeSettingsHash(settings);
                string initial = Hash();
                var copy = JournalStandards.ImportCopy(settings, journal);
                var another = JournalStandards.ImportCopy(settings, journal);
                AssertTrue(copy.Name == "Materials A (2)" && another.Name == "Materials A (3)" &&
                    copy.Id != journal.Id && copy.Id != another.Id &&
                    settings.JournalStandards.SelectMany(j => j.Rules).Select(r => r.Id).Distinct().Count() == 9 &&
                    JournalStandards.Active(settings) == journal, "import collision changed active journal or reused IDs");
                copy.Rules[0].Note = "copy";
                copy.Formats["Body"]["SpaceAfter"] = 8;
                journal.Formats["Body"]["SpaceAfter"] = 4;
                AssertTrue(journal.Rules[0].Note == "使用大写" && FormattingProfiles.Read(another.Formats, "Body").SpaceAfter == 0 &&
                    Hash() == initial, "inactive rule or format changed scan state");
                var rule = journal.Rules[0];
                rule.Italic = true;
                string italic = Hash();
                rule.Italic = false;
                string upright = Hash();
                rule.Italic = null;
                AssertTrue(italic != initial && upright != initial && upright != italic && Hash() == initial, "font states share scan cache");
                rule.MatchCase = true;
                AssertTrue(Hash() != initial, "case switch ignored");
                rule.MatchCase = false;
                settings.ActiveJournalId = copy.Id;
                string switched = Hash();
                settings.ActiveJournalId = "";
                AssertTrue(switched != initial && Hash() != initial && Hash() != switched && JournalStandards.Active(settings) == null,
                    "switching or disabling kept stale results");
                JournalStandards.ValidateAll(settings, false);
            });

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
