using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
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
            RunJournalSettingsPart2Tests();
        }
    }
}
