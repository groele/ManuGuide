using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static PluginSettings RevisionSettings(JournalStandard current)
        {
            var result = new PluginSettings { ActiveJournalId = current.Id };
            result.JournalStandards.Add(current);
            return result;
        }

        private static void RunJournalRevisionTests()
        {
            RunBackupTest("Journal preview compares provenance, warns on earlier dates and carries metadata through recovery", root =>
            {
                var journal = new JournalStandard { Name = "Editorial", GuidelineSource = "Guide A",
                    ReviewedOn = "2026-03-01", GuidelineRevision = "3.1" };
                var settings = RevisionSettings(journal);
                var previous = journal.Copy();
                previous.GuidelineSource = "Guide B";
                previous.ReviewedOn = "2025-12-03";
                previous.GuidelineRevision = "";
                var history = new JournalRevisionHistory(journal.Id, root);
                history.Save(previous);
                var restored = history.Read(history.List().Single());
                var preview = new JournalRevision(settings, journal, restored);
                CheckBackup(preview.Added == 0 && preview.Changed == 2 && preview.Removed == 1 &&
                    new[] { "Guide A", "Guide B", "3.1", "2025-12-03", "早于" }.All(preview.Details.Contains) &&
                    preview.Candidate.SameProvenance(previous) && JournalStandards.Active(settings) == journal &&
                    journal.GuidelineSource == "Guide A", "revision preview lost provenance or modified original");
                var same = new JournalRevision(settings, journal, journal);
                CheckBackup(same.Details.Contains("Guide A") && !same.Details.Contains("早于") && same.Changed == 0,
                    "identical source is hidden or marked stale");
                return Task.CompletedTask;
            });

            Run("Revision preview compares rules, format values, script and submission requirements without granting consent", () =>
            {
                var original = JournalFileSample();
                original.RuleScript = "limit body_words 3500\nrequire data";
                original.ScriptEnabled = true;
                var settings = RevisionSettings(original);
                var incoming = original.Copy();
                incoming.RuleScript = "limit body_words 4000\nrule \"缩略语\" \"afm\" -> upper upright fix";
                incoming.ScriptAllowFix = true;
                incoming.Rules[0].Italic = true;
                incoming.Formats["正文"]["FontSize"] = 12;
                var preview = new JournalRevision(settings, original, incoming);
                AssertTrue(preview.Added == 1 && preview.Changed == 4 && preview.Removed == 1 &&
                    new[] { "斜体", "字号 12", "3500", "4000", "数据可用性", "AFM" }.All(preview.Details.Contains),
                    "missing or incorrect semantic differences: " + preview.Details);
                AssertTrue(preview.Candidate.Name.EndsWith(" (2)") && preview.Candidate.Id != original.Id &&
                    preview.Candidate.ForScan().Rules.All(r => !r.AllowFix) && !preview.Candidate.ScriptAllowFix &&
                    incoming.ScriptAllowFix && incoming.Rules.Single().AllowFix && settings.JournalStandards.Count == 1 &&
                    JournalStandards.Active(settings) == original, "preview committed or inherited permissions");
                preview.Candidate.Formats["正文"]["FontSize"] = 14;
                AssertTrue((int)incoming.Formats["正文"]["FontSize"] == 12, "shared format objects");
            });

            Run("Revision preview keeps duplicate rules and warns about conflicting wording, styles and cycles", () =>
            {
                var journal = new JournalStandard { Name = "检查冲突" };
                JournalRule Rule(string a, string b, bool? italic = null) =>
                    new JournalRule { Category = "术语", Source = a, Replacement = b, Italic = italic };
                journal.Rules.AddRange(new[] { Rule("a", "x"), Rule("a", "y"), Rule("b", "", true),
                    Rule("b", "", false), Rule("c", "d"), Rule("d", "c") });
                var copy = journal.Copy();
                copy.Rules.Reverse();
                var compare = new JournalRevision(RevisionSettings(journal), journal, copy);
                AssertTrue(compare.Conflicts == 6 && compare.Added == 0 && compare.Removed == 0 && compare.Changed == 1 &&
                    compare.Candidate.Rules.All(r => !r.AllowFix) && compare.Details.Contains("顺序"), "conflict graph mismatch");
                copy.Rules.RemoveAt(5);
                AssertTrue(new JournalRevision(RevisionSettings(journal), journal, copy).Removed == 1,
                    "dropped repeated source");
            });

            RunBackupTest("Retained journal versions survive renames, preserve templates and restore only as inactive copies", root =>
            {
                var journal = JournalFileSample();
                var settings = RevisionSettings(journal);
                var history = new JournalRevisionHistory(journal.Id, root);
                string first = history.Save(journal);
                journal.Name = "已更新";
                journal.Rules[0].Source = "changed";
                string second = history.Save(journal);
                var versions = history.List();
                var old = history.Read(versions.Single(record => record.FileName == first));
                var revision = new JournalRevision(settings, journal, old);
                var restored = revision.Candidate;
                settings.JournalStandards.Add(restored);
                CheckBackup(first != second && versions.Count == 2 && restored.Id != journal.Id &&
                    restored.Rules[0].Source == "behaviour" && !restored.Rules[0].AllowFix &&
                    journal.Rules[0].AllowFix && ReferenceEquals(JournalStandards.Active(settings), journal),
                    "snapshot did not isolate journal or consent");
                foreach (var template in ManuscriptProfile.Choices)
                {
                    journal.RuleScript = template.Source;
                    journal.ScriptEnabled = template.Source.Length != 0;
                    string saved = history.Save(journal);
                    var next = history.Read(history.List().Single(record => record.FileName == saved));
                    CheckBackup(next.RuleScript == template.Source &&
                        next.PolicyForSubmission().Signature == journal.PolicyForSubmission().Signature,
                        "template round trip changed requirements");
                }
                return Task.CompletedTask;
            });

            RunBackupTest("Versions reject damaged, foreign and excessive candidates while leaving originals unchanged", root =>
            {
                var journal = JournalFileSample();
                var settings = RevisionSettings(journal);
                var history = new JournalRevisionHistory(journal.Id, root);
                var key = history.Save(journal);
                var record = history.List().Single();
                var path = Path.Combine(history.Folder, key);
                File.WriteAllText(path, "{}");
                ExpectJournalFailure(() => history.Read(record), "corrupt version");
                JournalFile.Write(path, JournalFileSample());
                ExpectJournalFailure(() => history.Read(record), "wrong journal identity");
                ExpectJournalFailure(() => new JournalRevisionHistory("../invalid", root), "unsafe journal ID");
                var bad = journal.Copy();
                bad.ScriptEnabled = true;
                bad.RuleScript = "limit body_words 0";
                ExpectJournalFailure(() => new JournalRevision(settings, journal, bad), "invalid body limit");
                for (int i = 1; i < 100; i++) settings.JournalStandards.Add(new JournalStandard { Name = i.ToString() });
                ExpectJournalFailure(() => new JournalRevision(settings, journal, journal), "full registry");
                CheckBackup(settings.JournalStandards.Count == 100 && JournalStandards.Active(settings) == journal &&
                    journal.Rules.Single().AllowFix, "failed recovery touched the saved journal");
                return Task.CompletedTask;
            });

            RunBackupTest("Imported settings and copies remove all repair permissions without changing local preferences", root =>
            {
                var journal = JournalFileSample();
                journal.RuleScript = JournalScriptCompiler.Example;
                journal.ScriptEnabled = journal.ScriptAllowFix = true;
                var settings = RevisionSettings(journal);
                string path = Path.Combine(root, "settings.json");
                SettingsManager.WriteSettings(path, settings);
                var local = SettingsManager.ParseSettings(File.ReadAllText(path), new PluginSettings(), false);
                var imported = SettingsManager.ReadImport(path, new PluginSettings());
                CheckBackup(JournalStandards.ActiveForScan(local).Rules.All(rule => rule.AllowFix) &&
                    JournalStandards.ActiveForScan(imported).Rules.All(rule => !rule.AllowFix) &&
                    JournalStandards.ImportCopy(settings, journal).ForScan().Rules.All(rule => !rule.AllowFix) &&
                    journal.ScriptAllowFix && journal.Rules.Single().AllowFix, "local and imported permissions were mixed");
                return Task.CompletedTask;
            });

            RunBackupTest("Journal version panel previews, saves and reopens without committing a selection", root =>
            {
                var journal = JournalFileSample();
                var settings = RevisionSettings(journal);
                var panel = new JournalRevisionDialog(settings, journal, null, root);
                CheckBackup(panel.Candidate == null, "missing version offered for restoration");
                panel.SaveSnapshot();
                var reopened = new JournalRevisionDialog(settings, journal, null, root);
                var preview = new JournalRevisionDialog(settings, journal, journal.Copy(), root);
                foreach (var view in new[] { panel, reopened, preview })
                {
                    foreach (int width in new[] { 344, 580 })
                    {
                        view.Measure(new Size(width, 480));
                        view.Arrange(new Rect(0, 0, width, 480));
                        view.UpdateLayout();
                        CheckBackup(view.DesiredSize.Width <= width && view.Candidate?.Rules.Single().AllowFix == false,
                            "candidate or width mismatch");
                    }
                }
                CheckBackup(settings.JournalStandards.Count == 1 && journal.Rules[0].AllowFix,
                    "opening or closing preview changed the active settings");
                return Task.CompletedTask;
            });
        }
    }
}
