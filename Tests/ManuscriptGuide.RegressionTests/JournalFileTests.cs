using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static JournalStandard JournalFileSample()
        {
            var journal = new JournalStandard
            {
                Name = "科研期刊 μm",
                Rules = new List<JournalRule>
                {
                    new JournalRule
                    {
                        Category = "拼写", Source = "behaviour", Replacement = "behavior",
                        Note = "统一拼写 \"β\" /Date(0)/", Enabled = true, MatchCase = false, WholeWord = true, AllowFix = true
                    }
                },
                Formats = new Dictionary<string, Dictionary<string, object>>
                {
                    ["正文"] = new Dictionary<string, object>
                    {
                        ["FontSize"] = 10.5f,
                        ["Alignment"] = 0, ["KeepTogether"] = false
                    }
                }
            };
            return journal;
        }

        private static void ExpectJournalFailure(Action action, string label)
        {
            try { action(); }
            catch (Exception error) when (error is IOException || error is InvalidDataException ||
                error is InvalidOperationException || error is ArgumentException || error is UnauthorizedAccessException) { return; }
            CheckBackup(false, "accepted invalid journal " + label);
        }

        private static void RunJournalFileTests()
        {
            RunBackupTest("Journal source, revision and maintenance date survive scripts, settings and legacy export", root =>
            {
                string path = Path.Combine(root, "provenance.json");
                foreach (bool scripted in new[] { false, true })
                {
                    var journal = JournalFileSample();
                    journal.RuleScript = scripted ? "limit body_words 3200" : "";
                    journal.ScriptEnabled = scripted;
                    var settings = RevisionSettings(journal);
                    var hash = DocumentStateManager.ComputeSettingsHash(settings);
                    JournalFile.Write(path, journal);
                    string legacy = File.ReadAllText(path);
                    CheckBackup(legacy.Contains(scripted ? "\"Version\":2" : "\"Version\":1") &&
                        !legacy.Contains("Provenance") && !JournalFile.Read(path).HasProvenance, "legacy journal changed");
                    journal.GuidelineSource = "Authors’ notes · https://example.invalid/guide?lang=en";
                    journal.GuidelineRevision = "spring 2.0";
                    journal.ReviewedOn = "2024-02-29";
                    CheckBackup(DocumentStateManager.ComputeSettingsHash(settings) == hash, "notes invalidated scan results");
                    JournalFile.Write(path, journal);
                    var imported = JournalFile.Read(path);
                    CheckBackup(File.ReadAllText(path).Contains("\"Version\":3") && imported.SameProvenance(journal) &&
                        imported.RuleScript == journal.RuleScript && imported.ScriptEnabled == scripted &&
                        !imported.ScriptAllowFix, "v3 portable round trip");
                    SettingsManager.WriteSettings(path, settings);
                    var saved = SettingsManager.ParseSettings(File.ReadAllText(path), new PluginSettings(), false);
                    CheckBackup(JournalStandards.Active(saved).SameProvenance(journal) &&
                        JournalStandards.Active(SettingsManager.ReadImport(path, new PluginSettings())).SameProvenance(journal) &&
                        JournalStandards.ImportCopy(settings, journal).SameProvenance(journal), "source lost on import");
                    journal.GuidelineSource = journal.GuidelineRevision = journal.ReviewedOn = "";
                    JournalFile.Write(path, journal);
                    CheckBackup(File.ReadAllText(path) == legacy, "clearing provenance did not restore legacy representation");
                }
                return Task.CompletedTask;
            });

            RunBackupTest("Journal provenance rejects malformed fields, date errors and mismatched exchange versions", root =>
            {
                string path = Path.Combine(root, "strict.json");
                var journal = JournalFileSample();
                journal.ReviewedOn = "2024-02-29";
                JournalFile.Write(path, journal);
                string valid = File.ReadAllText(path);
                CheckBackup(JournalFile.Read(path).ReviewedOn == journal.ReviewedOn, "date-only journal");
                foreach (string invalid in new[]
                {
                    valid.Replace("\"Version\":3", "\"Version\":1"), valid.Replace("\"Version\":3", "\"Version\":4"),
                    valid.Replace("2024-02-29", "2023-02-29"), valid.Replace("2024-02-29", "2024-2-29"),
                    valid.Replace("2024-02-29", ""), valid.Replace("\"2024-02-29\"", "null"),
                    valid.Replace("\"Revision\":\"\"", "\"Revision\":0"),
                    valid.Replace("\"Revision\":\"\"", "\"Revision\":\" \",\"Other\":1"),
                    valid.Replace("\"Revision\":\"\"", "\"Revision\":\"v1\",\"revision\":\"v2\""),
                    valid.Replace("\"Source\":\"\"", "\"Source\":\"x\\u202ey\""),
                    valid.Replace("\"Source\":\"\"", "\"Source\":\"" + new string('a', 513) + "\"")
                })
                {
                    CheckBackup(invalid != valid, "unchanged provenance fixture");
                    File.WriteAllText(path, invalid, new UTF8Encoding(false));
                    ExpectJournalFailure(() => JournalFile.Read(path), "malformed provenance");
                }
                File.WriteAllText(path, valid, new UTF8Encoding(false));
                journal.GuidelineRevision = new string('a', 61);
                ExpectJournalFailure(() => JournalFile.Write(path, journal), "overlong revision");
                CheckBackup(File.ReadAllText(path) == valid, "invalid notes replaced last valid export");
                return Task.CompletedTask;
            });

            RunBackupTest("Portable journal JSON preserves IDs, rule flags, literal strings and format types", root =>
            {
                string path = Path.Combine(root, "学术期刊.json");
                var sample = JournalFileSample();
                JournalFile.Write(path, sample);
                byte[] bytes = File.ReadAllBytes(path);
                CheckBackup(bytes[0] == (byte)'{' && new UTF8Encoding(false, true).GetString(bytes).Contains(sample.Name), "UTF-8 output");
                File.WriteAllBytes(path, new byte[] { 0xef, 0xbb, 0xbf }.Concat(bytes).ToArray());
                var imported = JournalFile.Read(path);
                var rule = imported.Rules.Single();
                CheckBackup(imported.Id == sample.Id && imported.Name == sample.Name && rule.Id == sample.Rules[0].Id &&
                    rule.Note == sample.Rules[0].Note && rule.Source == "behaviour" && rule.Replacement == "behavior" &&
                    rule.Enabled && rule.AllowFix && !rule.MatchCase && rule.WholeWord, "journal rule round trip");
                var format = FormattingProfiles.Read(imported.Formats, "正文", false);
                CheckBackup(format.FontSize == 10.5f && format.Alignment == SelectionAlignment.Left && format.KeepTogether == false,
                    "journal formats");
                rule.Source = "analyse";
                CheckBackup(sample.Rules[0].Source == "behaviour" && JournalFile.Read(path).Rules[0].Source == "behaviour", "mutated input");
                sample.Formats["正文"]["LatinFont"] = "Absent Font " + Guid.NewGuid().ToString("N");
                JournalFile.Write(path, sample);
                ExpectJournalFailure(() => JournalFile.Read(path), "missing font on import");
                var fields = new Dictionary<string, object>
                {
                    ["Id"] = sample.Id, ["Name"] = sample.Name, ["Rules"] = new object[0],
                    ["Formats"] = new Dictionary<string, object> { ["正文"] = new Dictionary<string, object>
                    {
                        ["LatinFont"] = sample.Formats["正文"]["LatinFont"], ["FontSize"] = 10.5m
                    } }
                };
                var restored = JournalFile.ReadDefinition(fields, false);
                CheckBackup(FormattingProfiles.Read(restored.Formats, "正文", false).FontSize == 10.5f,
                    "settings object[] or decimal values were rejected");
                return Task.CompletedTask;
            });

            RunBackupTest("Journal italic overrides preserve all three states and accept legacy rules", root =>
            {
                string path = Path.Combine(root, "italic.json");
                var sample = JournalFileSample();
                foreach (bool? state in new bool?[] { true, false, null })
                {
                    sample.Rules[0].Italic = state;
                    JournalFile.Write(path, sample);
                    string json = File.ReadAllText(path, Encoding.UTF8);
                    string expected = state == null ? "null" : state.Value ? "true" : "false";
                    CheckBackup(json.Contains("\"Italic\":" + expected) &&
                        JournalFile.Read(path).Rules.Single().Italic == state, "italic override " + expected);
                }
                string current = File.ReadAllText(path, Encoding.UTF8);
                string legacy = current.Replace(",\"Italic\":null", "");
                CheckBackup(legacy != current, "legacy fixture still has the new property");
                File.WriteAllText(path, legacy, new UTF8Encoding(false));
                CheckBackup(JournalFile.Read(path).Rules.Single().Italic == null, "legacy rule changed the font");
                return Task.CompletedTask;
            });

            RunBackupTest("Journal loader rejects malformed, ambiguous, unsafe and oversized payloads", root =>
            {
                string path = Path.Combine(root, "input.json");
                JournalFile.Write(path, JournalFileSample());
                string valid = File.ReadAllText(path, Encoding.UTF8);
                int i = 0;
                foreach (string text in new[]
                {
                    "", "{}", "null", "[1]", valid + "{}", valid.Substring(0, valid.Length - 1), valid + "//comment",
                    valid.Replace("\"Version\":1", "\"Version\":2"), valid.Replace("\"Version\":1", "\"Version\":\"1\""),
                    valid.Replace("\"Version\":1", "\"Version\":1.0"), valid.Replace("\"Version\":1", "\"Version\":01"),
                    valid.Replace("\"Version\":1", "\"Version\":1,\"Version\":1"),
                    valid.Replace("\"Version\":1", "\"Version\":1,\"vErsion\":1"),
                    valid.Replace("\"Version\":1", "\"Version\":1,\"\\u0056ersion\":1"),
                    valid.Replace("\"Enabled\":true", "\"Enabled\":1"),
                    valid.Replace("\"Italic\":null", "\"Italic\":\"false\""),
                    valid.Replace("\"Italic\":null", "\"Italic\":0"),
                    valid.Replace("\"Italic\":null", "\"Italic\":null,\"Italic\":true"),
                    valid.Replace("\"Italic\":null", "\"italic\":false"),
                    valid.Replace("\"AllowFix\":true,", ""),
                    valid.Replace("\"MatchCase\":false", "\"matchCase\":false"),
                    valid.Replace("\"Enabled\":true", "\"Enabled\":true,\"unknown\":5"),
                    valid.Replace("\"FontSize\":10.5", "\"FontSize\":\"10.5\""),
                    valid.Replace("\"FontSize\":10.5", "\"FontSize\":1e999"),
                    valid.Replace("\"FontSize\":10.5", "\"FontSize\":10.5,\"fontSize\":10.5"),
                    valid.Replace("\"Alignment\"", "\"__type\""), valid.Replace("\"Alignment\"", "\"__t\\u0079pe\""),
                    valid.Replace("\"behaviour\"", "\"\\uD800\""), valid.Replace("\"behaviour\"", "\"\\q\""),
                    valid.Replace("\"behaviour\"", "null"), valid.Replace("\"behaviour\"", "'behaviour'"),
                    valid.Replace("\"behaviour\"", "\"bad\nname\""), valid.Replace("\"behaviour\"", "[[[[[[[[[0]]]]]]]]]"),
                    valid.Replace("\"AllowFix\":true", "\"AllowFix\":true,")
                })
                {
                    CheckBackup(text != valid, "fixture failed to alter exported JSON " + i);
                    File.WriteAllText(path, text, new UTF8Encoding(false));
                    ExpectJournalFailure(() => JournalFile.Read(path), "fixture " + i++);
                }
                File.WriteAllBytes(path, new byte[] { 0x7b, 0xc0, 0xaf, 0x7d });
                ExpectJournalFailure(() => JournalFile.Read(path), "invalid UTF-8");
                using (var stream = File.Create(path)) stream.SetLength(2 * 1024 * 1024 + 1);
                ExpectJournalFailure(() => JournalFile.Read(path), "size");
                return Task.CompletedTask;
            });

            RunBackupTest("Journal export validates first and atomically replaces only unlocked targets", root =>
            {
                string path = Path.Combine(root, "saved.json");
                var sample = JournalFileSample();
                JournalFile.Write(path, sample);
                byte[] bytes = File.ReadAllBytes(path);
                var invalid = JournalFileSample();
                invalid.Name = "";
                ExpectJournalFailure(() => JournalFile.Write(path, invalid), "invalid export");
                CheckBackup(File.ReadAllBytes(path).SequenceEqual(bytes), "validation overwrote original");
                sample.Name = "新名称";
                using (File.Open(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                    ExpectJournalFailure(() => JournalFile.Write(path, sample), "locked target");
                CheckBackup(File.ReadAllBytes(path).SequenceEqual(bytes) && Directory.GetFiles(root).Length == 1, "failed replacement");
                JournalFile.Write(path, sample);
                CheckBackup(JournalFile.Read(path).Name == sample.Name && Directory.GetFiles(root).Length == 1, "atomic replacement");
                return Task.CompletedTask;
            });
        }
    }
}
