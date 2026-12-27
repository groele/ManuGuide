using System;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunJournalScriptStorageTests()
        {
            RunBackupTest("Reusable manuscript script generates fourteen entries and is safe by default", root =>
            {
                const string sample =
                    "# 材料物理稿件示例。打开后请先预览，再按本刊要求修改。\n" +
                    "# 以英文双引号界定文字。每条 rule 只占一行。\n" +
                    "# 示范限额不代表实际期刊。按投稿指南调整或删除。\n" +
                    "limit abstract_words 250\nlimit abstract_han 400\nlimit keywords_min 3\nlimit keywords_max 6\n" +
                    "require data\nrequire interests\nrequire contributions\nrequire funding\n\n" +
                    "set latin = [\"ab initio\", \"de novo\", \"ex situ\"]\n" +
                    "rule \"拉丁短语\" $latin -> keep italic nocase fix note \"斜体，保留原文大小写。\"\n\n" +
                    "set methods = [\"afm\", \"xrd\", \"xps\", \"sem\"]\n" +
                    "rule \"测试方法\" $methods -> upper upright fix\n\n" +
                    "rule \"材料写法\" [\"MoS2\", \"WSe2\", \"ReS2\"] -> canonical upright fix\n" +
                    "rule \"术语\" [\"photo-luminescence\", \"electro-luminescence\"] -> [\"photoluminescence\", \"electroluminescence\"] fix\n" +
                    "rule \"图号引用\" \"as depicted in Fig.\" -> \"as depicted in Figure\" fix\n" +
                    "rule \"人工核对\" \"unprecedented\" -> keep nocase note \"请核对证据及比较范围。\"\n";
                var path = Path.Combine(root, "example.mgs");
                JournalScriptFile.Write(path, sample);
                var input = JournalScriptFile.Read(path);
                var rows = JournalScriptCompiler.Compile(input, false);
                CheckBackup(rows.Count == 14 && rows.All(x => !x.AllowFix) &&
                    JournalScriptCompiler.Compile(input, true).Count(r => r.AllowFix) == 13,
                    "shipped script quota or consent");
                using (SettingsManager.UseReadSnapshot(ScriptIntegrationSettings(input)))
                {
                    var findings = CustomScan("ab initio afm mos2 photo-luminescence as depicted in Fig. 3 unprecedented");
                    CheckBackup(findings.Count == 6 && findings.Count(x => x.CanAutoFix) == 5 &&
                        findings.Single(x => x.OriginalText == "mos2").RecommendFix == "MoS2" &&
                        !findings.Single(x => x.OriginalText == "unprecedented").CanAutoFix,
                        "sample applications");
                }
                if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1")
                    JournalScriptFile.Write("work/example-script.mgs", sample);
                return Task.CompletedTask;
            });

            RunBackupTest("Script source round trip, local consent and portable journals are isolated", root =>
            {
                string path = Path.Combine(root, "期刊.json");
                var journal = JournalFileSample();
                journal.RuleScript = JournalScriptCompiler.Example;
                journal.ScriptEnabled = journal.ScriptAllowFix = true;
                var settings = new PluginSettings { ActiveJournalId = journal.Id };
                settings.JournalStandards.Add(journal);
                int count = journal.Rules.Count;
                var expanded = JournalStandards.ActiveForScan(settings);
                CheckBackup(expanded.Rules.Count == count + 5 && expanded.Rules.Skip(count).All(r => r.AllowFix)
                    && ReferenceEquals(expanded, JournalStandards.ActiveForScan(settings)), "compiled view not reused");

                JournalFile.Write(path, journal);
                string json = File.ReadAllText(path, Encoding.UTF8);
                CheckBackup(json.Contains("\"Version\":2") && !json.Contains("script:2:") &&
                    !json.Contains("\"Generated\""), "generated rows leaked to portable file");
                var imported = JournalFile.Read(path);
                CheckBackup(imported.ScriptEnabled && !imported.ScriptAllowFix && imported.RuleScript == journal.RuleScript
                    && imported.Rules.Count == count && JournalStandards.Effective(imported).Rules.Skip(count).All(r => !r.AllowFix),
                    "portable journal inherited consent");
                var copy = JournalStandards.ImportCopy(settings, journal);
                CheckBackup(copy.ScriptEnabled && !copy.ScriptAllowFix && copy.Id != journal.Id &&
                    journal.ScriptAllowFix && copy.Rules[0].Id != journal.Rules[0].Id, "journal clone identity or consent");
                var manual = journal.Rules[0].Copy();
                manual.Note = "changed";
                journal.Rules[0] = manual;
                CheckBackup(ReferenceEquals(JournalStandards.Effective(journal).Rules[0], manual), "stale manual rule");
                foreach (var invalid in new[] {
                    json.Replace("\"Version\":2", "\"Version\":1"),
                    json.Replace("\"ScriptEnabled\":true", "\"ScriptEnabled\":1"),
                    json.Replace("\"ScriptAllowFix\":true", "\"ScriptAllowFix\":null"),
                    json.Replace("\"RuleScript\":", "\"RuleScript\":\"\",\"RuleScript\":"),
                    json.Replace("\"ScriptAllowFix\"", "\"Other\"") })
                {
                    CheckBackup(invalid != json, "test fixture did not change JSON");
                    File.WriteAllText(path, invalid, new UTF8Encoding(false));
                    ExpectJournalFailure(() => JournalFile.Read(path), "invalid script fields");
                }

                SettingsManager.WriteSettings(path, settings);
                var local = SettingsManager.ParseSettings(File.ReadAllText(path), new PluginSettings(), false);
                CheckBackup(JournalStandards.Active(local).ScriptAllowFix, "local approval lost");
                var external = SettingsManager.ReadImport(path, new PluginSettings());
                CheckBackup(!JournalStandards.Active(external).ScriptAllowFix &&
                    JournalStandards.ActiveForScan(external).Rules.Count == count + 5, "external approval restored");
                string script = Path.Combine(root, "规范.mgs");
                JournalScriptFile.Write(script, journal.RuleScript);
                CheckBackup(JournalScriptFile.Read(script) == JournalScriptCompiler.Example, "UTF-8 round trip");
                var before = File.ReadAllBytes(script);
                ExpectJournalFailure(() => JournalScriptFile.Write(script, "a\0b"), "binary input");
                CheckBackup(before.SequenceEqual(File.ReadAllBytes(script)), "invalid overwrite");
                File.WriteAllBytes(script, new byte[] { 0xff, 0xfe, 0x22 });
                ExpectJournalFailure(() => JournalScriptFile.Read(script), "invalid UTF-8");
                File.WriteAllBytes(script, new byte[100000]);
                ExpectJournalFailure(() => JournalScriptFile.Read(script), "oversize");
                return Task.CompletedTask;
            });

            RunBackupTest("Disabled script drafts, malformed programs and combined quotas are transactional", root =>
            {
                string path = Path.Combine(root, "storage.json");
                using (SettingsManager.UseIsolatedFile(path))
                {
                    var draft = SettingsManager.CreateReadSnapshot();
                    var journal = new JournalStandard { Name = "Draft", RuleScript = "rule \"unfinished" };
                    draft.JournalStandards.Add(journal);
                    draft.ActiveJournalId = journal.Id;
                    CheckBackup(SettingsManager.TrySave(draft, out var error), "disabled draft " + error);
                    var before = File.ReadAllBytes(path);
                    var edited = SettingsManager.CreateReadSnapshot();
                    var current = JournalStandards.Active(edited);
                    current.ScriptEnabled = true;
                    CheckBackup(!SettingsManager.TrySave(edited, out error) && error.Contains("1") &&
                        before.SequenceEqual(File.ReadAllBytes(path)), "partial program committed");
                    current.RuleScript = JournalScriptCompiler.Example;
                    for (int i = 0; i < 496; ++i)
                        current.Rules.Add(new JournalRule { Category = "Term", Source = "sample" + i });
                    CheckBackup(!SettingsManager.TrySave(edited, out error) && error.Contains("500") &&
                        before.SequenceEqual(File.ReadAllBytes(path)), "combined quota not enforced");
                    current.Rules.RemoveAt(495);
                    CheckBackup(SettingsManager.TrySave(edited, out error), "valid combined limit " + error);
                    SettingsManager.Load();
                    var active = JournalStandards.Active(SettingsManager.Current);
                    CheckBackup(active.Rules.Count == 495 && JournalStandards.Effective(active).Rules.Count == 500,
                        "expanded rows persisted or dropped");
                }
                return Task.CompletedTask;
            });
        }
    }
}
