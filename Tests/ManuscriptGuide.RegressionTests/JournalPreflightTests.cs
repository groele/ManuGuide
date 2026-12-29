using System;
using System.Linq;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunJournalPreflightTests()
        {
            JournalStandard Profile(string source = "") => new JournalStandard
            {
                Name = "SECRET_PROFILE", RuleScript = source, ScriptEnabled = source.Length != 0
            };
            JournalRule Rule(string target, bool? italic = null) => new JournalRule
            {
                Category = "SECRET_TYPE", Source = "Secret_Name", Replacement = target, MatchCase = false,
                Note = "SECRET_NOTE", Italic = italic, WholeWord = true
            };
            Run("Profile preflight distinguishes schema version from required scope support", () =>
            {
                var plain = Profile();
                var empty = JournalPreflight.Inspect(plain);
                AssertTrue(empty.FileVersion == 1 && empty.WarningCount == 1, "empty plan looked active");
                var plan = Profile("limit body_words 4000\n# scope exclude_methods");
                var data = JournalPreflight.Inspect(plan);
                AssertTrue(data.FileVersion == 2 && data.Compatibility == "3.0+" && data.Requirements == 1,
                    "comment treated as a directive");
                plan.RuleScript += "\nscope exclude_methods";
                data = JournalPreflight.Inspect(plan);
                AssertTrue(data.FileVersion == 2 && data.Compatibility == "3.4+" && data.Requirements == 2,
                    "v2 is not a capability check");
                plain.GuidelineSource = "SECRET_URL";
                data = JournalPreflight.Inspect(plain);
                AssertTrue(data.FileVersion == 3 && data.Compatibility == "3.4+" &&
                    !(data.Summary + data.Details).Contains("SECRET"), "provenance exposed or misclassified");
            });
            Run("Disabled invalid script stays disabled, localized and private in diagnostics", () =>
            {
                var plan = Profile("# unrelated\n\nNOT_VALID SECRET_PAYLOAD");
                plan.ScriptEnabled = false;
                var data = JournalPreflight.Inspect(plan);
                AssertTrue(!plan.ScriptEnabled && data.Compatibility == "待核实" && data.WarningCount > 0 &&
                    data.Details.Contains("第 3 行") && !data.Details.Contains("SECRET") &&
                    data.ActiveRules == 0 && data.Requirements == 0, "disabled draft changed or leaked");
                plan.RuleScript = "# SECRET_COMMENT";
                data = JournalPreflight.Inspect(plan);
                AssertTrue(data.Details.Contains("没有可执行") && !data.Details.Contains("SECRET") &&
                    !data.Details.Contains("可生成"), "empty draft offered for activation");
                plan.RuleScript = "scope include_captions";
                data = JournalPreflight.Inspect(plan);
                AssertTrue(data.Compatibility == "3.4+" && data.Requirements == 0 &&
                    data.Details.Contains("本次未执行"), "disabled scope executed or lost");
            });
            Run("Profile preflight matches manual and generated duplicates without conflating case or boundaries", () =>
            {
                var plan = Profile("rule \"SECRET_CAT\" \"secret_name\" -> \"NAME\" word nocase fix");
                var manual = Rule("NAME");
                manual.AllowFix = plan.ScriptAllowFix = true;
                plan.Rules.Add(manual);
                var off = Rule("OTHER"); off.Enabled = false; plan.Rules.Add(off);
                var sensitive = Rule("OTHER"); sensitive.MatchCase = true; plan.Rules.Add(sensitive);
                var part = Rule("OTHER"); part.WholeWord = false; plan.Rules.Add(part);
                var data = JournalPreflight.Inspect(plan);
                AssertTrue(data.DuplicateCount == 1 && data.ConflictCount == 0 && data.ActiveRules == 4 &&
                    data.Details.Contains("手工第 1 条") && data.Details.Contains("脚本第 1 行") &&
                    !data.Details.Contains("NAME") && plan.ScriptAllowFix && manual.AllowFix, "wrong matching key or permissions");
            });
            Run("Profile preflight checks word and italic conflicts separately and bounds output", () =>
            {
                var plan = Profile();
                plan.Rules.Add(Rule("", true));
                plan.Rules.Add(Rule("NORMAL"));
                plan.Rules.Add(Rule("CHANGED"));
                plan.Rules.Add(Rule("", false));
                for (int i = 0; i < 496; i++) plan.Rules.Add(Rule("CHANGED"));
                var data = JournalPreflight.Inspect(plan);
                AssertTrue(data.ActiveRules == 500 && data.ConflictCount == 2 && data.DuplicateCount == 496 &&
                    data.Details.Length < 1200 && data.Details.Contains("另有") &&
                    !data.Details.Contains("CHANGED"), "unbounded or incomplete duplicate analysis");
            });
        }
    }
}
