using System;
using System.IO;
using System.Linq;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RejectJournalScript(string source, int line)
        {
            foreach (bool allow in new[] { false, true })
            {
                try { JournalScriptCompiler.Compile(source, allow); }
                catch (InvalidDataException error)
                {
                    AssertTrue(error.Message.StartsWith("第 " + line + " 行", StringComparison.Ordinal),
                        "incorrect diagnostic location: " + error.Message);
                    continue;
                }
                throw new InvalidOperationException("accepted invalid journal script at line " + line);
            }
        }

        private static void RunJournalScriptCompilerTests()
        {
            Run("Journal example compiles to independent rules with stable identities and two permission gates", () =>
            {
                string script = JournalScriptCompiler.Example;
                var preview = JournalScriptCompiler.Compile(script, false);
                var live = JournalScriptCompiler.Compile(script.Replace("\r\n", "\n"), true);
                AssertTrue(preview.Count == 5 && preview.All(r => r.Enabled && !r.AllowFix) &&
                    live.All(r => r.AllowFix && r.WholeWord) &&
                    preview.Select(r => r.Id).SequenceEqual(live.Select(r => r.Id)) &&
                    live.Select(r => r.Id).Distinct().Count() == 5 &&
                    live[0].Id == "script:2:1" && live[1].Id == "script:2:2", "identity or script authorization");
                AssertTrue(live[0].Source == "in situ" && live[0].Replacement == "" && live[0].Italic == true &&
                    live[1].Source == "ex situ" && !live[1].MatchCase &&
                    live[2].Source == "shg" && live[2].Replacement == "SHG" && live[2].Italic == false &&
                    live[3].Replacement == "AFM" && !live[3].MatchCase &&
                    live[4].Source == "as shown in Fig." && live[4].Replacement == "as shown in Figure",
                    "sample actions changed");
                preview[0].Source = "changed";
                AssertEqual("in situ", live[0].Source, "shared rule object");
                var manual = JournalScriptCompiler.Compile("rule \"术语\" \"alpha\" -> \"beta\"\n" +
                    "rule \"字体\" \"PL\" -> keep upright\nrule \"提醒\" \"TODO\" -> keep note \"请核对\"", true);
                AssertTrue(manual.All(r => !r.AllowFix && r.MatchCase && r.WholeWord) &&
                    manual[1].Italic == false && manual[2].Replacement == "" && manual[2].Note == "请核对",
                    "global authorization silently enabled a rule");
            });

            Run("Journal literals support Unicode, escaped quotes, comments, mappings and canonical case", () =>
            {
                const string script = "# ignored\rset terms_1 = [\"MoS2\", \"ReS2\"] # comment\r\n" +
                    "rule \"材料\" $terms_1 -> canonical part fix\n" +
                    "rule \"字母\" \"EX SITU\" -> lower\n" +
                    "rule \"映射\" [\"a\", \"b\"] -> [\"A1\", \"B1\"] case fix\n" +
                    "rule \"转义\" \"A#B,[]\" -> \"a\\\\b\\\"c\\u0023\" note \"# literally\" # ending\n" +
                    "rule \"同义词\" [\"hi\", \"hey\"] -> \"hello\" nocase part\n" +
                    "rule \"字面\" \"(a+)+$\" -> keep";
                var rules = JournalScriptCompiler.Compile(script, true);
                AssertTrue(rules.Count == 9 && rules[0].Id == "script:3:1" && rules[0].Replacement == "MoS2" &&
                    rules[1].Replacement == "ReS2" && rules.Take(2).All(r => !r.MatchCase && !r.WholeWord && r.AllowFix) &&
                    rules[2].Replacement == "ex situ" && !rules[2].MatchCase &&
                    rules[3].Replacement == "A1" && rules[4].Replacement == "B1" && rules[4].MatchCase &&
                    rules[5].Source == "A#B,[]" && rules[5].Replacement == "a\\b\"c#" && rules[5].Note == "# literally" &&
                    rules[6].Replacement == "hello" && rules[7].Replacement == "hello" &&
                    rules[8].Source == "(a+)+$", "unexpected macro, comment or string handling");
                AssertEqual(0, JournalScriptCompiler.Compile(" \t# only a comment\n\n", false).Count, "empty script");
            });

            Run("Journal duplicate sources use the effective case policy while many-to-one mappings remain valid", () =>
            {
                const string table = "set terms = [\"shg\", \"SHG\"]\n";
                foreach (string action in new[] { "upper", "lower", "canonical", "keep nocase", "\"other\" nocase" })
                    RejectJournalScript(table + "rule \"缩写\" $terms -> " + action, 2);
                RejectJournalScript("rule \"缩写\" [\"shg\", \"shg\"] -> keep case", 1);
                RejectJournalScript("rule \"缩写\" [\"shg\", \"SHG\"] -> upper fix", 1);
                var rows = JournalScriptCompiler.Compile(table +
                    "rule \"缩写\" $terms -> [\"shared\", \"shared\"] fix\n" +
                    "rule \"简称\" [\"A1\", \"A2\"] -> \"A\" nocase fix", true);
                AssertTrue(rows.Count == 4 && rows.All(r => r.AllowFix) &&
                    rows.Take(2).All(r => r.MatchCase && r.Replacement == "shared") &&
                    rows.Skip(2).All(r => !r.MatchCase && r.Replacement == "A"),
                    "case-sensitive terms or identical targets were rejected");
            });

            Run("Journal malformed statements and contradictory options fail atomically with the source line", () =>
            {
                const string head = "rule \"测试\" \"text\" -> ";
                const string prefix = "# header\r\nrule \"前置\" \"x\" -> keep\r";
                foreach (string statement in new[]
                {
                    "exec(\"x\")", "while true", "set n = []", "set n = [\"x\",]", "set n = [\"x\"] bad",
                    "set n = $n", "set 1n = [\"x\"]", "rule \"词\" $later -> upper", "rule \"词\" \"x\" => keep",
                    "rule \"词\" [\"a\",\"b\"] -> [\"x\"]", "rule \"词\" \"a\" -> [\"x\",\"y\"]",
                    head + "upper case", head + "unknown", head + "keep fix", head + "keep word part",
                    head + "keep italic upright", head + "keep case nocase", head + "lower fix fix",
                    head + "upper note \"a\" note \"b\"", head + "keep note missing", head + "keep; delete()",
                    head + "\"unterminated", head + "\"bad\\q\"", head + "\"\\u12q4\"", head + "\"\"",
                    head + "\"\\u000A\"", head + "\"\\u200B\"", head + "keep\0execute", head + "\"text\" fix",
                    head + "\"" + new string('x', 257) + "\"", "set bad = [\"" + new string('x', 129) + "\"]"
                })
                    RejectJournalScript(prefix + statement, 3);
                RejectJournalScript("set x = [\"a\"]\nset x = [\"b\"]", 2);
                RejectJournalScript("rule \"词\" $n -> upper\nset n = [\"x\"]", 1);
                AssertEqual(1, JournalScriptCompiler.Compile(prefix, false).Count, "a failed invocation leaked state");
            });

            Run("Journal source and list expansion enforce exact limits with bounded input", () =>
            {
                string atLimit = "#" + new string('z', 32767);
                AssertEqual(0, JournalScriptCompiler.Compile(atLimit, true).Count, "exact source budget");
                RejectJournalScript(atLimit + "z", 1);
                RejectJournalScript("#\r\n" + new string('x', 32766), 2);
                string names = string.Join(",", Enumerable.Range(0, 250).Select(i => "\"term" + i + "\""));
                string full = "set terms = [" + names + "]\nrule \"甲\" $terms -> upper\nrule \"乙\" $terms -> keep";
                var rules = JournalScriptCompiler.Compile(full, true);
                AssertTrue(rules.Count == 500 && rules.Select(r => r.Id).Distinct().Count() == 500,
                    "exact expansion budget or unique IDs");
                RejectJournalScript(full + "\nrule \"丙\" \"extra\" -> keep", 4);
                RejectJournalScript("set big = [" + names + "," + names + ",\"last\"]", 1);
            });
        }
    }
}
