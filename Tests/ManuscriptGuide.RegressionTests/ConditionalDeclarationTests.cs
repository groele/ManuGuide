using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunConditionalDeclarationTests()
        {
            var token = CancellationToken.None;
            SubmissionPolicy Policy(string source)
            {
                var rules = JournalScriptCompiler.CompilePlan(source, false, out var policy);
                AssertTrue(rules.Count == 0, "declarations must not generate edits");
                return policy;
            }
            List<SubmissionCheck> Check(string source, string text) =>
                ConditionalDeclarations.Inspect(text, Policy(source), token);
            SubmissionReport Report(string source, string text, SubmissionReport previous = null) =>
                SubmissionReport.Analyze(DateTime.UtcNow, new List<SubmissionCheck>(), text, token,
                    "synthetic", "PRIVATE_STANDARD", Policy(source), true, previous);
            SubmissionCheck Find(IEnumerable<SubmissionCheck> rows, string suffix) =>
                rows.Single(row => row.RuleId == "declaration." + suffix);

            Run("Conditional declarations are opt-in, validate applicability and skip unrelated study factors", () =>
            {
                const string body = "Introduction\nA synthetic manuscript.";
                AssertTrue(!SubmissionProviders.For(Policy("checks configured"), true)
                    .Any(p => p.Id == "declarations.conditional"), "legacy workflow changed");
                foreach (string bad in new[] { "article thesis", "article review\narticle research", "study humans",
                    "study humans perhaps", "study animals no\nstudy animals yes", "study data yes fix" })
                {
                    try { Policy(bad); throw new Exception("invalid factor accepted"); }
                    catch (InvalidDataException) { }
                }
                var rows = Check("article review\nstudy humans unknown\nstudy animals no", body);
                AssertTrue(rows.Count == 2 && Find(rows, "humans").Level == SubmissionLevel.Unknown &&
                    Find(rows, "animals").Level == SubmissionLevel.Info && Find(rows, "animals").Detail.Contains("未检查") &&
                    Check("article research", body).Single().Level == SubmissionLevel.Unknown, "implicit inference or false pass");
            });

            Run("Independent human, participation, animal and publication evidence stays anonymous in reports", () =>
            {
                const string source = "study humans yes\nstudy animals yes\nstudy publication yes";
                const string body = "Methods\r\nEthics approval\r\nThe study was approved by the PRIVATE_REVIEW_BOARD.\r\n" +
                    "All participants provided written informed consent.\r\n动物伦理审批：本实验获得动物伦理委员会批准。\r\n" +
                    "Consent for publication: Written consent was obtained from the patient.\r\nReferences\r\n[1] PRIVATE_SOURCE";
                var report = Report(source, body);
                var group = report.Groups.Single(g => g.Provider.Id == "declarations.conditional");
                AssertTrue(group.Rows.Count == 4 && group.Rows.Select(r => r.RuleId).Distinct().Count() == 4,
                    "missing or duplicate independent declaration checks");
                AssertTrue(group.Rows.All(r => r.Level == SubmissionLevel.Info),
                    "unexpected declaration states: " + string.Join(", ", group.Rows.Select(r => r.RuleId + "=" + r.Level)));
                AssertTrue(!report.ToHtml().Contains("PRIVATE"), "blind report disclosed declaration text");
                AssertTrue(Find(group.Rows, "humans").Detail.Contains("第 3 段"), "wrong approval location");
                var animal = Check(source, "The animal ethics committee approved the study.");
                AssertTrue(Find(animal, "animals").Level == SubmissionLevel.Info &&
                    Find(animal, "humans").Level != SubmissionLevel.Info, "animal approval counted as human approval");
                var published = Check(source, "Written informed consent for publication was obtained.");
                AssertTrue(Find(published, "publication").Level == SubmissionLevel.Info &&
                    Find(published, "consent").Level != SubmissionLevel.Info, "publication consent reused for participation");
            });

            Run("Draft, denial, waiver, empty headings and reference-only evidence cannot clear declarations", () =>
            {
                const string source = "study humans yes\nstudy data yes";
                foreach (string text in new[] {
                    "Ethics approval\nInformed consent\nData availability\n5. References\nThe ethics committee approved the protocol.\nWritten informed consent was obtained.\nData available on request.",
                    "伦理审批：待补充\n知情同意：患者未签署知情同意书。\n数据可用性：不适用。",
                    "Ethical approval was not granted.\nNo informed consent was obtained.\nData availability: TBD",
                    "Ethics approval: approved by [insert name]\nThe requirement for informed consent was waived.\nData availability: [insert repository]",
                    "Methods\nResults\n6、引用文献\nThe ethics committee approved the protocol.\nWritten informed consent was obtained.\nData are available at https://example.invalid/."
                })
                    AssertTrue(Check(source, text).All(r => r.Level != SubmissionLevel.Info), "unusable declaration accepted");
            });

            Run("Article type activates precise publication and registration checks without concealing conflicts", () =>
            {
                AssertTrue(Check("article case_report", "Informed consent was obtained.").Single().Level != SubmissionLevel.Info &&
                    Check("article case_report", "已征得患者的发表同意。").Single().Level == SubmissionLevel.Info &&
                    Check("article case_report\nstudy publication no", "Report").Single().Level == SubmissionLevel.Unknown,
                    "case report ignored publication consent or conflicting choice");
                foreach (string text in new[] { "Trial registration", "Trial registration: NCT00000000",
                    "The trial was not registered. NCT12345678", "NCT12345678 is a related study.",
                    "Registration: NCT123456789", "Registration: [insert number]" })
                    AssertTrue(Check("article clinical_trial", text).Single().Level != SubmissionLevel.Info, "unconfirmed registration accepted");
                foreach (string text in new[] { "Trial registration\nNCT12345678", "本研究已注册，注册号为ChiCTR2300012345。",
                    "The trial was registered as ISRCTN12345678." })
                    AssertTrue(Check("article clinical_trial", text).Single().Level == SubmissionLevel.Info, "recognized registration missed");
                AssertTrue(Check("article clinical_trial\nstudy clinical no", "Report").Single().Level == SubmissionLevel.Unknown,
                    "registration conflict lost");
            });

            Run("Combined headings need separate decisions and do not treat receipt of a protocol as approval", () =>
            {
                const string source = "study humans yes";
                var approval = Check(source, "Ethics approval and consent to participate\nEthics approval was obtained from the IRB.");
                AssertTrue(Find(approval, "humans").Level == SubmissionLevel.Info &&
                    Find(approval, "consent").Level != SubmissionLevel.Info, "one approval cleared two declarations");
                foreach (string text in new[] { "The ethics committee received our protocol.",
                    "本研究经伦理委员会审查，尚未决定。", "本研究没有获得伦理批准。", "Approval has been requested from the IRB." })
                    AssertTrue(Find(Check(source, text), "humans").Level != SubmissionLevel.Info, "approval inferred");
                var yes = Check(source, "本研究经医院伦理委员会审查批准。\n参与者均签署了知情同意书。");
                AssertTrue(yes.All(r => r.Level == SubmissionLevel.Info), "Chinese affirmative declarations missed");
            });

            Run("Separate decisions in one paragraph keep waivers local and combined titles do not supply answers", () =>
            {
                const string policy = "study humans yes\nstudy data yes";
                foreach (string body in new[] {
                    "Ethics approval: The protocol was approved by the IRB. Informed consent was waived; data are available on request.",
                    "伦理审批：本研究已获批准；知情同意已获豁免。数据可从作者处获取。" })
                {
                    var rows = Check(policy, body);
                    AssertTrue(Find(rows, "humans").Level == SubmissionLevel.Info &&
                        Find(rows, "consent").Level == SubmissionLevel.Review &&
                        Find(rows, "data").Level == SubmissionLevel.Info, "one waiver affected an independent decision");
                }
                foreach (string body in new[] {
                    "Ethics approval and consent to participate: Ethics approval was granted by the IRB.",
                    "Informed consent\nThe ethics committee granted approval." })
                {
                    var rows = Check(policy, body);
                    AssertTrue(Find(rows, "humans").Level == SubmissionLevel.Info &&
                        Find(rows, "consent").Level != SubmissionLevel.Info, "an approval doubled as consent");
                }
                var publication = Check("study humans yes\nstudy publication yes",
                    "Consent for publication\nWritten consent was obtained.");
                AssertTrue(Find(publication, "publication").Level == SubmissionLevel.Info &&
                    Find(publication, "consent").Level != SubmissionLevel.Info, "publication-only consent reused");
            });

            Run("Missing destinations, placeholder fields and future decisions remain open for review", () =>
            {
                foreach (string body in new[] {
                    "Data are available at.", "Data are available from [repository URL].",
                    "Data availability: https://", "Data availability: DOI: 10.", "Data are available at https://",
                    "Data will be deposited in [repository].", "数据已上传至【链接】。", "数据将公开提供。" })
                    AssertTrue(Check("study data yes", body).Single().Level != SubmissionLevel.Info, "empty data pointer accepted");
                foreach (string body in new[] {
                    "Ethics approval: The study will be approved by the board.",
                    "Ethical approval was obtained from <name>.", "本研究拟获得伦理批准。", "伦理审批：审批中。",
                    "The ethics committee hasn't approved the protocol.", "该研究未被伦理委员会批准。" })
                    AssertTrue(Find(Check("study humans yes", body), "humans").Level != SubmissionLevel.Info,
                        "future or generic decision accepted");
                AssertTrue(Find(Check("study humans yes", "Ethics approval: Granted."), "humans").Level == SubmissionLevel.Info &&
                    Check("article clinical_trial", "Trial registration: No. NCT12345678").Single().Level == SubmissionLevel.Info,
                    "short approval or registration number split into unrelated fragments");
                foreach (string body in new[] { "Data are available on request.", "Data are publicly available without restrictions.",
                    "Data availability: https://example.org/record/23", "数据可用性：可按需获取。" })
                    AssertTrue(Check("study data yes", body).Single().Level == SubmissionLevel.Info, "valid short pointer lost");
            });

            Run("Conflicting disclosure clues retain both paragraph numbers and keep source text private", () =>
            {
                const string policy = "study data yes";
                foreach (string body in new[] {
                    "Data are available upon request from PRIVATE_PERSON.\nThese data cannot be shared.",
                    "数据暂不公开。\n数据已上传至 PRIVATE_ARCHIVE。", "Data are unavailable.\nData are available from PRIVATE_REPO." })
                {
                    var report = Report(policy, body);
                    var row = Find(report.Groups.SelectMany(g => g.Rows), "data");
                    AssertTrue(row.Level == SubmissionLevel.Review && row.Detail.Contains("第 1 段") &&
                        row.Detail.Contains("第 2 段") && !report.ToHtml().Contains("PRIVATE"), "conflict lost or body leaked");
                }
                var neutral = Check(policy, "Missing data were not imputed.\nData are available on request.").Single();
                AssertTrue(neutral.Level == SubmissionLevel.Info, "ordinary data analysis confused with data access");
            });

            Run("Study data owns one check, preserves independent requirements and changes reuse inputs", () =>
            {
                const string body = "Methods\nData availability: Data are available upon reasonable request.";
                var first = Report("study data yes\nrequire data", body);
                var rows = first.Groups.SelectMany(g => g.Rows).Where(r => r.Title == "数据可用性").ToList();
                AssertTrue(rows.Count == 1 && Find(rows, "data").Level == SubmissionLevel.Info, "duplicate data finding");
                var next = Report("study data no\nrequire data", body, first);
                var changed = next.Groups.SelectMany(g => g.Rows).ToList();
                AssertTrue(Find(changed, "data").Level == SubmissionLevel.Unknown &&
                    changed.Any(r => r.RuleId == "statement.data") && !next.SameProfile(first),
                    "mandatory data statement lost when applicability changed");
                var unknown = Report("study data unknown", body, next);
                AssertTrue(Find(unknown.Groups.SelectMany(g => g.Rows), "data").Level == SubmissionLevel.Unknown &&
                    !unknown.Groups.SelectMany(g => g.Rows).Any(r => r.RuleId == "statement.data"), "stale summary");
            });

            Run("Declaration limits and cancellation never convert partial evidence into approval", () =>
            {
                var policy = Policy("study animals yes");
                foreach (string text in new[] { null, "   ", new string('a', 2000001),
                    new string('\n', 50001), new string('a', 16385), "References\nAnimal ethics approval granted." })
                    AssertTrue(ConditionalDeclarations.Inspect(text, policy, token).Single().Level == SubmissionLevel.Unknown,
                        "incomplete coverage presented as an answer");
                try
                {
                    ConditionalDeclarations.Inspect("Report", policy, new CancellationToken(true));
                    throw new Exception("declaration cancellation ignored");
                }
                catch (OperationCanceledException) { }
            });
        }
    }
}
