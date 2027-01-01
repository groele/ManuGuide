using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;

namespace Manuscript_guide.Services
{
    public static class PackageAudit
    {
        public const int MaxFiles = 20;
        private const int MaxCharacters = 8000000;
        private static readonly string[] Names = { "主稿", "独立图注", "补充材料", "回复信" };
        internal static string RoleName(PackageRole role) => Names[(int)role];

        private sealed class Source
        {
            internal string Name;
            internal int Position;
            internal PackageRole Role;
            internal PackageReader.Snapshot Snapshot;
            internal List<PackageFinding> Privacy;
            internal PackageReferences.Document Document;
            internal string Error;
        }

        public static PackageResult Run(IReadOnlyList<PackageInput> inputs, CancellationToken token) =>
            Run(inputs, null, token);

        public static PackageResult Run(IReadOnlyList<PackageInput> inputs, JournalStandard journal, CancellationToken token) =>
            Run(inputs, journal, null, token);

        // The caller supplies a snapshot of exceptions. Offline checks never read Word settings.
        public static PackageResult Run(IReadOnlyList<PackageInput> inputs, JournalStandard journal, string acronymExceptions,
            CancellationToken token) => RunSelected(inputs, journal, acronymExceptions, true, true, token);

        internal static PackageResult RunSelected(IReadOnlyList<PackageInput> inputs, JournalStandard journal, string acronymExceptions,
            bool inspectTerms, bool inspectFiles, CancellationToken token, bool inspectMain = false,
            PackageReader.FileStamp[] stamps = null, PackagePrivacyScope privacy = PackagePrivacyScope.None)
        {
            token.ThrowIfCancellationRequested();
            if (privacy != PackagePrivacyScope.None && privacy != PackagePrivacyScope.Main && privacy != PackagePrivacyScope.All)
                throw new ArgumentOutOfRangeException(nameof(privacy));
            var rows = new List<PackageFinding>();
            int count = inputs?.Count ?? 0;
            // This optional, caller-owned buffer is used only by the local window.
            // Incomplete or aborted runs must not leave reusable file identities.
            if (stamps != null)
            {
                if (stamps.Length != count) throw new ArgumentException(nameof(stamps));
                Array.Clear(stamps, 0, count);
            }
            // Freeze role and order before the first potentially slow file read.
            if (count > 0 && count <= MaxFiles) inputs = inputs.ToArray();
            if (count == 0 || count > MaxFiles || inputs.Count != count || inputs.Any(i => i == null || !Enum.IsDefined(typeof(PackageRole), i.Role)) ||
                inputs.Count(i => i.Role == PackageRole.Main) != 1)
            {
                rows.Add(new PackageFinding("Unknown", "文件角色", "请指定一份主稿。主稿与全部附件合计最多 20 个文件。"));
                return new PackageResult(count, 0, rows, privacy: privacy);
            }

            PackageTerminology terminology = null;
            PackageRequirements requirements = null;
            JournalStandard frozen = null;
            if (journal != null && (inspectTerms || inspectFiles || inspectMain))
            {
                JournalStandards.Validate(journal, false);
                frozen = journal.Copy();
                frozen.ClearRepairPermissions();
                var policy = frozen.PolicyForSubmission();
                if (inspectFiles && policy.FileRules.Count != 0)
                    requirements = new PackageRequirements(policy, inputs);
                // A submission plan does not imply a terminology policy. Preserve the
                // legacy package-only diagnostic when users supplied an empty word list.
                if (inspectTerms && ((!inspectMain && !policy.NeedsSubmission37) ||
                    frozen.ForScan().Rules.Any(rule => rule.Enabled)))
                    terminology = new PackageTerminology(frozen, token);
            }
            var sources = new List<Source>(count);
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int remaining = MaxCharacters;
            foreach (var item in inputs)
            {
                token.ThrowIfCancellationRequested();
                var source = new Source { Name = Names[(int)item.Role] + " #" + (sources.Count + 1),
                    Role = item.Role, Position = sources.Count + 1 };
                sources.Add(source);
                try
                {
                    if (remaining <= 0)
                    {
                        source.Error = "本次已达到 800 万字符的读取上限。";
                        continue;
                    }
                    if (privacy == PackagePrivacyScope.All ||
                        (privacy == PackagePrivacyScope.Main && item.Role == PackageRole.Main))
                        source.Privacy = new List<PackageFinding>();
                    var snapshot = PackageReader.Read(item.Path, token, source.Privacy);
                    if (!seen.Add(snapshot.Path))
                    {
                        source.Error = "同一文件只能选择一次，请检查重复选择与角色。";
                        continue;
                    }
                    remaining -= snapshot.Text.Length;
                    if (remaining < 0)
                    {
                        source.Error = "包含该文件将超过本次 800 万字符上限，请分组核对。";
                        continue;
                    }
                    source.Snapshot = snapshot;
                    if (!snapshot.Evidence.Partial)
                        source.Document = PackageReferences.Parse(snapshot.Text, item.Role, source.Name, token);
                }
                catch (InvalidDataException error) { source.Error = error.Message; }
            }

            var acronyms = inputs.Count(i => i.Role != PackageRole.Response) >= 2
                ? new PackageAcronyms(acronymExceptions, token) : null;
            var documents = new List<PackageReferences.Document>();
            var evidence = new List<PackageEvidence>(count);
            foreach (var source in sources)
            {
                token.ThrowIfCancellationRequested();
                if (source.Error == null && !source.Snapshot.MetadataCurrent(token))
                    source.Error = "文件在核对期间发生变化或已无法读取，请保存后重新核对。";
                if (source.Error != null)
                {
                    rows.Add(new PackageFinding("Unknown", source.Name, source.Error));
                    continue;
                }
                var observed = source.Snapshot.Evidence;
                evidence.Add(new PackageEvidence(source.Position, source.Role, observed));
                if (source.Privacy != null)
                    AppendPrivacy(source, rows, inspectMain && source.Role == PackageRole.Main, token);
                if (observed.Partial)
                {
                    rows.Add(new PackageFinding("Unknown", source.Name + " · 正文范围", observed.Summary));
                    continue;
                }
                if (observed.Revisions > 0)
                    rows.Add(new PackageFinding("Review", source.Name + " · 未决修订", DocumentEvidence.RevisionNotice));
                var document = source.Document;
                documents.Add(document);
                var visible = source.Snapshot.Text;
                requirements?.Inspect(source.Role, source.Name, visible, token);
                terminology?.Inspect(visible, source.Name, token);
                if (document.Role != PackageRole.Response) acronyms?.Inspect(visible, source.Name, token);
                // Run the submission checks against this exact main-story snapshot. The
                // final freshness pass below also covers the time spent on those checks.
                if (inspectMain && source.Role == PackageRole.Main)
                    SubmissionPackage.AppendMain(rows, visible, source.Name, frozen, token);
                else
                {
                    foreach (var check in SubmissionReadiness.Inspect(visible, token))
                    {
                        if (check.Level == SubmissionLevel.Info) continue;
                        rows.Add(new PackageFinding(check.Level == SubmissionLevel.Unknown ? "Unknown" : "Review",
                            source.Name + " · " + check.Title, check.Detail));
                    }
                }
                rows.Add(new PackageFinding("Info", source.Name,
                    observed.Summary + $"识别到 {document.Citations.Count} 个不同的引用编号和 {document.Captions.Count} 个不同的图表标题编号。"));
                if (document.Ambiguous)
                    rows.Add(new PackageFinding("Unknown", source.Name + " · 编号范围",
                        "未识别到独立标题或遇到难以拆分的范围、组合图注及非标准编号。请人工核对相关图表。"));
            }

            requirements?.AppendTo(rows);
            bool compareAbsences = documents.Count == count && !documents.Any(d => d.Ambiguous) &&
                (requirements == null || requirements.CanCompareAbsences);
            PackageReferences.Compare(documents, compareAbsences, rows, token);
            terminology?.AppendTo(rows, token);
            acronyms?.AppendTo(rows, token);
            if (!compareAbsences)
                rows.Add(new PackageFinding("Info", "比对范围受限", requirements?.CanCompareAbsences == false
                    ? "交稿文件缺少附件、角色待确认或正文重复，已跳过图表缺失、未引用和编号断档推断。"
                    : "部分输入未能完整核对，已跳过缺失、未引用和编号断档推断。"));
            if (evidence.Any(item => item.Evidence.Source == "DOCX"))
                rows.Add(new PackageFinding("Info", "DOCX 统计口径", DocumentEvidence.DocxScope));
            rows.Add(new PackageFinding("Info", "核对范围",
                "文件按选取顺序匿名标记。图表核对基于已保存的主文档文字或 UTF-8 文本。补充材料中的普通编号按补图或补表处理。" +
                "回复信不作为图注来源。只比较有明确标签的标题。所有可读文件核对常见占位符、模板语和交叉引用报错。" +
                "段号按提取文字的换行计算，包含空行。图像、版式、脚注和文本框需另行核对。" +
                (privacy == PackagePrivacyScope.None ? "页眉页脚未核对。" : "页眉页脚只核对常规身份线索。")));
            token.ThrowIfCancellationRequested();
            // Text and term checks can take time. A change to an earlier file
            // invalidates all cross-file inferences, even if its role stayed the same.
            // Later attachments may take longer to read than a main file. Recheck
            // metadata across the entire set after the last content verification.
            for (int pass = 0; pass < 2; ++pass)
            {
                foreach (var source in sources)
                {
                    token.ThrowIfCancellationRequested();
                    if (source.Error != null) continue;
                    bool current = pass == 0 ? source.Snapshot.StillCurrent(token) : source.Snapshot.MetadataCurrent(token);
                    if (!current)
                        return new PackageResult(count, 0, new List<PackageFinding> {
                            new PackageFinding("Unknown", source.Name, "文件在比对期间发生变化。已丢弃本组结果，请保存后重新核对。") }, privacy: privacy);
                }
            }
            if (stamps != null)
                foreach (var source in sources)
                    if (source.Error == null) stamps[source.Position - 1] = source.Snapshot.Stamp;
            return new PackageResult(count, documents.Count, rows, evidence, privacy);
        }

        private static void AppendPrivacy(Source source, List<PackageFinding> rows,
            bool mainTextAlreadyCovered, CancellationToken token)
        {
            string prefix = source.Name + " · ";
            foreach (var finding in source.Privacy)
                rows.Add(new PackageFinding(finding.Level, prefix + finding.Title, finding.Detail));
            var evidence = source.Snapshot.Evidence;
            if (evidence.HiddenRuns > 0)
                rows.Add(new PackageFinding("Review", prefix + "隐藏文字",
                    "主文档含显式隐藏文字。请在 Word 中显示隐藏文字并确认是否包含身份信息。"));
            // The main submission pass already covers visible-text privacy.
            // Unresolved main stories must never yield an absence claim.
            if (mainTextAlreadyCovered || evidence.Partial) return;
            foreach (var check in SubmissionBlind.InspectBlindText(source.Snapshot.Text, token))
            {
                if (check.RuleId == "blind.boundary") continue;
                string level = check.Level == SubmissionLevel.Info ? "Info" :
                    check.Level == SubmissionLevel.Unknown ? "Unknown" : "Review";
                rows.Add(new PackageFinding(level, prefix + check.Title, check.Detail));
            }
        }
    }
}
