using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text;
using System.Threading;

namespace Manuscript_guide.Services
{
    public enum PackageRole { Main, Captions, Supplement, Response }

    /// <summary>Additional saved-file privacy checks. None preserves the normal submission checks.</summary>
    public enum PackagePrivacyScope { None, Main, All }

    public sealed class PackageInput
    {
        public PackageInput(PackageRole role, string path) { Role = role; Path = path; }
        public PackageRole Role { get; }
        public string Path { get; }
    }

    public sealed class PackageFinding
    {
        internal PackageFinding(string level, string title, string detail, string localHint = null)
        {
            Level = level;
            Title = title;
            Detail = detail;
            LocalHint = localHint;
        }

        // Only the local WPF view may show journal terms or recognized short forms.
        // Never include hints in the public API, clipboard text or shared HTML.
        internal string LocalHint { get; }
        public string Level { get; }
        public string Title { get; }
        public string Detail { get; }
        public string Label => Level == "Info" ? "说明" : Level == "Review" ? "待确认" : "未核验";
    }

    // Exported findings contain only fixed strings, anonymous roles, counts and
    // recognized numeric labels. Never retain the inputs, paths or raw text.
    public sealed class PackageResult
    {
        internal PackageResult(int files, int read, List<PackageFinding> findings,
            List<PackageEvidence> evidence = null, PackagePrivacyScope privacy = PackagePrivacyScope.None)
        {
            PrivacyScope = privacy;
            FileCount = files;
            ReadCount = read;
            Findings = findings.AsReadOnly();
            Evidence = (evidence ?? new List<PackageEvidence>()).AsReadOnly();
            int docx = Evidence.Count(item => item.Evidence.Source == "DOCX" && !item.Evidence.Partial);
            int text = Evidence.Count(item => item.Evidence.Source == "TXT");
            EvidenceSummary = docx + text == 0 ? (Evidence.Count == 0 ? "" : "正文范围未确认") :
                (docx > 0 ? $"DOCX 结构 {docx} 份" : "") +
                (docx > 0 && text > 0 ? " · " : "") +
                (text > 0 ? $"TXT 仅文字 {text} 份" : "") +
                (files > read ? $" · 未完整读取 {files - read} 份" : "");
            if (privacy != PackagePrivacyScope.None)
                EvidenceSummary = PrivacyLabel + (EvidenceSummary.Length == 0 ? "" : "  ·  " + EvidenceSummary);
            ReviewCount = findings.Count(row => row.Level == "Review");
            UnknownCount = findings.Count(row => row.Level == "Unknown");
        }

        public IReadOnlyList<PackageFinding> Findings { get; }
        public IReadOnlyList<PackageEvidence> Evidence { get; }
        public string EvidenceSummary { get; }
        public PackagePrivacyScope PrivacyScope { get; }
        private string PrivacyLabel => PrivacyScope == PackagePrivacyScope.Main ? "文件隐私复查 · 仅主稿" :
            PrivacyScope == PackagePrivacyScope.All ? "文件隐私复查 · 全部文件" : "";
        private const string PrivacyLimits = "TXT 仅查文字。DOCX 另查常规作者属性、批注记录和页眉页脚线索。" +
            "文件名、图片、自引和自定义属性仍需人工核对。未发现线索不代表已匿名。";
        public int ReadCount { get; }
        public int FileCount { get; }
        public int ReviewCount { get; }
        public int UnknownCount { get; }
        public bool Complete => ReadCount == FileCount && UnknownCount == 0;
        public string Summary => $"已读取 {ReadCount}/{FileCount} 个文件  ·  待确认 {ReviewCount}  ·  未核验 {UnknownCount}";

        public string ToText()
        {
            var output = new StringBuilder("ManuGuide 交稿文件核对").AppendLine().AppendLine(Summary);
            if (PrivacyScope != PackagePrivacyScope.None)
                output.AppendLine().AppendLine(PrivacyLabel).AppendLine(PrivacyLimits);
            foreach (var row in Findings)
                output.AppendLine().Append('[').Append(row.Label).Append("] ").AppendLine(row.Title).AppendLine(row.Detail);
            return output.ToString();
        }

        // The pane, local hints and the private-data-free HTML use the same stable row numbers.
        internal PackageFinding[] OrderedFindings => Findings.OrderBy(row =>
            row.Level == "Unknown" ? 0 : row.Level == "Review" ? 1 : 2).ToArray();

        public string ToHtml() => RenderHtml(false);

        /// <summary>Share only outstanding review items and unverified coverage, with the original item numbers.</summary>
        public string ToPendingHtml() => RenderHtml(true);

        private string RenderHtml(bool pendingOnly)
        {
            var output = new StringBuilder("<!doctype html><html lang=\"zh-CN\"><head><meta charset=\"utf-8\">" +
                "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">" +
                "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none';style-src 'unsafe-inline'\">" +
                "<title>ManuGuide 交稿文件核对</title><style>" +
                ":root{color-scheme:light dark;--bg:#fff;--ink:#202124;--muted:#505968;--line:#dce1e6;" +
                "--link:#155ea2;--review:#895000;--unknown:#ab352b}" +
                "@media(prefers-color-scheme:dark){:root{--bg:#202124;--ink:#f3f3f3;--muted:#c4cbd4;--line:#474c52;" +
                "--link:#89c9ff;--review:#ffc36a;--unknown:#ffa198}}" +
                "body{max-width:48rem;margin:auto;padding:1.6rem clamp(1rem,5vw,3rem) 3rem;" +
                "font:16px/1.65 'Segoe UI','Microsoft YaHei UI',sans-serif;background:var(--bg);color:var(--ink);overflow-wrap:anywhere}" +
                "header{border-top:3px solid var(--link);padding-top:1rem}h1{font-size:1.65rem;margin:.15rem 0 .5rem}" +
                "h2{font-size:1.18rem;margin:1.6rem 0 .3rem}h3{font-size:1rem;margin:0}p{margin:.15rem 0}" +
                "small,article p{color:var(--muted)}small{font-size:.9rem}nav{display:flex;gap:.4rem 1.25rem;flex-wrap:wrap;margin:.9rem 0}" +
                "a{color:var(--link);text-underline-offset:.25em}a:focus-visible{outline:2px solid;outline-offset:3px}" +
                "article{border-top:1px solid var(--line);padding:.8rem 0;break-inside:avoid}" +
                "span{color:var(--link);margin-right:.75rem;font-variant-numeric:tabular-nums}" +
                ".Review span{color:var(--review)}.Unknown span{color:var(--unknown)}section{scroll-margin-top:1rem}" +
                "@media print{:root{color-scheme:light;--bg:white;--ink:black;--muted:#222;--line:#ccc;--link:#123;--review:#543;--unknown:#521}" +
                "nav{display:none}body{padding:0;font-size:11pt}h2,h3{break-after:avoid}}" +
                "</style></head><body><header><small>ManuGuide</small><h1>交稿文件核对</h1><p>")
                .Append(WebUtility.HtmlEncode(Summary)).Append("</p>");
            if (EvidenceSummary.Length != 0)
                output.Append("<small>").Append(WebUtility.HtmlEncode(EvidenceSummary)).Append("</small>");
            if (PrivacyScope != PackagePrivacyScope.None)
                output.Append("<p>").Append(PrivacyLimits).Append("</p>");
            // Unknown and Review precede Info in both views, preserving full-report numbers.
            var groups = OrderedFindings.Where(row => !pendingOnly || row.Level != "Info")
                .GroupBy(row => row.Level).ToList();
            if (pendingOnly)
            {
                output.Append("<p><strong>仅列待办</strong> · 包含全部未核验和待确认项目，省略说明项。")
                    .Append("仅限所选文件的已保存内容，实时修订、未保存的更改与版式请在 Word 中另查。</p>");
                if (groups.Count == 0)
                    return output.Append("</header><main><p>本次所选范围内没有待办项。请另行确认期刊的其他要求。</p></main></body></html>").ToString();
            }
            string Heading(string level) => level == "Unknown" ? "未核验" : level == "Review" ? "待确认" : "范围与说明";
            string Anchor(string level) => level == "Unknown" ? "unknown" : level == "Review" ? "review" : "scope";
            output.Append("<nav aria-label=\"核对清单目录\">");
            foreach (var group in groups)
                output.Append("<a href=\"#").Append(Anchor(group.Key)).Append("\">").Append(Heading(group.Key))
                    .Append(" (").Append(group.Count()).Append(")</a>");
            output.Append("</nav></header><main>");
            int number = 0;
            foreach (var group in groups)
            {
                output.Append("<section id=\"").Append(Anchor(group.Key)).Append("\"><h2>").Append(Heading(group.Key)).Append("</h2>");
                foreach (var row in group)
                    output.Append("<article class=\"").Append(WebUtility.HtmlEncode(row.Level)).Append("\"><h3><span>")
                        .Append(++number).Append(" · ").Append(row.Label).Append("</span>").Append(WebUtility.HtmlEncode(row.Title))
                        .Append("</h3><p>").Append(WebUtility.HtmlEncode(row.Detail)).Append("</p></article>");
                output.Append("</section>");
            }
            return output.Append("</main></body></html>").ToString();
        }
    }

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
