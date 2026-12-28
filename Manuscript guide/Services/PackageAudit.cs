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
        internal PackageResult(int files, int read, List<PackageFinding> findings)
        {
            FileCount = files;
            ReadCount = read;
            Findings = findings.AsReadOnly();
            ReviewCount = findings.Count(row => row.Level == "Review");
            UnknownCount = findings.Count(row => row.Level == "Unknown");
        }

        public IReadOnlyList<PackageFinding> Findings { get; }
        public int ReadCount { get; }
        public int FileCount { get; }
        public int ReviewCount { get; }
        public int UnknownCount { get; }
        public bool Complete => ReadCount == FileCount && UnknownCount == 0;
        public string Summary => $"已读取 {ReadCount}/{FileCount} 个文件  ·  待确认 {ReviewCount}  ·  未核验 {UnknownCount}";

        public string ToText()
        {
            var output = new StringBuilder("ManuGuide 交稿文件核对").AppendLine().AppendLine(Summary);
            foreach (var row in Findings)
                output.AppendLine().Append('[').Append(row.Label).Append("] ").AppendLine(row.Title).AppendLine(row.Detail);
            return output.ToString();
        }

        public string ToHtml()
        {
            var output = new StringBuilder("<!doctype html><html lang=\"zh-CN\"><meta charset=\"utf-8\">" +
                "<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">" +
                "<meta http-equiv=\"Content-Security-Policy\" content=\"default-src 'none';style-src 'unsafe-inline'\">" +
                "<title>ManuGuide 交稿文件核对</title><style>" +
                "body{max-width:50rem;margin:2rem auto;padding:0 1rem;font:15px/1.65 'Segoe UI','Microsoft YaHei UI',sans-serif;" +
                "color:#20252e;overflow-wrap:anywhere}h1{font-size:1.5rem}h2{font-size:1rem;margin:0}p{margin:.25rem 0}" +
                "article{border-top:1px solid #ccd5df;padding:.8rem 0;break-inside:avoid}span{color:#165da9;margin-right:.7rem}" +
                ".Review span{color:#8c4600}.Unknown span{color:#933737}header{margin-bottom:1.2rem}</style>" +
                "<body><header><h1>ManuGuide 交稿文件核对</h1><p>").Append(WebUtility.HtmlEncode(Summary)).Append("</p></header>");
            foreach (var row in Findings)
                output.Append("<article class=\"").Append(WebUtility.HtmlEncode(row.Level)).Append("\"><h2><span>")
                    .Append(row.Label).Append("</span>").Append(WebUtility.HtmlEncode(row.Title)).Append("</h2><p>")
                    .Append(WebUtility.HtmlEncode(row.Detail)).Append("</p></article>");
            return output.Append("</body></html>").ToString();
        }
    }

    public static class PackageAudit
    {
        public const int MaxFiles = 20;
        private const int MaxCharacters = 8000000;
        private static readonly string[] Names = { "主稿", "独立图注", "补充材料", "回复信" };

        private sealed class Source
        {
            internal string Name;
            internal PackageReader.Snapshot Snapshot;
            internal PackageReferences.Document Document;
            internal string Error;
        }

        public static PackageResult Run(IReadOnlyList<PackageInput> inputs, CancellationToken token) =>
            Run(inputs, null, token);

        public static PackageResult Run(IReadOnlyList<PackageInput> inputs, JournalStandard journal, CancellationToken token) =>
            Run(inputs, journal, null, token);

        // The caller supplies a snapshot of exceptions. Offline checks never read Word settings.
        public static PackageResult Run(IReadOnlyList<PackageInput> inputs, JournalStandard journal, string acronymExceptions,
            CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var rows = new List<PackageFinding>();
            int count = inputs?.Count ?? 0;
            if (count == 0 || count > MaxFiles || inputs.Any(i => i == null || !Enum.IsDefined(typeof(PackageRole), i.Role)) ||
                inputs.Count(i => i.Role == PackageRole.Main) != 1)
            {
                rows.Add(new PackageFinding("Unknown", "文件角色", "请指定一份主稿。独立图注、补充材料和回复信可选，总计最多 20 个文件。"));
                return new PackageResult(count, 0, rows);
            }

            PackageTerminology terminology = null;
            if (journal != null)
            {
                JournalStandards.Validate(journal, false);
                var frozen = journal.Copy();
                frozen.ClearRepairPermissions();
                terminology = new PackageTerminology(frozen, token);
            }
            var sources = new List<Source>(count);
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            int remaining = MaxCharacters;
            foreach (var item in inputs)
            {
                token.ThrowIfCancellationRequested();
                var source = new Source { Name = Names[(int)item.Role] + " #" + (sources.Count + 1) };
                sources.Add(source);
                try
                {
                    if (remaining <= 0)
                    {
                        source.Error = "本次已达到 800 万字符的读取上限。";
                        continue;
                    }
                    var snapshot = PackageReader.Read(item.Path, token);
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
                    source.Document = PackageReferences.Parse(snapshot.Text, item.Role, source.Name, token);
                    source.Snapshot = snapshot;
                }
                catch (InvalidDataException error) { source.Error = error.Message; }
            }

            var acronyms = inputs.Count(i => i.Role != PackageRole.Response) >= 2
                ? new PackageAcronyms(acronymExceptions, token) : null;
            var documents = new List<PackageReferences.Document>();
            foreach (var source in sources)
            {
                token.ThrowIfCancellationRequested();
                if (source.Error == null && !source.Snapshot.StillCurrent())
                    source.Error = "文件在核对期间发生变化或已无法读取，请保存后重新核对。";
                if (source.Error != null)
                {
                    rows.Add(new PackageFinding("Unknown", source.Name, source.Error));
                    continue;
                }
                var document = source.Document;
                documents.Add(document);
                var visible = source.Snapshot.Text;
                terminology?.Inspect(visible, source.Name, token);
                if (document.Role != PackageRole.Response) acronyms?.Inspect(visible, source.Name, token);
                foreach (var check in SubmissionReadiness.Inspect(visible, token))
                {
                    if (check.Level == SubmissionLevel.Info) continue;
                    rows.Add(new PackageFinding(check.Level == SubmissionLevel.Unknown ? "Unknown" : "Review",
                        source.Name + " · " + check.Title, check.Detail));
                }
                rows.Add(new PackageFinding("Info", source.Name,
                    $"已读取。识别到 {document.Citations.Count} 个不同的引用编号和 {document.Captions.Count} 个不同的图表标题编号。"));
                if (document.Ambiguous)
                    rows.Add(new PackageFinding("Unknown", source.Name + " · 编号范围",
                        "未识别到独立标题或遇到难以拆分的范围、组合图注及非标准编号。请人工核对相关图表。"));
            }

            bool compareAbsences = documents.Count == count && !documents.Any(d => d.Ambiguous);
            PackageReferences.Compare(documents, compareAbsences, rows, token);
            terminology?.AppendTo(rows, token);
            acronyms?.AppendTo(rows, token);
            if (!compareAbsences)
                rows.Add(new PackageFinding("Info", "比对范围受限", "部分输入未能完整核对，已跳过缺失、未引用和编号断档推断。"));
            rows.Add(new PackageFinding("Info", "核对范围",
                "文件按选取顺序匿名标记。仅核对已保存的主文档文字或 UTF-8 文本。补充材料中的普通编号按补图或补表处理。" +
                "回复信不作为图注来源。只比较有明确标签的标题。所有可读文件核对常见占位符、模板语和交叉引用报错。" +
                "段号按提取文字的换行计算，包含空行。图像、版式、页眉页脚、脚注和文本框需另行核对。"));
            token.ThrowIfCancellationRequested();
            // Text and term checks can take time. A change to an earlier file
            // invalidates all cross-file inferences, even if its role stayed the same.
            foreach (var source in sources)
            {
                token.ThrowIfCancellationRequested();
                if (source.Error != null || source.Snapshot.StillCurrent()) continue;
                return new PackageResult(count, 0, new List<PackageFinding> {
                    new PackageFinding("Unknown", source.Name, "文件在比对期间发生变化。已丢弃本组结果，请保存后重新核对。") });
            }
            return new PackageResult(count, documents.Count, rows);
        }
    }
}
