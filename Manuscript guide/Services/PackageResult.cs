using System.Collections.Generic;
using System.Linq;
using System.Net;
using System.Text;

namespace Manuscript_guide.Services
{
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
}
