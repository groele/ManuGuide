using System;
using System.Collections.Generic;
using System.Globalization;

namespace Manuscript_guide.Services
{
    /// <summary>Read-only observations about the main story. Null means unobserved, never zero.</summary>
    public sealed class DocumentEvidence
    {
        public string Source { get; }
        public int? Paragraphs { get; }
        public int? Tables { get; }
        public int? TableParagraphs { get; }
        public int? CaptionStyles { get; }
        public int? LanguageRuns { get; }
        public int? HiddenRuns { get; }
        public int? Revisions { get; }
        public bool Partial { get; }

        internal DocumentEvidence(string source, int? paragraphs, int? tables, int? tableParagraphs,
            int? captionStyles, int? languageRuns, int? hiddenRuns, int? revisions, bool partial = false)
        {
            if (source != "DOCX" && source != "TXT" && source != "Word" && source != "Text")
                throw new ArgumentException("不支持的文档来源。", nameof(source));
            Source = source;
            Paragraphs = paragraphs;
            Tables = tables;
            TableParagraphs = tableParagraphs;
            CaptionStyles = captionStyles;
            LanguageRuns = languageRuns;
            HiddenRuns = hiddenRuns;
            Revisions = revisions;
            Partial = partial;
        }

        internal static DocumentEvidence PlainText { get; } =
            new DocumentEvidence("Text", null, null, null, null, null, null, null);

        private static string Number(int? n) => n?.ToString(CultureInfo.InvariantCulture) ?? "未核验";

        public string Summary
        {
            get
            {
                if (Source == "TXT" || Source == "Text")
                    return (Source == "TXT" ? "TXT" : "传入文字") + " · 仅核对文字，未核验文档结构。";
                if (Partial) return Source + " · " + PartialNotice;
                var items = new List<string> { Source, "段落 " + Number(Paragraphs), "表格 " + Number(Tables) };
                if (Source == "DOCX")
                {
                    items.Add("表内段落 " + Number(TableParagraphs));
                    items.Add("题注样式 " + Number(CaptionStyles));
                    items.Add("显式语言标记文本片段 " + Number(LanguageRuns));
                    items.Add("隐藏片段 " + Number(HiddenRuns));
                    items.Add("修订标记 " + Number(Revisions));
                }
                return string.Join(" · ", items) + "。";
            }
        }

        internal const string PartialNotice = "部分正文无法确定可见版本，已跳过依赖完整正文的检查。请在 Word 中复核。";
        internal const string RevisionNotice = "读取的是保留插入、排除删除的文字。请核对未决修订及投稿版本，原稿未改动。";
        internal const string DocxScope = "仅统计主文档中的直接标记。题注样式数不代表图表数，语言标记不代表实际语种，修订标记数可能与 Word 不同。";
    }

    /// <summary>Position is one-based in the original selection, including unreadable files.</summary>
    public sealed class PackageEvidence
    {
        internal PackageEvidence(int position, PackageRole role, DocumentEvidence evidence)
        {
            Position = position;
            Role = role;
            Evidence = evidence;
        }

        public int Position { get; }
        public PackageRole Role { get; }
        public DocumentEvidence Evidence { get; }
    }
}
