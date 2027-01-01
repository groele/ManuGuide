using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Microsoft.Office.Interop.Word;


namespace Manuscript_guide.Scanners
{
    /// <summary>Conservative, read-only checks on numbered captions and explicit draft markers.</summary>
    public sealed partial class ManuscriptConsistencyScanner : ISpecializedScanner
    {
        public string ModuleType => "consistency";

        // Bound both the size of the index (six series, numbers 1..999) and list expansion.
        // Never treat a chapter number such as 3.2 as a reference to figure 3.
        private const string Space = @"[ \t\u00A0\u202F\u3000]";

        private static readonly Regex Placeholder = new Regex(
            SubmissionReadiness.DraftPattern,
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);
        private static readonly char[] LineEnds = { '\r', '\n', '\v' };
        private static readonly Regex BrokenReference = new Regex(
            SubmissionReadiness.BrokenPattern,
            RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);


        // A document often has no draft labels or broken fields at all. One
        // linear pass can rule out the expensive, independent regex searches.
        // Only necessary characters are tested here. The original patterns
        // still decide all matches inside their normal scannable ranges.
        private static (bool Draft, bool Error, bool Label, bool Pair, bool Bracket, bool Paren) FindSignals(string text)
        {
            bool draft = false, error = false, label = false, pair = false, bracket = false, paren = false;
            var token = DocumentScanContext.CurrentToken;
            for (int i = 0; i < text.Length; i++)
            {
                if ((i & 1023) == 0) token.ThrowIfCancellationRequested();
                char c = text[i];
                if (c == '[' || c == '【' || c == 'T' || c == 'F') draft = true;
                if (c == '[') bracket = true;
                if (c == '(' || c == '式' || c == 'E' || c == 'e') paren = true;
                if (c == '!' || c == '！') error = true;
                if (!label && (c == '图' || c == '表' || (i + 1 < text.Length &&
                    (((c == 'f' || c == 'F') && char.ToLowerInvariant(text[i + 1]) == 'i') ||
                     ((c == 't' || c == 'T') && char.ToLowerInvariant(text[i + 1]) == 'a')))))
                    label = true;
                if (!pair && (c == '(' || c == ')' || c == '[' || c == ']' || c == '"' ||
                    (c >= '\u2018' && (Opens.IndexOf(c) >= 0 || Closes.IndexOf(c) >= 0)))) pair = true;
                if (draft && error && label && pair && bracket && paren) break;
            }
            return (draft, error, label, pair, bracket, paren);
        }

        internal sealed class Marker
        {
            public int Start, Length, Number;
        }

        internal sealed class Series
        {
            public readonly Dictionary<int, Marker> Captions = new Dictionary<int, Marker>();
            public readonly Dictionary<int, Marker> References = new Dictionary<int, Marker>();
            public readonly List<Marker> OrderedCaptions = new List<Marker>();
            public readonly List<Marker> OrderedReferences = new List<Marker>();
            public readonly HashSet<int> Languages = new HashSet<int>();
            public readonly HashSet<int> VisibleCaptions = new HashSet<int>();
            public readonly HashSet<int> VisibleReferences = new HashSet<int>();
            public readonly List<Marker> Duplicates = new List<Marker>();
            public bool AmbiguousRange;
        }

        public List<IssueItem> Scan(Document doc)
        {
            var issues = new List<IssueItem>();
            string text = DocumentScanContext.GetText(doc);
            if (string.IsNullOrEmpty(text)) return issues;
            DocumentScanContext.CheckCancellation();

            void Report(string rule, Marker marker, string reason)
            {
                string original = text.Substring(marker.Start, marker.Length);
                var issue = IssueMatchFactory.Create(doc, text, ModuleType, rule, marker.Start,
                    marker.Length, original, original, reason);
                if (issue == null) return;
                issue.CanAutoFix = false;
                issues.Add(issue);
            }

            var signals = FindSignals(text);
            if (signals.Draft && SettingsManager.IsRuleEnabled(ModuleType, "draft_placeholder"))
            {
                foreach (Match match in DocumentScanContext.EnumerateMatches(Placeholder, text))
                    Report("draft_placeholder", new Marker { Start = match.Index, Length = match.Length },
                        "发现可能遗留的草稿标记。交稿前请补全或删除，若为专业缩写可忽略。");
            }

            if (signals.Error && SettingsManager.IsRuleEnabled(ModuleType, "broken_cross_reference"))
            {
                foreach (Match match in DocumentScanContext.EnumerateMatches(BrokenReference, text))
                    Report("broken_cross_reference", new Marker { Start = match.Index, Length = match.Length },
                        "疑似 Word 交叉引用报错。请核对原题注或书签是否仍在，必要时重新插入交叉引用。");
            }
            if (signals.Pair && SettingsManager.IsRuleEnabled(ModuleType, "unpaired_marks"))
                FindUnpairedMarks(text, (position, reason) =>
                    Report("unpaired_marks", new Marker { Start = position, Length = 1 }, reason));

            bool unitConsistency = SettingsManager.IsRuleEnabled(ModuleType, "unit_variant_consistency");
            bool spellingConsistency = SettingsManager.IsRuleEnabled(ModuleType, "spelling_variant_consistency");

            if (signals.Label)
            {
                bool duplicate = SettingsManager.IsRuleEnabled(ModuleType, "duplicate_caption");
                bool order = SettingsManager.IsRuleEnabled(ModuleType, "caption_sequence");
                bool missing = SettingsManager.IsRuleEnabled(ModuleType, "missing_caption");
                bool uncited = SettingsManager.IsRuleEnabled(ModuleType, "uncited_caption");
                bool firstOrder = SettingsManager.IsRuleEnabled(ModuleType, "citation_first_order");
                bool figLabelStyle = SettingsManager.IsRuleEnabled(ModuleType, "figure_label_consistency");
                bool citationGap = SettingsManager.IsRuleEnabled(ModuleType, "citation_sequence_gap");
                bool subfigureSeq = SettingsManager.IsRuleEnabled(ModuleType, "subfigure_sequence");

                if (duplicate || order || missing || uncited || firstOrder || citationGap)
                {
                    var groups = CreateSeriesArray();
                    Index(text, DocumentScanContext.EnumerateMatches(Labels, text), groups, false, marker =>
                    {
                        if (duplicate) Report("duplicate_caption", marker, "同类图表已有相同编号的题注。请核对编号及对应的正文引用。");
                    });

                    // A protected REF or SEQ field can hide an otherwise valid reference or caption.
                    // Use visible text only to suppress false absence reports, never as a source of
                    // issue locations, positive findings or candidate numbering.
                    var snapshot = DocumentScanContext.Current?.Snapshot;
                    if (snapshot != null && !string.IsNullOrEmpty(snapshot.SourceText) &&
                        text.IndexOf('\u0001') >= 0 && snapshot.SourceText != text &&
                        Array.Exists(groups, g => NeedsEvidence(g, missing, uncited, order, citationGap) || (firstOrder && g.OrderedReferences.Count > 1)))
                        Index(snapshot.SourceText, VisibleMatches(snapshot), groups, true, null);

                    for (int seriesIndex = 0; seriesIndex < groups.Length; seriesIndex++)
                    {
                        var group = groups[seriesIndex];
                        DocumentScanContext.CheckCancellation();
                        if (firstOrder && !group.AmbiguousRange && group.OrderedReferences.Count > 1)
                        {
                            int maxSeen = 0;
                            foreach (var refMarker in group.OrderedReferences)
                            {
                                DocumentScanContext.CheckCancellation();
                                if (refMarker.Number < maxSeen && !group.VisibleReferences.Contains(refMarker.Number))
                                    Report("citation_first_order", refMarker,
                                        $"正文首次引用顺序异常：此处首次提及编号 {FormatSeriesNumber(seriesIndex, refMarker.Number)}，但前文已先引用了编号 {FormatSeriesNumber(seriesIndex, maxSeen)}。请核对图表编号或正文提及顺序。");
                                if (refMarker.Number > maxSeen) maxSeen = refMarker.Number;
                            }
                        }

                        if (citationGap && !group.AmbiguousRange && group.References.Count >= 2 &&
                            (group.References.ContainsKey(1) || group.VisibleReferences.Contains(1)))
                        {
                            var citedNumbers = group.References.Keys.ToList();
                            if (!group.References.ContainsKey(1) && group.VisibleReferences.Contains(1))
                                citedNumbers.Add(1);
                            citedNumbers.Sort();
                            for (int k = 1; k < citedNumbers.Count; k++)
                            {
                                int prev = citedNumbers[k - 1];
                                int curr = citedNumbers[k];
                                if (curr <= prev + 1) continue;
                                var missingNums = new List<string>();
                                for (int m = prev + 1; m < curr && missingNums.Count < 10; m++)
                                {
                                    if (!group.VisibleReferences.Contains(m))
                                        missingNums.Add(FormatSeriesNumber(seriesIndex, m));
                                }
                                if (missingNums.Count > 0)
                                {
                                    Report("citation_sequence_gap", group.References[curr],
                                        $"正文引用从 {FormatSeriesNumber(seriesIndex, prev)} 跳至 {FormatSeriesNumber(seriesIndex, curr)}，疑似遗漏编号 {string.Join("、", missingNums)}。请核对正文引用或图号连续性。");
                                }
                            }
                        }

                        if (group.Captions.Count == 0) continue;
                        int last = 0;
                        foreach (var caption in group.OrderedCaptions)
                        {
                            DocumentScanContext.CheckCancellation();
                            int n = caption.Number;
                            if (order && last > 0)
                            {
                                if (n < last)
                                    Report("caption_sequence", caption, $"上一条同类题注编号为 {last}，当前为 {n}。请核对题注顺序。");
                                else if (n > last + 1 && !group.Captions.ContainsKey(n - 1) && !group.VisibleCaptions.Contains(n - 1))
                                    Report("caption_sequence", caption, $"同类题注从 {last} 跳至 {n}。请核对是否漏号或有未识别的题注。");
                            }
                            last = n;
                            if (uncited && !group.AmbiguousRange && group.References.Count > 0 &&
                                !group.References.ContainsKey(n) && !group.VisibleReferences.Contains(n))
                                Report("uncited_caption", caption, "未在可识别的正文引用中找到该编号。请核对正文、自动域或单独提交的文件。");
                        }
                        if (!missing) continue;
                        foreach (var pair in group.References)
                        {
                            DocumentScanContext.CheckCancellation();
                            if (!group.Captions.ContainsKey(pair.Key) && !group.VisibleCaptions.Contains(pair.Key))
                                Report("missing_caption", pair.Value, $"未识别到同类编号 {pair.Key} 的题注。请核对引用、题注格式或另附的图表文件。");
                        }
                    }
                }

                if (figLabelStyle)
                    CheckFigureLabelConsistency(text, Report);

                if (subfigureSeq)
                    CheckSubfigureConsistency(text, Report);
            }

            if (unitConsistency)
                CheckUnitVariantConsistency(text, Report);

            if (spellingConsistency)
                CheckSpellingVariantConsistency(text, Report);

            if (signals.Paren && SettingsManager.IsRuleEnabled(ModuleType, "equation_numbering"))
                CheckEquationNumbering(text, DocumentScanContext.Current?.Snapshot, Report);

            if ((signals.Label || signals.Bracket) && SettingsManager.IsRuleEnabled(ModuleType, "abstract_citation_ban"))
                CheckAbstractCitations(text, Report);

            if (signals.Bracket && SettingsManager.IsRuleEnabled(ModuleType, "citation_bracket_format"))
                CheckCitationBracketFormat(text, Report);

            if (SettingsManager.IsRuleEnabled(ModuleType, "duplicate_bibliography_entry"))
                CheckDuplicateBibliography(text, DocumentScanContext.Current?.Snapshot, Report);

            return issues;
        }

        private const string Opens = "(（[［【“‘「『《\"";
        private const string Closes = ")）]］】”’」』》\"";
        private static readonly char[] PairLineEnds = { '\r', '\n', '\v', '\f', '\a' };
        private static readonly char[] FormulaHints = { '\\', '$', '=', '∈', '∫', '∑', '≤', '≥', '±', '√', '\u0001', '\t', '\x60' };

        // Keep one pending opener per kind across complete paragraphs. A later closer can
        // resolve it, but a field or partial paragraph never supplies pairing evidence.
        private static void FindUnpairedMarks(string text, Action<int, string> report)
        {
            var stack = new int[32];
            var pending = new int[Opens.Length];
            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(span.Start, 0), end = Math.Min(span.End, text.Length);
                if (start >= end) continue;
                Array.Clear(pending, 0, pending.Length);
                while (start < end)
                {
                    DocumentScanContext.CheckCancellation();
                    int next = text.IndexOfAny(PairLineEnds, start, end - start);
                    int stop = next < 0 ? end : next;
                    if (stop > start && (start == 0 || Array.IndexOf(PairLineEnds, text[start - 1]) >= 0) &&
                        (stop == text.Length || Array.IndexOf(PairLineEnds, text[stop]) >= 0) &&
                        text.IndexOfAny(FormulaHints, start, stop - start) < 0)
                        CheckParagraph(start, stop);
                    start = stop + 1;
                }
                // A protected bibliography starts at a paragraph boundary. Do not lose
                // an unclosed mark in the last fully readable paragraph before it.
                if (end == text.Length || Array.IndexOf(PairLineEnds, text[end - 1]) >= 0 ||
                    Array.IndexOf(PairLineEnds, text[end]) >= 0)
                    foreach (int saved in pending)
                        if (saved != 0) Missing(saved - 1);
            }

            void Missing(int position) =>
                report(position, $"未找到与“{text[position]}”配对的结束符，请核对原文。");

            void CheckParagraph(int left, int right)
            {
                int depth = 0;
                for (int i = left; i < right; i++)
                {
                    if ((i & 1023) == 0) DocumentScanContext.CheckCancellation();
                    char c = text[i];
                    if (c < 128 && c != '(' && c != ')' && c != '[' && c != ']' && c != '"') continue;
                    int opening = Opens.IndexOf(c);
                    int closing = Closes.IndexOf(c);
                    if (opening < 0 && closing < 0) continue;
                    int top = depth == 0 ? -1 : Opens.IndexOf(text[stack[depth - 1]]);
                    if (c == '’' && (top != closing && pending[closing] == 0 ||
                        (i > left && i + 1 < right && IsLatin(text[i - 1]) && IsLatin(text[i + 1])))) continue;
                    if (c == '"')
                    {
                        if (top == closing || pending[closing] != 0) opening = -1;
                        else if (i > left && char.IsDigit(text[i - 1])) continue; // inches or arcseconds
                    }
                    if (opening >= 0)
                    {
                        if (depth == stack.Length) return; // deeply nested notation is not prose
                        if (i == left && "“‘「『".IndexOf(c) >= 0) pending[opening] = 0;
                        stack[depth++] = i;
                        continue;
                    }
                    if (top == closing) { depth--; continue; }
                    if (top < 0 && pending[closing] != 0) { pending[closing] = 0; continue; }
                    if (top < 0 && (c == ')' || c == '）') && IsListNumber(text, left, i)) continue;
                    if (top >= 0 && IsInterval(text, stack[depth - 1], i)) { depth--; continue; }
                    report(i, top < 0 ? "未找到配对的起始符，请核对这里的括号或引号。" :
                        $"与前面的“{Opens[top]}”不匹配，请核对符号类型和嵌套顺序。");
                    return; // avoid cascading warnings from a single typo
                }
                if (depth == 0) return;
                int key = Opens.IndexOf(text[stack[0]]);
                if (pending[key] != 0) Missing(pending[key] - 1);
                pending[key] = stack[0] + 1;
            }
        }

        private static bool IsLatin(char c) => (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z');

        private static bool IsListNumber(string text, int left, int end)
        {
            int first = end;
            while (first > left && end - first < 5 && (IsLatin(text[first - 1]) ||
                char.IsDigit(text[first - 1]) || "一二三四五六七八九十".IndexOf(text[first - 1]) >= 0)) first--;
            if (first == end || (first > left && !IsSpace(text[first - 1]) &&
                "，,：:；;、".IndexOf(text[first - 1]) < 0)) return false;
            if (end - first == 1) return true;
            for (int i = first; i < end; i++)
                if (!char.IsDigit(text[i]) && "ivxlIVXL".IndexOf(text[i]) < 0) return false;
            return true;
        }

        private static bool IsInterval(string text, int start, int end)
        {
            if (end - start > 96 || !(("[［".IndexOf(text[start]) >= 0 && ")）".IndexOf(text[end]) >= 0) ||
                ("(（".IndexOf(text[start]) >= 0 && "]］".IndexOf(text[end]) >= 0))) return false;
            bool comma = false;
            for (int i = start + 1; i < end; i++)
            {
                char c = text[i];
                if (c == ',' || c == '，' || c == ';') comma = true;
                else if (char.IsLetter(c) && i + 1 < end && char.IsLetter(text[i + 1])) return false;
            }
            return comma;
        }

        private static bool IsSpace(char c) =>
            c == ' ' || c == '\t' || c == '\u00A0' || c == '\u202F' || c == '\u3000';
    }
}
