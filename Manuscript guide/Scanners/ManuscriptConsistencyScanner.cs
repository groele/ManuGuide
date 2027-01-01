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
    public sealed class ManuscriptConsistencyScanner : ISpecializedScanner
    {
        public string ModuleType => "consistency";

        // Bound both the size of the index (six series, numbers 1..999) and list expansion.
        // Never treat a chapter number such as 3.2 as a reference to figure 3.
        private const string Space = @"[ \t\u00A0\u202F\u3000]";
        private const string Panel = @"(?:[a-z]|\([a-z]\))";
        private const string Number = @"(?<id>(?:S-?)?[1-9][0-9]{0,2})(?<panel>" + Panel + "(?:[–—-]" + Panel +
            @")?)?(?![a-z0-9_]|[.．][0-9])";
        private const string Separator = @"(?<sep>[–—\-至到]|[,，、](?:" + Space + @"{1,4}and)?|and|to|和|与|及|&)";
        private const string EnglishSuppPrefix =
            @"(?<supp>Supplementary|Supplemental|Supp\.?|Supporting(?:" + Space + @"{1,4}(?:Information|Info\.?))?|S\.?I\.?|(?<ext>Extended" + Space + @"{1,4}Data)|Appendix)";
        private const string ChineseSuppPrefix =
            @"(?<supp>补充(?:材料|信息|资料)?|支撑(?:材料|信息)?|支持信息|附录|附)";
        private static readonly Regex Labels = new Regex(
            @"(?:(?<![a-z0-9_])(?:" + EnglishSuppPrefix + Space + @"{1,8})?" +
            @"(?:Fig(?:ure)?(?<plural>s)?\.?|(?<table>Table)(?<plural>s)?)|(?<cn>" + ChineseSuppPrefix + @"?(?:图|(?<table>表))))" +
            Space + @"{0,8}" + Number + @"(?:" + Space + @"{0,8}" + Separator + Space + @"{0,8}" + Number + @"){0,32}",
            RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);
        private static readonly Regex Placeholder = new Regex(
            SubmissionReadiness.DraftPattern,
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);
        private static readonly char[] LineEnds = { '\r', '\n', '\v' };
        private static readonly Regex BrokenReference = new Regex(
            SubmissionReadiness.BrokenPattern,
            RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);
        private static readonly Regex ChineseSentence = new Regex(
            @"\G(?:所|中|是|为|显示|展示|给出|示出|说明|表明|呈现|比较|列出|汇总|描述|反映|对应|包含|提供|可|分别|还|与|和|及|的|则)",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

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

        private static Series[] CreateSeriesArray() =>
            new[] { new Series(), new Series(), new Series(), new Series(), new Series(), new Series() };

        private static string FormatSeriesNumber(int seriesIndex, int number)
        {
            if (seriesIndex == 2 || seriesIndex == 3) return "S" + number;
            if (seriesIndex == 4 || seriesIndex == 5) return "Extended Data " + number;
            return number.ToString(CultureInfo.InvariantCulture);
        }

        private static string FormatFigureLabel(int seriesIndex, int number)
        {
            if (seriesIndex == 2) return "Fig. S" + number;
            if (seriesIndex == 4) return "Extended Data Fig. " + number;
            return "Fig. " + number;
        }

        private static int ResolveSeriesIndex(bool isTable, bool supplement, bool isExtended) =>
            (isTable ? 1 : 0) + (isExtended ? 4 : (supplement ? 2 : 0));

        private static int ParseSeriesNumber(string token, out bool explicitS)
        {
            explicitS = token[0] == 'S' || token[0] == 's';
            string digits = explicitS ? token.Substring(1).TrimStart('-') : token;
            return int.Parse(digits, CultureInfo.InvariantCulture);
        }

        private static bool NeedsEvidence(Series group, bool missing, bool uncited, bool order, bool citationGap = false)
        {
            if (citationGap && group.References.Count >= 2) return true;
            if (group.Captions.Count == 0) return false;
            if (missing)
                foreach (int n in group.References.Keys)
                    if (!group.Captions.ContainsKey(n)) return true;
            int last = 0;
            foreach (var caption in group.OrderedCaptions)
            {
                if (uncited && group.References.Count > 0 && !group.References.ContainsKey(caption.Number)) return true;
                if (order && last > 0 && caption.Number > last + 1) return true;
                last = caption.Number;
            }
            return false;
        }

        private static IEnumerable<Match> VisibleMatches(DocumentSnapshot snapshot)
        {
            string text = snapshot.SourceText;
            int end = text.Length;
            foreach (var range in snapshot.ProtectedRanges.Ranges)
            {
                DocumentScanContext.CheckCancellation();
                if (range.Source?.Contains("references-heading") != true) continue;
                // Visible text and Word coordinates differ. Reuse the heading matcher only
                // on ambiguous manuscripts with fields AND a known bibliography.
                var section = ProtectedRangeService.FindReferencesSectionInText(text, 0, System.Threading.CancellationToken.None);
                if (section == null) yield break;
                end = section.Start;
                break;
            }
            for (var match = Labels.Match(text, 0, end); match.Success; match = match.NextMatch())
            {
                DocumentScanContext.CheckCancellation();
                yield return match;
            }
        }

        // The inventory is read-only, so it can use the visible results of SEQ and REF
        // fields directly. The editable scan above still respects protected spans.
        internal static Series[] ReadCaptionSeries(string text, System.Threading.CancellationToken token,
            ISet<int> captionStarts = null)
        {
            token.ThrowIfCancellationRequested();
            int end = ProtectedRangeService.FindReferencesSectionInText(text, 0, token)?.Start ?? text.Length;
            IEnumerable<Match> Matches()
            {
                for (var match = Labels.Match(text, 0, end); match.Success; match = match.NextMatch())
                {
                    token.ThrowIfCancellationRequested();
                    yield return match;
                }
                // Many journals put the legends after the bibliography. Only
                // resume after an explicit caption heading, never inside a title.
                for (int line = end; line < text.Length;)
                {
                    token.ThrowIfCancellationRequested();
                    int stop = text.IndexOfAny(LineEnds, line);
                    if (stop < 0) break;
                    if (stop - line <= 100 && SubmissionLength.IsCaptionHeading(
                        SubmissionSections.HeadingKey(text.Substring(line, stop - line))))
                    {
                        for (var match = Labels.Match(text, stop + 1); match.Success; match = match.NextMatch())
                        {
                            token.ThrowIfCancellationRequested();
                            yield return match;
                        }
                        break;
                    }
                    line = stop + 1;
                }
            }
            var groups = CreateSeriesArray();
            Index(text, Matches(), groups, false, null, captionStarts);
            return groups;
        }

        private static void Index(string text, IEnumerable<Match> matches, Series[] groups,
            bool evidenceOnly, Action<Marker> repeated, ISet<int> captionStarts = null)
        {
            int skipTo = 0;
            foreach (Match match in matches)
            {
                if (match.Index < skipTo) continue;
                var ids = match.Groups["id"].Captures;
                var separators = match.Groups["sep"].Captures;
                bool chinese = match.Groups["cn"].Success;
                bool caption = ids.Count == 1 && !match.Groups["panel"].Success &&
                    !match.Groups["plural"].Success && IsCaption(text, match, chinese);
                if (caption)
                {
                    captionStarts?.Add(match.Index);
                    // A reference in another figure's legend is not evidence of a body citation.
                    int end = text.IndexOfAny(LineEnds, match.Index + match.Length);
                    skipTo = end < 0 ? text.Length : end;
                }

                bool supplement = match.Groups["supp"].Success;
                bool isExtended = match.Groups["ext"].Success;
                int previous = 0;
                for (int i = 0; i < ids.Count; i++)
                {
                    var id = ids[i];
                    int number = ParseSeriesNumber(id.Value, out bool explicitS);
                    if (explicitS && !supplement) { supplement = true; previous = 0; }
                    var group = groups[ResolveSeriesIndex(match.Groups["table"].Success, supplement, isExtended)];
                    if (caption)
                    {
                        if (evidenceOnly) { group.VisibleCaptions.Add(number); continue; }
                        var marker = new Marker { Start = match.Index, Length = match.Length, Number = number };
                        // A bilingual caption pair with the same number counts only once.
                        if (!group.Languages.Add(number * 2 + (chinese ? 1 : 0)))
                        {
                            if (repeated == null) group.Duplicates.Add(marker);
                            else repeated(marker);
                        }
                        if (!group.Captions.ContainsKey(number))
                        {
                            group.Captions.Add(number, marker);
                            group.OrderedCaptions.Add(marker);
                        }
                        continue;
                    }

                    // In "Fig. 1, 300 K was reached", 300 is not another figure.
                    // A lone comma after a singular English label is ambiguous: allow
                    // the number to explain a citation but never report a missing caption.
                    if (i == 1 && ids.Count == 2 && !chinese && !match.Groups["plural"].Success &&
                        separators[0].Value == ",")
                    {
                        group.VisibleReferences.Add(number);
                        continue;
                    }

                    int from = number;
                    if (previous != 0 && "–—-至到tT".IndexOf(separators[i - 1].Value[0]) >= 0)
                    {
                        if (number > previous && number - previous <= 50) from = previous + 1;
                        else group.AmbiguousRange = true;
                    }
                    for (int n = from; n <= number; n++)
                    {
                        if (evidenceOnly) { group.VisibleReferences.Add(n); continue; }
                        if (group.References.ContainsKey(n)) continue;
                        int start = i == 0 || n != number ? match.Index : id.Index;
                        var refMarker = new Marker
                        {
                            Start = start, Length = id.Index + id.Length - start, Number = n
                        };
                        group.References.Add(n, refMarker);
                        group.OrderedReferences.Add(refMarker);
                    }
                    previous = number;
                }
            }
        }

        private static bool IsCaption(string text, Match match, bool chinese)
        {
            int before = match.Index - 1;
            while (before >= 0 && IsSpace(text[before])) before--;
            if (before >= 0 && Array.IndexOf(LineEnds, text[before]) < 0) return false;
            int after = match.Index + match.Length;
            int next = after;
            while (next < text.Length && IsSpace(text[next])) next++;
            if (next == text.Length || Array.IndexOf(LineEnds, text[next]) >= 0) return true;
            char c = text[next];
            if (".．。:：|｜—–".IndexOf(c) >= 0) return true;
            // A sentence beginning with “图 1 显示…” or “Figure 1 shows…” is a reference.
            // Otherwise allow an unpunctuated Chinese title after a separating space.
            return chinese && next > after && !ChineseSentence.IsMatch(text, next) &&
                ((c >= '\u4e00' && c <= '\u9fff') || char.IsUpper(c));
        }

        private static bool IsSpace(char c) =>
            c == ' ' || c == '\t' || c == '\u00A0' || c == '\u202F' || c == '\u3000';

        private const int MaxVariantReportsPerFamily = 50;

        private static readonly Regex FigureStyleRegex = new Regex(
            @"(?<![A-Za-z0-9_])(?<label>Figures?|Figs?\.?)[ \t\u00A0\u202F]+S?[1-9][0-9]{0,2}(?![A-Za-z0-9_]|[.．][0-9])",
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private static readonly Regex UnitVariantRegex = new Regex(
            @"(?<![A-Za-z0-9_])(?:\d+(?:\.\d+)?)(?<sp>[ \t\u00A0\u202F]?)(?<unit>mL|ml|μL|µL|uL|ul|nL|nl|dL|dl|hours|hour|hrs|hr|h|minutes|minute|mins|min|secs|sec|s|wt\.?\s*%|vol\.?\s*%|r/min|RPM|rpm)(?![A-Za-z0-9_/])",
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private sealed class SpellingInfo
        {
            public readonly bool IsUs;
            public readonly string Counterpart;
            public SpellingInfo(bool isUs, string counterpart)
            {
                IsUs = isUs;
                Counterpart = counterpart;
            }
        }

        private static readonly Dictionary<string, SpellingInfo> SpellingPairs = BuildSpellingPairs();

        private static Dictionary<string, SpellingInfo> BuildSpellingPairs()
        {
            var dict = new Dictionary<string, SpellingInfo>(StringComparer.Ordinal);
            string[,] pairs =
            {
                { "analyze", "analyse" }, { "analyzed", "analysed" }, { "analyzing", "analysing" },
                { "characterize", "characterise" }, { "characterized", "characterised" }, { "characterization", "characterisation" },
                { "optimize", "optimise" }, { "optimized", "optimised" }, { "optimization", "optimisation" },
                { "synthesize", "synthesise" }, { "synthesized", "synthesised" },
                { "utilize", "utilise" }, { "utilized", "utilised" },
                { "normalize", "normalise" }, { "normalized", "normalised" },
                { "stabilize", "stabilise" }, { "stabilized", "stabilised" },
                { "catalyze", "catalyse" }, { "catalyzed", "catalysed" },
                { "crystallize", "crystallise" }, { "crystallized", "crystallised" },
                { "vaporize", "vaporise" },
                { "oxidize", "oxidise" }, { "oxidized", "oxidised" },
                { "polymerize", "polymerise" }, { "polymerized", "polymerised" },
                { "homogenize", "homogenise" },
                { "behavior", "behaviour" },
                { "color", "colour" },
                { "favor", "favour" }, { "favorable", "favourable" },
                { "vapor", "vapour" },
                { "neighbor", "neighbour" }, { "neighboring", "neighbouring" },
                { "center", "centre" }, { "centered", "centred" },
                { "fiber", "fibre" },
                { "meter", "metre" }, { "micrometer", "micrometre" }, { "nanometer", "nanometre" }, { "millimeter", "millimetre" },
                { "liter", "litre" },
                { "modeling", "modelling" },
                { "labeled", "labelled" }, { "labeling", "labelling" },
                { "canceled", "cancelled" },
                { "gray", "grey" },
                { "aging", "ageing" },
                { "aluminum", "aluminium" },
                { "sulfur", "sulphur" }, { "sulfate", "sulphate" }, { "sulfide", "sulphide" }, { "sulfuric", "sulphuric" },
                { "artifact", "artefact" },
                { "analog", "analogue" },
                { "catalog", "catalogue" },
                { "defense", "defence" }
            };
            for (int i = 0; i < pairs.GetLength(0); i++)
            {
                string us = pairs[i, 0];
                string uk = pairs[i, 1];
                dict[us] = new SpellingInfo(true, uk);
                dict[uk] = new SpellingInfo(false, us);
            }
            return dict;
        }

        private static bool IsSentenceInitial(string text, int index)
        {
            int pos = index - 1;
            while (pos >= 0 && IsSpace(text[pos])) pos--;
            if (pos < 0) return true;
            char c = text[pos];
            return Array.IndexOf(LineEnds, c) >= 0 || c == '.' || c == '?' || c == '!' || c == '。' || c == '？' || c == '！' || c == '\f' || c == '\a';
        }

        private static void CheckFigureLabelConsistency(string text, Action<string, Marker, string> report)
        {
            var singular = new Dictionary<string, List<Marker>>(StringComparer.Ordinal);
            var plural = new Dictionary<string, List<Marker>>(StringComparer.Ordinal);
            var singularOrder = new List<string>();
            var pluralOrder = new List<string>();

            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (end - start < 5) continue;

                for (var match = FigureStyleRegex.Match(text, start, end - start); match.Success; match = match.NextMatch())
                {
                    DocumentScanContext.CheckCancellation();
                    if (IsCaption(text, match, false)) continue;

                    var labelGroup = match.Groups["label"];
                    string label = labelGroup.Value;
                    bool isPlural = label.StartsWith("Figs", StringComparison.Ordinal) || label.StartsWith("Figures", StringComparison.Ordinal);
                    bool sentenceStart = IsSentenceInitial(text, labelGroup.Index);
                    if (sentenceStart && (label == "Figure" || label == "Figures")) continue;

                    var bucket = isPlural ? plural : singular;
                    var order = isPlural ? pluralOrder : singularOrder;
                    if (!bucket.TryGetValue(label, out var list))
                    {
                        list = new List<Marker>();
                        bucket[label] = list;
                        order.Add(label);
                    }
                    list.Add(new Marker { Start = labelGroup.Index, Length = labelGroup.Length });
                }
            }

            ReportMajorityMismatch("figure_label_consistency", singular, singularOrder, report,
                (pref, prefCount, varName, varCount) =>
                    $"全文句中同时使用了 “{pref}”({prefCount} 处) 与 “{varName}”({varCount} 处)，建议统一图表引用格式。");
            ReportMajorityMismatch("figure_label_consistency", plural, pluralOrder, report,
                (pref, prefCount, varName, varCount) =>
                    $"全文句中同时使用了 “{pref}”({prefCount} 处) 与 “{varName}”({varCount} 处)，建议统一图表引用格式。");
        }

        private static bool TryNormalizeUnitVariant(string rawUnit, bool hasSpace, string text, int matchIndex, out string family, out string canonical)
        {
            family = null;
            canonical = null;
            switch (rawUnit)
            {
                case "mL": family = "vol_mL"; canonical = "mL"; return true;
                case "ml": family = "vol_mL"; canonical = "ml"; return true;
                case "μL":
                case "µL": family = "vol_uL"; canonical = "μL"; return true;
                case "uL": family = "vol_uL"; canonical = "uL"; return true;
                case "ul": family = "vol_uL"; canonical = "ul"; return true;
                case "nL": family = "vol_nL"; canonical = "nL"; return true;
                case "nl": family = "vol_nL"; canonical = "nl"; return true;
                case "dL": family = "vol_dL"; canonical = "dL"; return true;
                case "dl": family = "vol_dL"; canonical = "dl"; return true;
                case "h":
                    if (!hasSpace) return false;
                    family = "time_h"; canonical = "h"; return true;
                case "hr":
                case "hrs": family = "time_h"; canonical = "hr"; return true;
                case "hour":
                case "hours": family = "time_h"; canonical = "hour"; return true;
                case "min": family = "time_min"; canonical = "min"; return true;
                case "mins": family = "time_min"; canonical = "mins"; return true;
                case "minute":
                case "minutes": family = "time_min"; canonical = "minute"; return true;
                case "s":
                    if (!hasSpace) return false;
                    if (IsXpsOrbitalPrefix(text, matchIndex)) return false;
                    family = "time_s"; canonical = "s"; return true;
                case "sec":
                case "secs": family = "time_s"; canonical = "sec"; return true;
                case "rpm": family = "speed_rpm"; canonical = "rpm"; return true;
                case "RPM": family = "speed_rpm"; canonical = "RPM"; return true;
                case "r/min": family = "speed_rpm"; canonical = "r/min"; return true;
            }
            if (rawUnit.StartsWith("wt", StringComparison.Ordinal))
            {
                family = "pct_wt";
                canonical = rawUnit.Contains(".") ? "wt.%" : (rawUnit.Any(char.IsWhiteSpace) ? "wt %" : "wt%");
                return true;
            }
            if (rawUnit.StartsWith("vol", StringComparison.Ordinal))
            {
                family = "pct_vol";
                canonical = rawUnit.Contains(".") ? "vol.%" : (rawUnit.Any(char.IsWhiteSpace) ? "vol %" : "vol%");
                return true;
            }
            return false;
        }

        private static bool IsXpsOrbitalPrefix(string text, int numberStart)
        {
            int pos = numberStart - 1;
            while (pos >= 0 && IsSpace(text[pos])) pos--;
            if (pos < 0 || !IsLatin(text[pos])) return false;
            int end = pos;
            while (pos > 0 && IsLatin(text[pos - 1])) pos--;
            int len = end - pos + 1;
            if (len < 1 || len > 2) return false;
            // Element symbol followed by 1s/2s/3s orbital (e.g., C 1s, O 1s, Si 2s)
            if (char.IsUpper(text[pos]) && (len == 1 || char.IsLower(text[pos + 1])))
            {
                if (pos == 0 || !IsLatin(text[pos - 1])) return true;
            }
            return false;
        }

        private static void CheckUnitVariantConsistency(string text, Action<string, Marker, string> report)
        {
            var families = new Dictionary<string, (Dictionary<string, List<Marker>> Buckets, List<string> Order)>(StringComparer.Ordinal);

            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (end - start < 2) continue;

                for (var match = UnitVariantRegex.Match(text, start, end - start); match.Success; match = match.NextMatch())
                {
                    DocumentScanContext.CheckCancellation();
                    var unitGroup = match.Groups["unit"];
                    bool hasSpace = match.Groups["sp"].Length > 0;
                    if (!TryNormalizeUnitVariant(unitGroup.Value, hasSpace, text, match.Index, out string family, out string canonical))
                        continue;

                    if (!families.TryGetValue(family, out var entry))
                    {
                        entry = (new Dictionary<string, List<Marker>>(StringComparer.Ordinal), new List<string>());
                        families[family] = entry;
                    }
                    if (!entry.Buckets.TryGetValue(canonical, out var list))
                    {
                        list = new List<Marker>();
                        entry.Buckets[canonical] = list;
                        entry.Order.Add(canonical);
                    }
                    list.Add(new Marker { Start = unitGroup.Index, Length = unitGroup.Length });
                }
            }

            foreach (var entry in families.Values)
            {
                ReportMajorityMismatch("unit_variant_consistency", entry.Buckets, entry.Order, report,
                    (pref, prefCount, varName, varCount) =>
                        $"全文同时使用了单位写法 “{pref}”({prefCount} 处) 与 “{varName}”({varCount} 处)，建议全文统一。");
            }
        }

        private static void ReportMajorityMismatch(
            string rule,
            Dictionary<string, List<Marker>> buckets,
            List<string> order,
            Action<string, Marker, string> report,
            Func<string, int, string, int, string> formatReason)
        {
            if (buckets.Count < 2) return;
            string preferred = order[0];
            int preferredCount = buckets[preferred].Count;
            for (int i = 1; i < order.Count; i++)
            {
                string candidate = order[i];
                int count = buckets[candidate].Count;
                if (count > preferredCount)
                {
                    preferred = candidate;
                    preferredCount = count;
                }
            }

            int reported = 0;
            foreach (string variant in order)
            {
                if (string.Equals(variant, preferred, StringComparison.Ordinal)) continue;
                var markers = buckets[variant];
                string reason = formatReason(preferred, preferredCount, variant, markers.Count);
                foreach (var marker in markers)
                {
                    if (reported >= MaxVariantReportsPerFamily) return;
                    DocumentScanContext.CheckCancellation();
                    report(rule, marker, reason);
                    reported++;
                }
            }
        }

        private sealed class SpellingHit
        {
            public Marker Marker;
            public string Word;
            public string Counterpart;
        }

        private static void CheckSpellingVariantConsistency(string text, Action<string, Marker, string> report)
        {
            var usHits = new List<SpellingHit>();
            var ukHits = new List<SpellingHit>();

            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                int i = start;
                while (i < end)
                {
                    if ((i & 1023) == 0) DocumentScanContext.CheckCancellation();
                    if (!IsLatin(text[i])) { i++; continue; }
                    int wordStart = i;
                    while (i < end && IsLatin(text[i])) i++;
                    int len = i - wordStart;
                    if (len < 4 || len > 20) continue;
                    if ((wordStart > 0 && (char.IsDigit(text[wordStart - 1]) || text[wordStart - 1] == '_')) ||
                        (i < text.Length && (char.IsDigit(text[i]) || text[i] == '_'))) continue;

                    string raw = text.Substring(wordStart, len);
                    string lower = raw.ToLowerInvariant();
                    if (!SpellingPairs.TryGetValue(lower, out var info)) continue;

                    string counterpart = char.IsUpper(raw[0])
                        ? char.ToUpperInvariant(info.Counterpart[0]) + info.Counterpart.Substring(1)
                        : info.Counterpart;
                    var hit = new SpellingHit
                    {
                        Marker = new Marker { Start = wordStart, Length = len },
                        Word = raw,
                        Counterpart = counterpart
                    };
                    if (info.IsUs) usHits.Add(hit);
                    else ukHits.Add(hit);
                }
            }

            if (usHits.Count == 0 || ukHits.Count == 0) return;
            bool usMajority = usHits.Count >= ukHits.Count;
            var minority = usMajority ? ukHits : usHits;
            int majorCount = usMajority ? usHits.Count : ukHits.Count;
            int minorCount = minority.Count;
            string majorLabel = usMajority ? "美式" : "英式";
            string minorLabel = usMajority ? "英式" : "美式";

            int reported = 0;
            foreach (var hit in minority)
            {
                if (reported >= MaxVariantReportsPerFamily) break;
                DocumentScanContext.CheckCancellation();
                report("spelling_variant_consistency", hit.Marker,
                    $"全文以{majorLabel}拼写为主（{majorCount} 处），此处为{minorLabel}拼写 “{hit.Word}”（共 {minorCount} 处），建议统一为 “{hit.Counterpart}”。");
                reported++;
            }
        }

        private const string PanelItem = @"(?:\([A-Za-z]\)|[A-Za-z](?![A-Za-z0-9_]))";
        private static readonly Regex SubfigureCitationRegex = new Regex(
            @"(?:(?<![a-z0-9_])(?:" + EnglishSuppPrefix + Space + @"{1,8})?Fig(?:ure)?s?\.?|(?<cn>" + ChineseSuppPrefix + @"?图))" +
            Space + @"{0,8}(?<id>(?:S-?)?[1-9][0-9]{0,2})" +
            @"(?<panels>(?:" + Space + @"{0,2}\([A-Za-z]\)(?:" + Space + @"*(?:[–—\-,，、]|and|和|与|及)" + Space + @"*\([A-Za-z]\))*|" +
            Space + @"{0,2}\([A-Za-z](?:" + Space + @"*[–—\-,，、]" + Space + @"*[A-Za-z])*\)|" +
            @"[A-Za-z](?![A-Za-z0-9_])(?:" + Space + @"*(?:[–—\-,，、]|(?<=" + Space + @")and|和|与|及)" + Space + @"*" + PanelItem + @")*))",
            RegexOptions.Compiled | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private static readonly Regex PanelRangeRegex = new Regex(
            @"\(?(?<from>[A-Za-z])\)?" + Space + @"*[–—\-]" + Space + @"*\(?(?<to>[A-Za-z])\)?",
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private static readonly Regex SinglePanelTokenRegex = new Regex(
            @"(?<![A-Za-z])(?:\((?<p>[A-Za-z])\)|(?<p>[A-Za-z]))(?![A-Za-z])",
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private static readonly Regex CaptionPanelRegex = new Regex(
            @"(?<![A-Za-z0-9])(?:\((?<p>[A-Za-z])\)|(?<p>[A-Za-z])\))(?=\s|[\u4e00-\u9fffA-Za-z])",
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);

        private sealed class FigurePanelState
        {
            public readonly HashSet<char> CitedPanels = new HashSet<char>();
            public readonly Dictionary<char, Marker> FirstCiteMarker = new Dictionary<char, Marker>();
            public readonly HashSet<char> CaptionPanels = new HashSet<char>();
            public readonly List<char> OrderedCaptionPanels = new List<char>();
            public Marker CaptionMarker;
        }

        private static List<char> ExpandPanelTokens(string rawPanels)
        {
            var result = new List<char>();
            if (string.IsNullOrEmpty(rawPanels)) return result;

            var consumed = new bool[rawPanels.Length];
            foreach (Match range in PanelRangeRegex.Matches(rawPanels))
            {
                char from = char.ToLowerInvariant(range.Groups["from"].Value[0]);
                char to = char.ToLowerInvariant(range.Groups["to"].Value[0]);
                if (from >= 'a' && to <= 'z' && to > from && to - from <= 15)
                {
                    for (char c = from; c <= to; c++) result.Add(c);
                    for (int k = range.Index; k < range.Index + range.Length; k++) consumed[k] = true;
                }
            }

            foreach (Match tok in SinglePanelTokenRegex.Matches(rawPanels))
            {
                if (consumed[tok.Index]) continue;
                char p = char.ToLowerInvariant(tok.Groups["p"].Value[0]);
                if (p >= 'a' && p <= 'z') result.Add(p);
            }
            return result;
        }

        internal enum PanelStatus { Complete, Uncited, MissingInCaption, MissingInSequence }

        internal sealed class SubfigurePanelEntry
        {
            public char Label { get; set; }
            public PanelStatus Status { get; set; }
            public string CiteTarget { get; set; }
            public string Reason { get; set; }
        }

        internal sealed class SubfigureOverview
        {
            public int SeriesIndex { get; set; }
            public int Number { get; set; }
            public bool HasCaptionPanels { get; set; }
            public List<char> CaptionPanels { get; } = new List<char>();
            public List<char> CitedPanels { get; } = new List<char>();
            public List<char> MissingCaptionPanels { get; } = new List<char>();
            public List<char> MissingBodyPanels { get; } = new List<char>();
            public List<char> UncitedCaptionPanels { get; } = new List<char>();
            public List<char> UndefinedCitedPanels { get; } = new List<char>();
            public List<SubfigurePanelEntry> Entries { get; } = new List<SubfigurePanelEntry>();
            public Marker CaptionMarker { get; set; }
            public Marker FirstCiteMarker { get; set; }
            public Dictionary<char, Marker> PanelCiteMarkers { get; } = new Dictionary<char, Marker>();
            public bool HasIssue =>
                MissingCaptionPanels.Count > 0 || MissingBodyPanels.Count > 0 ||
                UncitedCaptionPanels.Count > 0 || UndefinedCitedPanels.Count > 0;
        }

        internal static Dictionary<(int Series, int Number), SubfigureOverview> ReadSubfigureOverviews(
            string text, System.Threading.CancellationToken token)
        {
            var result = new Dictionary<(int Series, int Number), SubfigureOverview>();
            if (string.IsNullOrEmpty(text)) return result;
            token.ThrowIfCancellationRequested();

            int end = ProtectedRangeService.FindReferencesSectionInText(text, 0, token)?.Start ?? text.Length;
            var regions = new List<(int Start, int End)>();
            if (end > 0) regions.Add((0, end));
            for (int line = end; line < text.Length;)
            {
                token.ThrowIfCancellationRequested();
                int stop = text.IndexOfAny(LineEnds, line);
                if (stop < 0) break;
                if (stop - line <= 100 && SubmissionLength.IsCaptionHeading(
                    SubmissionSections.HeadingKey(text.Substring(line, stop - line))))
                {
                    if (stop + 1 < text.Length) regions.Add((stop + 1, text.Length));
                    break;
                }
                line = stop + 1;
            }

            var states = new Dictionary<(int Series, int Number), FigurePanelState>();
            FigurePanelState GetState(int series, int number)
            {
                var key = (series, number);
                if (!states.TryGetValue(key, out var state))
                {
                    state = new FigurePanelState();
                    states[key] = state;
                }
                return state;
            }

            foreach (var region in regions)
            {
                int start = region.Start;
                int regionEnd = region.End;
                if (regionEnd - start < 5) continue;

                for (var match = SubfigureCitationRegex.Match(text, start, regionEnd - start); match.Success; match = match.NextMatch())
                {
                    token.ThrowIfCancellationRequested();
                    bool chinese = match.Groups["cn"].Success;
                    if (IsCaption(text, match, chinese)) continue;

                    int figNum = ParseSeriesNumber(match.Groups["id"].Value, out bool explicitS);
                    bool supplement = match.Groups["supp"].Success || explicitS;
                    bool isExtended = match.Groups["ext"].Success;
                    int seriesIndex = ResolveSeriesIndex(false, supplement, isExtended);

                    var panels = ExpandPanelTokens(match.Groups["panels"].Value);
                    if (panels.Count == 0) continue;

                    var state = GetState(seriesIndex, figNum);
                    var marker = new Marker { Start = match.Index, Length = match.Length, Number = figNum };
                    foreach (char p in panels)
                    {
                        if (state.CitedPanels.Add(p))
                            state.FirstCiteMarker[p] = marker;
                    }
                }

                for (var match = Labels.Match(text, start, regionEnd - start); match.Success; match = match.NextMatch())
                {
                    token.ThrowIfCancellationRequested();
                    if (match.Groups["table"].Success) continue;
                    var ids = match.Groups["id"].Captures;
                    if (ids.Count != 1 || match.Groups["panel"].Success || match.Groups["plural"].Success) continue;
                    bool chinese = match.Groups["cn"].Success;
                    if (!IsCaption(text, match, chinese)) continue;

                    int lineStart = match.Index + match.Length;
                    int lineEnd = text.IndexOfAny(LineEnds, lineStart);
                    if (lineEnd < 0) lineEnd = text.Length;
                    if (lineEnd > regionEnd) lineEnd = regionEnd;
                    if (lineEnd <= lineStart) continue;

                    int figNum = ParseSeriesNumber(ids[0].Value, out bool explicitS);
                    bool supplement = match.Groups["supp"].Success || explicitS;
                    bool isExtended = match.Groups["ext"].Success;
                    int seriesIndex = ResolveSeriesIndex(false, supplement, isExtended);

                    var detected = new List<char>();
                    var seen = new HashSet<char>();
                    for (var pm = CaptionPanelRegex.Match(text, lineStart, lineEnd - lineStart); pm.Success; pm = pm.NextMatch())
                    {
                        char p = char.ToLowerInvariant(pm.Groups["p"].Value[0]);
                        if (p < 'a' || p > 'z') continue;
                        if (p > 'p' && (detected.Count == 0 || p > detected.Max() + 1)) continue;
                        if (seen.Add(p)) detected.Add(p);
                    }
                    if (detected.Count < 2) continue;

                    var state = GetState(seriesIndex, figNum);
                    if (state.CaptionMarker == null)
                    {
                        state.CaptionMarker = new Marker { Start = match.Index, Length = match.Length, Number = figNum };
                        foreach (char p in detected)
                        {
                            if (state.CaptionPanels.Add(p))
                                state.OrderedCaptionPanels.Add(p);
                        }
                    }
                }
            }

            foreach (var kv in states)
            {
                token.ThrowIfCancellationRequested();
                var (seriesIndex, figNum) = kv.Key;
                var state = kv.Value;
                bool hasCaption = state.CaptionPanels.Count >= 2 && state.CaptionMarker != null;
                var overview = new SubfigureOverview
                {
                    SeriesIndex = seriesIndex,
                    Number = figNum,
                    HasCaptionPanels = hasCaption,
                    CaptionMarker = state.CaptionMarker
                };
                overview.CaptionPanels.AddRange(state.OrderedCaptionPanels);
                overview.CitedPanels.AddRange(state.CitedPanels.OrderBy(c => c));
                foreach (var pm in state.FirstCiteMarker)
                    overview.PanelCiteMarkers[pm.Key] = pm.Value;

                if (hasCaption)
                {
                    char minCap = state.CaptionPanels.Min();
                    char maxCap = state.CaptionPanels.Max();
                    char startChar = minCap == 'b' ? 'a' : minCap;
                    for (char c = startChar; c <= maxCap; c++)
                    {
                        if (!state.CaptionPanels.Contains(c))
                            overview.MissingCaptionPanels.Add(c);
                    }
                }

                var reportedBodyGap = new HashSet<char>();
                if (state.CitedPanels.Count >= 2)
                {
                    char minCite = state.CitedPanels.Min();
                    char maxCite = state.CitedPanels.Max();
                    char startChar = minCite == 'b' ? 'a' : minCite;
                    char firstAfterGap = '\0';
                    for (char c = startChar; c <= maxCite; c++)
                    {
                        if (state.CitedPanels.Contains(c))
                        {
                            if (overview.MissingBodyPanels.Count > 0 && firstAfterGap == '\0')
                                firstAfterGap = c;
                            continue;
                        }
                        if (!hasCaption)
                        {
                            overview.MissingBodyPanels.Add(c);
                            reportedBodyGap.Add(c);
                        }
                    }
                    if (overview.MissingBodyPanels.Count > 0)
                    {
                        overview.FirstCiteMarker = (firstAfterGap != '\0' && state.FirstCiteMarker.TryGetValue(firstAfterGap, out var m))
                            ? m : state.FirstCiteMarker.Values.First();
                    }
                }
                if (overview.FirstCiteMarker == null && state.FirstCiteMarker.Count > 0)
                    overview.FirstCiteMarker = state.FirstCiteMarker.OrderBy(p => p.Key).First().Value;

                if (hasCaption && state.CitedPanels.Count > 0)
                {
                    foreach (char p in state.OrderedCaptionPanels)
                    {
                        if (!state.CitedPanels.Contains(p) && !reportedBodyGap.Contains(p))
                            overview.UncitedCaptionPanels.Add(p);
                    }
                }
                if (hasCaption)
                {
                    foreach (char p in state.CitedPanels.OrderBy(c => c))
                    {
                        if (!state.CaptionPanels.Contains(p))
                            overview.UndefinedCitedPanels.Add(p);
                    }
                }

                var union = new SortedSet<char>();
                foreach (char c in state.CaptionPanels) union.Add(c);
                foreach (char c in state.CitedPanels) union.Add(c);
                if (union.Count > 0)
                {
                    char minAll = union.Min == 'b' ? 'a' : union.Min;
                    char maxAll = union.Max;
                    string figLabel = FormatFigureLabel(seriesIndex, figNum);
                    for (char c = minAll; c <= maxAll; c++)
                    {
                        bool inCap = state.CaptionPanels.Contains(c);
                        bool inCite = state.CitedPanels.Contains(c);
                        PanelStatus status;
                        string reason;
                        if (hasCaption && inCap && inCite)
                        {
                            status = PanelStatus.Complete;
                            reason = $"{figLabel}({c})：图注与正文引用已匹配。";
                        }
                        else if (hasCaption && inCap && !inCite)
                        {
                            status = state.CitedPanels.Count > 0 ? PanelStatus.Uncited : PanelStatus.Complete;
                            reason = state.CitedPanels.Count > 0
                                ? $"{figLabel}({c})：图注已定义，但正文分图引用未提及。"
                                : $"{figLabel}({c})：图注已定义（正文整体引用）。";
                        }
                        else if (hasCaption && !inCap && inCite)
                        {
                            status = PanelStatus.MissingInCaption;
                            reason = $"{figLabel}({c})：正文已引用，但图注中未识别到该子图。";
                        }
                        else if (hasCaption && !inCap && !inCite)
                        {
                            status = PanelStatus.MissingInSequence;
                            reason = $"{figLabel}({c})：图注子图编号疑似遗漏。";
                        }
                        else if (!hasCaption && inCite)
                        {
                            status = PanelStatus.Complete;
                            reason = $"{figLabel}({c})：正文已引用（未识别到多子图图注）。";
                        }
                        else
                        {
                            status = PanelStatus.MissingInSequence;
                            reason = $"{figLabel}({c})：正文子图引用序列疑似遗漏。";
                        }
                        overview.Entries.Add(new SubfigurePanelEntry
                        {
                            Label = c,
                            Status = status,
                            Reason = reason
                        });
                    }
                }

                result[kv.Key] = overview;
            }

            return result;
        }

        private static string FormatPanelList(IEnumerable<char> panels) =>
            string.Join(", ", panels.Select(c => "(" + c + ")"));

        private static void CheckSubfigureConsistency(string text, Action<string, Marker, string> report)
        {
            var states = new Dictionary<(int Series, int Number), FigurePanelState>();

            FigurePanelState GetState(int series, int number)
            {
                var key = (series, number);
                if (!states.TryGetValue(key, out var state))
                {
                    state = new FigurePanelState();
                    states[key] = state;
                }
                return state;
            }

            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (end - start < 5) continue;

                // 1. Collect body subfigure citations
                for (var match = SubfigureCitationRegex.Match(text, start, end - start); match.Success; match = match.NextMatch())
                {
                    DocumentScanContext.CheckCancellation();
                    bool chinese = match.Groups["cn"].Success;
                    if (IsCaption(text, match, chinese)) continue;

                    int figNum = ParseSeriesNumber(match.Groups["id"].Value, out bool explicitS);
                    bool supplement = match.Groups["supp"].Success || explicitS;
                    bool isExtended = match.Groups["ext"].Success;
                    int seriesIndex = ResolveSeriesIndex(false, supplement, isExtended);

                    var panels = ExpandPanelTokens(match.Groups["panels"].Value);
                    if (panels.Count == 0) continue;

                    var state = GetState(seriesIndex, figNum);
                    var marker = new Marker { Start = match.Index, Length = match.Length, Number = figNum };
                    foreach (char p in panels)
                    {
                        if (state.CitedPanels.Add(p))
                            state.FirstCiteMarker[p] = marker;
                    }
                }

                // 2. Collect caption subfigure definitions
                for (var match = Labels.Match(text, start, end - start); match.Success; match = match.NextMatch())
                {
                    DocumentScanContext.CheckCancellation();
                    if (match.Groups["table"].Success) continue;
                    var ids = match.Groups["id"].Captures;
                    if (ids.Count != 1 || match.Groups["panel"].Success || match.Groups["plural"].Success) continue;
                    bool chinese = match.Groups["cn"].Success;
                    if (!IsCaption(text, match, chinese)) continue;

                    int lineStart = match.Index + match.Length;
                    int lineEnd = text.IndexOfAny(LineEnds, lineStart);
                    if (lineEnd < 0) lineEnd = text.Length;
                    if (lineEnd > end) lineEnd = end;
                    if (lineEnd <= lineStart) continue;

                    int figNum = ParseSeriesNumber(ids[0].Value, out bool explicitS);
                    bool supplement = match.Groups["supp"].Success || explicitS;
                    bool isExtended = match.Groups["ext"].Success;
                    int seriesIndex = ResolveSeriesIndex(false, supplement, isExtended);

                    var detected = new List<char>();
                    var seen = new HashSet<char>();
                    for (var pm = CaptionPanelRegex.Match(text, lineStart, lineEnd - lineStart); pm.Success; pm = pm.NextMatch())
                    {
                        char p = char.ToLowerInvariant(pm.Groups["p"].Value[0]);
                        if (p < 'a' || p > 'z') continue;
                        if (p > 'p' && (detected.Count == 0 || p > detected.Max() + 1)) continue;
                        if (seen.Add(p)) detected.Add(p);
                    }
                    if (detected.Count < 2) continue;

                    var state = GetState(seriesIndex, figNum);
                    if (state.CaptionMarker == null)
                    {
                        state.CaptionMarker = new Marker { Start = match.Index, Length = match.Length, Number = figNum };
                        foreach (char p in detected)
                        {
                            if (state.CaptionPanels.Add(p))
                                state.OrderedCaptionPanels.Add(p);
                        }
                    }
                }
            }

            // 3. Report omissions and mismatches
            foreach (var kv in states)
            {
                DocumentScanContext.CheckCancellation();
                var (seriesIndex, figNum) = kv.Key;
                var state = kv.Value;
                string figLabel = FormatFigureLabel(seriesIndex, figNum);
                bool hasCaption = state.CaptionPanels.Count >= 2 && state.CaptionMarker != null;

                // 3a. Internal gap in caption panels
                if (hasCaption)
                {
                    char minCap = state.CaptionPanels.Min();
                    char maxCap = state.CaptionPanels.Max();
                    char startChar = minCap == 'b' ? 'a' : minCap;
                    var missingInCaption = new List<char>();
                    for (char c = startChar; c <= maxCap; c++)
                    {
                        if (!state.CaptionPanels.Contains(c)) missingInCaption.Add(c);
                    }
                    if (missingInCaption.Count > 0)
                    {
                        report("subfigure_sequence", state.CaptionMarker,
                            $"图注 {figLabel} 的子图编号疑似遗漏 {FormatPanelList(missingInCaption)}，请核对子图标号连续性。");
                    }
                }

                // 3b. Gap in body subfigure citations
                var reportedBodyGap = new HashSet<char>();
                if (state.CitedPanels.Count >= 2)
                {
                    char minCite = state.CitedPanels.Min();
                    char maxCite = state.CitedPanels.Max();
                    char startChar = minCite == 'b' ? 'a' : minCite;
                    var missingInBody = new List<char>();
                    char firstAfterGap = '\0';
                    for (char c = startChar; c <= maxCite; c++)
                    {
                        if (state.CitedPanels.Contains(c))
                        {
                            if (missingInBody.Count > 0 && firstAfterGap == '\0')
                                firstAfterGap = c;
                            continue;
                        }
                        if (!hasCaption)
                        {
                            missingInBody.Add(c);
                            reportedBodyGap.Add(c);
                        }
                    }
                    if (missingInBody.Count > 0)
                    {
                        Marker anchor = (firstAfterGap != '\0' && state.FirstCiteMarker.TryGetValue(firstAfterGap, out var m))
                            ? m : state.FirstCiteMarker.Values.First();
                        report("subfigure_sequence", anchor,
                            $"正文中 {figLabel} 的子图引用疑似遗漏 {FormatPanelList(missingInBody)}，请核对是否漏引子图。");
                    }
                }

                if (!hasCaption) continue;

                // 3c. Caption-defined panels uncited in body (only when body cites specific panels)
                if (state.CitedPanels.Count > 0)
                {
                    var uncited = state.OrderedCaptionPanels
                        .Where(p => !state.CitedPanels.Contains(p) && !reportedBodyGap.Contains(p))
                        .ToList();
                    if (uncited.Count > 0)
                    {
                        report("subfigure_sequence", state.CaptionMarker,
                            $"图注 {figLabel} 定义了子图 {FormatPanelList(uncited)}，但正文分图引用中未出现，请核对是否漏引。");
                    }
                }

                // 3d. Body cites a panel absent from the caption
                foreach (char p in state.CitedPanels.OrderBy(c => c))
                {
                    if (!state.CaptionPanels.Contains(p) && state.FirstCiteMarker.TryGetValue(p, out var citeMarker))
                    {
                        report("subfigure_sequence", citeMarker,
                            $"正文引用了 {figLabel}({p})，但对应图注中未识别到子图 ({p})，请核对子图编号。");
                    }
                }
            }
        }

        // ===== Equation Numbering, Abstract Citations, Citation Brackets & Duplicate Bibliography =====

        private static readonly Regex DisplayEquationTagRegex = new Regex(
            @"\([ \t\u00A0]*(?<id>(?:S-?)?[1-9][0-9]{0,2})[ \t\u00A0]*\)[ \t\u00A0\u3000]*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex EquationCiteRegex = new Regex(
            @"(?:(?<![A-Za-z0-9_])(?<label>Equations?|Eqs?\.?)|(?<cn>公式|式))" + Space + @"{0,4}" +
            @"(?<paren>\()?" + Space + @"{0,2}(?<id>(?:S-?)?[1-9][0-9]{0,2})(?(paren)" + Space + @"{0,2}\)|(?![A-Za-z0-9_]|[.．][0-9]))" +
            @"(?:" + Space + @"{0,4}" + Separator + Space + @"{0,4}(?<op>\()?(?<id>(?:S-?)?[1-9][0-9]{0,2})(?(op)\)|(?![A-Za-z0-9_]|[.．][0-9]))){0,16}",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex AbstractBracketCiteRegex = new Regex(
            @"\[[1-9][0-9]?(?:[ \t]*[,，–—\-][ \t]*[1-9][0-9]?)*\]",
            RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex CitationBracketGroupRegex = new Regex(
            @"\[(?<body>[1-9][0-9]{0,2}(?:[ \t]*[,，–—\-][ \t]*[1-9][0-9]{0,2})+)\]",
            RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex NonCitationPrefixRegex = new Regex(
            @"(?:\b(?:eqs?\.?|equations?|figs?\.?|figures?|tables?|intervals?|ranges?|from|between|direction|axis|plane)|区间|晶向|晶面|[=∈])\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex BibEntryStartRegex = new Regex(
            @"^\s*(?:\[(?<n>[1-9][0-9]{0,3})\]|(?<n>[1-9][0-9]{0,3})[.．、\)）])\s+(?<body>.+)$",
            RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex BibEndHeadingRegex = new Regex(
            @"\A(?:supplementary|supplemental|supporting\s+information|appendix|acknowledg(?:e)?ments?|figure\s+(?:legends|captions)|tables?|figures?|补充材料|附录|致谢|图注)\b",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex BibDoiRegex = new Regex(
            @"10\.\d{4,9}/[^\s,;>\]）)。]+",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex BibYearRegex = new Regex(
            @"(?<!\d)(?:19|20)\d{2}(?!\d)",
            RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly char[] EquationMathHints = { '\t', '\u0001', '=', '≈', '≠', '≤', '≥', '∝', '→', '⇌', '±', '+', '−' };

        private static bool LooksLikeDisplayEquationLine(string text, int lineStart, int tagStart)
        {
            if (tagStart <= lineStart) return false;
            int mathIdx = text.LastIndexOfAny(EquationMathHints, tagStart - 1, tagStart - lineStart);
            if (mathIdx < 0) return false;
            // Require trailing segment after last math marker to stay short (avoid prose sentences ending in "(1)").
            int asciiWords = 0;
            bool inWord = false;
            for (int i = mathIdx + 1; i < tagStart; i++)
            {
                char c = text[i];
                if (IsLatin(c))
                {
                    if (!inWord) { asciiWords++; inWord = true; }
                }
                else inWord = false;
            }
            return asciiWords <= 8;
        }

        internal static Series[] ReadEquationSeries(string text, System.Threading.CancellationToken token)
        {
            var groups = new[] { new Series(), new Series() };
            if (string.IsNullOrEmpty(text)) return groups;
            int end = ProtectedRangeService.FindReferencesSectionInText(text, 0, token)?.Start ?? text.Length;
            IndexEquations(text, 0, end, groups, false, null, token);
            return groups;
        }

        private static void IndexEquations(
            string text,
            int rangeStart,
            int rangeEnd,
            Series[] groups,
            bool evidenceOnly,
            Action<int, Marker> onDuplicate,
            System.Threading.CancellationToken token)
        {
            // 1. Display equation tags at end of lines
            int pos = rangeStart;
            while (pos < rangeEnd)
            {
                token.ThrowIfCancellationRequested();
                int lineEnd = text.IndexOfAny(LineEnds, pos, rangeEnd - pos);
                int stop = lineEnd < 0 ? rangeEnd : lineEnd;
                if (stop > pos)
                {
                    int tailStart = Math.Max(pos, stop - 24);
                    var tagMatch = DisplayEquationTagRegex.Match(text, tailStart, stop - tailStart);
                    if (tagMatch.Success && LooksLikeDisplayEquationLine(text, pos, tagMatch.Index))
                    {
                        var idGroup = tagMatch.Groups["id"];
                        int num = ParseSeriesNumber(idGroup.Value, out bool isSupp);
                        var group = groups[isSupp ? 1 : 0];
                        if (evidenceOnly)
                        {
                            group.VisibleCaptions.Add(num);
                        }
                        else
                        {
                            var marker = new Marker { Start = tagMatch.Index, Length = tagMatch.Length, Number = num };
                            if (group.Captions.ContainsKey(num))
                            {
                                group.Duplicates.Add(marker);
                                onDuplicate?.Invoke(isSupp ? 1 : 0, marker);
                            }
                            else
                            {
                                group.Captions.Add(num, marker);
                                group.OrderedCaptions.Add(marker);
                            }
                        }
                    }
                }
                if (lineEnd < 0) break;
                pos = lineEnd + 1;
            }

            // 2. Body equation references
            for (var match = EquationCiteRegex.Match(text, rangeStart, rangeEnd - rangeStart); match.Success; match = match.NextMatch())
            {
                token.ThrowIfCancellationRequested();
                var ids = match.Groups["id"].Captures;
                var seps = match.Groups["sep"].Captures;
                int previous = 0;
                bool supplement = false;
                for (int i = 0; i < ids.Count; i++)
                {
                    var id = ids[i];
                    int num = ParseSeriesNumber(id.Value, out bool explicitS);
                    if (explicitS) { supplement = true; previous = 0; }
                    var group = groups[supplement ? 1 : 0];
                    int from = num;
                    if (previous != 0 && i - 1 < seps.Count && "–—-至到tT".IndexOf(seps[i - 1].Value[0]) >= 0)
                    {
                        if (num > previous && num - previous <= 30) from = previous + 1;
                        else group.AmbiguousRange = true;
                    }
                    for (int n = from; n <= num; n++)
                    {
                        if (evidenceOnly) group.VisibleReferences.Add(n);
                        else if (!group.References.ContainsKey(n))
                        {
                            int start = i == 0 || n != num ? match.Index : id.Index;
                            var refMarker = new Marker { Start = start, Length = id.Index + id.Length - start, Number = n };
                            group.References.Add(n, refMarker);
                            group.OrderedReferences.Add(refMarker);
                        }
                    }
                    previous = num;
                }
            }
        }

        private static void CheckEquationNumbering(string text, DocumentSnapshot snapshot, Action<string, Marker, string> report)
        {
            var token = DocumentScanContext.CurrentToken;
            var groups = new[] { new Series(), new Series() };
            var dupReports = new List<(int Series, Marker Marker)>();
            var styleBuckets = new Dictionary<string, List<Marker>>(StringComparer.Ordinal);
            var styleOrder = new List<string>();

            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                token.ThrowIfCancellationRequested();
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (end <= start) continue;

                IndexEquations(text, start, end, groups, false, (s, m) => dupReports.Add((s, m)), token);

                // Track mid-sentence English equation reference style: "Eq. (1)" vs "Eq. 1" vs "Equation (1)"
                for (var m = EquationCiteRegex.Match(text, start, end - start); m.Success; m = m.NextMatch())
                {
                    token.ThrowIfCancellationRequested();
                    if (!m.Groups["label"].Success) continue;
                    string label = m.Groups["label"].Value;
                    bool isPlural = label.StartsWith("Eqs", StringComparison.Ordinal) || label.StartsWith("Equations", StringComparison.Ordinal);
                    if (isPlural) continue;
                    if (IsSentenceInitial(text, m.Groups["label"].Index) && label == "Equation") continue;
                    string styleKey = label + (m.Groups["paren"].Success ? " (n)" : " n");
                    if (!styleBuckets.TryGetValue(styleKey, out var list))
                    {
                        list = new List<Marker>();
                        styleBuckets[styleKey] = list;
                        styleOrder.Add(styleKey);
                    }
                    list.Add(new Marker { Start = m.Index, Length = m.Length });
                }
            }

            if (snapshot != null && !string.IsNullOrEmpty(snapshot.SourceText) &&
                text.IndexOf('\u0001') >= 0 && snapshot.SourceText != text)
            {
                int refEnd = ProtectedRangeService.FindReferencesSectionInText(snapshot.SourceText, 0, token)?.Start ?? snapshot.SourceText.Length;
                IndexEquations(snapshot.SourceText, 0, refEnd, groups, true, null, token);
            }

            foreach (var dup in dupReports)
            {
                string prefix = dup.Series == 1 ? "S" : "";
                report("equation_numbering", dup.Marker, $"独立公式编号 ({prefix}{dup.Marker.Number}) 重复出现，请核对公式序号。");
            }

            for (int s = 0; s < groups.Length; s++)
            {
                var group = groups[s];
                string prefix = s == 1 ? "S" : "";
                int last = 0;
                foreach (var eq in group.OrderedCaptions)
                {
                    token.ThrowIfCancellationRequested();
                    if (last > 0)
                    {
                        if (eq.Number < last)
                            report("equation_numbering", eq, $"公式编号倒序：上一个为 ({prefix}{last})，当前为 ({prefix}{eq.Number})。");
                        else if (eq.Number > last + 1 && !group.Captions.ContainsKey(eq.Number - 1) && !group.VisibleCaptions.Contains(eq.Number - 1))
                            report("equation_numbering", eq, $"公式编号从 ({prefix}{last}) 跳至 ({prefix}{eq.Number})，疑似漏编公式序号。");
                    }
                    last = eq.Number;
                }

                if (group.Captions.Count > 0)
                {
                    foreach (var pair in group.References)
                    {
                        token.ThrowIfCancellationRequested();
                        if (!group.Captions.ContainsKey(pair.Key) && !group.VisibleCaptions.Contains(pair.Key))
                            report("equation_numbering", pair.Value, $"正文引用了公式 ({prefix}{pair.Key})，但未在文中识别到对应公式编号。");
                    }
                }
            }

            ReportMajorityMismatch("equation_numbering", styleBuckets, styleOrder, report,
                (pref, prefCount, varName, varCount) =>
                    $"全文句中公式引用写法混用：主要为 “{pref}”（{prefCount} 处），此处为 “{varName}”（{varCount} 处），建议统一。");
        }

        private static void CheckAbstractCitations(string text, Action<string, Marker, string> report)
        {
            var abstractSpans = ProtectedRangeService.FindAbstractSpans(text);
            if (abstractSpans.Count == 0) return;

            var token = DocumentScanContext.CurrentToken;
            foreach (var absSpan in abstractSpans)
            {
                foreach (var scanSpan in DocumentScanContext.GetScannableSpans(text))
                {
                    int start = Math.Max(absSpan.Start, scanSpan.Start);
                    int end = Math.Min(absSpan.End, scanSpan.End);
                    if (end <= start) continue;

                    for (var m = AbstractBracketCiteRegex.Match(text, start, end - start); m.Success; m = m.NextMatch())
                    {
                        token.ThrowIfCancellationRequested();
                        int preStart = Math.Max(start, m.Index - 20);
                        if (NonCitationPrefixRegex.IsMatch(text.Substring(preStart, m.Index - preStart))) continue;
                        report("abstract_citation_ban", new Marker { Start = m.Index, Length = m.Length },
                            $"摘要中出现文献引用角标 “{m.Value}”。多数期刊要求摘要独立成篇，不引用文献。");
                    }

                    for (var m = Labels.Match(text, start, end - start); m.Success; m = m.NextMatch())
                    {
                        token.ThrowIfCancellationRequested();
                        report("abstract_citation_ban", new Marker { Start = m.Index, Length = m.Length },
                            $"摘要中出现图表引用 “{m.Value}”。多数期刊要求摘要独立成篇，不引用正文图表。");
                    }
                }
            }
        }

        private static string FormatCompressedCitations(List<int> sortedDistinct)
        {
            var parts = new List<string>();
            int i = 0;
            while (i < sortedDistinct.Count)
            {
                int start = sortedDistinct[i];
                int end = start;
                while (i + 1 < sortedDistinct.Count && sortedDistinct[i + 1] == end + 1)
                {
                    i++;
                    end = sortedDistinct[i];
                }
                if (end - start >= 2) parts.Add($"{start}–{end}");
                else if (end == start + 1) { parts.Add(start.ToString(CultureInfo.InvariantCulture)); parts.Add(end.ToString(CultureInfo.InvariantCulture)); }
                else parts.Add(start.ToString(CultureInfo.InvariantCulture));
                i++;
            }
            return "[" + string.Join(", ", parts) + "]";
        }

        private static void CheckCitationBracketFormat(string text, Action<string, Marker, string> report)
        {
            var token = DocumentScanContext.CurrentToken;
            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (end - start < 5) continue;

                for (var m = CitationBracketGroupRegex.Match(text, start, end - start); m.Success; m = m.NextMatch())
                {
                    token.ThrowIfCancellationRequested();
                    int preStart = Math.Max(start, m.Index - 20);
                    if (NonCitationPrefixRegex.IsMatch(text.Substring(preStart, m.Index - preStart))) continue;

                    string body = m.Groups["body"].Value;
                    string[] rawTokens = body.Split(',', '，');
                    var expanded = new List<int>();
                    bool valid = true;
                    bool outOfOrder = false;
                    bool uncompressedRun = false;
                    int prev = 0;
                    int singletonRun = 0;
                    int prevSingleton = -1;

                    foreach (string rawTok in rawTokens)
                    {
                        string tok = rawTok.Trim();
                        int dashIdx = tok.IndexOfAny(new[] { '–', '—', '-' });
                        if (dashIdx > 0)
                        {
                            singletonRun = 0;
                            prevSingleton = -1;
                            if (!int.TryParse(tok.Substring(0, dashIdx).Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int a) ||
                                !int.TryParse(tok.Substring(dashIdx + 1).Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int b) ||
                                b < a || b - a > 50)
                            {
                                valid = false;
                                break;
                            }
                            if (a <= prev) outOfOrder = true;
                            for (int n = a; n <= b; n++) expanded.Add(n);
                            prev = b;
                        }
                        else
                        {
                            if (!int.TryParse(tok, NumberStyles.None, CultureInfo.InvariantCulture, out int n))
                            {
                                valid = false;
                                break;
                            }
                            if (n <= prev) outOfOrder = true;
                            if (prevSingleton >= 0 && n == prevSingleton + 1)
                            {
                                singletonRun++;
                                if (singletonRun >= 3) uncompressedRun = true;
                            }
                            else
                            {
                                singletonRun = 1;
                            }
                            prevSingleton = n;
                            expanded.Add(n);
                            prev = n;
                        }
                    }

                    if (!valid || (!outOfOrder && !uncompressedRun)) continue;
                    var sortedDistinct = expanded.Distinct().OrderBy(x => x).ToList();
                    string suggestion = FormatCompressedCitations(sortedDistinct);
                    string reason = outOfOrder
                        ? $"文献角标 “{m.Value}” 存在乱序或重复编号，建议整理为 “{suggestion}”。"
                        : $"连续文献角标 “{m.Value}” 未压缩为范围，建议合并为 “{suggestion}”。";
                    report("citation_bracket_format", new Marker { Start = m.Index, Length = m.Length }, reason);
                }
            }
        }

        internal sealed class DuplicateBibInfo
        {
            public int FirstNum;
            public int DupNum;
            public int DupLineStart;
            public int DupLineLen;
            public string DupSnippet;
            public bool SameDoi;
        }

        internal static List<DuplicateBibInfo> FindDuplicateBibliographyEntries(string fullText, System.Threading.CancellationToken token)
        {
            var results = new List<DuplicateBibInfo>();
            if (string.IsNullOrEmpty(fullText)) return results;
            var refSection = ProtectedRangeService.FindReferencesSectionInText(fullText, 0, token);
            if (refSection == null) return results;

            var byDoi = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var byTitle = new Dictionary<string, (int Num, string Year)>(StringComparer.Ordinal);

            int pos = refSection.Start;
            bool skippedHeading = false;
            while (pos < fullText.Length)
            {
                token.ThrowIfCancellationRequested();
                int lineEnd = fullText.IndexOfAny(LineEnds, pos);
                int stop = lineEnd < 0 ? fullText.Length : lineEnd;
                string line = fullText.Substring(pos, stop - pos);
                string trimmed = line.Trim();

                if (trimmed.Length > 0)
                {
                    if (!skippedHeading)
                    {
                        skippedHeading = true;
                    }
                    else if (trimmed.Length <= 80 && BibEndHeadingRegex.IsMatch(trimmed))
                    {
                        break;
                    }
                    else
                    {
                        var m = BibEntryStartRegex.Match(line);
                        if (m.Success && int.TryParse(m.Groups["n"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int entryNum))
                        {
                            string body = m.Groups["body"].Value.Trim();
                            var doiMatch = BibDoiRegex.Match(body);
                            string doi = doiMatch.Success ? doiMatch.Value.TrimEnd('.', ',', ';', ')', '）').ToLowerInvariant() : null;
                            if (doi != null)
                            {
                                if (byDoi.TryGetValue(doi, out int firstDoiNum) && firstDoiNum != entryNum)
                                {
                                    results.Add(new DuplicateBibInfo
                                    {
                                        FirstNum = firstDoiNum,
                                        DupNum = entryNum,
                                        DupLineStart = pos,
                                        DupLineLen = Math.Min(trimmed.Length, 80),
                                        DupSnippet = trimmed.Length > 80 ? trimmed.Substring(0, 80) + "…" : trimmed,
                                        SameDoi = true
                                    });
                                }
                                else byDoi[doi] = entryNum;
                            }
                            else
                            {
                                string cleaned = Regex.Replace(body, @"https?://\S+", " ", RegexOptions.IgnoreCase);
                                string bestSeg = cleaned;
                                foreach (string seg in cleaned.Split('.'))
                                {
                                    int letters = seg.Count(IsLatin);
                                    if (letters >= 25 && letters > bestSeg.Count(IsLatin) * 0.4 && seg.Length >= 30)
                                    {
                                        if (seg.Length > bestSeg.Length || bestSeg == cleaned) bestSeg = seg;
                                    }
                                }
                                string key = new string(bestSeg.Where(c => char.IsLetter(c)).Select(char.ToLowerInvariant).ToArray());
                                int minLen = key.Any(c => c >= '\u4e00' && c <= '\u9fff') ? 12 : 30;
                                if (key.Length >= minLen)
                                {
                                    var yearMatch = BibYearRegex.Match(body);
                                    string year = yearMatch.Success ? yearMatch.Value : "";
                                    if (byTitle.TryGetValue(key, out var existing) && existing.Num != entryNum &&
                                        (string.IsNullOrEmpty(year) || string.IsNullOrEmpty(existing.Year) || year == existing.Year))
                                    {
                                        results.Add(new DuplicateBibInfo
                                        {
                                            FirstNum = existing.Num,
                                            DupNum = entryNum,
                                            DupLineStart = pos,
                                            DupLineLen = Math.Min(trimmed.Length, 80),
                                            DupSnippet = trimmed.Length > 80 ? trimmed.Substring(0, 80) + "…" : trimmed,
                                            SameDoi = false
                                        });
                                    }
                                    else if (!byTitle.ContainsKey(key))
                                    {
                                        byTitle[key] = (entryNum, year);
                                    }
                                }
                            }
                        }
                    }
                }

                if (lineEnd < 0) break;
                pos = lineEnd + 1;
            }
            return results;
        }

        private static void CheckDuplicateBibliography(string text, DocumentSnapshot snapshot, Action<string, Marker, string> report)
        {
            var token = DocumentScanContext.CurrentToken;
            string source = snapshot != null && !string.IsNullOrEmpty(snapshot.SourceText) ? snapshot.SourceText : text;
            var dups = FindDuplicateBibliographyEntries(source, token);
            if (dups.Count == 0) return;

            var scannable = DocumentScanContext.GetScannableSpans(text);
            foreach (var dup in dups)
            {
                token.ThrowIfCancellationRequested();
                string reason = dup.SameDoi
                    ? $"参考文献 [{dup.FirstNum}] 与 [{dup.DupNum}] 具有相同 DOI，疑似重复收录同一篇文献。"
                    : $"参考文献 [{dup.FirstNum}] 与 [{dup.DupNum}] 题名/内容高度重合，疑似重复收录同一篇文献。";

                bool anchored = false;
                if (dup.DupLineStart + dup.DupLineLen <= text.Length)
                {
                    foreach (var sp in scannable)
                    {
                        if (dup.DupLineStart >= sp.Start && dup.DupLineStart + dup.DupLineLen <= sp.End)
                        {
                            report("duplicate_bibliography_entry", new Marker { Start = dup.DupLineStart, Length = dup.DupLineLen }, reason);
                            anchored = true;
                            break;
                        }
                    }
                }
                if (anchored) continue;

                // When References is protected, anchor the warning to the body citation of the duplicate number.
                var citeRx = new Regex($@"\[(?:[^\]]*,\s*)?{dup.DupNum}(?:\s*,[^\]]*)?\]", RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);
                foreach (var sp in scannable)
                {
                    var m = citeRx.Match(text, Math.Max(0, sp.Start), Math.Max(0, Math.Min(text.Length, sp.End) - Math.Max(0, sp.Start)));
                    if (m.Success)
                    {
                        report("duplicate_bibliography_entry", new Marker { Start = m.Index, Length = m.Length }, reason);
                        break;
                    }
                }
            }
        }
    }
}
