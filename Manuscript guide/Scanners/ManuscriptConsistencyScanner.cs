using System;
using System.Collections.Generic;
using System.Globalization;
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

        // Bound both the size of the index (four series, numbers 1..999) and list expansion.
        // Never treat a chapter number such as 3.2 as a reference to figure 3.
        private const string Space = @"[ \t\u00A0\u202F\u3000]";
        private const string Panel = @"(?:[a-z]|\([a-z]\))";
        private const string Number = @"(?<id>S?[1-9][0-9]{0,2})(?<panel>" + Panel + "(?:[–—-]" + Panel +
            @")?)?(?![a-z0-9_]|[.．][0-9])";
        private const string Separator = @"(?<sep>[–—\-至到]|[,，、](?:" + Space + @"{1,4}and)?|and|to|和|与|及|&)";
        private static readonly Regex Labels = new Regex(
            @"(?:(?<![a-z0-9_])(?:(?<supp>Supplementary|Supplemental|Supp\.?)" + Space + @"{1,8})?" +
            @"(?:Fig(?:ure)?(?<plural>s)?\.?|(?<table>Table)(?<plural>s)?)|(?<cn>(?<supp>补充|附)?(?:图|(?<table>表))))" +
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
        private static (bool Draft, bool Error, bool Label, bool Pair) FindSignals(string text)
        {
            bool draft = false, error = false, label = false, pair = false;
            var token = DocumentScanContext.CurrentToken;
            for (int i = 0; i < text.Length; i++)
            {
                if ((i & 1023) == 0) token.ThrowIfCancellationRequested();
                char c = text[i];
                if (c == '[' || c == '【' || c == 'T' || c == 'F') draft = true;
                if (c == '!' || c == '！') error = true;
                if (!label && (c == '图' || c == '表' || (i + 1 < text.Length &&
                    (((c == 'f' || c == 'F') && char.ToLowerInvariant(text[i + 1]) == 'i') ||
                     ((c == 't' || c == 'T') && char.ToLowerInvariant(text[i + 1]) == 'a')))))
                    label = true;
                if (!pair && (c == '(' || c == ')' || c == '[' || c == ']' || c == '"' ||
                    (c >= '\u2018' && (Opens.IndexOf(c) >= 0 || Closes.IndexOf(c) >= 0)))) pair = true;
                if (draft && error && label && pair) break;
            }
            return (draft, error, label, pair);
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

            if (!signals.Label) return issues;
            bool duplicate = SettingsManager.IsRuleEnabled(ModuleType, "duplicate_caption");
            bool order = SettingsManager.IsRuleEnabled(ModuleType, "caption_sequence");
            bool missing = SettingsManager.IsRuleEnabled(ModuleType, "missing_caption");
            bool uncited = SettingsManager.IsRuleEnabled(ModuleType, "uncited_caption");
            if (!duplicate && !order && !missing && !uncited) return issues;

            var groups = new[] { new Series(), new Series(), new Series(), new Series() };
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
                Array.Exists(groups, g => NeedsEvidence(g, missing, uncited, order)))
                Index(snapshot.SourceText, VisibleMatches(snapshot), groups, true, null);

            foreach (var group in groups)
            {
                DocumentScanContext.CheckCancellation();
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

        private static bool NeedsEvidence(Series group, bool missing, bool uncited, bool order)
        {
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
            var groups = new[] { new Series(), new Series(), new Series(), new Series() };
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
                int previous = 0;
                for (int i = 0; i < ids.Count; i++)
                {
                    var id = ids[i];
                    string token = id.Value;
                    bool explicitS = token[0] == 'S' || token[0] == 's';
                    if (explicitS && !supplement) { supplement = true; previous = 0; }
                    int number = int.Parse(explicitS ? token.Substring(1) : token, CultureInfo.InvariantCulture);
                    var group = groups[(match.Groups["table"].Success ? 1 : 0) + (supplement ? 2 : 0)];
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
                        group.References.Add(n, new Marker
                        {
                            Start = start, Length = id.Index + id.Length - start, Number = n
                        });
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
    }
}
