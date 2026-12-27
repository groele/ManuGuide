using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    /// <summary>Conservative prose spacing. Every replacement changes ASCII spaces only.</summary>
    public sealed class ManuscriptCleanupScanner : ISpecializedScanner
    {
        public string ModuleType => "cleanup";

        // Searches are bounded to a few characters on either side of the current space.
        // \A and \z refer to this match region, never to a different scannable span.
        private static Regex Pattern(string text) => new Regex(text,
            RegexOptions.Compiled | RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);
        private static readonly Regex Number = Pattern(@"(?<![A-Za-z0-9_./])[0-9]{1,12}(?:\.[0-9]{1,10})?\z");
        private static readonly Regex Unit = Pattern(
            @"\A(?:°C|K|[µμnpckm]?m|[µμnpkm]?A|[µμnpkm]?V|[µμnpkmM]?W|[µμnpm]?s|min|h|[µμnmk]?g|[µμm]?L|[kMGT]?Hz|[km]?eV|[kMGT]?Pa|[µμm]?mol|[kM]?Ω|dB)(?![A-Za-z0-9_])");
        private static readonly Regex Label = Pattern(
            @"(?i)(?<![A-Za-z0-9_])(?:figs?\.?|figures?|tables?|schemes?|图|表)\z");
        private static readonly Regex LabelNumber = Pattern(@"\A[Ss]?[1-9][0-9]{0,3}[a-zA-Z]?(?![A-Za-z0-9_])");
        private const string Punctuation = ",.;:!?，。；：！？、";

        public List<IssueItem> Scan(Word.Document doc)
        {
            var issues = new List<IssueItem>();
            var text = DocumentScanContext.GetText(doc);
            bool repeat = SettingsManager.IsRuleEnabled(ModuleType, "repeated_spaces");
            bool before = SettingsManager.IsRuleEnabled(ModuleType, "before_punctuation");
            bool units = SettingsManager.IsRuleEnabled(ModuleType, "unit_nbsp");
            bool labels = SettingsManager.IsRuleEnabled(ModuleType, "label_nbsp");
            if (string.IsNullOrEmpty(text) || !(repeat || before || units || labels)) return issues;

            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(0, span.Start), end = Math.Min(span.End, text.Length);
                bool layout = false;
                for (int i = start; i <= end; i++)
                {
                    if ((i & 1023) == 0) DocumentScanContext.CheckCancellation();
                    if (i == end || text[i] == '\r' || text[i] == '\n' || text[i] == '\v' || text[i] == '\f' || text[i] == '\a')
                    {
                        if (!layout) ScanLine(start, i);
                        layout = false;
                        start = i + 1;
                    }
                    else if (text[i] == '\t' || text[i] == '`' || text[i] == '|' || text[i] == '\\')
                        layout = true; // tabular alignment, quoted code and paths
                }
            }
            return issues;

            void ScanLine(int start, int end)
            {
                for (int i = start; i < end; i++)
                {
                    if ((i & 1023) == 0) DocumentScanContext.CheckCancellation();
                    if (text[i] != ' ') continue;
                    int gap = i;
                    while (i < end && text[i] == ' ')
                    {
                        if ((i & 1023) == 0) DocumentScanContext.CheckCancellation();
                        i++;
                    }
                    if (gap == start || i == end || i - gap > 3) continue;
                    char left = text[gap - 1], right = text[i];
                    if (!IsWord(left) && ")]）】.,;:!?".IndexOf(left) < 0) continue;
                    bool ordinary = repeat && i - gap >= 2;
                    bool labelCandidate = labels && (char.IsDigit(right) || right == 'S' || right == 's');
                    bool unitCandidate = units && char.IsDigit(left) && (char.IsLetter(right) || right == '°');
                    bool punctuation = before && Punctuation.IndexOf(right) >= 0;
                    if (!punctuation && !ordinary && (i - gap > 1 || !(labelCandidate || unitCandidate))) continue;
                    if (IdentifierNextTo(text, gap, i, start, end)) continue;

                    if (punctuation && (IsWord(left) || ")]）】".IndexOf(left) >= 0))
                    {
                        // Avoid spaced decimals, time/ratio notation, ellipses and punctuation runs.
                        if (i + 1 < end && (Punctuation.IndexOf(text[i + 1]) >= 0 ||
                            (right < 128 && !char.IsWhiteSpace(text[i + 1]) && "\"'”’)]".IndexOf(text[i + 1]) < 0)))
                            continue;
                        if (char.IsDigit(left) && ",.:".IndexOf(right) >= 0 && i + 2 < end &&
                            text[i + 1] == ' ' && char.IsDigit(text[i + 2])) continue;
                        Add("before_punctuation", gap, i + 1, gap, i, "", "删除标点前的普通空格。");
                        continue;
                    }
                    if (labelCandidate)
                    {
                        var prefix = Label.Match(text, Math.Max(start, gap - 12), Math.Min(12, gap - start));
                        var suffix = LabelNumber.Match(text, i, Math.Min(12, end - i));
                        if (prefix.Success && suffix.Success)
                        {
                            Add("label_nbsp", prefix.Index, i + suffix.Length, gap, i, "\u00a0", "用不换行空格保持图表名称和编号同处一行。");
                            continue;
                        }
                    }
                    if (unitCandidate)
                    {
                        var value = Number.Match(text, Math.Max(start, gap - 26), Math.Min(26, gap - start));
                        var unit = Unit.Match(text, i, Math.Min(10, end - i));
                        if (value.Success && unit.Success)
                        {
                            int labelEnd = value.Index;
                            while (labelEnd > start && value.Index - labelEnd < 4 && char.IsWhiteSpace(text[labelEnd - 1])) labelEnd--;
                            if (Label.Match(text, Math.Max(start, labelEnd - 12), Math.Min(12, labelEnd - start)).Success) continue;
                            Add("unit_nbsp", value.Index, i + unit.Length, gap, i, "\u00a0", "用不换行空格保持数值和单位同处一行。");
                            continue;
                        }
                    }
                    if (ordinary && IsWord(right) && !(char.IsDigit(left) && char.IsDigit(right)))
                    {
                        // Keep an independent anchor even for consecutive one-letter words,
                        // or when an earlier NBSP recommendation ends on our left character.
                        bool useRight = issues.Count != 0 && issues[issues.Count - 1].End > gap - 1;
                        Add("repeated_spaces", useRight ? gap : gap - 1, useRight ? i + 1 : i, gap, i, " ",
                            "将正文中的 " + (i - gap) + " 个连续普通空格合并为一个。");
                    }
                }
            }

            // Keep a visible anchor so Word can verify the source and undo a deletion.
            void Add(string id, int from, int to, int gap, int next, string spacing, string description)
            {
                // The previous issue can have already anchored the first letter of this label or value.
                if (issues.Count != 0) from = Math.Min(gap, Math.Max(from, issues[issues.Count - 1].End));
                string original = text.Substring(from, to - from);
                string replacement = text.Substring(from, gap - from) + spacing + text.Substring(next, to - next);
                var issue = IssueMatchFactory.Create(doc, text, ModuleType, id, from, to - from, original, replacement, description);
                if (issue != null) issues.Add(issue);
            }
        }

        private static bool IsWord(char c) =>
            (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') ||
            (c >= '\u3400' && c <= '\u9fff');

        private static bool IdentifierNextTo(string text, int gap, int next, int start, int end)
        {
            int from = gap, to = next;
            // Do not treat a whole CJK paragraph without inter-word spaces as one long identifier.
            while (from > start && gap - from < 64 && text[from - 1] < 128 && !char.IsWhiteSpace(text[from - 1])) from--;
            while (to < end && to - next < 64 && text[to] < 128 && !char.IsWhiteSpace(text[to])) to++;
            if (gap - from >= 64 || to - next >= 64) return true;
            return text.IndexOf('@', from, to - from) >= 0 || text.IndexOf('/', from, to - from) >= 0 ||
                text.IndexOf("www.", from, to - from, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}
