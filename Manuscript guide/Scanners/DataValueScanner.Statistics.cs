using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    public partial class DataValueScanner
    {
        private static readonly Regex PValueRegex = new Regex(
            @"(?<![A-Za-z0-9_.])(?<p>[pP])(?<ls>[ \t\u00A0]*)(?<op><=|>=|=|<|>|≤|≥)(?<rs>[ \t\u00A0]*)(?<val>-?\d+(?:\.\d+)?)(?![0-9A-Za-z_.])",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex PlusMinusPrecisionRegex = new Regex(
            @"(?<![A-Za-z0-9_.])(?<m>-?\d+(?:\.(?<md>\d+))?)[ \t\u00A0]*±[ \t\u00A0]*(?<e>\d+(?:\.(?<ed>\d+))?)(?![0-9.])",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex PercentRangeSharedRegex = new Regex(
            @"(?<![A-Za-z0-9_.%])\d+(?:\.\d+)?[ \t]*[–—\-][ \t]*\d+(?:\.\d+)?%",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex PercentRangeRepeatedRegex = new Regex(
            @"(?<![A-Za-z0-9_.])\d+(?:\.\d+)?%[ \t]*(?:[–—\-]|to)[ \t]*\d+(?:\.\d+)?%",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex ThousandCommaRegex = new Regex(
            @"(?<![A-Za-z0-9_.,\-/])\d{1,3}(?:,\d{3})+(?:\.\d+)?(?![A-Za-z0-9_\-/]|,\d|\.\d)",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex ThousandPlainRegex = new Regex(
            @"(?<![A-Za-z0-9_.,\-/])\d{5,9}(?:\.\d+)?(?![A-Za-z0-9_\-/]|,\d|\.\d)",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private const int MaxConsistencyReports = 50;

        private IssueItem CreateManualIssue(Document doc, string text, string subtype, int start, int length,
            string origText, string recommendFix, string description)
        {
            IssueItem issue = IssueMatchFactory.Create(doc, text, ModuleType, subtype, start, length, origText, recommendFix, description);
            if (issue != null) issue.CanAutoFix = false;
            return issue;
        }

        private static bool LooksLikeDatePageOrDoi(string text, int index, int length)
        {
            int start = Math.Max(0, index - 24);
            int end = Math.Min(text.Length, index + length + 24);
            if (IsFigureLabel(text, index)) return true;
            string prefix = text.Substring(start, index - start);
            if (PageOrLabelPrefix.IsMatch(prefix)) return true;
            string window = text.Substring(start, end - start);
            foreach (Match id in Identifier.Matches(window))
            {
                if (start + id.Index < index + length && start + id.Index + id.Length > index)
                    return true;
            }
            return DateOrDoiContext.IsMatch(window);
        }

        private void ScanStatisticalAndNumberFormatting(Document doc, string text, List<IssueItem> issues)
        {
            ScanStatisticalPValue(doc, text, issues);
            ScanPlusMinusPrecision(doc, text, issues);
            ScanPercentRangeConsistency(doc, text, issues);
            ScanThousandSeparatorConsistency(doc, text, issues);
        }

        private void ScanStatisticalPValue(Document doc, string text, List<IssueItem> issues)
        {
            if (!SettingsManager.IsRuleEnabled(ModuleType, "statistical_p_value") ||
                (text.IndexOf('p') < 0 && text.IndexOf('P') < 0))
            {
                return;
            }

            var pHits = new List<(int Index, int Length, string Orig, bool Lower, bool Flagged)>();
            int lowerCount = 0, upperCount = 0;
            foreach (Match match in DocumentScanContext.EnumerateMatches(PValueRegex, text))
            {
                string pChar = match.Groups["p"].Value;
                string ls = match.Groups["ls"].Value;
                string op = match.Groups["op"].Value;
                string rs = match.Groups["rs"].Value;
                string valStr = match.Groups["val"].Value;

                if (!double.TryParse(valStr, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed))
                    continue;
                bool isStatP = (valStr.IndexOf('.') >= 0 && parsed <= 2.0) ||
                               valStr == "0" ||
                               (valStr == "1" && (op == ">" || op == "="));
                if (!isStatP) continue;

                bool isLower = pChar == "p";
                if (isLower) lowerCount++; else upperCount++;

                string reason = null;
                string suggested = match.Value;
                if (parsed == 0.0 && op == "=")
                {
                    reason = $"统计显著性不应写作 “{match.Value}”，建议改为 “{pChar} < 0.001”。";
                    suggested = $"{pChar} < 0.001";
                }
                else if (parsed < 0.0 || parsed > 1.0)
                {
                    reason = $"统计 p 值 “{match.Value}” 超出合法范围 [0, 1]，请核对数据。";
                }
                else if (ls.Length != 1 || rs.Length != 1 || op == "<=" || op == ">=")
                {
                    string normOp = op == "<=" ? "≤" : (op == ">=" ? "≥" : op);
                    suggested = $"{pChar} {normOp} {valStr}";
                    reason = $"统计 p 值 “{match.Value}” 比较符规范建议为 “{suggested}”（两侧各留一个半角空格）。";
                }

                bool flagged = false;
                if (reason != null)
                {
                    IssueItem issue = CreateManualIssue(doc, text, "StatisticalPValue",
                        match.Index, match.Length, match.Value, suggested, reason);
                    if (issue != null) { issues.Add(issue); flagged = true; }
                }
                pHits.Add((match.Index, match.Length, match.Value, isLower, flagged));
            }

            if (lowerCount == 0 || upperCount == 0) return;
            bool lowerMajority = lowerCount >= upperCount;
            string majorSym = lowerMajority ? "p" : "P";
            string minorSym = lowerMajority ? "P" : "p";
            int majorCnt = lowerMajority ? lowerCount : upperCount;
            int minorCnt = lowerMajority ? upperCount : lowerCount;
            int reported = 0;
            foreach (var hit in pHits)
            {
                if (reported >= MaxConsistencyReports) break;
                if (hit.Lower == lowerMajority || hit.Flagged) continue;
                IssueItem issue = CreateManualIssue(doc, text, "StatisticalPValue",
                    hit.Index, hit.Length, hit.Orig, hit.Orig,
                    $"全文统计显著性符号混用：主要使用 “{majorSym}”（{majorCnt} 处），此处为 “{minorSym}”（{minorCnt} 处），建议全文统一。");
                if (issue != null) { issues.Add(issue); reported++; }
            }
        }

        private void ScanPlusMinusPrecision(Document doc, string text, List<IssueItem> issues)
        {
            if (!SettingsManager.IsRuleEnabled(ModuleType, "plus_minus_precision") || text.IndexOf('±') < 0) return;
            foreach (Match match in DocumentScanContext.EnumerateMatches(PlusMinusPrecisionRegex, text))
            {
                int startIdx = match.Index;
                if (startIdx >= 3)
                {
                    int preFrom = Math.Max(0, startIdx - 8);
                    if (text.Substring(preFrom, startIdx - preFrom).IndexOf("10^", StringComparison.Ordinal) >= 0)
                        continue;
                }
                int decMain = match.Groups["md"].Success ? match.Groups["md"].Length : 0;
                int decErr = match.Groups["ed"].Success ? match.Groups["ed"].Length : 0;
                if (decMain == decErr || (decMain == 0 && decErr == 0)) continue;

                IssueItem issue = CreateManualIssue(doc, text, "PlusMinusPrecision",
                    match.Index, match.Length, match.Value, match.Value,
                    $"均值与误差小数位数不对齐（主值 {decMain} 位小数，误差 {decErr} 位小数）：“{match.Value}”，建议核对有效数字并统一小数位数。");
                if (issue != null) issues.Add(issue);
            }
        }

        private void ScanPercentRangeConsistency(Document doc, string text, List<IssueItem> issues)
        {
            if (!SettingsManager.IsRuleEnabled(ModuleType, "percent_range_consistency") || text.IndexOf('%') < 0) return;
            var shared = new List<Match>();
            var repeated = new List<Match>();
            foreach (Match m in DocumentScanContext.EnumerateMatches(PercentRangeSharedRegex, text))
                shared.Add(m);
            foreach (Match m in DocumentScanContext.EnumerateMatches(PercentRangeRepeatedRegex, text))
                repeated.Add(m);
            if (shared.Count == 0 || repeated.Count == 0) return;

            bool sharedMajority = shared.Count >= repeated.Count;
            var minority = sharedMajority ? repeated : shared;
            string majorStyle = sharedMajority ? "10–20%" : "10%–20%";
            string minorStyle = sharedMajority ? "10%–20%" : "10–20%";
            int majorCnt = sharedMajority ? shared.Count : repeated.Count;
            int reported = 0;
            foreach (Match m in minority)
            {
                if (reported >= MaxConsistencyReports) break;
                IssueItem issue = CreateManualIssue(doc, text, "PercentRangeConsistency",
                    m.Index, m.Length, m.Value, m.Value,
                    $"全文百分数范围写法混用：主要为 {majorStyle}（{majorCnt} 处），此处为 {minorStyle}（{minority.Count} 处），建议统一。");
                if (issue != null) { issues.Add(issue); reported++; }
            }
        }

        private void ScanThousandSeparatorConsistency(Document doc, string text, List<IssueItem> issues)
        {
            if (!SettingsManager.IsRuleEnabled(ModuleType, "thousand_separator_consistency")) return;
            var withComma = new List<Match>();
            var withoutComma = new List<Match>();
            if (text.IndexOf(',') >= 0)
            {
                foreach (Match m in DocumentScanContext.EnumerateMatches(ThousandCommaRegex, text))
                    withComma.Add(m);
            }
            if (withComma.Count > 0)
            {
                foreach (Match m in DocumentScanContext.EnumerateMatches(ThousandPlainRegex, text))
                {
                    if (LooksLikeDatePageOrDoi(text, m.Index, m.Length)) continue;
                    withoutComma.Add(m);
                }
            }
            if (withComma.Count == 0 || withoutComma.Count == 0) return;

            bool commaMajority = withComma.Count >= withoutComma.Count;
            var minority = commaMajority ? withoutComma : withComma;
            string majorDesc = commaMajority ? "带千分位逗号（如 10,000）" : "无千分位逗号（如 10000）";
            string minorDesc = commaMajority ? "无千分位逗号" : "带千分位逗号";
            int majorCnt = commaMajority ? withComma.Count : withoutComma.Count;
            int reported = 0;
            foreach (Match m in minority)
            {
                if (reported >= MaxConsistencyReports) break;
                IssueItem issue = CreateManualIssue(doc, text, "ThousandSeparatorConsistency",
                    m.Index, m.Length, m.Value, m.Value,
                    $"全文大数千分位分隔符混用：主要为{majorDesc}（{majorCnt} 处），此处为{minorDesc}（{minority.Count} 处），建议统一。");
                if (issue != null) { issues.Add(issue); reported++; }
            }
        }
    }
}
