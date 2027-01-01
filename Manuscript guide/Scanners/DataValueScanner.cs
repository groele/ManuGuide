using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;
using Manuscript_guide.Services;

namespace Manuscript_guide.Scanners
{
    public class DataValueScanner : ISpecializedScanner
    {
        public string ModuleType => "data";

        private static readonly Regex FigurePrefix = new Regex(
            @"\b(?:fig(?:ure)?s?\.?|tables?|schemes?|panels?)\s*(?:S)?$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);
        private static readonly Regex CompoundFigurePrefix = new Regex(
            @"\b(?:fig(?:ure)?s?\.?|tables?|schemes?|panels?)\s*S?\d+[A-Za-z]?(?:\s*(?:,|and|&|to|-|–)\s*S?\d+[A-Za-z]?)*\s*(?:,|and|&)\s*S?$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);
        private static readonly Regex Identifier = new Regex(
            @"(?<!\d)(?:\d{4}-\d{4}-\d{4}-\d{3}[\dXx]|\d{2,7}-\d{2}-\d|\d{2,5}-\d{1,4}-\d{1,4})(?!\d)",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);
        private static readonly Regex DateOrDoiContext = new Regex(
            @"(doi\s*:|10\.\d{4,9}/|\b(?:ISO|IEC|ASTM|GB/T|IEEE)\s+\d+|\b\d{4}\s*[-–—]\s*\d{1,2}\s*[-–—]\s*\d{1,2}\b|\b\d{1,2}\s*[-–—]\s*\d{1,2}\s*[-–—]\s*\d{2,4}\b)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);
        private static readonly Regex PageOrLabelPrefix = new Regex(
            @"(?:\bpp?\.?|\bpages?|\bfigs?\.?|\bfigures?|\btables?|\bschemes?|\bpanels?|\brefs?\.?|\bsections?|\bchapters?)\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);
        private static readonly Regex FromPrefixRegex = new Regex(
            @"\bfrom\s+-?$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);
        private static readonly Regex UnicodeSupOnlyRegex = new Regex(
            @"^[⁺⁻⁰¹²³⁴⁵⁶⁷⁸⁹]+$",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);
        private static readonly Regex OrbitalPrefixRegex = new Regex(
            @"(?:\b(?:H|He|Li|Be|B|C|N|O|F|Ne|Na|Mg|Al|Si|P|S|Cl|Ar|K|Ca|Sc|Ti|V|Cr|Mn|Fe|Co|Ni|Cu|Zn|Ga|Ge|As|Se|Br|Kr|Rb|Sr|Y|Zr|Nb|Mo|Tc|Ru|Rh|Pd|Ag|Cd|In|Sn|Sb|Te|I|Xe|Cs|Ba|La|Ce|Pr|Nd|Pm|Sm|Eu|Gd|Tb|Dy|Ho|Er|Tm|Yb|Lu|Hf|Ta|W|Re|Os|Ir|Pt|Au|Hg|Tl|Pb|Bi|Po|At|Rn|Fr|Ra|Ac|Th|Pa|U)|XPS|orbital|core[- ]level|shell)\s*$",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex UnitSpacingRegex = new Regex(
            @"\b(\d+(?:\.\d+)?)\s*(K|nm|µm|um|pm|mA|A|GHz|MHz|kHz|Hz|cm|mm|m|eV|meV|keV|V|Pa|GPa|MPa|s|min|h|kg|g|mg|mW|W|MW|dB|mol|M)\b",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex ScientificRegex = new Regex(
            @"(?<!\d)((?>\d+)(?:\.(?>\d+))?)\s*[xX*]\s*10\s*(\^\{[-+]?\d+\}|\^[-+]?\d+|\{[-+]?\d+\}|[⁺⁻⁰¹²³⁴⁵⁶⁷⁸⁹]+)(?!\d)",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex FromRangeRegex = new Regex(
            @"\bfrom\s+(-?\d+(?:\.\d+)?)\s*[-–—]\s*(-?\d+(?:\.\d+)?)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex RangeHyphenRegex = new Regex(
            @"\b(-?\d+(?:\.\d+)?)\s*[-—]\s*(-?\d+(?:\.\d+)?)\b",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex NegativeNumberRegex = new Regex(
            @"(?<=\s|^)-(\d+(\.\d+)?)\b",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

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

        public List<IssueItem> Scan(Document doc)
        {
            List<IssueItem> issues = new List<IssueItem>();
            string text = DocumentScanContext.RequireSnapshot().FullText;
            if (string.IsNullOrEmpty(text)) return issues;
            DocumentScanContext.CheckCancellation();
            // These literal characters are necessary, never sufficient. Keep the
            // original regex regions so anchors and protected boundaries are unchanged.
            bool hyphen = text.IndexOf('-') >= 0;
            bool range = hyphen || text.IndexOf('—') >= 0;

            // 1. Value-Unit spacing: e.g. 300K -> 300 K, 15nm -> 15 nm
            // Match digits followed immediately by unit (K, nm, mA, GHz, cm, eV, V, Hz, Pa, s, min, h, K, °C, % is excluded)
            if (SettingsManager.IsRuleEnabled(ModuleType, "value_unit_spacing"))
            {
                foreach (Match match in DocumentScanContext.EnumerateMatches(UnitSpacingRegex, text))
                {
                    // If there's no space between value and unit, flag it
                    int valueLength = match.Groups[1].Length;
                    string numPart = match.Groups[1].Value;
                    string unitPart = match.Groups[2].Value;
                    if (match.Length == valueLength + unitPart.Length &&
                        !IsFigureLabel(text, match.Index) &&
                        !IsUnitSpacingFalsePositive(text, match.Index, numPart, unitPart))
                    {
                        string origText = match.Value;
                        IssueItem issue = IssueMatchFactory.Create(
                            doc,
                            text,
                            ModuleType,
                            "ValueUnitSpacing",
                            match.Index,
                            match.Length,
                            origText,
                            origText.Insert(valueLength, " "),
                            $"数值与物理单位“{origText}”之间缺失空格，建议补充一个半角空格。");
                        if (issue != null)
                        {
                            issues.Add(issue);
                        }
                    }
                }
            }

            // 2. Scientific Notation multiplier: e.g. 5.2x10^12 -> 5.2 × 10^12
            if (SettingsManager.IsRuleEnabled(ModuleType, "scientific_notation") &&
                text.IndexOf("10", StringComparison.Ordinal) >= 0)
            {
                foreach (Match match in DocumentScanContext.EnumerateMatches(ScientificRegex, text))
                {
                    string origText = match.Value;
                    string baseVal = match.Groups[1].Value;
                    string expMarker = NormalizeExponent(match.Groups[2].Value);

                    IssueItem issue = IssueMatchFactory.Create(
                        doc,
                        text,
                        ModuleType,
                        "ScientificNotation",
                        match.Index,
                        match.Length,
                        origText,
                        $"{baseVal} × 10{expMarker}",
                        "科学计数法乘号误用了字符“x”或“*”，建议替换为标准学术乘号“×”。");
                    if (issue != null)
                    {
                        issues.Add(issue);
                    }
                }
            }

            // 3. Range representations: "from 10-300 K" -> "from 10 to 300 K"
            if (SettingsManager.IsRuleEnabled(ModuleType, "from_range_expression") && (range || text.IndexOf('–') >= 0))
            {
                foreach (Match match in DocumentScanContext.EnumerateMatches(FromRangeRegex, text))
                {
                    if (LooksLikeDatePageOrDoi(text, match.Index, match.Length))
                    {
                        DocumentScanContext.RecordCandidate(ModuleType, "RangeExpression");
                        DocumentScanContext.RecordSkip(ModuleType, "RangeExpression", ScannerSkipReason.RuleFilter);
                        continue;
                    }

                    string origText = match.Value;
                    string val1 = match.Groups[1].Value;
                    string val2 = match.Groups[2].Value;

                    IssueItem issue = IssueMatchFactory.Create(
                        doc,
                        text,
                        ModuleType,
                        "RangeExpression",
                        match.Index,
                        match.Length,
                        origText,
                        $"from {val1} to {val2}",
                        "在英文学术论文中，使用“from”引导范围时应使用“to”连接数值，不能使用横线（如 from A to B）。");
                    if (issue != null)
                    {
                        issues.Add(issue);
                    }
                }
            }

            // 4. Standalone numerical range without "from": e.g. 10 - 300 K or 10-300K -> 10–300 K using En-dash without spaces
            if (SettingsManager.IsRuleEnabled(ModuleType, "range_endash") && range)
            {
                foreach (Match match in DocumentScanContext.EnumerateMatches(RangeHyphenRegex, text))
                {
                    if (LooksLikeDatePageOrDoi(text, match.Index, match.Length))
                    {
                        DocumentScanContext.RecordCandidate(ModuleType, "RangeEnDash");
                        DocumentScanContext.RecordSkip(ModuleType, "RangeEnDash", ScannerSkipReason.RuleFilter);
                        continue;
                    }

                    // Skip if preceded by "from" (handled by previous regex)
                    int startIndex = match.Index;
                    if (startIndex >= 4)
                    {
                        int prefixStart = Math.Max(0, startIndex - 12);
                        if (FromPrefixRegex.IsMatch(text.Substring(prefixStart, startIndex - prefixStart))) continue;
                    }

                    string origText = match.Value;
                    string val1 = match.Groups[1].Value;
                    string val2 = match.Groups[2].Value;

                    // If there's spaces around the hyphen, or it is a simple hyphen/em-dash instead of En-dash, flag it
                    if (origText.Contains(" ") || origText.Contains("-") || origText.Contains("—"))
                    {
                        IssueItem issue = IssueMatchFactory.Create(
                            doc,
                            text,
                            ModuleType,
                            "RangeEnDash",
                            match.Index,
                            match.Length,
                            origText,
                            $"{val1}–{val2}",
                            "纯数值范围连接应使用紧凑的 En-dash（–，U+2013）连接线，且两侧不留空格。");
                        if (issue != null)
                        {
                            issues.Add(issue);
                        }
                    }
                }
            }

            // 5. Mathematical sign corrections:
            // +/- to ± (U+00B1)
            if (SettingsManager.IsRuleEnabled(ModuleType, "plus_minus_sign") && hyphen)
            {
                foreach (SnapshotTextSpan span in DocumentScanContext.GetScannableSpans(text))
                {
                    int cursor = Math.Max(0, span.Start);
                    int end = Math.Min(text.Length, span.End);
                    while (cursor <= end - 3)
                    {
                        DocumentScanContext.CheckCancellation();
                        int index = text.IndexOf("+/-", cursor, end - cursor, StringComparison.Ordinal);
                        if (index < 0)
                        {
                            break;
                        }

                        IssueItem issue = IssueMatchFactory.Create(
                            doc,
                            text,
                            ModuleType,
                            "PlusMinusSign",
                            index,
                            3,
                            "+/-",
                            "±",
                            "检测到 ASCII 拼写的“+/-”符号，建议规范替换为标准的物理正负号“±”（U+00B1）。");
                        if (issue != null)
                        {
                            issues.Add(issue);
                        }

                        cursor = index + 3;
                    }
                }
            }

            // Standard minus sign U+2212 inside negative number values: e.g. -30 K -> −30 K
            if (SettingsManager.IsRuleEnabled(ModuleType, "negative_minus_sign") && hyphen)
            {
                foreach (Match match in DocumentScanContext.EnumerateMatches(NegativeNumberRegex, text))
                {
                    // Guard against ScannableSpan slice starts where ^ matches right after a protected range.
                    if (match.Index > 0 && !char.IsWhiteSpace(text[match.Index - 1]))
                    {
                        continue;
                    }
                    if (LooksLikeDatePageOrDoi(text, match.Index, match.Length))
                    {
                        DocumentScanContext.RecordCandidate(ModuleType, "NegativeMinusSign");
                        DocumentScanContext.RecordSkip(ModuleType, "NegativeMinusSign", ScannerSkipReason.RuleFilter);
                        continue;
                    }

                    string origText = match.Value;
                    string val = match.Groups[1].Value;

                    IssueItem issue = IssueMatchFactory.Create(
                        doc,
                        text,
                        ModuleType,
                        "NegativeMinusSign",
                        match.Index,
                        match.Length,
                        origText,
                        "−" + val,
                        "负号连接符误用了普通连字符（-），建议规范替换为排版专用的减号“−”（U+2212）。");
                    if (issue != null)
                    {
                        issues.Add(issue);
                    }
                }
            }

            // 6. Statistical p-value formatting, range and casing consistency
            if (SettingsManager.IsRuleEnabled(ModuleType, "statistical_p_value") &&
                (text.IndexOf('p') >= 0 || text.IndexOf('P') >= 0))
            {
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

                if (lowerCount > 0 && upperCount > 0)
                {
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
            }

            // 7. Mean ± error decimal precision alignment
            if (SettingsManager.IsRuleEnabled(ModuleType, "plus_minus_precision") && text.IndexOf('±') >= 0)
            {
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

            // 8. Percent range consistency: 10–20% vs 10%–20%
            if (SettingsManager.IsRuleEnabled(ModuleType, "percent_range_consistency") && text.IndexOf('%') >= 0)
            {
                var shared = new List<Match>();
                var repeated = new List<Match>();
                foreach (Match m in DocumentScanContext.EnumerateMatches(PercentRangeSharedRegex, text))
                    shared.Add(m);
                foreach (Match m in DocumentScanContext.EnumerateMatches(PercentRangeRepeatedRegex, text))
                    repeated.Add(m);
                if (shared.Count > 0 && repeated.Count > 0)
                {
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
            }

            // 9. Thousand separator consistency: 10,000 vs 50000
            if (SettingsManager.IsRuleEnabled(ModuleType, "thousand_separator_consistency"))
            {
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
                if (withComma.Count > 0 && withoutComma.Count > 0)
                {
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

            return issues;
        }

        private IssueItem CreateManualIssue(Document doc, string text, string subtype, int start, int length,
            string origText, string recommendFix, string description)
        {
            IssueItem issue = IssueMatchFactory.Create(doc, text, ModuleType, subtype, start, length, origText, recommendFix, description);
            if (issue != null) issue.CanAutoFix = false;
            return issue;
        }

        private static string NormalizeExponent(string exponent)
        {
            if (string.IsNullOrEmpty(exponent))
            {
                return exponent;
            }

            string value = exponent.Trim();
            if (UnicodeSupOnlyRegex.IsMatch(value))
            {
                return value;
            }

            if (value.StartsWith("^", StringComparison.Ordinal))
            {
                value = value.Substring(1);
            }
            if (value.Length >= 2 && value[0] == '{' && value[value.Length - 1] == '}')
            {
                value = value.Substring(1, value.Length - 2);
            }

            return "^" + value;
        }

        private static bool IsFigureLabel(string text, int index)
        {
            int start = Math.Max(0, index - 48);
            string prefix = text.Substring(start, index - start);
            // Every ASCII label ends in g/e/l/s (fig, figure, table, scheme,
            // panel and their plurals), possibly followed by a dot and whitespace.
            // Also check compound figure lists like "Fig. 1A and 2A".
            int last = index - 1;
            while (last >= start && char.IsWhiteSpace(text[last])) --last;
            if (last >= start && text[last] == '.') --last;
            if (last >= start)
            {
                char c = text[last];
                if (c >= 128 || "GgEeLlSs".IndexOf(c) >= 0)
                {
                    if (FigurePrefix.IsMatch(prefix)) return true;
                }
            }
            return CompoundFigurePrefix.IsMatch(prefix);
        }

        private static bool IsUnitSpacingFalsePositive(string text, int index, string numPart, string unitPart)
        {
            // Decades like 1990s, 2020s, 1980s, 90s
            if (unitPart == "s" && numPart.IndexOf('.') < 0 && numPart.EndsWith("0", StringComparison.Ordinal) &&
                (numPart.Length == 2 || (numPart.Length == 4 && (numPart.StartsWith("19", StringComparison.Ordinal) || numPart.StartsWith("20", StringComparison.Ordinal)))))
                return true;

            // Atomic / XPS orbitals like C 1s, O 1s, N 1s, S 2s, Si 2s
            if (unitPart == "s" && numPart.Length == 1 && numPart[0] >= '1' && numPart[0] <= '7')
            {
                int beforeStart = Math.Max(0, index - 24);
                if (OrbitalPrefixRegex.IsMatch(text.Substring(beforeStart, index - beforeStart)))
                    return true;
            }

            // Common brand/time expressions: 3M, 10pm / 12pm
            if (unitPart == "M" && numPart == "3")
                return true;
            if (unitPart == "pm" && numPart.IndexOf('.') < 0 && int.TryParse(numPart, out int hour) && hour >= 1 && hour <= 12)
                return true;

            return false;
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
    }
}
