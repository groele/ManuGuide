using System;
using System.Collections.Generic;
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

            return issues;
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
