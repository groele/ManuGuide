using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    public class DashSpacingScanner : ISpecializedScanner
    {
        public string ModuleType => "dash";

        private static readonly Regex CompoundPatternRegex = new Regex(
            @"\b(?:exciton-polariton|spin-orbit|metal-semiconductor|gate-doping|electron-phonon|metal-insulator|structure-property|donor-acceptor|hole-electron|vapor-liquid-solid)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);
        private static readonly Regex MixedSpacingExclusionRegex = new Regex(
            @"(?:https?://\S+|www\.\S+|doi\s*:\s*\S+|10\.\d{4,9}/\S+|sample\s*[A-Z]?\d+|(?:Fig|Table)\.?\s*[A-Z]?\d+)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        public List<IssueItem> Scan(Document doc)
        {
            List<IssueItem> issues = new List<IssueItem>();
            string text = DocumentScanContext.GetText(doc);
            if (string.IsNullOrEmpty(text)) return issues;

            if (SettingsManager.IsRuleEnabled(ModuleType, "cjk_latin_spacing"))
                AddMixedSpacing(doc, text, issues, true);
            if (SettingsManager.IsRuleEnabled(ModuleType, "latin_cjk_spacing"))
                AddMixedSpacing(doc, text, issues, false);

            // 2. Hyphen to En-dash for Academic Compound Words
            // Scan for common academic noun pairs connected by hyphens
            DocumentScanContext.CheckCancellation();
            if (SettingsManager.IsRuleEnabled(ModuleType, "academic_hyphen_endash") && text.IndexOf('-') >= 0)
            {
                foreach (Match match in DocumentScanContext.EnumerateMatches(CompoundPatternRegex, text))
                {
                    string matched = match.Value;
                    string replacement = matched.Replace("-", "–"); // En-dash (U+2013)

                    IssueItem issue = IssueMatchFactory.Create(
                        doc,
                        text,
                        ModuleType,
                        "HyphenToEnDash",
                        match.Index,
                        match.Length,
                        matched,
                        replacement,
                        $"表示并列或关联特征的学术复合词组“{matched}”，中间应使用标准的 En-dash（–，U+2013）而非普通连字符（-）。");
                    if (issue != null)
                    {
                        issues.Add(issue);
                    }
                }
            }

            return issues;
        }

        private void AddMixedSpacing(Document doc, string text, List<IssueItem> issues, bool cjkFirst)
        {
            // A candidate must contain exactly one basic CJK character. Test
            // that side first, preserving the two independent rule orders.
            string subtype = cjkFirst ? "CJKLatinSpacing" : "LatinCJKSpacing";
            int offset = cjkFirst ? 0 : 1;
            var token = DocumentScanContext.CurrentToken;
            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                token.ThrowIfCancellationRequested();
                int start = Math.Max(0, span.Start), end = Math.Min(text.Length, span.End);
                for (int index = start; index < end - 1; index++)
                {
                    if ((index & 1023) == 0) token.ThrowIfCancellationRequested();
                    char cjk = text[index + offset];
                    if (cjk < '\u4e00' || cjk > '\u9fa5') continue;
                    char latin = text[index + 1 - offset];
                    if (!((latin >= 'a' && latin <= 'z') || (latin >= 'A' && latin <= 'Z') ||
                          (latin >= '0' && latin <= '9'))) continue;
                    if (ShouldSkipMixedSpacing(text, index, 2))
                    {
                        DocumentScanContext.RecordCandidate(ModuleType, subtype);
                        DocumentScanContext.RecordSkip(ModuleType, subtype, ScannerSkipReason.RuleFilter);
                        continue;
                    }

                    string matched = text.Substring(index, 2);
                    string description = cjkFirst
                        ? $"中文与英文/数字“{matched}”之间应留有一个半角空格以优化排版视觉体验。"
                        : $"英文/数字与中文“{matched}”之间应留有一个半角空格以优化排版视觉体验。";
                    var issue = IssueMatchFactory.Create(doc, text, ModuleType, subtype, index, 2,
                        matched, matched.Insert(1, " "), description);
                    if (issue != null) issues.Add(issue);
                }
            }
        }

        private static bool ShouldSkipMixedSpacing(string text, int index, int length)
        {
            int start = Math.Max(0, index - 32);
            int end = Math.Min(text.Length, index + length + 32);
            string window = text.Substring(start, end - start);
            int relStart = index - start;
            int relEnd = relStart + length;
            foreach (Match m in MixedSpacingExclusionRegex.Matches(window))
            {
                // Skip only when the excluded URL/DOI/label overlaps or directly touches this transition.
                if (m.Index <= relEnd && m.Index + m.Length >= relStart)
                {
                    return true;
                }
            }
            return false;
        }
    }
}
