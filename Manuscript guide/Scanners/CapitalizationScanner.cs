using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    public partial class CapitalizationScanner : ISpecializedScanner
    {
        public string ModuleType => "cap";

        private const int MaxStoredPositionsPerVariant = 500;

        private static readonly Regex DefinitionRegex = new Regex(
            @"\b([a-zA-Z0-9 \t\-]{3,80}) \(([A-Z]{2,6})\)(?![A-Za-z0-9_])",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex CrossRefRegex = new Regex(
            @"\b(fig\.|figure|table|eq\.|equation|ref\.)([ \t\u00A0]+)(S?\d+[A-Za-z]?|[A-HJ-Z])\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex RomanNumeralRegex = new Regex(
            @"^(I|II|III|IV|V|VI|VII|VIII|IX|X|XI|XII|XIII|XIV|XV)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex UnitTokenRegex = new Regex(
            @"^(K|V|A|W|Hz|GHz|MHz|THz|eV|meV|keV|nm|um|cm|mm|Pa|GPa|MPa|mol|M)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex MaterialTokenRegex = new Regex(
            @"^(MoS|WS|WSe|MoSe|hBN|SiO|AlO|TiO|ITO|FTO)\d*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex NonNameCharacterRegex = new Regex(
            @"[^a-zA-Z\s\-]",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly HashSet<string> CommonShortWords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "THE", "AND", "FOR", "BUT", "NOT", "YES", "WHO", "YOU", "ITS", "HAS", "HAD", "WAS", "ARE",
            "SI", "DOI", "URL", "PDF", "XML", "HTML", "CSV", "AFM", "SEM", "TEM", "XRD", "XPS",
            "PL", "DFT", "DOS", "PDOS", "FET", "LED", "OLED", "TMD", "TMDC", "FIG", "EQ", "REF"
        };

        public List<IssueItem> Scan(Document doc)
        {
            List<IssueItem> issues = new List<IssueItem>();
            string text = DocumentScanContext.GetText(doc);
            if (string.IsNullOrEmpty(text)) return issues;

            PluginSettings settings = SettingsManager.Current;

            // Load Whitelists
            HashSet<string> casingWhitelist = ParseWhitelist(settings.WhitelistCasing);
            HashSet<string> acronymWhitelist = ParseWhitelist(settings.WhitelistAcronyms);

            // --- 1. Acronym First-Definition Analysis ---
            if (SettingsManager.IsRuleEnabled(ModuleType, "acronym_definition"))
            {
                AnalyzeAbbreviationsFlow(
                    doc,
                    text,
                    acronymWhitelist,
                    Math.Max(0, settings.MaxAcronymLagCharacters),
                    issues);
            }

            // --- 2. Casing Consistency Analysis ---
            if (SettingsManager.IsRuleEnabled(ModuleType, "casing_consistency"))
            {
                AnalyzeCasingConsistencyFlow(doc, text, casingWhitelist, settings, issues);
            }

            // --- 3. Cross-Reference Capitalization ---
            if (SettingsManager.IsRuleEnabled(ModuleType, "crossref_capitalization"))
            {
                AnalyzeCrossRefCapitalizationFlow(doc, text, issues);
            }

            return issues;
        }

        private HashSet<string> ParseWhitelist(string csv)
        {
            var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrEmpty(csv)) return set;
            foreach (var item in csv.Split(','))
            {
                string trimmed = item.Trim();
                if (trimmed.Length > 0)
                {
                    set.Add(trimmed);
                }
            }
            return set;
        }

        private static bool IsAsciiLetter(char c) =>
            (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z');

        private void AddManualCapIssue(Document doc, string text, List<IssueItem> issues, string subtype,
            int start, int length, string originalText, string recommendFix, string description)
        {
            IssueItem issue = IssueMatchFactory.Create(doc, text, ModuleType, subtype, start, length, originalText, recommendFix, description);
            if (issue != null)
            {
                issue.CanAutoFix = false;
                issues.Add(issue);
            }
        }

        private void AnalyzeCasingConsistencyFlow(Document doc, string text, HashSet<string> casingWhitelist, PluginSettings settings, List<IssueItem> issues)
        {
            // Word frequency maps
            // Case-insensitive word -> exact spelling -> retained positions
            var casingMap = new Dictionary<string, Dictionary<string, CasingVariantStats>>(StringComparer.OrdinalIgnoreCase);

            bool lockPhysicalVariables = SettingsManager.IsRuleEnabled(ModuleType, "physical_variable_casing_lock");
            foreach (var match in Words(text, false))
            {
                string word = text.Substring(match.Index, match.Length);

                // Skip if whitelisted
                if (casingWhitelist.Contains(word)) continue;

                // Skip if variable lock is active and the word is in the locked physical variables/units set
                if (lockPhysicalVariables && LockedVariables.Contains(word)) continue;

                // The outer dictionary already groups ASCII words ordinally without
                // regard to case. Keep the exact spelling only in the inner dictionary.
                if (!casingMap.TryGetValue(word, out var spellings))
                {
                    spellings = new Dictionary<string, CasingVariantStats>();
                    casingMap.Add(word, spellings);
                }
                if (!spellings.TryGetValue(word, out var variant))
                {
                    variant = new CasingVariantStats();
                    spellings.Add(word, variant);
                }
                variant.Count++;
                // The majority is document-wide, but the retained-position cap belongs
                // to the current review scope, just like the final reservation budget.
                if (!DocumentScanContext.IntersectsScope(match.Index, match.Index + match.Length)) continue;
                variant.CandidateCount++;
                if (variant.Positions.Count < MaxStoredPositionsPerVariant)
                {
                    variant.Positions.Add(match.Index);
                }
            }

            // Majority-decision check
            foreach (var kvp in casingMap)
            {
                DocumentScanContext.CheckCancellation();
                var variants = kvp.Value;
                if (variants.Count > 1)
                {
                    // Find the majority variation
                    string majorityVariant = null;
                    int maxCount = -1;
                    int totalCount = 0;

                    foreach (var varKvp in variants)
                    {
                        int c = varKvp.Value.Count;
                        totalCount += c;
                        if (c > maxCount)
                        {
                            maxCount = c;
                            majorityVariant = varKvp.Key;
                        }
                    }

                    // Check majority ratio threshold (e.g. 70%)
                    double ratio = (double)maxCount / totalCount * 100;
                    if (ratio >= settings.CasingRatioThreshold)
                    {
                        foreach (var varKvp in variants)
                        {
                            string spelling = varKvp.Key;
                            if (spelling == majorityVariant) continue;

                            // Stored positions still pass through the normal shared issue
                            // budget. Only the unretained tail needs separate accounting.
                            var minority = varKvp.Value;
                            DocumentScanContext.RecordOmittedCandidates(ModuleType, "CasingInconsistency",
                                minority.CandidateCount - minority.Positions.Count);
                            foreach (int charIndex in minority.Positions)
                            {
                                AddIssue(doc, text, issues, "CasingInconsistency", charIndex, spelling.Length, spelling, majorityVariant,
                                    $"大小写全局不一致。全篇主要使用 '{majorityVariant}' （{maxCount}次，占比 {ratio:F1}%），而此处拼写为 '{spelling}'。");
                            }
                        }
                    }
                }
            }
        }

        private static readonly HashSet<string> LockedVariables = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "e", "E", "f", "F", "p", "P", "v", "V", "t", "T", "c", "C", "q", "Q", "k", "K", "a", "A", "d", "D", "h", "H", "m", "M", "n", "N", "r", "R", "s", "S", "x", "X", "y", "Y", "z", "Z",
            "eV", "keV", "MeV", "GeV", "pH", "kB", "kb", "Hz", "kHz", "MHz", "GHz", "THZ", "THz", "dB", "Raman", "afm", "AFM", "raman"
        };

        private void AnalyzeCrossRefCapitalizationFlow(Document doc, string text, List<IssueItem> issues)
        {
            // Match pattern like "figure 1", "fig. 2", "table 3", "eq 4", "equation 5", "ref 6", "reference 7", etc.
            foreach (Match match in DocumentScanContext.EnumerateMatches(CrossRefRegex, text))
            {
                string word = match.Groups[1].Value;
                string spacing = match.Groups[2].Value;
                string number = match.Groups[3].Value;

                // If first letter is lowercase
                if (char.IsLower(word[0]))
                {
                    string capitalizedWord = char.ToUpperInvariant(word[0]) + word.Substring(1);
                    string orig = match.Value;
                    string replacement = capitalizedWord + spacing + number;

                    AddIssue(doc, text, issues, "CrossRefCapitalization", match.Index, match.Length, orig, replacement,
                        $"学术交叉引用首字母应大写。此处将 '{orig}' 识别为对特定图表/文献的引用，建议规范化为大写开头的 '{replacement}'。");
                }
            }
        }

        private void AddIssue(Document doc, string text, List<IssueItem> issues, string subtype, int start, int length, string originalText, string recommendFix, string description)
        {
            IssueItem issue = IssueMatchFactory.Create(
                doc,
                text,
                ModuleType,
                subtype,
                start,
                length,
                originalText,
                recommendFix,
                description);
            if (issue != null)
            {
                issues.Add(issue);
            }
        }

        private sealed class CasingVariantStats
        {
            public int Count { get; set; }
            public int CandidateCount { get; set; }
            public List<int> Positions { get; } = new List<int>();
        }
    }
}
