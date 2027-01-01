using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;
using Manuscript_guide.Services;

namespace Manuscript_guide.Scanners
{
    public class CapitalizationScanner : ISpecializedScanner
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

        // The only possible delimiter is " (". Testing the long, greedy name
        // expression at every word boundary is expensive even on a page with
        // no definitions. Search for '(' first and run the identical regex in
        // the small window that can contain that definition.
        private static IEnumerable<Match> EnumerateDefinitions(string text)
        {
            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                DocumentScanContext.CheckCancellation();
                int start = Math.Max(0, span.Start), end = Math.Min(text.Length, span.End);
                int previousOpen = start;
                for (int cursor = start; cursor < end;)
                {
                    int open = text.IndexOf('(', cursor, end - cursor);
                    if (open < 0) break;
                    DocumentScanContext.CheckCancellation();
                    cursor = open + 1;

                    // '(' cannot occur in the name. Include the previous delimiter or
                    // one character before the longest possible name so \b sees the
                    // same predecessor as in the original scannable span.
                    int left = Math.Max(previousOpen, open - (80 + 2));
                    previousOpen = open;
                    if (open - start < 4 || end - open < 4 || text[open - 1] != ' ' ||
                        text[open + 1] < 'A' || text[open + 1] > 'Z' ||
                        text[open + 2] < 'A' || text[open + 2] > 'Z') continue;

                    // '(' + at most six initials + ')' + one lookahead character.
                    int right = open + Math.Min(end - open, 6 + 3);
                    Match match = DefinitionRegex.Match(text, left, right - left);
                    if (match.Success && match.Groups[2].Index == open + 1) yield return match;
                }
            }
        }

        // These two diagnostics only accept whole ASCII words. Walk each readable
        // range directly, preserving the Unicode word boundaries of .NET regex \b.
        // A span edge acts as the edge of the regex input, even beside hidden text.
        private static IEnumerable<(int Index, int Length)> Words(string text, bool acronyms)
        {
            var token = DocumentScanContext.CurrentToken;
            int min = acronyms ? 2 : 3, max = acronyms ? 6 : 20;
            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                token.ThrowIfCancellationRequested();
                int start = Math.Max(0, span.Start), end = Math.Min(text.Length, span.End);
                for (int cursor = start; cursor < end;)
                {
                    if ((cursor & 1023) == 0) token.ThrowIfCancellationRequested();
                    int first = cursor;
                    if (!IsAsciiLetter(text[cursor++])) continue;
                    bool upper = text[first] <= 'Z';
                    while (cursor < end && IsAsciiLetter(text[cursor]))
                    {
                        if ((cursor & 1023) == 0) token.ThrowIfCancellationRequested();
                        if (text[cursor++] > 'Z') upper = false;
                    }
                    int length = cursor - first;
                    if (length < min || length > max || (acronyms && !upper) ||
                        (first > start && IsWordCharacter(text[first - 1])) ||
                        (cursor < end && IsWordCharacter(text[cursor]))) continue;
                    if (!acronyms)
                    {
                        // Match the original (^|\r|\n|[.!?]\s+) sentence prefix.
                        if (first == start || text[first - 1] == '\r' || text[first - 1] == '\n') continue;
                        int previous = first - 1;
                        while (previous >= start && char.IsWhiteSpace(text[previous]))
                        {
                            if ((previous & 1023) == 0) token.ThrowIfCancellationRequested();
                            previous--;
                        }
                        if (previous >= start && previous < first - 1 &&
                            (text[previous] == '.' || text[previous] == '!' || text[previous] == '?')) continue;
                    }
                    yield return (first, length);
                }
            }
        }

        private static bool IsAsciiLetter(char c) =>
            (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z');

        private static bool IsWordCharacter(char c)
        {
            if (c < 128) return IsAsciiLetter(c) || (c >= '0' && c <= '9') || c == '_';
            if (char.IsLetterOrDigit(c) || c == '\u200C' || c == '\u200D') return true;
            var category = char.GetUnicodeCategory(c);
            return category == System.Globalization.UnicodeCategory.NonSpacingMark ||
                   category == System.Globalization.UnicodeCategory.ConnectorPunctuation;
        }

        private void AnalyzeAbbreviationsFlow(
            Document doc,
            string text,
            HashSet<string> acronymWhitelist,
            int maxDefinitionLagCharacters,
            List<IssueItem> issues)
        {
            // Acronyms definitions: e.g. "photoluminescence (PL)" or "PL (photoluminescence)"
            bool checkAbstract = SettingsManager.IsRuleEnabled(ModuleType, "abstract_acronym_independence");
            var abstractSpans = checkAbstract ? ProtectedRangeService.FindAbstractSpans(text) : new List<(int Start, int End)>();
            int GetAbstractIndex(int pos)
            {
                for (int i = 0; i < abstractSpans.Count; i++)
                {
                    if (pos >= abstractSpans[i].Start && pos < abstractSpans[i].End) return i;
                }
                return -1;
            }
            bool hasAbstractBoundary = abstractSpans.Count > 0;
            int bodyStart = hasAbstractBoundary ? abstractSpans[abstractSpans.Count - 1].End : 0;

            Dictionary<string, int> definitionPositions = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, string> definitionTexts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            var abstractDefs = new Dictionary<(int AbsIndex, string Acronym), (int Start, int Length, string Value, string Full)>(
                new AbsAcronymComparer());
            var bodyDefPositions = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var bodyDefTexts = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            // 1. Scan for definitions: Full name (Acronym)
            // Group 1: Full name, Group 2: Acronym
            foreach (Match match in EnumerateDefinitions(text))
            {
                string rawFull = match.Groups[1].Value;
                string acronym = match.Groups[2].Value;

                // Validate and trim leading prose words outside the actual full-name span.
                if (TryExtractAcronymDefinition(rawFull, acronym, out int fullOffset, out string full))
                {
                    int actualStart = match.Groups[1].Index + fullOffset;
                    int actualLength = match.Index + match.Length - actualStart;
                    string actualValue = text.Substring(actualStart, actualLength);

                    if (hasAbstractBoundary)
                    {
                        int absIdx = GetAbstractIndex(actualStart);
                        if (absIdx >= 0)
                        {
                            var key = (absIdx, acronym);
                            if (!abstractDefs.ContainsKey(key))
                                abstractDefs[key] = (actualStart, actualLength, actualValue, full);
                            else
                                AddIssue(doc, text, issues, "RedundantDefinition", actualStart, actualLength, actualValue, acronym,
                                    $"缩写词 '{acronym}' 已在当前摘要中定义过，此处重复定义。");
                            if (!definitionPositions.ContainsKey(acronym))
                            {
                                definitionPositions[acronym] = actualStart;
                                definitionTexts[acronym] = full;
                            }
                            continue;
                        }
                        if (!bodyDefPositions.ContainsKey(acronym))
                        {
                            bodyDefPositions[acronym] = actualStart;
                            bodyDefTexts[acronym] = full;
                            if (!definitionPositions.ContainsKey(acronym))
                            {
                                definitionPositions[acronym] = actualStart;
                                definitionTexts[acronym] = full;
                            }
                            continue;
                        }
                        AddIssue(doc, text, issues, "RedundantDefinition", actualStart, actualLength, actualValue, acronym,
                            $"缩写词 '{acronym}' 已在正文中定义过，此处重复定义。");
                        continue;
                    }

                    if (!definitionPositions.ContainsKey(acronym))
                    {
                        definitionPositions[acronym] = actualStart;
                        definitionTexts[acronym] = full;
                    }
                    else
                    {
                        // Redundant definition: second definition occurrence in text
                        AddIssue(doc, text, issues, "RedundantDefinition", actualStart, actualLength, actualValue, acronym,
                            $"缩写词 '{acronym}' 已在前文定义过，此处重复定义。");
                    }
                }
            }

            // 2. Scan all acronyms: \b[A-Z]{2,6}\b
            // Keep track of the first usage of each acronym
            Dictionary<string, int> firstUsagePositions = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var abstractUsageCounts = new Dictionary<(int AbsIndex, string Acronym), int>(new AbsAcronymComparer());
            var firstBodyUsage = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);

            foreach (var match in Words(text, true))
            {
                string acronym = text.Substring(match.Index, match.Length);
                if (CommonShortWords.Contains(acronym) || acronymWhitelist.Contains(acronym)) continue;

                // Filter out standard Roman numerals (I, II, III, IV, VI, VII, VIII, IX, X, etc.)
                if (IsRomanNumeral(acronym)) continue;
                if (LooksLikeMaterialOrUnitToken(acronym)) continue;

                if (hasAbstractBoundary)
                {
                    int absIdx = GetAbstractIndex(match.Index);
                    if (absIdx >= 0)
                    {
                        var key = (absIdx, acronym);
                        abstractUsageCounts[key] = abstractUsageCounts.TryGetValue(key, out int c) ? c + 1 : 1;
                    }
                    else if (match.Index >= bodyStart && !firstBodyUsage.ContainsKey(acronym))
                    {
                        firstBodyUsage[acronym] = match.Index;
                    }
                }

                if (!firstUsagePositions.ContainsKey(acronym))
                {
                    firstUsagePositions[acronym] = match.Index;
                }
            }

            // Check abstract acronym independence
            if (hasAbstractBoundary)
            {
                // 2a. Defined in abstract but never reused in the same abstract
                foreach (var kv in abstractDefs)
                {
                    DocumentScanContext.CheckCancellation();
                    int uses = abstractUsageCounts.TryGetValue(kv.Key, out int c) ? c : 0;
                    if (uses <= 1)
                    {
                        AddManualCapIssue(doc, text, issues, "AbstractAcronymIndependence",
                            kv.Value.Start, kv.Value.Length, kv.Value.Value, kv.Value.Value,
                            $"摘要中定义的缩写 '{kv.Key.Acronym}' 在当前摘要内仅出现 1 次（定义处），多数期刊建议直接写全称而不单独定义缩写。");
                    }
                }

                // 2b. Defined in abstract, used in main body, but never redefined in main body
                var abstractDefinedNames = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var kv in abstractDefs)
                {
                    if (!abstractDefinedNames.ContainsKey(kv.Key.Acronym))
                        abstractDefinedNames[kv.Key.Acronym] = kv.Value.Full;
                }
                foreach (var kv in abstractDefinedNames)
                {
                    DocumentScanContext.CheckCancellation();
                    if (bodyDefPositions.ContainsKey(kv.Key)) continue;
                    int bodyPos;
                    if (!firstBodyUsage.TryGetValue(kv.Key, out bodyPos))
                    {
                        bodyPos = FindFirstScannableWord(text, bodyStart, kv.Key);
                    }
                    if (bodyPos >= 0)
                    {
                        AddManualCapIssue(doc, text, issues, "AbstractAcronymIndependence",
                            bodyPos, kv.Key.Length, kv.Key, $"{kv.Value} ({kv.Key})",
                            $"缩写 '{kv.Key}' 虽已在摘要中定义，但正文首次出现处未重新定义；多数期刊要求摘要与正文独立，建议在此处补全全称“{kv.Value} ({kv.Key})”。");
                    }
                }
            }

            // Check acronyms for missing definition or definition lag
            foreach (var kvp in firstUsagePositions)
            {
                DocumentScanContext.CheckCancellation();
                string acronym = kvp.Key;
                int firstUseIndex = kvp.Value;

                if (!definitionPositions.ContainsKey(acronym))
                {
                    // Acronym has no definition anywhere in the document
                    AddIssue(doc, text, issues, "UndefinedAcronym", firstUseIndex, acronym.Length, acronym, acronym + " (Supplement Definition)",
                        $"缩写词 '{acronym}' 首次出现，但全文中均未检测到对应的全称定义。");
                }
                else
                {
                    int defIndex = definitionPositions[acronym];
                    // Check if definition is lagging significantly (e.g. acronym used before definition, or defined >1000 chars late)
                    int definitionLag = defIndex - firstUseIndex;
                    if (definitionLag > maxDefinitionLagCharacters)
                    {
                        // Definition lag! Acronym used before the definition
                        string fullDefText = definitionTexts[acronym];

                        AddIssue(doc, text, issues, "DefinitionLag", firstUseIndex, acronym.Length, acronym, $"{fullDefText} ({acronym})",
                            $"缩写词 '{acronym}' 出现滞后定义。在第 {firstUseIndex} 字符处首次使用，全称定义 '{fullDefText}' 位于第 {defIndex} 字符处，滞后 {definitionLag} 个字符，超过当前允许的 {maxDefinitionLagCharacters} 个字符。建议将全称定义迁移至首次出现处。");
                    }
                }
            }
        }

        private sealed class AbsAcronymComparer : IEqualityComparer<(int AbsIndex, string Acronym)>
        {
            public bool Equals((int AbsIndex, string Acronym) x, (int AbsIndex, string Acronym) y) =>
                x.AbsIndex == y.AbsIndex && string.Equals(x.Acronym, y.Acronym, StringComparison.OrdinalIgnoreCase);

            public int GetHashCode((int AbsIndex, string Acronym) obj) =>
                obj.AbsIndex * 397 ^ StringComparer.OrdinalIgnoreCase.GetHashCode(obj.Acronym ?? string.Empty);
        }

        private static int FindFirstScannableWord(string text, int fromIndex, string word)
        {
            if (string.IsNullOrEmpty(word)) return -1;
            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                int start = Math.Max(fromIndex, Math.Max(0, span.Start));
                int end = Math.Min(text.Length, span.End);
                int cursor = start;
                while (cursor <= end - word.Length)
                {
                    int idx = text.IndexOf(word, cursor, end - cursor, StringComparison.Ordinal);
                    if (idx < 0) break;
                    bool leftOk = idx == start || !IsWordCharacter(text[idx - 1]);
                    bool rightOk = idx + word.Length == end || !IsWordCharacter(text[idx + word.Length]);
                    if (leftOk && rightOk) return idx;
                    cursor = idx + 1;
                }
            }
            return -1;
        }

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

        private bool TryExtractAcronymDefinition(string rawFullName, string acronym, out int startOffset, out string trimmedFull)
        {
            startOffset = 0;
            trimmedFull = null;
            var tokens = new List<(int Start, int Length, string Word)>();
            for (int i = 0; i < rawFullName.Length;)
            {
                while (i < rawFullName.Length && !char.IsLetter(rawFullName[i])) i++;
                if (i >= rawFullName.Length) break;
                int first = i;
                while (i < rawFullName.Length && char.IsLetter(rawFullName[i])) i++;
                tokens.Add((first, i - first, rawFullName.Substring(first, i - first)));
            }

            // Read backwards from the parenthesis. An established abbreviation
            // can contribute several initials, e.g. time-resolved PL (TRPL).
            int acronymIndex = acronym.Length - 1;
            int firstMatchedToken = -1;
            for (int i = tokens.Count - 1; i >= 0 && acronymIndex >= 0; i--)
            {
                string word = tokens[i].Word;
                if (word.Length > 1 && word.Length <= acronymIndex + 1 &&
                    string.CompareOrdinal(acronym, acronymIndex + 1 - word.Length, word, 0, word.Length) == 0)
                {
                    acronymIndex -= word.Length;
                    firstMatchedToken = i;
                }
                else if (char.ToUpperInvariant(word[0]) == acronym[acronymIndex])
                {
                    acronymIndex--;
                    firstMatchedToken = i;
                }
                else if (acronymIndex >= 1 && acronym[acronymIndex - 1] == 'H' &&
                    acronym[acronymIndex] == 'B' &&
                    (word.StartsWith("homobilayer", StringComparison.OrdinalIgnoreCase) ||
                     word.StartsWith("heterobilayer", StringComparison.OrdinalIgnoreCase)))
                {
                    acronymIndex -= 2;
                    firstMatchedToken = i;
                }
            }

            if (acronymIndex >= 0 || firstMatchedToken < 0) return false;
            startOffset = tokens[firstMatchedToken].Start;
            trimmedFull = rawFullName.Substring(startOffset).Trim();
            return trimmedFull.Length > 0;
        }

        private bool IsRomanNumeral(string text)
        {
            return RomanNumeralRegex.IsMatch(text);
        }

        private bool LooksLikeMaterialOrUnitToken(string text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return false;
            }

            if (UnitTokenRegex.IsMatch(text))
            {
                return true;
            }

            return MaterialTokenRegex.IsMatch(text);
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
