using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Scanners
{
    public partial class CapitalizationScanner
    {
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
    }
}
