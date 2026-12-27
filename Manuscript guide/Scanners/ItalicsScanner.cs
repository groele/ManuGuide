using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;
using Manuscript_guide.Services;

namespace Manuscript_guide.Scanners
{
    public class ItalicsScanner : ISpecializedScanner
    {
        public string ModuleType => "ital";

        private const int LegacyFindLimit = 150;

        private static readonly Regex LatinPhraseRegex = new Regex(
            @"\b(et\s+al\.|in\s+situ|in\s+vivo|in\s+vitro|vs\.|e\.g\.|i\.e\.|ca\.)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex MathFunctionRegex = new Regex(
            @"\b(sin|cos|tan|exp|log|ln|lim|max|min|det)\b(?=\s*[\(\[])",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly char[] FunctionDelimiters = { '(', '[' };

        private static readonly HashSet<char> CandidateVariables = new HashSet<char>
        {
            'a', 'b', 'c', 'd', 'e', 'f', 'g', 'h', 'i', 'j', 'k', 'l', 'm', 'n',
            'p', 'q', 'r', 's', 't', 'u', 'v', 'w', 'x', 'y', 'z',
            'A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'I', 'J', 'K', 'L', 'M', 'N',
            'P', 'Q', 'R', 'S', 'T', 'U', 'V', 'W', 'X', 'Y', 'Z'
        };

        private static readonly HashSet<char> SingleLetterUnitSymbols = new HashSet<char>
        {
            'A', 'C', 'F', 'H', 'K', 'S', 'T', 'V', 'W', 'g', 'h', 'm', 's'
        };

        public List<IssueItem> Scan(Document doc)
        {
            List<IssueItem> issues = new List<IssueItem>();
            string documentText = DocumentScanContext.GetText(doc);
            if (string.IsNullOrEmpty(documentText))
            {
                return issues;
            }

            if (SettingsManager.IsRuleEnabled(ModuleType, "latin_phrase_upright"))
            {
                AddUprightIssues(doc, documentText, LatinPhraseRegex, "LatinUpright",
                    "拉丁短语“{0}”在现代学术写作中推荐使用标准的常规正体（Upright/Roman）。", issues);
            }

            if (SettingsManager.IsRuleEnabled(ModuleType, "math_function_upright"))
            {
                AddUprightIssues(doc, documentText, MathFunctionRegex, "MathFunctionUpright",
                    "标准数学函数名称“{0}”必须使用正体排版，不能设为斜体。", issues);
            }

            if (SettingsManager.IsRuleEnabled(ModuleType, "existing_italics_review"))
            {
                AddExistingItalicReviewIssues(doc, documentText, issues);
            }

            if (SettingsManager.IsRuleEnabled(ModuleType, "variable_italic"))
            {
                AddVariableItalicIssues(doc, documentText, issues);
            }

            return issues;
        }

        private void AddUprightIssues(Document doc, string documentText, Regex regex, string subtype, string description, List<IssueItem> issues)
        {
            var context = DocumentScanContext.Current;
            var snapshot = context?.Snapshot;

            DocumentScanContext.CheckCancellation();
            // Every upright suggestion requires a fully italicized match. The
            // planning pass still requests the real fonts before this decision.
            if (snapshot != null && snapshot.Italics.Ranges.Count == 0) return;
            if (regex == MathFunctionRegex && documentText.IndexOfAny(FunctionDelimiters) < 0) return;
            foreach (Match match in DocumentScanContext.EnumerateMatches(regex, documentText))
            {
                int index = match.Index;
                int length = match.Length;

                if (snapshot != null)
                {
                    if (!snapshot.Italics.IsSpanFullyCovered(index, index + length))
                    {
                        continue;
                    }
                    if (snapshot.ProtectedRanges.Intersects(index, index + length))
                    {
                        continue;
                    }
                }
                else
                {
                    Range targetRange = DocumentScanContext.CreateRangeFromTextSpan(doc, index, length, match.Value);
                    if (targetRange == null || ProtectedRangeService.IsRangeProtected(targetRange) || targetRange.Font.Italic != 1)
                    {
                        continue;
                    }
                }

                AddIssue(doc, documentText, subtype, index, length, match.Value, match.Value,
                    string.Format(description, match.Value), issues);
            }
        }

        private void AddExistingItalicReviewIssues(Document doc, string documentText, List<IssueItem> issues)
        {
            var context = DocumentScanContext.Current;
            var snapshot = context?.Snapshot;

            if (snapshot != null)
            {
                foreach (var range in snapshot.Italics.Ranges)
                {
                    DocumentScanContext.CheckCancellation();

                    int start = range.Start;
                    int end = range.End;
                    if (start < 0 || end > documentText.Length) continue;

                    while (start < end && char.IsWhiteSpace(documentText[start])) start++;
                    while (end > start && char.IsWhiteSpace(documentText[end - 1])) end--;
                    if (start == end) continue;
                    string text = documentText.Substring(start, end - start);
                    if (!snapshot.ProtectedRanges.Intersects(start, end))
                    {
                        AddIssue(doc, documentText, "ExistingItalicReview", start, end - start, text, text,
                            $"检测到已存在的斜体文本“{text}”。此项仅用于复核正文中所有斜体位置，确认其是否确实应作为变量、物种名或期刊要求的斜体保留。",
                            issues);
                    }
                }
            }
            else
            {
                Range italicRange = doc.Content;
                italicRange.Find.ClearFormatting();
                italicRange.Find.Font.Italic = 1;
                italicRange.Find.Text = "";
                italicRange.Find.Forward = true;
                italicRange.Find.Format = true;
                italicRange.Find.Wrap = WdFindWrap.wdFindStop;

                int guard = 0;
                while (italicRange.Find.Execute())
                {
                    if (++guard > LegacyFindLimit)
                    {
                        break;
                    }

                    string text = italicRange.Text == null ? string.Empty : italicRange.Text.Trim();
                    if (!string.IsNullOrEmpty(text) && !ProtectedRangeService.IsRangeProtected(italicRange))
                    {
                        AddIssue(doc, documentText, "ExistingItalicReview", italicRange.Start - doc.Content.Start, italicRange.End - italicRange.Start, text, text,
                            $"检测到已存在的斜体文本“{text}”。此项仅用于复核正文中所有斜体位置，确认其是否确实应作为变量、物种名或期刊要求的斜体保留。",
                            issues);
                    }

                    int nextStart = Math.Max(italicRange.End, italicRange.Start + 1);
                    if (nextStart >= doc.Content.End)
                    {
                        break;
                    }

                    italicRange.SetRange(nextStart, doc.Content.End);
                    italicRange.Find.ClearFormatting();
                    italicRange.Find.Font.Italic = 1;
                    italicRange.Find.Text = "";
                    italicRange.Find.Forward = true;
                    italicRange.Find.Format = true;
                    italicRange.Find.Wrap = WdFindWrap.wdFindStop;
                }
            }
        }

        // The final standalone-token check already rejects letters, digits and
        // underscores on both sides, including across a scannable-span boundary.
        // Do the cheap tests first and allocate text only for actual findings.
        private static IEnumerable<int> VariablePositions(string text)
        {
            var token = DocumentScanContext.CurrentToken;
            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                token.ThrowIfCancellationRequested();
                int start = Math.Max(0, span.Start), end = Math.Min(text.Length, span.End);
                for (int i = start; i < end; i++)
                {
                    if ((i & 1023) == 0) token.ThrowIfCancellationRequested();
                    char c = text[i];
                    if (!((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z')) ||
                        c == 'a' || c == 'A' || c == 'I' ||
                        (i > 0 && char.IsLetterOrDigit(text[i - 1])) ||
                        (i + 1 < text.Length && char.IsLetterOrDigit(text[i + 1]))) continue;
                    if (CandidateVariables.Contains(c) && IsStandaloneVariableToken(text, i) &&
                        !LooksLikeSingleLetterUnit(text, i, c) && LooksLikeVariableContext(text, i, c))
                        yield return i;
                }
            }
        }

        // The planning pass and the diagnostic pass share the same match boundaries
        // and filters. Do not cap the former at the display limit: some candidates
        // may already be italic and therefore not count towards the result limit.
        internal static void PlanFormatting(string text, FormattingQueryPlan plan)
        {
            if (SettingsManager.IsRuleEnabled("ital", "existing_italics_review"))
            {
                plan.RequireFullIndex();
                return;
            }
            if (SettingsManager.IsRuleEnabled("ital", "latin_phrase_upright"))
                foreach (var m in DocumentScanContext.EnumerateMatches(LatinPhraseRegex, text))
                    if (!plan.AddItalic(m.Index, m.Length)) return;
            if (SettingsManager.IsRuleEnabled("ital", "math_function_upright") &&
                text.IndexOfAny(FunctionDelimiters) >= 0)
                foreach (var m in DocumentScanContext.EnumerateMatches(MathFunctionRegex, text))
                    if (!plan.AddItalic(m.Index, m.Length)) return;
            if (SettingsManager.IsRuleEnabled("ital", "variable_italic"))
                foreach (int index in VariablePositions(text))
                    if (!plan.AddItalic(index, 1)) return;
        }

        private void AddVariableItalicIssues(Document doc, string documentText, List<IssueItem> issues)
        {
            var context = DocumentScanContext.Current;
            var snapshot = context?.Snapshot;

            foreach (int tokenIndex in VariablePositions(documentText))
            {
                string text = documentText[tokenIndex].ToString();

                if (snapshot != null)
                {
                    if (snapshot.Italics.IsSpanFullyCovered(tokenIndex, tokenIndex + text.Length))
                    {
                        continue;
                    }
                    if (snapshot.ProtectedRanges.Intersects(tokenIndex, tokenIndex + text.Length))
                    {
                        continue;
                    }
                }
                else
                {
                    Range targetRange = DocumentScanContext.CreateRangeFromTextSpan(doc, tokenIndex, text.Length, text);
                    if (targetRange == null || ProtectedRangeService.IsRangeProtected(targetRange) || targetRange.Font.Italic == 1)
                    {
                        continue;
                    }
                }

                AddIssue(doc, documentText, "VariableItalic", tokenIndex, text.Length, text, text,
                    $"作为物理或数学公式变量的单字母“{text}”在学术规范中应设为斜体（Italic）排版。",
                    issues);
            }
        }

        private static bool LooksLikeVariableContext(string text, int index, char letter)
        {
            int start = Math.Max(0, index - 36);
            int end = Math.Min(text.Length, index + 37);
            string window = text.Substring(start, end - start);

            if (Regex.IsMatch(window, @"(=|≈|~|∝|<|>|≤|≥|\+|-|×|/|\(|\)|\[|\]|\{|\})"))
            {
                return true;
            }

            if (Regex.IsMatch(window, @"\b(where|variable|parameter|constant|field|temperature|voltage|current|energy|time|axis|coordinate|denoted|defined|plotted|fitted|measured|calculated|value|values)\b", RegexOptions.IgnoreCase))
            {
                return true;
            }

            if ((letter == 'x' || letter == 'y' || letter == 'z') &&
                Regex.IsMatch(window, @"\b(axis|coordinate|direction|component|plot|versus|vs\.?)\b", RegexOptions.IgnoreCase))
            {
                return true;
            }

            return false;
        }

        private static bool LooksLikeSingleLetterUnit(string text, int index, char symbol)
        {
            if (!SingleLetterUnitSymbols.Contains(symbol))
            {
                return false;
            }

            int beforeStart = Math.Max(0, index - 24);
            string before = text.Substring(beforeStart, index - beforeStart);
            if (Regex.IsMatch(before, @"\d(?:\.\d+)?\s*$"))
            {
                return true;
            }

            return index > 0 && index + 1 < text.Length &&
                   text[index - 1] == '(' && text[index + 1] == ')';
        }

        private static bool IsStandaloneVariableToken(string text, int index)
        {
            char before = index > 0 ? text[index - 1] : '\0';
            char after = index + 1 < text.Length ? text[index + 1] : '\0';

            if (IsWordTokenChar(before) || IsWordTokenChar(after))
            {
                return false;
            }

            if ((before == '-' && index > 1 && char.IsLetterOrDigit(text[index - 2])) ||
                (after == '-' && index + 2 < text.Length && char.IsLetterOrDigit(text[index + 2])))
            {
                return false;
            }

            return true;
        }

        private static bool IsWordTokenChar(char c)
        {
            if (char.IsLetterOrDigit(c) || c == '_')
            {
                return true;
            }

            // Treat Unicode subscripts and superscripts as part of the word
            string unicodeSubSups = "₀₁₂₃₄₅₆₇₈₉ₓ⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼";
            return unicodeSubSups.IndexOf(c) >= 0;
        }

        private void AddIssue(Document doc, string documentText, string subtype, int start, int length, string originalText, string recommendFix, string desc, List<IssueItem> issues)
        {
            IssueItem issue = IssueMatchFactory.Create(
                doc,
                documentText,
                ModuleType,
                subtype,
                start,
                length,
                originalText,
                recommendFix,
                desc);
            if (issue != null)
            {
                issues.Add(issue);
            }
        }
    }
}
