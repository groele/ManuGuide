using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Microsoft.Office.Interop.Word;
using Manuscript_guide.Models;
using Manuscript_guide.Services;

namespace Manuscript_guide.Scanners
{
    public class PunctuationScanner : ISpecializedScanner
    {
        public string ModuleType => "punc";

        private class FullWidthRule
        {
            public string Replacement { get; }
            public string Subtype { get; }
            public string Description { get; }

            public FullWidthRule(string replacement, string subtype, string description)
            {
                Replacement = replacement;
                Subtype = subtype;
                Description = description;
            }
        }

        public List<IssueItem> Scan(Document doc)
        {
            List<IssueItem> issues = new List<IssueItem>();
            string text = DocumentScanContext.GetText(doc);
            if (string.IsNullOrEmpty(text)) return issues;

            // 1. Full-width punctuation checks inside English context (Optimized with Aho-Corasick Automaton O(M))
            if (SettingsManager.IsRuleEnabled(ModuleType, "fullwidth_punctuation"))
            {
                foreach (SnapshotTextSpan span in DocumentScanContext.GetScannableSpans(text))
                {
                    int start = Math.Max(0, span.Start);
                    int end = Math.Min(text.Length, span.End);
                    for (int i = start; i < end; i++)
                    {
                        if ((i & 1023) == 0) DocumentScanContext.CheckCancellation();
                        if (!TryGetFullWidthRule(text[i], out FullWidthRule rule) ||
                            !IsLikelyEnglishContext(text, i))
                        {
                            continue;
                        }

                        string original = text[i].ToString();
                        IssueItem issue = IssueMatchFactory.Create(
                            doc,
                            text,
                            ModuleType,
                            rule.Subtype,
                            i,
                            1,
                            original,
                            BuildFullWidthReplacement(text, i, rule),
                            rule.Description);
                        if (issue != null)
                        {
                            issues.Add(issue);
                        }
                    }
                }
            }

            // 2. Missing half-width space after comma/semicolon/colon
            if (SettingsManager.IsRuleEnabled(ModuleType, "punctuation_spacing"))
            {
                var token = DocumentScanContext.CurrentToken;
                foreach (var span in DocumentScanContext.GetScannableSpans(text))
                {
                    token.ThrowIfCancellationRequested();
                    int first = Math.Max(0, span.Start), end = Math.Min(text.Length, span.End);
                    // The former pattern was exactly [A-Za-z0-9][,;:?!][A-Za-z].
                    // Probe its rare middle character before either common flank.
                    for (int i = first + 1; i < end - 1; ++i)
                    {
                        if ((i & 1023) < 3) token.ThrowIfCancellationRequested();
                        char mark = text[i];
                        if (mark != ',' && mark != ';' && mark != ':' && mark != '?' && mark != '!') continue;
                        char left = text[i - 1];
                        if ((!AsciiLetter(left) && (uint)(left - '0') > 9) || !AsciiLetter(text[i + 1])) continue;
                        int index = i - 1;
                        i += 2; // NextMatch consumes all three characters, even on a URL skip.
                        if (LooksLikeUrlOrEmailContext(text, index) || IsScientificPunctuationException(text, index, mark)) continue;
                        string original = text.Substring(index, 3);
                        var issue = IssueMatchFactory.Create(doc, text, ModuleType,
                            "MissingSpaceAfterPunctuation", index, 3, original, original.Insert(2, " "),
                            $"半角标点“{mark}”后缺失英文空格。");
                        if (issue != null) issues.Add(issue);
                    }
                }
            }

            // 3. Greek Mu / Micro Symbol normalization
            if (SettingsManager.IsRuleEnabled(ModuleType, "greek_mu_encoding"))
            {
                foreach (SnapshotTextSpan span in DocumentScanContext.GetScannableSpans(text))
                {
                    int start = Math.Max(0, span.Start);
                    int end = Math.Min(text.Length, span.End);
                    for (int i = start; i < end; i++)
                    {
                        if ((i & 1023) == 0) DocumentScanContext.CheckCancellation();
                        if (text[i] == '\u00B5')
                        {
                            IssueItem issue = IssueMatchFactory.Create(
                                doc,
                                text,
                                ModuleType,
                                "MicroSymbolEncoding",
                                i,
                                1,
                                "\u00B5",
                                "\u03BC",
                                "微符号编码不规范 (U+00B5)，建议自动规范化为学术出版标准的希腊字母 Mu (U+03BC) 以避免 XML 解析错误。");
                            if (issue != null)
                            {
                                issues.Add(issue);
                            }
                        }
                    }
                }
            }

            // 3b. Degree and temperature homoglyphs (º U+00BA, ˚ U+02DA, ∘ U+2218, and ℃/℉ in English context)
            if (SettingsManager.IsRuleEnabled(ModuleType, "degree_prime_homoglyph"))
            {
                foreach (SnapshotTextSpan span in DocumentScanContext.GetScannableSpans(text))
                {
                    int start = Math.Max(0, span.Start);
                    int end = Math.Min(text.Length, span.End);
                    for (int i = start; i < end; i++)
                    {
                        if ((i & 1023) == 0) DocumentScanContext.CheckCancellation();
                        char c = text[i];
                        if (c == '\u00BA' || c == '\u02DA' || c == '\u2218')
                        {
                            bool precededByDigit = i > 0 && char.IsDigit(text[i - 1]);
                            bool precededByDigitSpace = i > 1 && text[i - 1] == ' ' && char.IsDigit(text[i - 2]);
                            bool followedByTemp = i + 1 < text.Length && (text[i + 1] == 'C' || text[i + 1] == 'F' || text[i + 1] == 'K');
                            if (precededByDigit || (precededByDigitSpace && followedByTemp))
                            {
                                string orig = c.ToString();
                                IssueItem issue = IssueMatchFactory.Create(
                                    doc,
                                    text,
                                    ModuleType,
                                    "DegreeHomoglyph",
                                    i,
                                    1,
                                    orig,
                                    "\u00B0",
                                    $"检测到形近度符号 “{orig}” (U+{(int)c:X4})，建议替换为标准度符号 “°” (U+00B0) 以避免排版乱码。");
                                if (issue != null) issues.Add(issue);
                            }
                        }
                        else if ((c == '\u2103' || c == '\u2109') && IsLikelyEnglishContext(text, i))
                        {
                            string orig = c.ToString();
                            string fix = c == '\u2103' ? "°C" : "°F";
                            IssueItem issue = IssueMatchFactory.Create(
                                doc,
                                text,
                                ModuleType,
                                "DegreeHomoglyph",
                                i,
                                1,
                                orig,
                                fix,
                                $"英文语境下建议将全角温度符 “{orig}” 拆分为标准 ASCII 组合 “{fix}”。");
                            if (issue != null) issues.Add(issue);
                        }
                    }
                }
            }

            // 4. Word Inline Equation punctuation and spacing audit
            bool checkEquationSpacing = SettingsManager.IsRuleEnabled(ModuleType, "equation_spacing");
            bool checkEquationTerminalPunctuation = SettingsManager.IsRuleEnabled(ModuleType, "equation_terminal_punctuation");
            if (ProtectedRangeService.IsFormulaProtectionEnabled())
            {
                checkEquationSpacing = false;
                checkEquationTerminalPunctuation = false;
            }

            if (checkEquationSpacing || checkEquationTerminalPunctuation)
            {
                var context = DocumentScanContext.Current;
                if (context != null && context.Snapshot != null)
                {
                    // High Performance: Scan purely from the immutable snapshot
                    var snapshot = context.Snapshot;
                    foreach (var range in snapshot.OMaths.Ranges)
                    {
                        int start = range.Start;
                        int end = range.End;

                        // Check equation spacing before
                        if (checkEquationSpacing && start > 0 && start <= text.Length)
                        {
                            string preText = text.Substring(start - 1, 1);
                            if (IsAsciiAlphaNumeric(preText[0]))
                            {
                                IssueItem issue = IssueMatchFactory.Create(
                                    doc,
                                    text,
                                    ModuleType,
                                    "EquationSpacing",
                                    start - 1,
                                    1,
                                    preText,
                                    preText + " ",
                                    "公式域与前文英文单词之间缺失空格，建议添加半角空格以满足国际主流期刊排版规范。");
                                if (issue != null)
                                {
                                    issues.Add(issue);
                                }
                            }
                        }

                        // Check equation spacing & punctuation after
                        if (end >= 0 && end < text.Length)
                        {
                            string postText = text.Substring(end, 1);

                            // Missing space after formula when followed by an alphanumeric character
                            if (checkEquationSpacing && IsAsciiAlphaNumeric(postText[0]))
                            {
                                IssueItem issue = IssueMatchFactory.Create(
                                    doc,
                                    text,
                                    ModuleType,
                                    "EquationSpacing",
                                    end,
                                    1,
                                    postText,
                                    " " + postText,
                                    "公式域与后文英文单词之间缺失空格，建议添加半角空格以满足国际主流期刊排版规范。");
                                if (issue != null)
                                {
                                    issues.Add(issue);
                                }
                            }

                            // Missing punctuation when equation paragraph ends
                            if (checkEquationTerminalPunctuation && end > 0 && (postText == "\r" || postText == "\n"))
                            {
                                string lastChar = text.Substring(end - 1, 1);
                                if (!IsTerminalPunctuation(lastChar[0]))
                                {
                                    IssueItem issue = IssueMatchFactory.Create(
                                        doc,
                                        text,
                                        ModuleType,
                                        "EquationPunctuation",
                                        end - 1,
                                        1,
                                        lastChar,
                                        lastChar + ".",
                                        "行内或独立公式作为句子结尾，末尾遗漏了标点符号（如句点“.”或逗号“,”），请检查并规范。");
                                    if (issue != null)
                                    {
                                        issues.Add(issue);
                                    }
                                }
                            }
                        }
                    }
                }
                else
                {
                    // Fallback (only used if running outside snapshot context)
                    try
                    {
                        foreach (OMath omath in doc.OMaths)
                        {
                            DocumentScanContext.CheckCancellation();
                            Range omathRange = omath.Range;
                            int start = DocumentScanContext.DocumentPositionToTextOffset(doc, omathRange.Start);
                            int end = DocumentScanContext.DocumentPositionToTextOffset(doc, omathRange.End);

                            // Check equation spacing before
                            if (checkEquationSpacing && start > 0 && start <= text.Length)
                            {
                                string preText = text.Substring(start - 1, 1);
                                if (IsAsciiAlphaNumeric(preText[0]))
                                {
                                    IssueItem issue = IssueMatchFactory.Create(
                                        doc,
                                        text,
                                        ModuleType,
                                        "EquationSpacing",
                                        start - 1,
                                        1,
                                        preText,
                                        preText + " ",
                                        "公式域与前文英文单词之间缺失空格，建议添加半角空格以满足国际主流期刊排版规范。");
                                    if (issue != null)
                                    {
                                        issues.Add(issue);
                                    }
                                }
                            }

                            // Check equation spacing & punctuation after
                            if (end >= 0 && end < text.Length)
                            {
                                string postText = text.Substring(end, 1);

                                // Missing space after formula when followed by an alphanumeric character
                                if (checkEquationSpacing && IsAsciiAlphaNumeric(postText[0]))
                                {
                                    IssueItem issue = IssueMatchFactory.Create(
                                        doc,
                                        text,
                                        ModuleType,
                                        "EquationSpacing",
                                        end,
                                        1,
                                        postText,
                                        " " + postText,
                                        "公式域与后文英文单词之间缺失空格，建议添加半角空格以满足国际主流期刊排版规范。");
                                    if (issue != null)
                                    {
                                        issues.Add(issue);
                                    }
                                }

                                // Missing punctuation when equation paragraph ends
                                if (checkEquationTerminalPunctuation && end > 0 && (postText == "\r" || postText == "\n"))
                                {
                                    string lastChar = text.Substring(end - 1, 1);
                                    if (!IsTerminalPunctuation(lastChar[0]))
                                    {
                                        IssueItem issue = IssueMatchFactory.Create(
                                            doc,
                                            text,
                                            ModuleType,
                                            "EquationPunctuation",
                                            end - 1,
                                            1,
                                            lastChar,
                                            lastChar + ".",
                                            "行内或独立公式作为句子结尾，末尾遗漏了标点符号（如句点“.”或逗号“,”），请检查并规范。");
                                        if (issue != null)
                                        {
                                            issues.Add(issue);
                                        }
                                    }
                                }
                            }
                        }
                    }
                    catch (OperationCanceledException)
                    {
                        throw;
                    }
                    catch (Exception)
                    {
                    }
                }
            }

            return issues;
        }

        private static readonly FullWidthRule FullWidthCommaRule =
            new FullWidthRule(",", "全角逗号", "在英文手稿中误用了中文全角逗号“，”");
        private static readonly FullWidthRule FullWidthPeriodRule =
            new FullWidthRule(".", "全角句号", "在英文手稿中误用了中文全角句号“。”");
        private static readonly FullWidthRule FullWidthSemicolonRule =
            new FullWidthRule(";", "全角分号", "在英文手稿中误用了中文全角分号“；”");
        private static readonly FullWidthRule FullWidthColonRule =
            new FullWidthRule(":", "全角冒号", "在英文手稿中误用了中文全角冒号“：”");
        private static readonly FullWidthRule FullWidthOpenParenRule =
            new FullWidthRule("(", "全角括号", "在英文手稿中误用了中文全角左括号“（”");
        private static readonly FullWidthRule FullWidthCloseParenRule =
            new FullWidthRule(")", "全角括号", "在英文手稿中误用了中文全角右括号“）”");
        private static bool AsciiLetter(char value) => (uint)((value | 32) - 'a') < 26;
        private static bool IsAsciiAlphaNumeric(char value) => AsciiLetter(value) || (uint)(value - '0') <= 9;
        private static bool IsTerminalPunctuation(char value) => ",.;:?!，。；：？！".IndexOf(value) >= 0;
        private static bool IsCjkChar(char c) => (c >= '\u4E00' && c <= '\u9FFF') || (c >= '\u3400' && c <= '\u4DBF');
        private static readonly Regex UrlOrEmailContextRegex = new Regex(
            @"(https?://|www\.|doi\s*:|10\.\d{4,9}/|@\w|[\w.-]+\.[A-Za-z]{2,})",
            RegexOptions.IgnoreCase | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);
        private static readonly Regex ChemicalLocantCommaRegex = new Regex(
            @"(?<![A-Za-z0-9])(?:N,N|O,O|S,S|D,L|R,S|cis,trans|trans,cis)(?=[-'\s,)]|$)",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);
        private static readonly Regex ScientificColonTokenRegex = new Regex(
            @"(?<![A-Za-z0-9])(?:(?:arXiv|UniProt|PDB|ISBN|ISSN|PMID|PMCID|ORCID|DOI|GO|EC|KEGG|GEO|SRA|PRJNA):[A-Za-z0-9._-]+|(?:[A-Z][a-z]?\d*){1,4}:(?:[A-Z][a-z]?\d*){1,4}(?![A-Za-z0-9]))",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static bool TryGetFullWidthRule(char value, out FullWidthRule rule)
        {
            switch (value)
            {
                case '，':
                    rule = FullWidthCommaRule;
                    return true;
                case '。':
                    rule = FullWidthPeriodRule;
                    return true;
                case '；':
                    rule = FullWidthSemicolonRule;
                    return true;
                case '：':
                    rule = FullWidthColonRule;
                    return true;
                case '（':
                    rule = FullWidthOpenParenRule;
                    return true;
                case '）':
                    rule = FullWidthCloseParenRule;
                    return true;
                default:
                    rule = null;
                    return false;
            }
        }

        private static string BuildFullWidthReplacement(string text, int index, FullWidthRule rule)
        {
            string replacement = rule.Replacement;
            if (replacement == "(" || replacement == ")")
            {
                return replacement;
            }

            int next = index + 1;
            if (next >= text.Length || char.IsWhiteSpace(text[next]) ||
                ",.;:?!)]}".IndexOf(text[next]) >= 0)
            {
                return replacement;
            }

            return replacement + " ";
        }

        private static bool IsLikelyEnglishContext(string text, int index)
        {
            // Adjacent CJK characters strongly indicate Chinese prose with embedded English terms.
            int prev = index - 1;
            while (prev >= 0 && char.IsWhiteSpace(text[prev])) prev--;
            int next = index + 1;
            while (next < text.Length && char.IsWhiteSpace(text[next])) next++;
            bool prevCjk = prev >= 0 && IsCjkChar(text[prev]);
            bool nextCjk = next < text.Length && IsCjkChar(text[next]);
            if (prevCjk && nextCjk) return false;

            int start = Math.Max(0, index - 18);
            int end = Math.Min(text.Length, index + 19);
            int latinCount = 0;
            int cjkCount = 0;
            for (int i = start; i < end; i++)
            {
                char c = text[i];
                if ((c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z')) latinCount++;
                else if (IsCjkChar(c)) cjkCount++;
            }

            if (latinCount == 0) return false;
            if (cjkCount == 0) return true;
            // In mixed Chinese-English sentences, preserve Chinese punctuation unless
            // the local window is clearly predominantly English and neither side is CJK.
            if (prevCjk || nextCjk) return false;
            return latinCount >= cjkCount * 3;
        }

        private static bool IsScientificPunctuationException(string text, int index, char mark)
        {
            int start = Math.Max(0, index - 12);
            int end = Math.Min(text.Length, index + 15);
            string window = text.Substring(start, end - start);
            int relMark = index + 1 - start;
            if (mark == ',')
            {
                foreach (Match m in ChemicalLocantCommaRegex.Matches(window))
                {
                    if (m.Index <= relMark && m.Index + m.Length > relMark) return true;
                }
            }
            else if (mark == ':')
            {
                foreach (Match m in ScientificColonTokenRegex.Matches(window))
                {
                    if (m.Index <= relMark && m.Index + m.Length > relMark) return true;
                }
            }
            return false;
        }

        private static bool LooksLikeUrlOrEmailContext(string text, int index)
        {
            int start = Math.Max(0, index - 30);
            int end = Math.Min(text.Length, index + 31);
            string window = text.Substring(start, end - start);
            return UrlOrEmailContextRegex.IsMatch(window);
        }

        public static string GetContextSnippet(string text, int index, int length)
        {
            int start = Math.Max(0, index - 20);
            int end = Math.Min(text.Length, index + length + 20);
            string snippet = text.Substring(start, end - start);
            snippet = snippet.Replace('\u0001', ' ').Replace("\r", " ").Replace("\n", " ");

            int matchOffset = index - start;
            if (matchOffset >= 0 && matchOffset < snippet.Length)
            {
                string before = snippet.Substring(0, matchOffset);
                string matchText = snippet.Substring(matchOffset, Math.Min(length, snippet.Length - matchOffset));
                string after = snippet.Substring(Math.Min(matchOffset + length, snippet.Length));
                return $"{before}【{matchText}】{after}";
            }
            return snippet;
        }
    }
}
