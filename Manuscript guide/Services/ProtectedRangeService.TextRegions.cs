using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    public static partial class ProtectedRangeService
    {
        private static readonly char[] ReferenceBreaks = { '\r', '\n', '\v', '\f', '\a', '\u2028', '\u2029' };
        private const string ReferenceInitials = "rRbBwWlL参引";
        private const string NumberSuffixes = ".．、)）";
        // Keep standalone bibliography titles in sync with SubmissionReferences
        // and SubmissionAuthorYear. Never accept a prefix of a sentence or TOC row.
        private static readonly Regex ReferencesHeadingRegex = new Regex(
            @"\A(?:references?|reference\s+list|bibliography|works\s+cited|literature\s+cited|references\s+cited|" +
            @"references\s+and\s+notes|参考文献|参考资料|引用文献|参考文献（references）|references\s+\(参考文献\))\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex LatexBlockRegex = new Regex(
            @"\$\$[\s\S]*?\$\$|\\\[[\s\S]*?\\\]|\\begin\{(equation\*?|align\*?|gather\*?|multline\*?|eqnarray\*?|flalign\*?|alignat\*?|displaymath|subequations)\}[\s\S]*?\\end\{\1\}",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex LatexInlineRegex = new Regex(
            @"(?<!\\)\$[^\r\n$]{1,500}?(?<!\\)\$|\\\([^\r\n]{1,500}?\\\)",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex CurrencySpanRegex = new Regex(
            @"^\$\d+(?:,\d{3})*(?:\.\d+)?\s+[A-Za-z][A-Za-z\s,;:\-]+\$$",
            RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private sealed class TextEvidence
        {
            internal int Start;
            internal string Text;
            internal bool References, Formula;
            internal List<ProtectedTextRange> Ranges;
        }

        internal static List<string> CompleteTextProtection(List<ProtectedTextRange> ranges,
            string text, int origin, bool formulae, bool references, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var notices = new List<string>();
            if (formulae)
            {
                try { ranges.AddRange(BuildLatexTextRanges(text, origin, token)); }
                catch (RegexMatchTimeoutException)
                {
                    Debug.WriteLine("LaTeX protection scan timed out; native formula ranges remain protected.");
                    notices.Add("LaTeX 保护区扫描超时，当前仅保留原生公式保护区。");
                }
            }
            if (references)
            {
                try
                {
                    var section = FindReferencesSectionInText(text, origin, token);
                    if (section != null) ranges.Add(section);
                }
                catch (RegexMatchTimeoutException)
                {
                    Debug.WriteLine("References heading scan timed out.");
                    notices.Add("参考文献标题扫描超时，参考文献区可能未完整排除。");
                }
            }
            token.ThrowIfCancellationRequested();
            MergeRanges(ranges, token);
            token.ThrowIfCancellationRequested();
            return notices;
        }

        internal static bool MayContainLatex(string text)
        {
            if (string.IsNullOrEmpty(text)) return false;
            int first = text.IndexOf('$');
            return (first >= 0 && text.IndexOf('$', first + 1) >= 0) ||
                (text.IndexOf('\\') >= 0 && (text.IndexOf(@"\(", StringComparison.Ordinal) >= 0 ||
                    text.IndexOf(@"\[", StringComparison.Ordinal) >= 0 ||
                    text.IndexOf(@"\begin{", StringComparison.Ordinal) >= 0));
        }

        private static List<ProtectedTextRange> BuildLatexTextRanges(string documentText, int contentStart, CancellationToken token)
        {
            var ranges = new List<ProtectedTextRange>();
            if (!MayContainLatex(documentText))
            {
                return ranges;
            }

            var blockRanges = new List<(int Start, int End)>();
            foreach (Match match in LatexBlockRegex.Matches(documentText))
            {
                token.ThrowIfCancellationRequested();
                blockRanges.Add((match.Index, match.Index + match.Length));
                ranges.Add(new ProtectedTextRange
                {
                    Start = contentStart + match.Index,
                    End = contentStart + match.Index + match.Length,
                    Source = "latex-block"
                });
            }

            // Mask block-level LaTeX spans before scanning inline $...$ so the closing $
            // of one $$...$$ block can never pair with the opening $ of a later $$...$$ block.
            string inlineInput = documentText;
            if (blockRanges.Count > 0)
            {
                char[] masked = documentText.ToCharArray();
                foreach (var block in blockRanges)
                {
                    for (int i = block.Start; i < block.End; i++)
                    {
                        if (masked[i] != '\r' && masked[i] != '\n') masked[i] = '\u0001';
                    }
                }
                inlineInput = new string(masked);
            }

            foreach (Match match in LatexInlineRegex.Matches(inlineInput))
            {
                token.ThrowIfCancellationRequested();
                if (LooksLikeCurrencyPair(documentText, match.Index, match.Length))
                {
                    continue;
                }
                ranges.Add(new ProtectedTextRange
                {
                    Start = contentStart + match.Index,
                    End = contentStart + match.Index + match.Length,
                    Source = "latex-inline"
                });
            }

            return ranges;
        }

        private static bool LooksLikeCurrencyPair(string text, int index, int length)
        {
            if (length < 4 || text[index] != '$' || text[index + length - 1] != '$') return false;
            int after = index + length;
            if (after >= text.Length || !char.IsDigit(text[after])) return false;
            return CurrencySpanRegex.IsMatch(text.Substring(index, length));
        }

        private static List<int> FindReferenceHeadingOffsets(string documentText, CancellationToken token)
        {
            var offsets = new List<int>();
            if (string.IsNullOrEmpty(documentText)) return offsets;
            for (int start = 0; start < documentText.Length;)
            {
                token.ThrowIfCancellationRequested();
                DocumentScanContext.CheckCancellation();
                int next = documentText.IndexOfAny(ReferenceBreaks, start);
                int end = next < 0 ? documentText.Length : next;
                bool isTableCell = next >= 0 && documentText[next] == '\a';
                if (!isTableCell)
                {
                    bool heading = IsReferenceHeading(documentText, start, end);
                    if (!heading && next >= 0 && documentText[next] != '\r')
                    {
                        int first = SkipHeadingPrefix(documentText, start, end);
                        if (first < end && "wWlL".IndexOf(documentText[first]) >= 0)
                        {
                            int cursor = next + 1;
                            while (cursor < documentText.Length && documentText[cursor] != '\r' &&
                                char.IsWhiteSpace(documentText[cursor])) ++cursor;
                            int after = documentText.IndexOfAny(ReferenceBreaks, cursor);
                            heading = IsReferenceHeading(documentText, start, after < 0 ? documentText.Length : after);
                        }
                    }
                    if (heading) offsets.Add(start);
                }
                start = end + 1;
            }
            return offsets;
        }

        private static int SkipHeadingPrefix(string text, int start, int end)
        {
            while (start < end && char.IsWhiteSpace(text[start])) ++start;
            int number = start;
            while (start < end && text[start] >= '0' && text[start] <= '9') ++start;
            if (number != start)
            {
                if (start < end && NumberSuffixes.IndexOf(text[start]) >= 0) ++start;
                while (start < end && char.IsWhiteSpace(text[start])) ++start;
            }
            return start;
        }

        // A replacement may be just the number, punctuation or part of a word.
        // Only rule it out when no surrounding text could make a valid heading.
        internal static bool CouldCompleteReferenceHeading(string fragment)
        {
            if (fragment.IndexOfAny(ReferenceBreaks) >= 0) return true;
            int first = 0;
            while (first < fragment.Length && char.IsWhiteSpace(fragment[first])) ++first;
            if (first < fragment.Length && fragment[first] >= '0' && fragment[first] <= '9')
            {
                first = SkipHeadingPrefix(fragment, first, fragment.Length);
                if (first < fragment.Length && ReferenceInitials.IndexOf(fragment[first]) < 0) return false;
            }
            for (int i = first; i < fragment.Length; ++i)
            {
                char c = fragment[i];
                if (!char.IsLetter(c) && !char.IsWhiteSpace(c) &&
                    NumberSuffixes.IndexOf(c) < 0 && ":：(（".IndexOf(c) < 0) return false;
            }
            return true;
        }

        private static bool IsReferenceHeading(string text, int start, int end)
        {
            int first = SkipHeadingPrefix(text, start, end);
            if (first == end || ReferenceInitials.IndexOf(text[first]) < 0) return false;
            while (end > first && char.IsWhiteSpace(text[end - 1])) --end;
            while (end > first && (text[end - 1] == ':' || text[end - 1] == '：')) --end;
            while (end > first && char.IsWhiteSpace(text[end - 1])) --end;
            // Anchor both ends of this region without copying whole paragraphs.
            return ReferencesHeadingRegex.Match(text, first, end - first).Success;
        }

        internal static ProtectedTextRange FindReferencesSectionInText(string documentText, int contentStart, CancellationToken token) =>
            FindReferencesSectionInText(documentText, contentStart, token, null);

        internal static ProtectedTextRange FindReferencesSectionInText(string documentText, int contentStart, CancellationToken token, Func<int, bool> isInTable)
        {
            if (string.IsNullOrEmpty(documentText)) return null;
            foreach (int start in FindReferenceHeadingOffsets(documentText, token))
            {
                if (isInTable != null && isInTable(contentStart + start)) continue;
                return new ProtectedTextRange
                {
                    Start = contentStart + start,
                    End = contentStart + documentText.Length,
                    Source = "references-heading"
                };
            }
            return null;
        }

        private static readonly Regex AbstractHeadingRegex = new Regex(
            @"\A(?:[0-9一二三四五六七八九十]+[.．、)\s]+)?(?:abstract|摘[ \t\u3000]*要)(?:\s*[:：]\s*(?<inline>.+))?\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex KeywordsLineRegex = new Regex(
            @"\A(?:key\s*words?|关键词|关键字)(?:\s*[:：]|$)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex SectionBoundaryHeadingRegex = new Regex(
            @"\A(?:[0-9IVXivx]+[.．、)\s]+|[一二三四五六七八九十]+[、.．\s]+)?(?:introduction|background|results?(?:\s+and\s+discussion)?|materials?\s+and\s+methods?|methods?|experimental(?:\s+section)?|discussion|conclusions?|references?|摘[ \t\u3000]*要|abstract|引[ \t\u3000]*言|前[ \t\u3000]*言|绪[ \t\u3000]*论|材料与方法|实验部分|实验方法|结果与讨论|结[ \t\u3000]*果|讨[ \t\u3000]*论|结[ \t\u3000]*论|参考文献)\s*[:：]?\z",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        internal static List<(int Start, int End)> FindAbstractSpans(string text)
        {
            var spans = new List<(int Start, int End)>();
            if (string.IsNullOrEmpty(text)) return spans;

            int pos = 0;
            while (pos < text.Length)
            {
                int lineEnd = text.IndexOfAny(ReferenceBreaks, pos);
                int stop = lineEnd < 0 ? text.Length : lineEnd;
                int trimStart = pos;
                while (trimStart < stop && char.IsWhiteSpace(text[trimStart])) trimStart++;
                int trimEnd = stop;
                while (trimEnd > trimStart && char.IsWhiteSpace(text[trimEnd - 1])) trimEnd--;

                if (trimEnd > trimStart && trimEnd - trimStart <= 1200)
                {
                    var heading = AbstractHeadingRegex.Match(text, trimStart, trimEnd - trimStart);
                    if (heading.Success)
                    {
                        var inline = heading.Groups["inline"];
                        int spanStart = inline.Success ? inline.Index : (lineEnd < 0 ? text.Length : lineEnd + 1);
                        int scanPos = lineEnd < 0 ? text.Length : lineEnd + 1;
                        int spanEnd = -1;
                        bool foundBoundary = false;

                        while (scanPos < text.Length && scanPos - spanStart <= 6000)
                        {
                            int nextEnd = text.IndexOfAny(ReferenceBreaks, scanPos);
                            int nextStop = nextEnd < 0 ? text.Length : nextEnd;
                            int s = scanPos;
                            while (s < nextStop && char.IsWhiteSpace(text[s])) s++;
                            int e = nextStop;
                            while (e > s && char.IsWhiteSpace(text[e - 1])) e--;

                            if (e > s)
                            {
                                int len = e - s;
                                if (len <= 160 && KeywordsLineRegex.IsMatch(text.Substring(s, len)))
                                {
                                    spanEnd = scanPos;
                                    foundBoundary = true;
                                    break;
                                }
                                if (len <= 80 && SectionBoundaryHeadingRegex.IsMatch(text.Substring(s, len)))
                                {
                                    spanEnd = scanPos;
                                    foundBoundary = true;
                                    break;
                                }
                            }
                            if (nextEnd < 0) break;
                            scanPos = nextEnd + 1;
                        }

                        if (foundBoundary && spanEnd > spanStart)
                        {
                            spans.Add((spanStart, spanEnd));
                            pos = spanEnd;
                            continue;
                        }
                    }
                }

                if (lineEnd < 0) break;
                pos = lineEnd + 1;
            }
            return spans;
        }
    }
}
