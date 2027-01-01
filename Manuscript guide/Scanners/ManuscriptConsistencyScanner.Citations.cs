using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using Manuscript_guide.Models;
using Manuscript_guide.Services;


namespace Manuscript_guide.Scanners
{
    public sealed partial class ManuscriptConsistencyScanner
    {
        private static readonly Regex AbstractBracketCiteRegex = new Regex(
            @"\[[1-9][0-9]?(?:[ \t]*[,，–—\-][ \t]*[1-9][0-9]?)*\]",
            RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex CitationBracketGroupRegex = new Regex(
            @"\[(?<body>[1-9][0-9]{0,2}(?:[ \t]*[,，–—\-][ \t]*[1-9][0-9]{0,2})+)\]",
            RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex NonCitationPrefixRegex = new Regex(
            @"(?:\b(?:eqs?\.?|equations?|figs?\.?|figures?|tables?|intervals?|ranges?|from|between|direction|axis|plane)|区间|晶向|晶面|[=∈])\s*$",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex BibEntryStartRegex = new Regex(
            @"^\s*(?:\[(?<n>[1-9][0-9]{0,3})\]|(?<n>[1-9][0-9]{0,3})[.．、\)）])\s+(?<body>.+)$",
            RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex BibEndHeadingRegex = new Regex(
            @"\A(?:supplementary|supplemental|supporting\s+information|appendix|acknowledg(?:e)?ments?|figure\s+(?:legends|captions)|tables?|figures?|补充材料|附录|致谢|图注)\b",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex BibDoiRegex = new Regex(
            @"10\.\d{4,9}/[^\s,;>\]）)。]+",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static readonly Regex BibYearRegex = new Regex(
            @"(?<!\d)(?:19|20)\d{2}(?!\d)",
            RegexOptions.CultureInvariant | RegexOptions.Compiled, DocumentScanContext.MatchTimeout);

        private static void CheckAbstractCitations(string text, Action<string, Marker, string> report)
        {
            var abstractSpans = ProtectedRangeService.FindAbstractSpans(text);
            if (abstractSpans.Count == 0) return;

            var token = DocumentScanContext.CurrentToken;
            foreach (var absSpan in abstractSpans)
            {
                foreach (var scanSpan in DocumentScanContext.GetScannableSpans(text))
                {
                    int start = Math.Max(absSpan.Start, scanSpan.Start);
                    int end = Math.Min(absSpan.End, scanSpan.End);
                    if (end <= start) continue;

                    for (var m = AbstractBracketCiteRegex.Match(text, start, end - start); m.Success; m = m.NextMatch())
                    {
                        token.ThrowIfCancellationRequested();
                        int preStart = Math.Max(start, m.Index - 20);
                        if (NonCitationPrefixRegex.IsMatch(text.Substring(preStart, m.Index - preStart))) continue;
                        report("abstract_citation_ban", new Marker { Start = m.Index, Length = m.Length },
                            $"摘要中出现文献引用角标 “{m.Value}”。多数期刊要求摘要独立成篇，不引用文献。");
                    }

                    for (var m = Labels.Match(text, start, end - start); m.Success; m = m.NextMatch())
                    {
                        token.ThrowIfCancellationRequested();
                        report("abstract_citation_ban", new Marker { Start = m.Index, Length = m.Length },
                            $"摘要中出现图表引用 “{m.Value}”。多数期刊要求摘要独立成篇，不引用正文图表。");
                    }
                }
            }
        }

        private static string FormatCompressedCitations(List<int> sortedDistinct)
        {
            var parts = new List<string>();
            int i = 0;
            while (i < sortedDistinct.Count)
            {
                int start = sortedDistinct[i];
                int end = start;
                while (i + 1 < sortedDistinct.Count && sortedDistinct[i + 1] == end + 1)
                {
                    i++;
                    end = sortedDistinct[i];
                }
                if (end - start >= 2) parts.Add($"{start}–{end}");
                else if (end == start + 1) { parts.Add(start.ToString(CultureInfo.InvariantCulture)); parts.Add(end.ToString(CultureInfo.InvariantCulture)); }
                else parts.Add(start.ToString(CultureInfo.InvariantCulture));
                i++;
            }
            return "[" + string.Join(", ", parts) + "]";
        }

        private static void CheckCitationBracketFormat(string text, Action<string, Marker, string> report)
        {
            var token = DocumentScanContext.CurrentToken;
            foreach (var span in DocumentScanContext.GetScannableSpans(text))
            {
                int start = Math.Max(0, span.Start);
                int end = Math.Min(text.Length, span.End);
                if (end - start < 5) continue;

                for (var m = CitationBracketGroupRegex.Match(text, start, end - start); m.Success; m = m.NextMatch())
                {
                    token.ThrowIfCancellationRequested();
                    int preStart = Math.Max(start, m.Index - 20);
                    if (NonCitationPrefixRegex.IsMatch(text.Substring(preStart, m.Index - preStart))) continue;

                    string body = m.Groups["body"].Value;
                    string[] rawTokens = body.Split(',', '，');
                    var expanded = new List<int>();
                    bool valid = true;
                    bool outOfOrder = false;
                    bool uncompressedRun = false;
                    int prev = 0;
                    int singletonRun = 0;
                    int prevSingleton = -1;

                    foreach (string rawTok in rawTokens)
                    {
                        string tok = rawTok.Trim();
                        int dashIdx = tok.IndexOfAny(new[] { '–', '—', '-' });
                        if (dashIdx > 0)
                        {
                            singletonRun = 0;
                            prevSingleton = -1;
                            if (!int.TryParse(tok.Substring(0, dashIdx).Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int a) ||
                                !int.TryParse(tok.Substring(dashIdx + 1).Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out int b) ||
                                b < a || b - a > 50)
                            {
                                valid = false;
                                break;
                            }
                            if (a <= prev) outOfOrder = true;
                            for (int n = a; n <= b; n++) expanded.Add(n);
                            prev = b;
                        }
                        else
                        {
                            if (!int.TryParse(tok, NumberStyles.None, CultureInfo.InvariantCulture, out int n))
                            {
                                valid = false;
                                break;
                            }
                            if (n <= prev) outOfOrder = true;
                            if (prevSingleton >= 0 && n == prevSingleton + 1)
                            {
                                singletonRun++;
                                if (singletonRun >= 3) uncompressedRun = true;
                            }
                            else
                            {
                                singletonRun = 1;
                            }
                            prevSingleton = n;
                            expanded.Add(n);
                            prev = n;
                        }
                    }

                    if (!valid || (!outOfOrder && !uncompressedRun)) continue;
                    var sortedDistinct = expanded.Distinct().OrderBy(x => x).ToList();
                    string suggestion = FormatCompressedCitations(sortedDistinct);
                    string reason = outOfOrder
                        ? $"文献角标 “{m.Value}” 存在乱序或重复编号，建议整理为 “{suggestion}”。"
                        : $"连续文献角标 “{m.Value}” 未压缩为范围，建议合并为 “{suggestion}”。";
                    report("citation_bracket_format", new Marker { Start = m.Index, Length = m.Length }, reason);
                }
            }
        }

        internal sealed class DuplicateBibInfo
        {
            public int FirstNum;
            public int DupNum;
            public int DupLineStart;
            public int DupLineLen;
            public string DupSnippet;
            public bool SameDoi;
        }

        internal static List<DuplicateBibInfo> FindDuplicateBibliographyEntries(string fullText, System.Threading.CancellationToken token)
        {
            var results = new List<DuplicateBibInfo>();
            if (string.IsNullOrEmpty(fullText)) return results;
            var refSection = ProtectedRangeService.FindReferencesSectionInText(fullText, 0, token);
            if (refSection == null) return results;

            var byDoi = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var byTitle = new Dictionary<string, (int Num, string Year)>(StringComparer.Ordinal);

            int pos = refSection.Start;
            bool skippedHeading = false;
            while (pos < fullText.Length)
            {
                token.ThrowIfCancellationRequested();
                int lineEnd = fullText.IndexOfAny(LineEnds, pos);
                int stop = lineEnd < 0 ? fullText.Length : lineEnd;
                string line = fullText.Substring(pos, stop - pos);
                string trimmed = line.Trim();

                if (trimmed.Length > 0)
                {
                    if (!skippedHeading)
                    {
                        skippedHeading = true;
                    }
                    else if (trimmed.Length <= 80 && BibEndHeadingRegex.IsMatch(trimmed))
                    {
                        break;
                    }
                    else
                    {
                        var m = BibEntryStartRegex.Match(line);
                        if (m.Success && int.TryParse(m.Groups["n"].Value, NumberStyles.None, CultureInfo.InvariantCulture, out int entryNum))
                        {
                            string body = m.Groups["body"].Value.Trim();
                            var doiMatch = BibDoiRegex.Match(body);
                            string doi = doiMatch.Success ? doiMatch.Value.TrimEnd('.', ',', ';', ')', '）').ToLowerInvariant() : null;
                            if (doi != null)
                            {
                                if (byDoi.TryGetValue(doi, out int firstDoiNum) && firstDoiNum != entryNum)
                                {
                                    results.Add(new DuplicateBibInfo
                                    {
                                        FirstNum = firstDoiNum,
                                        DupNum = entryNum,
                                        DupLineStart = pos,
                                        DupLineLen = Math.Min(trimmed.Length, 80),
                                        DupSnippet = trimmed.Length > 80 ? trimmed.Substring(0, 80) + "…" : trimmed,
                                        SameDoi = true
                                    });
                                }
                                else byDoi[doi] = entryNum;
                            }
                            else
                            {
                                string cleaned = Regex.Replace(body, @"https?://\S+", " ", RegexOptions.IgnoreCase);
                                string bestSeg = cleaned;
                                foreach (string seg in cleaned.Split('.'))
                                {
                                    int letters = seg.Count(IsLatin);
                                    if (letters >= 25 && letters > bestSeg.Count(IsLatin) * 0.4 && seg.Length >= 30)
                                    {
                                        if (seg.Length > bestSeg.Length || bestSeg == cleaned) bestSeg = seg;
                                    }
                                }
                                string key = new string(bestSeg.Where(c => char.IsLetter(c)).Select(char.ToLowerInvariant).ToArray());
                                int minLen = key.Any(c => c >= '\u4e00' && c <= '\u9fff') ? 12 : 30;
                                if (key.Length >= minLen)
                                {
                                    var yearMatch = BibYearRegex.Match(body);
                                    string year = yearMatch.Success ? yearMatch.Value : "";
                                    if (byTitle.TryGetValue(key, out var existing) && existing.Num != entryNum &&
                                        (string.IsNullOrEmpty(year) || string.IsNullOrEmpty(existing.Year) || year == existing.Year))
                                    {
                                        results.Add(new DuplicateBibInfo
                                        {
                                            FirstNum = existing.Num,
                                            DupNum = entryNum,
                                            DupLineStart = pos,
                                            DupLineLen = Math.Min(trimmed.Length, 80),
                                            DupSnippet = trimmed.Length > 80 ? trimmed.Substring(0, 80) + "…" : trimmed,
                                            SameDoi = false
                                        });
                                    }
                                    else if (!byTitle.ContainsKey(key))
                                    {
                                        byTitle[key] = (entryNum, year);
                                    }
                                }
                            }
                        }
                    }
                }

                if (lineEnd < 0) break;
                pos = lineEnd + 1;
            }
            return results;
        }

        private static void CheckDuplicateBibliography(string text, DocumentSnapshot snapshot, Action<string, Marker, string> report)
        {
            var token = DocumentScanContext.CurrentToken;
            string source = snapshot != null && !string.IsNullOrEmpty(snapshot.SourceText) ? snapshot.SourceText : text;
            var dups = FindDuplicateBibliographyEntries(source, token);
            if (dups.Count == 0) return;

            var scannable = DocumentScanContext.GetScannableSpans(text);
            foreach (var dup in dups)
            {
                token.ThrowIfCancellationRequested();
                string reason = dup.SameDoi
                    ? $"参考文献 [{dup.FirstNum}] 与 [{dup.DupNum}] 具有相同 DOI，疑似重复收录同一篇文献。"
                    : $"参考文献 [{dup.FirstNum}] 与 [{dup.DupNum}] 题名/内容高度重合，疑似重复收录同一篇文献。";

                bool anchored = false;
                if (dup.DupLineStart + dup.DupLineLen <= text.Length)
                {
                    foreach (var sp in scannable)
                    {
                        if (dup.DupLineStart >= sp.Start && dup.DupLineStart + dup.DupLineLen <= sp.End)
                        {
                            report("duplicate_bibliography_entry", new Marker { Start = dup.DupLineStart, Length = dup.DupLineLen }, reason);
                            anchored = true;
                            break;
                        }
                    }
                }
                if (anchored) continue;

                // When References is protected, anchor the warning to the body citation of the duplicate number.
                var citeRx = new Regex($@"\[(?:[^\]]*,\s*)?{dup.DupNum}(?:\s*,[^\]]*)?\]", RegexOptions.CultureInvariant, DocumentScanContext.MatchTimeout);
                foreach (var sp in scannable)
                {
                    var m = citeRx.Match(text, Math.Max(0, sp.Start), Math.Max(0, Math.Min(text.Length, sp.End) - Math.Max(0, sp.Start)));
                    if (m.Success)
                    {
                        report("duplicate_bibliography_entry", new Marker { Start = m.Index, Length = m.Length }, reason);
                        break;
                    }
                }
            }
        }
    }
}
