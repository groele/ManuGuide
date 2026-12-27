using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    // A deliberately limited offline join. The transient key and source offsets
    // belong to a single run. Only counts and coverage notes reach the HTML.
    internal static class SubmissionAuthorYear
    {
        private const int TextLimit = 2000000, ParagraphLimit = 50000, LineLimit = 16384;
        private const int CitationLimit = 20000, EntryLimit = 10000, GroupLimit = 512;
        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\a', '\u2028', '\u2029' };
        private static readonly char[] Open = { '(', '（' }, Close = { ')', '）' };
        private static readonly char[] Separators = { ';', '；' };
        private static readonly char[] FieldMarks = { '\u0013', '\u0014', '\u0015' };
        private const string Latin = @"(?:(?:de|van|von|da|del)\s+(?:(?:der|den|la)\s+)?)?[\p{Lu}\p{Lt}][\p{L}\p{M}'’\--[\u3400-\u9fff]]{1,59}";
        private const string Han = @"[\u3400-\u9fff]{2,4}?";
        // Match the entire list so a narrative citation cannot silently use the
        // last author as its lookup key. Keep the comma list bounded.
        private const string LatinAuthors = @"(?<name>" + Latin + @")(?:\s+(?i:et\s+al)\.?|\s*等人?|" +
            @"(?:\s*[,，]\s*" + Latin + @"){0,5}(?:\s*[,，]\s*|\s+)(?:&|and)\s+" + Latin + @")?";
        private const string HanAuthors = @"(?<name>" + Han + @")(?:等人?|(?:[和与、]" + Han + @"){1,5})?";
        private const string Authors = @"(?:" + LatinAuthors + "|" + HanAuthors + ")";
        private const string Date = @"(?<year>(?:18|19|20|21)[0-9]{2}[a-zA-Z]?)";
        private const string Dates = Date + @"(?:\s*[,，]\s*(?:" + Date + @"|(?<year>[a-zA-Z])))*";
        private const string Month = @"(?i:Jan(?:uary)?|Feb(?:ruary)?|Mar(?:ch)?|Apr(?:il)?|May|Jun(?:e)?|" +
            @"Jul(?:y)?|Aug(?:ust)?|Sep(?:t(?:ember)?)?|Oct(?:ober)?|Nov(?:ember)?|Dec(?:ember)?)\.?";
        private static Regex Pattern(string source, bool ignore = false) => new Regex(source,
            RegexOptions.Compiled | RegexOptions.CultureInvariant |
            (ignore ? RegexOptions.IgnoreCase : RegexOptions.None), TimeSpan.FromMilliseconds(120));
        private static readonly Regex Heading = Pattern(
            @"^(?:[0-9]{1,3}[.．、)）]?\s*)?(?:references?|reference list|bibliography|literature cited|works cited|references and notes|references cited|参考文献|参考资料|引用文献|参考文献（references）|references \(参考文献\))\s*[:：]?$", true);
        private static readonly Regex Supplement = Pattern(
            @"^(?:(?:[0-9]{1,3}[.．、)）]?\s*)?(?:appendi(?:x|ces)|supplement(?:ary|al)?(?: (?:information|materials?|references|figures|tables|notes?|methods|appendix))?|supporting information|附录|补充(?:资料|材料|信息|参考文献|文献)))(?:\s*[a-z0-9一二三四五六七八九十]{1,3})?(?:\s*[:：.、–—\-].*)?$", true);
        private static readonly Regex End = Pattern(
            @"^(?:acknowledg(?:e)?ments|funding|data availability(?: statement)?|author contributions|conflicts? of interest|competing interests|figures?|tables?|figure (?:captions|legends)|notes|致谢|资助信息|作者贡献|利益冲突|图注|图表说明)\s*[:：]?$", true);
        private static readonly Regex Field = Pattern(@"CSL_(?:CITATION|BIBLIOGRAPHY)|(?<![\p{L}\p{Nd}])ADDIN\s", true);
        private static readonly Regex MaybeDate = Pattern(@"(?:18|19|20|21)[0-9]{2}|\bn\.\s*d\.|\bin press\b|待刊|无日期", true);
        private static readonly Regex InParentheses = Pattern(@"^(?:(?i:e\.g\.,?|see(?: also)?|cf\.)\s+|参见|另见|例如)?" +
            Authors + @"(?:\s*[,，]\s*|\s+)" + Dates + @"(?:\s*[,，]\s*pp?\.\s*[0-9]+(?:[–\-][0-9]+)?)?$");
        private static readonly Regex Years = Pattern(@"^" + Dates + @"$");
        private static readonly Regex Narrative = Pattern(
            @"(?:(?<![\p{L}\p{M}\p{Nd}_-[\u3400-\u9fff]])" + LatinAuthors +
            @"|(?:(?:根据|参见|另见|例如|据|如|由|见)\s*|(?<![\p{L}\p{M}\p{Nd}_]))" + HanAuthors + @")\s*$");
        private static readonly Regex Measurement = Pattern(
            @"^(?:18|19|20|21)[0-9]{2}(?:\.[0-9]+)?\s*(?:nm|[μµu]m|mm|cm|m|[mkMGT]?Hz|[mkM]?eV|K|[mk]?g|°C|[mkM]?W|[mkM]?Pa|cm[−\-]1|cm⁻¹)$");
        private static readonly Regex EntryName = Pattern(@"^(?<name>" + Latin + "|" + Han + @")(?=[\s,.，、．（(]|等)");
        private static readonly Regex EntryDate = Pattern(@"(?:[（(]\s*" + Date +
            @"(?:,\s*" + Month + @"(?:\s+(?:0?[1-9]|[12]\d|3[01]))?)?\s*[)）]|(?<=[\s,，.．])" +
            Date + @"(?=[.,，．:：。]|\s|$))");
        private static readonly Regex NonName = Pattern(
            @"^(?:fig(?:ure)?s?|tables?|appendix|section|chapter|year|model|version|copyright|source|updated|accessed|retrieved|doi|url|https?|图表|表格|版本|年份)$", true);
        private static readonly Regex Numeric = Pattern(@"[\[［【]\s*[0-9]{1,4}(?:\s*[,，、\-–]\s*[0-9]{1,4})*\s*[\]］】]");

        private sealed class Hit
        {
            internal int Start, End, Count;
            internal string Family;
        }

        private sealed class Audit
        {
            internal readonly Dictionary<string, Hit> Citations = new Dictionary<string, Hit>(StringComparer.OrdinalIgnoreCase);
            internal readonly Dictionary<string, Hit> Entries = new Dictionary<string, Hit>(StringComparer.OrdinalIgnoreCase);
            internal readonly Dictionary<string, int> Forms = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            internal int CitationCount, EntryCount;
            internal bool Partial, PartialEntries, Mixed;

            internal void Record(bool citation, string name, string date, int start, int end)
            {
                string family = name.Replace('’', '\'') + "\t" + date.Substring(0, 4);
                string key = date.Length == 4 ? family : family + date[4];
                Forms.TryGetValue(family, out int forms);
                Forms[family] = forms | (date.Length == 4 ? 1 : 2);
                var index = citation ? Citations : Entries;
                if (!index.TryGetValue(key, out var hit))
                    index.Add(key, hit = new Hit { Start = start, End = end, Family = family });
                hit.Count++;
                if (citation) CitationCount++; else EntryCount++;
            }
        }

        internal static List<SubmissionCheck> Inspect(string text, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (text == null || text.Length > TextLimit) return Unknown("没有可见正文或正文超出 200 万字符的核对范围。");
            try { return Read(text, token); }
            catch (RegexMatchTimeoutException) { return Unknown("部分文字结构过于复杂，未完成核验。"); }
        }

        private static List<SubmissionCheck> Read(string text, CancellationToken token)
        {
            var audit = new Audit();
            int first = -1, end = text.Length, count = 0;
            for (int at = 0; at < text.Length;)
            {
                token.ThrowIfCancellationRequested();
                int stop = text.IndexOfAny(Breaks, at);
                if (stop < 0) stop = text.Length;
                int start = at;
                at = stop + 1;
                if (++count > ParagraphLimit || stop - start > LineLimit)
                    return Unknown("超过 5 万段或单段超过 16384 个字符，未推断缺引。");
                while (start < stop && char.IsWhiteSpace(text[start])) start++;
                while (stop > start && char.IsWhiteSpace(text[stop - 1])) stop--;
                if (stop == start) continue;
                string line = text.Substring(start, stop - start);
                if (line.IndexOfAny(FieldMarks) >= 0 || Field.IsMatch(line))
                    return Unknown("检测到域码，无法区分正文与文献管理器数据。请先显示域结果。");
                if (line.Length <= 96)
                {
                    if (Heading.IsMatch(line))
                    {
                        if (first >= 0) return Unknown("存在多个参考文献标题，请检查目录或分章文献表。");
                        first = Math.Min(text.Length, at);
                        continue;
                    }
                    if (Supplement.IsMatch(line) || (first >= 0 && End.IsMatch(line)))
                    {
                        end = start;
                        break;
                    }
                }
                if (first < 0)
                {
                    ReadCitations(line, start, audit);
                    if (audit.CitationCount > CitationLimit) return Unknown("超过 2 万处作者年份候选，未推断缺引。");
                }
                else
                {
                    if (char.IsDigit(line[0]) || "[［【(（".IndexOf(line[0]) >= 0)
                        return Unknown("文末条目疑似带编号或以年份开头，请检查引文模式和条目边界。");
                    if (!ReadEntry(line, start, stop, audit)) audit.PartialEntries = true;
                    if (audit.EntryCount > EntryLimit) return Unknown("超过 1 万条文献，未推断缺引。");
                }
            }
            if (first < 0) return Unknown("未在附录或补充材料之前找到独立的参考文献标题。");
            if (audit.EntryCount == 0) return Unknown("未识别到可配对的文末条目，请核对首作者和出版年格式。");
            token.ThrowIfCancellationRequested();
            var result = Compare(text, audit);
            // Let the established DOI recognizer identify its own entry boundaries.
            var doi = audit.PartialEntries ? null : SubmissionDoi.Create(text, first, end);
            if (doi != null)
            {
                for (int at = first; at < end;)
                {
                    token.ThrowIfCancellationRequested();
                    int stop = text.IndexOfAny(Breaks, at, end - at);
                    if (stop < 0) stop = end;
                    int start = at;
                    while (start < stop && char.IsWhiteSpace(text[start])) start++;
                    if (start < stop) doi.Read(text, start, stop, 0);
                    at = stop + 1;
                }
                var row = doi.Result(text, EntryTarget);
                if (row != null) result.Add(row);
            }
            return result;
        }

        private static bool ReadEntry(string line, int start, int stop, Audit audit)
        {
            // Require an author at the start, a nearby year and title text after
            // it. A publication year found only in a DOI or URL is not evidence.
            var author = EntryName.Match(line);
            if (!author.Success || NonName.IsMatch(author.Groups["name"].Value)) return false;
            var date = EntryDate.Match(line, author.Length, Math.Min(256, line.Length - author.Length));
            if (!date.Success || date.Index + date.Length >= line.Length - 1 ||
                date.Groups["year"].Index + 4 > 200) return false;
            for (int i = author.Length; i < date.Index; i++)
            {
                char c = line[i];
                if (char.IsDigit(c) || c == '/' || c == ':' || c == '：' || c == '[' || c == '。') return false;
            }
            audit.Record(false, author.Groups["name"].Value, date.Groups["year"].Value, start, stop);
            return true;
        }

        private static void ReadCitations(string line, int offset, Audit audit)
        {
            if (line.IndexOf('[') >= 0 || line.IndexOf('［') >= 0 || line.IndexOf('【') >= 0)
                audit.Mixed |= Numeric.IsMatch(line);
            for (int cursor = 0; cursor < line.Length && audit.CitationCount <= CitationLimit;)
            {
                int left = line.IndexOfAny(Open, cursor);
                if (left < 0) return;
                int right = line.IndexOfAny(Close, left + 1);
                if (right < 0)
                {
                    if (MaybeDate.IsMatch(line, left)) audit.Partial = true;
                    return;
                }
                cursor = right + 1;
                int size = right - left - 1;
                if (size <= GroupLimit && line.IndexOfAny(Open, left + 1, size) >= 0)
                {
                    // A balanced formula such as (Zn(OH)2) says nothing about
                    // citation coverage. A nested date still requires review.
                    int depth = 1, at = left + 1;
                    while (at < line.Length && at - left <= GroupLimit + 1 && depth > 0)
                    {
                        char c = line[at++];
                        if (c == '(' || c == '（') depth++;
                        else if (c == ')' || c == '）') depth--;
                    }
                    if (depth != 0 || MaybeDate.Match(line, left, at - left).Success) audit.Partial = true;
                    if (depth == 0) cursor = at;
                    continue;
                }
                if (size > GroupLimit || (line[left] == '(') != (line[right] == ')'))
                {
                    audit.Partial = true;
                    continue;
                }
                if (size < 2) continue;
                if (TrySimpleCitation(line, left, right, offset, audit)) continue;
                string body = line.Substring(left + 1, size).Trim();
                if (!MaybeDate.IsMatch(body)) continue;
                if (char.IsDigit(body[0]) && Measurement.IsMatch(body)) continue;
                var years = Years.Match(body);
                if (years.Success)
                {
                    int start = Math.Max(0, left - 160);
                    var name = Narrative.Match(line.Substring(start, left - start));
                    if (!name.Success || NonName.IsMatch(name.Groups["name"].Value) ||
                        (start > 0 && name.Index == 0))
                    {
                        audit.Partial = true;
                        continue;
                    }
                    RecordDates(audit, name.Groups["name"].Value, years, offset + start + name.Index, offset + right + 1);
                    continue;
                }
                foreach (string part in body.Split(Separators))
                {
                    var item = InParentheses.Match(part.Trim());
                    if (!item.Success || NonName.IsMatch(item.Groups["name"].Value))
                    {
                        audit.Partial = true;
                        continue;
                    }
                    RecordDates(audit, item.Groups["name"].Value, item, offset + left, offset + right + 1);
                }
            }
        }

        // Accept only the plain ASCII subset of InParentheses. The general parser
        // handles all punctuation variants, grouped dates and compound names.
        private static bool TrySimpleCitation(string line, int left, int right, int offset, Audit audit)
        {
            int start = left + 1, year = right - 4, comma = year - 2;
            if (comma - start < 2 || comma - start > 60 || line[comma] != ',' || line[comma + 1] != ' ' ||
                line[start] < 'A' || line[start] > 'Z') return false;
            for (int i = start + 1; i < comma; i++)
                if (line[i] < 'a' || line[i] > 'z') return false;
            for (int i = year; i < right; i++)
                if (line[i] < '0' || line[i] > '9') return false;
            int century = (line[year] - '0') * 10 + (line[year + 1] - '0');
            if (century < 18 || century > 21) return false;
            string name = line.Substring(start, comma - start);
            if (NonName.IsMatch(name)) audit.Partial = true;
            else audit.Record(true, name, line.Substring(year, 4), offset + left, offset + right + 1);
            return true;
        }

        private static void RecordDates(Audit audit, string name, Match match, int start, int end)
        {
            var dates = match.Groups["year"].Captures;
            // Validate the whole group before recording any keys. A suffix may
            // follow "2020a", never a bare "2020".
            for (int i = 1; i < dates.Count; ++i)
                if (dates[i].Length == 1 && dates[i - 1].Length == 4) { audit.Partial = true; return; }
            string prior = null;
            foreach (Capture capture in dates)
            {
                string year = capture.Value;
                if (year.Length == 1) year = prior.Substring(0, 4) + year;
                audit.Record(true, name, year, start, end);
                prior = year;
            }
        }

        private static List<SubmissionCheck> Compare(string text, Audit audit)
        {
            int matched = 0, missing = 0, unused = 0;
            Hit absent = null, uncited = null, example = null;
            var ambiguous = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (var pair in audit.Entries)
            {
                var entry = pair.Value;
                if (entry.Count > 1 || audit.Forms[entry.Family] == 3)
                {
                    ambiguous.Add(entry.Family);
                    if (example == null) example = entry;
                }
                else if (audit.Citations.ContainsKey(pair.Key)) matched++;
                else { unused++; if (uncited == null) uncited = entry; }
            }
            foreach (var pair in audit.Citations)
            {
                if (audit.Entries.ContainsKey(pair.Key) || ambiguous.Contains(pair.Value.Family)) continue;
                missing++;
                if (absent == null) absent = pair.Value;
            }
            var rows = new List<SubmissionCheck>
            {
                new SubmissionCheck(SubmissionLevel.Info, "作者与年份配对",
                    $"识别正文引文 {audit.CitationCount} 处、文末条目 {audit.EntryCount} 条。可按首作者和年份唯一配对 {matched} 组。", ruleId: "author-year.matches")
            };
            if (ambiguous.Count > 0)
                rows.Add(new SubmissionCheck(SubmissionLevel.Review, "同姓同年或年份后缀不明确",
                    $"有 {ambiguous.Count} 组无法区分，请核对首作者、年份后缀及实际篇名。", Target(text, example), ruleId: "author-year.ambiguous"));
            bool limited = audit.PartialEntries || audit.Partial || audit.Mixed || audit.CitationCount == 0;
            if (!limited && missing > 0)
                rows.Add(new SubmissionCheck(SubmissionLevel.Review, "正文引文未匹配文末条目",
                    $"有 {missing} 组未配对，请检查作者拼写、年份及文献表。", Target(text, absent), ruleId: "author-year.missing"));
            if (!limited && matched > 0 && unused > 0)
                rows.Add(new SubmissionCheck(SubmissionLevel.Review, "文末条目未见正文作者年份引用",
                    $"有 {unused} 条未在可识别的正文引文中找到，请核对是否漏引。", Target(text, uncited), ruleId: "author-year.uncited"));
            string warning = audit.PartialEntries ? "部分文末条目格式不明，未推断缺引，也未比对 DOI。" :
                audit.Partial ? "部分正文引文格式不明，未推断缺引。" :
                audit.Mixed ? "正文含疑似编号引用，未推断缺引。" :
                audit.CitationCount == 0 ? "未识别到可用的正文作者年份引用。" :
                matched == 0 ? "未取得唯一配对，请核对引文模式。" : "";
            rows.Add(new SubmissionCheck(warning.Length > 0 ? SubmissionLevel.Unknown : SubmissionLevel.Info,
                "作者年份核验范围", warning + "仅核对可识别的首作者、年份及后缀，中文按首作者署名。不能确认题录真伪或引文内容。", ruleId: "author-year.scope"));
            return rows;
        }

        private static List<SubmissionCheck> Unknown(string detail) => new List<SubmissionCheck>
        {
            new SubmissionCheck(SubmissionLevel.Unknown, "作者年份核验范围", detail, ruleId: "author-year.scope")
        };

        private static string EntryTarget(string text, int at)
        {
            int end = text.IndexOfAny(Breaks, at);
            return Target(text, new Hit { Start = at, End = end < 0 ? text.Length : end });
        }

        private static string Target(string text, Hit hit)
        {
            if (hit == null) return null;
            string part = text.Substring(hit.Start, Math.Min(hit.End - hit.Start, 96)).TrimEnd();
            if (part.Length < 4) return null;
            foreach (char c in part)
                if (char.IsControl(c) || char.IsSurrogate(c)) return null;
            return text.IndexOf(part, StringComparison.Ordinal) == hit.Start &&
                text.IndexOf(part, hit.Start + 1, StringComparison.Ordinal) < 0 ? part : null;
        }
    }
}
