using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    internal static class SubmissionBlind
    {
        private static readonly char[] FieldMarkers = { '\u0013', '\u0014', '\u0015' };
        internal const string EmailTitle = "邮箱线索";
        internal const string OrcidTitle = "ORCID 线索";
        internal const string AffiliationTitle = "作者与单位线索";
        private static class BlindPatterns
        {
            internal static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\u2028', '\u2029' };
            private static Regex Pattern(string pattern) => new Regex(pattern,
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100));

            internal static readonly Regex References = Pattern(
                @"^(?:(?:[0-9.]{1,10}|[IVX一二三四五六七八九十]{1,8})[、.．)）]?\s*)?" +
                @"(?:references?(?:\s+list|\s+cited|\s+and\s+notes)?|bibliography|works\s+cited|literature\s+cited|" +
                @"参考文献|参考资料|引用文献|参考文献\s*[(（]references[)）]|references\s*[(（]参考文献[)）])\s*[:：]?$");
            internal static readonly Regex Body = Pattern(
                @"^(?:abstract|introduction|key\s*words|摘要|关键词|引言)(?:\s|[:：]|$)");
            internal static readonly Regex Email = Pattern(
                @"(?<![a-z0-9._%+-])[a-z0-9._%+-]{1,64}@(?:[a-z0-9][a-z0-9-]{0,62}\.){1,8}[a-z]{2,24}(?![a-z0-9_-])");
            internal static readonly Regex Orcid = Pattern(
                @"(?:(?<![a-z0-9_])ORCID(?:\s*iD)?\s*[:：]?\s*|orcid\.org/)[0-9]{4}-[0-9]{4}-[0-9]{4}-[0-9]{3}[0-9X](?![a-z0-9])");
            internal static readonly Regex Label = Pattern(
                @"^(?:corresponding authors?|authors?|author names?|(?:author )?affiliations?|作者(?:姓名|单位|信息)?|通[讯信]作者|工作单位)\s*[:：]\s*");
            internal static readonly Regex Omitted = Pattern(
                @"^[\[\(（【]?\s*(?:anonymous|anonymi[sz]ed|redacted|blinded|withheld|removed|omitted|hidden|n/a|匿名|已隐去|已删除|已隐藏|隐去|盲审|双盲)\s*[\]\)）】]?\s*[.。]?$");
            internal static readonly Regex Institution = Pattern(
                @"^[0-9¹²³⁴⁵*†,.\s]{0,12}(?:(?:department|school|faculty|laboratory|college) of [^.!?]{1,160},\s*[^.?!]{0,100}\b(?:university|institute|college|hospital)\b|" +
                @"[\u3400-\u9fff]{2,24}大学[\u3400-\u9fff]{1,28}(?:学院|学系|研究院|实验室)(?:[，,、\s]|$))");
        }

        // Only the caller's background report builder invokes this method.
        // No input fragments, offsets, identifiers or exceptions become report data.
        internal static List<SubmissionCheck> InspectBlindText(string text, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var rows = new List<SubmissionCheck>();
            const int budget = 2000000, maxParagraph = 16384;
            bool mail = false, orcid = false, author = false, front = true, partial = false;
            int count = 0, cursor = 0, end = Math.Min(text?.Length ?? 0, budget);
            try
            {
                while (cursor < end)
                {
                    if ((count & 127) == 0) token.ThrowIfCancellationRequested();
                    int start = cursor;
                    int stop = text.IndexOfAny(BlindPatterns.Breaks, start, end - start);
                    if (stop < 0)
                    {
                        if (end < text.Length) break;
                        stop = end;
                    }
                    cursor = stop + 1;
                    if (stop - start > maxParagraph) { partial = true; continue; }
                    while (start < stop && char.IsWhiteSpace(text[start])) ++start;
                    while (stop > start && char.IsWhiteSpace(text[stop - 1])) --stop;
                    if (start == stop) continue;
                    if (text.IndexOfAny(FieldMarkers, start, stop - start) >= 0) { partial = true; continue; }
                    int length = stop - start;
                    char initial = text[start];
                    bool heading = length <= 100 && "rRbBwWlL参引.0123456789iIvVxX一二三四五六七八九十".IndexOf(initial) >= 0;
                    if (heading && (initial == 'R' || initial == 'r'))
                        heading = length > 2 && (text[start + 2] == 'f' || text[start + 2] == 'F');
                    bool labelCandidate = !author && "aAcC作通工".IndexOf(initial) >= 0;
                    bool mailCandidate = !mail && text.IndexOf('@', start, length) >= 0;
                    bool orcidCandidate = !orcid && length >= 24 && text.IndexOf('-', start, length) >= 0 &&
                        text.IndexOf("orcid", start, length, StringComparison.OrdinalIgnoreCase) >= 0;
                    // Most body paragraphs contain no signal. Skip both the
                    // substring allocation and the regexes on those paragraphs.
                    if (!front && !heading && !labelCandidate && !mailCandidate && !orcidCandidate)
                    {
                        if (++count > 50000) { partial = true; break; }
                        continue;
                    }
                    string line = text.Substring(start, length);
                    if (heading && BlindPatterns.References.IsMatch(line))
                    {
                        end = 0;
                        break;
                    }
                    if (++count > 50000) { partial = true; break; }
                    if (front && (count > 30 || BlindPatterns.Body.IsMatch(line))) front = false;
                    if (mailCandidate) mail = BlindPatterns.Email.IsMatch(line);
                    if (orcidCandidate) orcid = BlindPatterns.Orcid.IsMatch(line);
                    if (labelCandidate)
                    {
                        var label = BlindPatterns.Label.Match(line);
                        if (label.Success && line.Length > label.Length)
                            author = !BlindPatterns.Omitted.IsMatch(line.Substring(label.Length));
                    }
                    if (!author && front && length <= 400) author = BlindPatterns.Institution.IsMatch(line);
                }
                if (end != 0 && cursor < text.Length) partial = true;
            }
            catch (RegexMatchTimeoutException) { partial = true; }

            if (mail) rows.Add(new SubmissionCheck(SubmissionLevel.Attention, EmailTitle,
                "检出邮箱格式。请在 Word 中搜索 @，核对作者联系方式。", ruleId: "blind.email"));
            if (orcid) rows.Add(new SubmissionCheck(SubmissionLevel.Attention, OrcidTitle,
                "检出带标签或网址的 ORCID 标识。请搜索 ORCID 并核对投稿副本。", ruleId: "blind.orcid"));
            if (author) rows.Add(new SubmissionCheck(SubmissionLevel.Review, AffiliationTitle,
                "发现作者或单位信息行。请核对题名页与正文，按期刊要求另交作者信息。", ruleId: "blind.affiliation"));
            if (count == 0 || partial)
                rows.Add(new SubmissionCheck(SubmissionLevel.Unknown, "双盲正文范围",
                    "可核对的正文为空或检查不完整。请人工核对联系方式、署名与单位。", ruleId: "blind.scope"));
            else if (!mail && !orcid && !author)
                rows.Add(new SubmissionCheck(SubmissionLevel.Info, "双盲正文范围",
                    "未检出常见邮箱、带标签的 ORCID 或明确署名行。仍需人工检查身份线索。", ruleId: "blind.clear"));
            rows.Add(new SubmissionCheck(SubmissionLevel.Info, "双盲核验边界",
                "仅检查可见正文，遇到可识别的文献标题即停止。请另查姓名、自引、致谢、文件名、页眉页脚、脚注、图片和附件。", ruleId: "blind.boundary"));
            return rows;
        }

    }
}
