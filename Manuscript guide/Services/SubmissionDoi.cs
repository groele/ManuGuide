using System;
using System.Collections.Generic;

namespace Manuscript_guide.Services
{
    // Identifiers and manuscript fragments stay in memory. Only counts and
    // explicit bibliography numbers belong in the exported title and detail.
    internal sealed class SubmissionDoi
    {
        private const int MaxLength = 256, MaxTokens = 20000;
        private sealed class Entry
        {
            internal int At, Number, Distinct;
        }
        private sealed class Seen
        {
            internal Entry First, Second, Last;
        }

        private readonly Dictionary<string, Seen> seen = new Dictionary<string, Seen>(StringComparer.OrdinalIgnoreCase);
        private Entry current;
        private int tokens, duplicates;
        private Seen example;
        private bool uncertain, skipped;

        // A bare "10." is normally just the tenth entry in a numbered list.
        internal static SubmissionDoi Create(string s, int start, int end)
        {
            while (start < end)
            {
                int at = s.IndexOf("10.", start, end - start, StringComparison.Ordinal);
                if (at < 0 || end - at < 8) break;
                if (Digit(s[at + 3]) && Digit(s[at + 4]) && Digit(s[at + 5]) && Digit(s[at + 6]))
                    return new SubmissionDoi();
                start = at + 3;
            }
            return null;
        }

        internal void SkipField() { current = null; skipped = true; }

        // Only a DOI-only continuation can safely be exempted from the mixed
        // numbering warning. A free-form continuation might be another entry.
        internal bool Read(string s, int start, int end, int number)
        {
            if (tokens > MaxTokens) return false;
            int at = s.IndexOf("10.", start, end - start, StringComparison.Ordinal);
            if (number > 0)
                current = new Entry { At = start, Number = number };
            else if (AuthorYear(s, start, at < 0 ? end : at))
            {
                if (current != null && current.Number > 0) uncertain = true;
                else current = new Entry { At = start };
            }
            bool continuation = false;
            while (at >= 0)
            {
                int next = at + 3;
                int reg = next;
                while (next < end && Digit(s[next]) && next - reg < 9) ++next;
                if (next - reg >= 4 && next < end && s[next] == '/' && Start(s, start, at, out bool url))
                {
                    if (++tokens > MaxTokens) { uncertain = true; break; }
                    int stop = Suffix(s, at, ++next, end, url, out int resume);
                    if (stop < 0 || current == null) uncertain = true;
                    else
                    {
                        Remember(s.Substring(at, stop - at));
                        continuation = current.Number > 0 && number == 0 && resume == end &&
                            (start == at || Prefix(s, start, at, url));
                    }
                    next = resume;
                }
                at = s.IndexOf("10.", next, end - next, StringComparison.Ordinal);
            }
            return continuation;
        }

        private void Remember(string key)
        {
            if (!seen.TryGetValue(key, out var record))
            {
                record = new Seen { First = current };
                seen.Add(key, record);
            }
            if (record.Last == current) return; // URL and doi: in one record
            ++current.Distinct;
            record.Last = current;
            if (record.First == current || record.Second != null) return;
            record.Second = current;
            ++duplicates;
            if (example == null) example = record;
        }

        internal SubmissionCheck Result(string text, Func<string, int, string> target)
        {
            if (tokens == 0) return null;
            string limit = tokens > MaxTokens ? $"仅处理前 {MaxTokens} 个候选。" :
                uncertain ? "部分标识或条目边界不明，已略过。" : "";
            if (skipped) limit += "已跳过含域码的段落。";
            if (example == null)
            {
                string count = seen.Count == 0 ? "" : $"比对 {seen.Count} 个不同 DOI，未见跨条目重复。";
                return new SubmissionCheck(uncertain || skipped ? SubmissionLevel.Unknown : SubmissionLevel.Info,
                    "文末 DOI 比对", count + limit + "仅比对文本，未联网验证。", ruleId: "references.doi");
            }
            Entry a = example.First, b = example.Second;
            bool numbered = a.Number > 0 && b.Number > 0 && a.Number != b.Number;
            string where = numbered ? $"首组涉及编号 {a.Number} 和 {b.Number}。" : "";
            bool clear = numbered && !uncertain && !skipped && a.Distinct == 1 && b.Distinct == 1;
            return new SubmissionCheck(clear ? SubmissionLevel.Attention : SubmissionLevel.Review,
                "文末 DOI 重复", $"有 {duplicates} 个 DOI 出现在不同条目中。{where}请核对是否重复列出同一文献。" +
                limit + "未联网验证。", target(text, b.At) ?? target(text, a.At), ruleId: "references.doi");
        }

        private static bool Digit(char c) => c >= '0' && c <= '9';
        private static bool AuthorYear(string s, int start, int end)
        {
            if (end - start < 6 || !char.IsLetter(s[start])) return false;
            // DOI links, metadata and retrieval dates do not begin an author.
            if (Has(s, start, end, "doi") || Has(s, start, end, "http") || Has(s, start, end, "url") ||
                Has(s, start, end, "accessed") || Has(s, start, end, "retrieved") || Has(s, start, end, "pmid"))
                return false;
            end = start + Math.Min(200, end - start);
            for (int i = start + 1; i + 3 < end; ++i)
            {
                if (!((s[i] == '1' && (s[i + 1] == '8' || s[i + 1] == '9')) ||
                    (s[i] == '2' && (s[i + 1] == '0' || s[i + 1] == '1')))) continue;
                if (Digit(s[i + 2]) && Digit(s[i + 3]) && (i + 4 == end || !Digit(s[i + 4])) &&
                    (char.IsWhiteSpace(s[i - 1]) || "(（,，.．;；".IndexOf(s[i - 1]) >= 0)) return true;
            }
            return false;
        }

        private static bool Has(string s, int start, int end, string token) => end - start >= token.Length &&
            string.Compare(s, start, token, 0, token.Length, StringComparison.OrdinalIgnoreCase) == 0;

        private static bool Start(string s, int start, int at, out bool url)
        {
            url = false;
            if (at == start) return true;
            char c = s[at - 1];
            if (c != '/') return char.IsWhiteSpace(c) || "(:：<（[【“\"'，,;；".IndexOf(c) >= 0;
            int host = at - 8;
            if (host < start || !Has(s, host, at, "doi.org/")) return false;
            if (host >= start + 3 && Has(s, host - 3, host, "dx.")) host -= 3;
            else if (host >= start + 4 && Has(s, host - 4, host, "www.")) host -= 4;
            if (host > start && s[host - 1] == '/')
            {
                if (host - start >= 8 && Has(s, host - 8, host, "https://")) host -= 8;
                else if (host - start >= 7 && Has(s, host - 7, host, "http://")) host -= 7;
                else return false;
            }
            if (host > start && !char.IsWhiteSpace(s[host - 1]) &&
                "(（<【[\"':：".IndexOf(s[host - 1]) < 0) return false;
            url = true;
            return true;
        }

        private static bool Prefix(string s, int start, int at, bool url)
        {
            if (at - start > 40) return false;
            string prefix = s.Substring(start, at - start).Trim().ToLowerInvariant();
            if (url)
            {
                if (prefix.StartsWith("https://", StringComparison.Ordinal)) prefix = prefix.Substring(8);
                else if (prefix.StartsWith("http://", StringComparison.Ordinal)) prefix = prefix.Substring(7);
                return prefix == "doi.org/" || prefix == "dx.doi.org/" || prefix == "www.doi.org/";
            }
            return prefix == "doi:" || prefix == "doi：" || prefix == "doi";
        }

        // Accept common literal DOI characters, retaining balanced parentheses.
        // Never collapse an unsupported token onto an otherwise valid prefix.
        private static int Suffix(string s, int at, int start, int end, bool url, out int resume)
        {
            int p = start, depth = 0;
            bool content = false, invalid = false;
            while (p < end)
            {
                char c = s[p];
                if (char.IsWhiteSpace(c) || "，。；：！？、）】］”’\"',]".IndexOf(c) >= 0) break;
                if (c == ')' && depth == 0)
                {
                    if (p + 1 < end && char.IsLetterOrDigit(s[p + 1]) && s[p + 1] < 128) invalid = true;
                    break;
                }
                if (c == '>' && (url || at > 0 && s[at - 1] == '<')) break;
                if (url && (c == '?' || c == '#')) break;
                if (c == '(') ++depth;
                else if (c == ')') --depth;
                else if (Digit(c) || (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z')) content = true;
                else if (".-_:;/+".IndexOf(c) < 0) invalid = true;
                ++p;
            }
            resume = p;
            if (url && p < end && (s[p] == '?' || s[p] == '#'))
                while (resume < end && !char.IsWhiteSpace(s[resume])) ++resume;
            while (resume < end && ".,;:，。；：）】］”’\"')]".IndexOf(s[resume]) >= 0) ++resume;
            while (p > start && ".;:".IndexOf(s[p - 1]) >= 0) --p;
            return !content || invalid || depth != 0 || p - at > MaxLength || s[p - 1] == '/' ? -1 : p;
        }
    }
}
