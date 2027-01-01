using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text.RegularExpressions;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Accept only consecutive English initials in "long form (ABC)". The Word
    // scanner also handles loose first-use matches, unsuitable for comparing
    // definitions. Keep the short form local and never export manuscript words.
    internal sealed class PackageAcronyms
    {
        private const int MaxCandidates = 50000, MaxCodes = 4096, MaxRows = 50;
        private const int MaxExceptions = 65536, MaxSpan = 160;
        private static readonly char[] Opens = { '(', '（' };
        private static readonly Regex Roman = new Regex(@"\AX{0,3}(?:IX|IV|V?I{0,3})\z", RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100));
        private static readonly HashSet<string> SkipWords = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            { "and", "the", "with", "for", "our", "from", "has", "was", "were", "are", "this", "that",
              "its", "but", "can", "may", "not", "see", "of", "in", "or", "as", "to", "is", "by", "we", "an", "on", "at", "it" };

        private sealed class Definition
        {
            internal string File;
            internal string Form;
            internal int Line;
            // A repeat in this file alone is never a cross-file conflict.
            internal string OtherForm;
            internal int OtherLine;
            internal bool Reported;
        }

        private readonly HashSet<string> exclusions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, Definition> first = new Dictionary<string, Definition>(StringComparer.Ordinal);
        private readonly List<PackageFinding> conflicts = new List<PackageFinding>();
        private int candidates, files, matched;
        private string incomplete;

        internal PackageAcronyms(string exceptions, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (string.IsNullOrEmpty(exceptions)) return;
            if (exceptions.Length > MaxExceptions)
            {
                incomplete = "缩写例外超过 65,536 个字符，未检查缩写释义。请精简例外后重试。";
                return;
            }
            int start = 0;
            for (int pos = 0; pos <= exceptions.Length; pos++)
            {
                if ((pos & 255) == 0) token.ThrowIfCancellationRequested();
                if (pos < exceptions.Length && !char.IsWhiteSpace(exceptions[pos]) &&
                    ",，;；".IndexOf(exceptions[pos]) < 0) continue;
                int length = pos - start;
                if (length >= 3 && length <= 8) exclusions.Add(exceptions.Substring(start, length));
                start = pos + 1;
            }
        }

        internal void Inspect(string text, string name, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (incomplete != null) return;
            ++files;
            if (text.IndexOfAny(Opens) < 0) return;
            try
            {
                foreach (var line in PackageParagraph.Prose(text, token))
                {
                    for (int pos = line.Start; pos < line.End; ++pos)
                    {
                        pos = text.IndexOfAny(Opens, pos, line.End - pos);
                        if (pos < 0) break;
                        token.ThrowIfCancellationRequested();
                        int begin = SkipPadding(text, pos + 1, line.End);
                        int end = begin;
                        while (end < line.End && end - begin < 8 && text[end] >= 'A' && text[end] <= 'Z') ++end;
                        int close = SkipPadding(text, end, line.End);
                        if (end - begin < 3 || close >= line.End || text[close] != (text[pos] == '(' ? ')' : '）')) continue;
                        if (++candidates > MaxCandidates)
                        {
                            incomplete = "本组缩写候选超过 5 万处，请分组核对。";
                            return;
                        }
                        string code = text.Substring(begin, end - begin);
                        if (exclusions.Contains(code) || Roman.IsMatch(code)) continue;
                        if (first.TryGetValue(code, out var known) && known.Reported) continue;
                        string form = Expand(text, line.Start, pos, code);
                        if (form == null) continue;
                        if (known == null)
                        {
                            if (first.Count == MaxCodes)
                            {
                                incomplete = "本组不同缩写超过 4,096 种，请分组核对。";
                                return;
                            }
                            first.Add(code, new Definition { File = name, Line = line.Number, Form = form });
                        }
                        else Compare(code, known, form, name, line.Number);
                    }
                }
            }
            catch (RegexMatchTimeoutException)
            {
                incomplete = "文献范围识别超时，无法完整比对缩写释义。请分组核对。";
            }
        }

        private static int SkipPadding(string text, int start, int end)
        {
            int pos = start;
            while (pos < end && pos - start < 4 &&
                (text[pos] == '\t' || char.GetUnicodeCategory(text[pos]) == UnicodeCategory.SpaceSeparator)) ++pos;
            return pos;
        }

        private static bool Hyphen(char c) => c == '-' || c == '\u2010' || c == '\u2011' || c == '\u2013';
        private static bool StartsPhraseAfter(char c) => (c >= '\u3400' && c <= '\u9fff') ||
            (c >= '\uf900' && c <= '\ufaff') || ",:;(.!?\"“，：；（。".IndexOf(c) >= 0;
        private static bool Letter(char c) => c >= 'A' && c <= 'Z' || c >= 'a' && c <= 'z';

        private static string Expand(string text, int start, int open, string code)
        {
            int floor = Math.Max(start, open - MaxSpan);
            int at = open;
            var words = new string[code.Length];
            for (int i = code.Length - 1; i >= 0; --i)
            {
                while (at > floor && char.IsWhiteSpace(text[at - 1])) --at;
                if (i < code.Length - 1 && at > floor && Hyphen(text[at - 1])) --at;
                int end = at;
                while (at > floor && Letter(text[at - 1])) --at;
                if (end - at < 2 || end - at > 40 || char.ToUpperInvariant(text[at]) != code[i]) return null;
                if (at > start && !char.IsWhiteSpace(text[at - 1]))
                {
                    char before = text[at - 1];
                    if (i > 0 ? !Hyphen(before) : !StartsPhraseAfter(before)) return null;
                }
                string word = text.Substring(at, end - at);
                if (SkipWords.Contains(word)) return null;
                words[i] = word;
            }
            return string.Join(" ", words);
        }

        private static bool Same(string a, string b)
        {
            if (a.Length == b.Length) return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
            // A regular plural at the end is not enough to flag a new meaning.
            string longer = a.Length > b.Length ? a : b;
            string shorter = a.Length > b.Length ? b : a;
            return longer.Length == shorter.Length + 1 && longer.EndsWith("s", StringComparison.OrdinalIgnoreCase) &&
                longer.StartsWith(shorter, StringComparison.OrdinalIgnoreCase);
        }

        private void Compare(string code, Definition known, string form, string name, int line)
        {
            bool same = Same(known.Form, form);
            if (known.File == name)
            {
                if (!same && known.OtherForm == null) { known.OtherForm = form; known.OtherLine = line; }
                return;
            }
            if (same && (known.OtherForm == null || Same(known.OtherForm, form))) return;
            known.Reported = true;
            if (++matched > MaxRows) return;
            int origin = same ? known.OtherLine : known.Line;
            conflicts.Add(new PackageFinding("Review", $"跨文件缩写释义 · #{matched}",
                $"{known.File} 第 {origin} 段与{name} 第 {line} 段对同一缩写给出不同英文全称。请确认是否指同一概念。",
                $"缩写「{code}」"));
        }

        internal void AppendTo(List<PackageFinding> rows, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (incomplete != null)
            {
                rows.Add(new PackageFinding("Unknown", "跨文件缩写释义 · 核对范围受限", incomplete));
                return;
            }
            if (files < 2) return;
            rows.AddRange(conflicts);
            if (matched > MaxRows)
                rows.Add(new PackageFinding("Unknown", "跨文件缩写释义 · 未全部列出",
                    $"共 {matched} 种可能冲突，仅列出前 50 种。请分组核对其余缩写。"));
            rows.Add(new PackageFinding("Info", "跨文件缩写释义 · 检查范围",
                $"在 {files} 个可读文件中识别到 {first.Count} 种符合条件的缩写。仅比较英文全称后括号内 3–8 位大写字母，" +
                "全称各词首字母须依次对应。跳过回复信、可识别的文献列表和指定例外。每种缩写仅列一对位置，不推断缺失定义。"));
        }
    }
}
