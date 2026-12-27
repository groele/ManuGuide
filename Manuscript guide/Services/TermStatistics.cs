using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Manuscript_guide.Models;

namespace Manuscript_guide.Services
{
    // Candidate frequency, not a terminology dictionary. Chinese runs are split on
    // common connective words. Do not invent phrases by spanning a protected gap.
    internal static class TermStatistics
    {
        internal const int MaxChars = 2000000;
        private const int MaxKinds = 8192, MaxForms = 16384, MaxTokens = 150000;
        private static readonly HashSet<string> Stop = new HashSet<string>(
            ("the and for with from were have has had this these that those which their our its into " +
             "are was been can could would will about than using used use show shown between where such " +
             "when under over both also each but not here more very can all there then two one three " +
             "of to on in by it as an at or is be we if so no et al fig figs figure figures table " +
             "results result data samples sample method methods study studies via other different after " +
             "before first obtained respectively may based corresponding compared only these above below " +
             "本文 我们 本研究 样品 结论 结果 方法 实验 分析 结果表明 图中 不同 相关 之间 发现 说明").Split(' '),
            StringComparer.OrdinalIgnoreCase);
        private static readonly HashSet<int> Dividers = new HashSet<int>(
            "本文 我们 表明 发现 通过 采用 研究 使用 具有 进行 提出 获得 显示 可以 以及 观察 之间 其中 因此 结果 基于 说明 分别"
                .Split(' ').Where(w => w.Length == 2).Select(w => (w[0] << 16) | w[1]));

        internal sealed class Row
        {
            internal readonly Dictionary<string, int> Forms = new Dictionary<string, int>(StringComparer.Ordinal);
            internal string Word;
            internal int Count;
            internal IEnumerable<string> Ranked => Forms.OrderByDescending(x => x.Value)
                .ThenBy(x => x.Key, StringComparer.Ordinal).Select(x => x.Key);
        }

        internal sealed class Result
        {
            internal bool Selection, Limited;
            internal int Total;
            internal Row[] Rows;
        }

        private static bool Han(char c) => c >= '\u3400' && c <= '\u9fff';
        private static bool Letter(char c) => c <= '\u03ff' && char.IsLetter(c);
        private static bool Atom(char c) => Letter(c) || char.IsDigit(c) || c >= '₀' && c <= '₉';
        private static bool Join(char c) => c == '-' || c == '‐' || c == '‑';
        private static int Divider(string text, int i, int end) =>
            i + 1 < end && Dividers.Contains((text[i] << 16) | text[i + 1]) ? 2 :
            "的和与为对及是了将在并从该把由而或其也可使".IndexOf(text[i]) >= 0 ? 1 : 0;

        internal static Result Measure(DocumentSnapshot snapshot, ReviewScope selection, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (snapshot?.IsComplete != true || snapshot.ScannableRanges == null || snapshot.ProtectedRanges == null ||
                snapshot.FullText == null || (snapshot.Features & SnapshotFeatures.ProtectedRanges) == 0 ||
                snapshot.FullText.Length > MaxChars || selection != null && selection.End > snapshot.FullText.Length)
                throw new InvalidOperationException("无法确认统计范围。");
            string text = snapshot.FullText;
            var groups = new Dictionary<string, Row>(StringComparer.OrdinalIgnoreCase);
            var result = new Result { Selection = selection != null };
            int prior = 0, forms = 0;
            foreach (var span in snapshot.ScannableRanges)
            {
                token.ThrowIfCancellationRequested();
                if (span == null || span.Start < prior || span.End < span.Start || span.End > text.Length ||
                    snapshot.ProtectedRanges.Intersects(checked(snapshot.ContentStart + span.Start),
                        checked(snapshot.ContentStart + span.End))) throw new InvalidOperationException("保护区范围无效。");
                prior = span.End;
                int first = Math.Max(span.Start, selection?.Start ?? 0), end = Math.Min(span.End, selection?.End ?? text.Length);
                int i = first;
                while (i < end && !result.Limited)
                {
                    token.ThrowIfCancellationRequested();
                    int start = i;
                    if (Han(text[i]))
                    {
                        int cut = Divider(text, i, end);
                        if (cut > 0) { i += cut; continue; }
                        while (i < end && Han(text[i]) && Divider(text, i, end) == 0)
                        {
                            if ((i & 1023) == 0) token.ThrowIfCancellationRequested();
                            i++;
                        }
                        if (i - start < 2 || i - start > 12) continue;
                    }
                    else if (Atom(text[i]))
                    {
                        bool letter = false;
                        while (i < end && (Atom(text[i]) || Join(text[i]) && i + 1 < end && Atom(text[i + 1])))
                        {
                            if ((i & 1023) == 0) token.ThrowIfCancellationRequested();
                            letter |= Letter(text[i++]);
                        }
                        if (!letter || i - start < 2 || i - start > 64 ||
                            char.IsDigit(text[start]) && (i - start != 2 || !char.IsUpper(text[start + 1])) ||
                            start == first && first > span.Start && Atom(text[first - 1]) ||
                            i == end && end < span.End && Atom(text[end])) continue;
                    }
                    else { i++; continue; }
                    string term = text.Substring(start, i - start);
                    if (Stop.Contains(term)) continue;
                    bool exists = groups.TryGetValue(term, out var row);
                    int count = 0;
                    bool spelling = exists && row.Forms.TryGetValue(term, out count);
                    if (result.Total >= MaxTokens || !exists && groups.Count >= MaxKinds || !spelling && forms >= MaxForms)
                    { result.Limited = true; break; }
                    if (!exists) groups.Add(term, row = new Row());
                    if (!spelling) forms++;
                    row.Forms[term] = count + 1;
                    row.Count++;
                    result.Total++;
                }
            }
            token.ThrowIfCancellationRequested();
            foreach (var row in groups.Values)
            {
                token.ThrowIfCancellationRequested();
                row.Word = row.Forms.Count == 1 ? row.Forms.Keys.First() : row.Ranked.First();
            }
            result.Rows = groups.Values.OrderByDescending(r => r.Count).ThenBy(r => r.Word, StringComparer.Ordinal).ToArray();
            token.ThrowIfCancellationRequested();
            return result;
        }
    }
}
