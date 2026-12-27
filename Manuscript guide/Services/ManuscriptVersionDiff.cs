using System;
using System.Collections.Generic;
using System.Text;
using System.Threading;

namespace Manuscript_guide.Services
{
    // Paragraph numbers refer to visible text, not Word's page or range offsets.
    internal static class ManuscriptVersionDiff
    {
        private const int MaxChars = 2000000, MaxParagraphs = 100000;
        private const int MaxEdits = 1024, MaxRows = 80, Excerpt = 240;
        private const string Scope = "仅比较可见正文，按换行分段，空段计入。未比较格式、图像、批注、页眉和页脚。";

        internal static string Compare(string before, string after, CancellationToken token) =>
            Detailed(before, after, token).Summary;

        internal static ManuscriptComparison Detailed(string before, string after, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (before == null || after == null) throw new ArgumentNullException(before == null ? nameof(before) : nameof(after));
            if (before.Length > MaxChars || after.Length > MaxChars)
                return new ManuscriptComparison("正文超过 200 万字符，未完成比较。请恢复副本后使用 Word 比较。\r\n" + Scope);
            var a = Split(before, token);
            var b = Split(after, token);
            if (a == null || b == null)
                return new ManuscriptComparison("正文超过 10 万段，未完成比较。请恢复副本后使用 Word 比较。\r\n" + Scope);

            int first = 0, endA = a.Count, endB = b.Count;
            while (first < endA && first < endB && a[first] == b[first]) first++;
            while (endA > first && endB > first && a[endA - 1] == b[endB - 1]) { endA--; endB--; }
            token.ThrowIfCancellationRequested();
            if (first == endA && first == endB)
                return Build(a, b, new List<Block>(), "可见正文相同，文件仍可能有其他变化。\r\n" + Scope, token);

            var blocks = Align(a, b, first, endA, endB, token);
            var result = new StringBuilder();
            if (blocks == null)
            {
                // A bounded search must never turn remaining unmatched text into false edits.
                result.AppendLine("差异较多，未完成逐段对齐。以下为首个差异附近的原文，可能包含未改段落。").AppendLine(Scope);
                for (int i = first; i < first + 3; i++)
                {
                    if (i < endA) Row(result, "旧稿", i, a[i], 0);
                    if (i < endB) Row(result, "新稿", i, b[i], 0);
                }
                return new ManuscriptComparison(result.ToString());
            }
            return Build(a, b, blocks, Excerpts(a, b, blocks, token), token);
        }

        private static ManuscriptComparison Build(List<string> a, List<string> b, List<Block> blocks,
            string summary, CancellationToken token)
        {
            var rows = new List<ComparisonRow>(Math.Max(a.Count, b.Count));
            int old = 0, current = 0;
            void Common(int until)
            {
                while (old < until)
                {
                    token.ThrowIfCancellationRequested();
                    rows.Add(new ComparisonRow(old + 1, a[old], current + 1, b[current]));
                    old++; current++;
                }
            }
            foreach (var block in blocks)
            {
                Common(block.A);
                while (old < block.EndA || current < block.EndB)
                {
                    token.ThrowIfCancellationRequested();
                    bool left = old < block.EndA, right = current < block.EndB;
                    rows.Add(new ComparisonRow(left ? old + 1 : 0, left ? a[old++] : null,
                        right ? current + 1 : 0, right ? b[current++] : null));
                }
            }
            Common(a.Count);
            return new ManuscriptComparison(summary, rows);
        }

        private static string Excerpts(List<string> a, List<string> b, List<Block> blocks, CancellationToken token)
        {
            var result = new StringBuilder();
            int removed = 0, added = 0;
            foreach (var block in blocks) { removed += block.EndA - block.A; added += block.EndB - block.B; }
            result.AppendLine($"删除 {removed} 段  ·  新增 {added} 段。改写按删去旧段、加入新段计。")
                .AppendLine(Scope);
            int rows = 0;
            bool clipped = false;
            foreach (var block in blocks)
            {
                token.ThrowIfCancellationRequested();
                int i = block.A, j = block.B;
                while (i < block.EndA || j < block.EndB)
                {
                    int need = (i < block.EndA ? 1 : 0) + (j < block.EndB ? 1 : 0);
                    if (rows + need > MaxRows)
                        return result.AppendLine($"仅显示前 {rows} 条，长段以省略号节选。请恢复副本后查看全部差异。").ToString();
                    int offset = 0;
                    if (i == block.A || need == 2) result.AppendLine();
                    if (need == 2)
                    {
                        // Adjacent changed paragraphs are shown in order. Each pair gets its own focus.
                        int characters = 0;
                        while (offset < a[i].Length && offset < b[j].Length && a[i][offset] == b[j][offset])
                        {
                            if ((offset & 4095) == 0) token.ThrowIfCancellationRequested();
                            if (!char.IsLowSurrogate(a[i][offset])) characters++;
                            offset++;
                        }
                        if (offset > 0 && char.IsHighSurrogate(a[i][offset - 1])) { offset--; characters--; }
                        result.AppendLine($"首处差异在第 {characters + 1} 个字符");
                    }
                    if (i < block.EndA) { clipped |= Row(result, "− 旧稿", i, a[i], offset); i++; }
                    if (j < block.EndB) { clipped |= Row(result, "＋ 新稿", j, b[j], offset); j++; }
                    rows += need;
                }
            }
            if (clipped) result.AppendLine().AppendLine("长段仅显示节选，省略号表示还有文字。");
            return result.ToString();
        }

        private static List<string> Split(string text, CancellationToken token)
        {
            var lines = new List<string>();
            int start = 0;
            for (int i = 0; i < text.Length; i++)
            {
                if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                char c = text[i];
                if (c != '\r' && c != '\n' && c != '\v' && c != '\f' && c != '\u2028' && c != '\u2029') continue;
                if (lines.Count == MaxParagraphs) return null;
                lines.Add(text.Substring(start, i - start));
                if (c == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                start = i + 1;
            }
            // A final Word paragraph terminator does not create a second, empty paragraph.
            if (start < text.Length) lines.Add(text.Substring(start));
            return lines.Count <= MaxParagraphs ? lines : null;
        }

        private static bool Row(StringBuilder output, string label, int index, string text, int focus)
        {
            int left = Math.Max(0, Math.Min(text.Length - Excerpt, focus - Excerpt / 3));
            if (left > 0 && char.IsLowSurrogate(text[left])) left--;
            int right = Math.Min(text.Length, left + Excerpt);
            if (right < text.Length && char.IsLowSurrogate(text[right])) right--;
            output.Append(label).Append("第 ").Append(index + 1).Append(" 段  ");
            if (text.Length == 0) output.AppendLine("（空段）");
            else
            {
                output.Append("「");
                if (left > 0) output.Append("…");
                output.Append(text.Substring(left, right - left).Replace("\t", "⇥"));
                if (right < text.Length) output.Append("…");
                output.AppendLine("」");
            }
            return left > 0 || right < text.Length;
        }

        private sealed class Block
        {
            internal int A, B, EndA, EndB;
        }

        // Myers edit path. At distance d, row[j] is the furthest old-text index on
        // diagonal 2*j-d. Store only reachable diagonals, never an N by M matrix.
        private static List<Block> Align(List<string> a, List<string> b, int first, int endA, int endB, CancellationToken token)
        {
            if (first == endA || first == endB)
                return new List<Block> { new Block { A = first, B = first, EndA = endA, EndB = endB } };
            if (Math.Abs(endA - endB) > MaxEdits) return null;
            var trace = new List<int[]>();
            int budget = 16000000; // Bound repeated comparisons, including empty paragraphs.
            for (int d = 0; d <= MaxEdits; d++)
            {
                token.ThrowIfCancellationRequested();
                var row = new int[d + 1];
                for (int j = 0; j <= d; j++)
                {
                    int x = first;
                    if (d > 0)
                    {
                        var last = trace[d - 1];
                        x = Insert(last, j) ? last[j] : last[j - 1] + 1;
                    }
                    int y = x - (2 * j - d);
                    while (x < endA && y < endB && a[x].Length == b[y].Length)
                    {
                        if ((x & 1023) == 0) token.ThrowIfCancellationRequested();
                        budget -= 1 + a[x].Length;
                        if (budget < 0) return null;
                        if (a[x] != b[y]) break;
                        x++; y++;
                    }
                    row[j] = x;
                    if (x == endA && y == endB) return Backtrack(trace, x, y);
                }
                trace.Add(row);
            }
            return null;
        }

        private static bool Insert(int[] last, int j) => j == 0 || j < last.Length && last[j - 1] < last[j];

        private static List<Block> Backtrack(List<int[]> trace, int x, int y)
        {
            var blocks = new List<Block>();
            Block next = null;
            for (int d = trace.Count; d > 0; d--)
            {
                var last = trace[d - 1];
                int j = (x - y + d) / 2;
                bool insert = Insert(last, j);
                if (!insert) j--;
                x = last[j];
                y = x - (2 * j - (d - 1));
                int endA = insert ? x : x + 1, endB = insert ? y + 1 : y;
                if (next == null || endA != next.A || endB != next.B)
                {
                    next = new Block { EndA = endA, EndB = endB };
                    blocks.Add(next);
                }
                next.A = x;
                next.B = y;
            }
            blocks.Reverse();
            return blocks;
        }
    }
}
