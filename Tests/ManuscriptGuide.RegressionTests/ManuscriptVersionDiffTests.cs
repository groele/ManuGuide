using System;
using System.Linq;
using System.Text;
using System.Threading;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunManuscriptVersionDiffTests()
        {
            Run("Version comparison keeps visible paragraph numbers and explains equal text", () =>
            {
                var token = CancellationToken.None;
                string same = ManuscriptVersionDiff.Compare("A\r\n\rB\vC\u2028D\u2029E\fF\r", "A\n\nB\nC\nD\nE\nF", token);
                AssertTrue(same.Contains("可见正文相同") && same.Contains("格式、图像、批注") &&
                    ManuscriptVersionDiff.Compare("", "", token) == same, "format-only change treated as identical files");
                string result = ManuscriptVersionDiff.Compare("A\r\n\r旧句\r尾段\r", "A\r\r新句\r尾段\r", token);
                AssertTrue(result.Contains("旧稿第 3 段  「旧句」") && result.Contains("新稿第 3 段  「新句」") &&
                    !result.Contains("尾段") && result.Contains("第 1 个字符"), "blank paragraph or CRLF shifted positions");
                AssertTrue(ManuscriptVersionDiff.Compare("", "\r", token).Contains("新稿第 1 段  （空段）"), "blank addition");
                AssertTrue(ManuscriptVersionDiff.Compare("a", "", token).Contains("旧稿第 1 段"), "full removal");
            });
            Run("Version comparison aligns repeated paragraphs around independent insertions and deletions", () =>
            {
                string result = ManuscriptVersionDiff.Compare("标题\r甲\r乙\r甲\r丙\r删去\r丁",
                    "标题\r插入\r甲\r乙\r甲\r丙\r丁", CancellationToken.None);
                AssertTrue(result.StartsWith("删除 1 段  ·  新增 1 段", StringComparison.Ordinal) &&
                    result.Contains("新稿第 2 段  「插入」") && result.Contains("旧稿第 6 段  「删去」") &&
                    !result.Contains("甲") && !result.Contains("乙"), "unchanged repeats were marked");
            });
            Run("Version comparison agrees with a small independent LCS oracle and reconstructs common text", () =>
            {
                var rng = new Random(328);
                Func<string[]> sample = () => Enumerable.Range(0, rng.Next(17)).Select(_ => "P" + rng.Next(5)).ToArray();
                for (int trial = 0; trial < 250; trial++)
                {
                    var a = sample();
                    var b = sample();
                    int[,] table = new int[a.Length + 1, b.Length + 1];
                    for (int i = 1; i <= a.Length; i++)
                        for (int j = 1; j <= b.Length; j++)
                            table[i, j] = a[i - 1] == b[j - 1] ? 1 + table[i - 1, j - 1] :
                                Math.Max(table[i, j - 1], table[i - 1, j]);
                    string result = ManuscriptVersionDiff.Compare(string.Join("\r", a), string.Join("\r", b), CancellationToken.None);
                    var oldCommon = a.Where((line, i) => !result.Contains($"旧稿第 {i + 1} 段  「{line}」")).ToArray();
                    var newCommon = b.Where((line, i) => !result.Contains($"新稿第 {i + 1} 段  「{line}」")).ToArray();
                    AssertTrue(oldCommon.Length == table[a.Length, b.Length] && oldCommon.SequenceEqual(newCommon),
                        "incorrect edit path for sample " + trial);
                }
            });
            Run("Version excerpts center a late edit without breaking supplementary Unicode characters", () =>
            {
                string start = new string('a', 1800) + "😀";
                string end = string.Concat(Enumerable.Repeat("A😀", 160));
                string result = ManuscriptVersionDiff.Compare(start + "😀" + end, start + "😁" + end, CancellationToken.None);
                AssertTrue(result.Contains("第 1802 个字符") && result.Contains("😁") && result.Contains("仅显示节选") &&
                    result.Length < 1000, "late difference missing");
                new UTF8Encoding(false, true).GetByteCount(result);
                var two = ManuscriptVersionDiff.Compare(start + "a\r" + start + "b", start + "c\r" + start + "d", CancellationToken.None);
                AssertTrue(two.Contains("😀a」") && two.Contains("😀b」") && two.Contains("😀c」") &&
                    two.Contains("😀d」"), "consecutive edits fell outside the excerpts");
                var many = ManuscriptVersionDiff.Compare("", string.Concat(Enumerable.Repeat(end + "\r", 400)), CancellationToken.None);
                AssertTrue(many.Contains("仅显示前 80 条") && many.Length < 24000, "output bound not applied");
                new UTF8Encoding(false, true).GetByteCount(many);
            });
            Run("Version comparison marks incomplete alignment, rejects oversize input and respects cancellation", () =>
            {
                var token = CancellationToken.None;
                string mismatch = ManuscriptVersionDiff.Compare(new string('A', 1199).Replace("A", "甲\r"),
                    new string('B', 1199).Replace("B", "乙\r"), token);
                AssertTrue(mismatch.Contains("未完成逐段对齐") && mismatch.Contains("旧稿第 1 段") &&
                    !mismatch.Contains("删除"), "unmatched region was counted as known changes");
                AssertTrue(ManuscriptVersionDiff.Compare(new string('a', 2000001), "x", token).Contains("未完成比较") &&
                    ManuscriptVersionDiff.Compare("x", new string('\r', 100001), token).Contains("未完成比较"),
                    "input bounds ignored");
                try { ManuscriptVersionDiff.Compare("", "", new CancellationToken(true)); throw new Exception("not cancelled"); }
                catch (OperationCanceledException) { }
            });
        }
    }
}
