using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using Manuscript_guide.Scanners;

namespace Manuscript_guide.Services
{
    // Pure analysis of a single visible main-story snapshot. No Word objects on worker threads.
    internal sealed class ManuscriptInsights
    {
        internal const int TextLimit = 2000000;
        private const int RowLimit = 500;
        private static readonly char[] Breaks = { '\r', '\n', '\v', '\f', '\a', '\u2028', '\u2029' };
        internal readonly List<SubmissionCheck> Sections = new List<SubmissionCheck>();
        internal readonly Dictionary<SubmissionCheck, (int Words, int Han)> ChapterCounts =
            new Dictionary<SubmissionCheck, (int, int)>();
        internal readonly List<SubmissionCheck> Links = new List<SubmissionCheck>();
        internal readonly Dictionary<SubmissionCheck, string> LinkedCaption = new Dictionary<SubmissionCheck, string>();
        internal readonly List<SubmissionCheck> Inventory = new List<SubmissionCheck>();
        internal readonly List<SubmissionCheck> Problems = new List<SubmissionCheck>();
        internal readonly List<SubmissionCheck> Citations = new List<SubmissionCheck>();
        internal int Words, Han, Characters, Figures, Tables, CitedFigures, CitedTables;
        internal bool Truncated;
        private void Add(List<SubmissionCheck> rows, SubmissionCheck row)
        {
            if (rows.Count < RowLimit) rows.Add(row);
            else Truncated = true;
        }

        internal static ManuscriptInsights Read(string text, bool checkReferences, bool authorYear, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            if (string.IsNullOrWhiteSpace(text)) throw new InvalidOperationException("没有可读取的正文，请检查文档或选区。");
            if (text.Length > TextLimit) throw new InvalidOperationException("可见文本超过 200 万字符，请缩小范围后重试。");
            var result = new ManuscriptInsights();
            if (!checkReferences) result.Measure(text, token);
            result.ReadFigures(text, checkReferences, token);
            if (checkReferences)
            {
                foreach (var row in SubmissionReadiness.Inspect(text, token))
                    if ((row.RuleId == "readiness.reference" || row.RuleId == "readiness.scope") && row.Level != SubmissionLevel.Info)
                    {
                        result.Add(result.Problems, row);
                        result.Add(result.Links, row);
                    }
                result.Citations.AddRange(authorYear ? SubmissionAuthorYear.Inspect(text, token) :
                    SubmissionReferences.InspectCancellable(text, token));
            }
            token.ThrowIfCancellationRequested();
            return result;
        }

        private void Measure(string text, CancellationToken token)
        {
            SubmissionLength.Count(text, 0, text.Length, token, out Words, out Han);
            for (int i = 0; i < text.Length; i++)
            {
                if ((i & 4095) == 0) token.ThrowIfCancellationRequested();
                if (char.IsWhiteSpace(text[i]) || char.IsControl(text[i]) || text[i] == '\ufffc') continue;
                if (char.IsSurrogatePair(text, i)) i++;
                Characters++;
            }

            string heading = null;
            int from = 0;
            void Finish(int end)
            {
                if (heading == null) return;
                SubmissionLength.Count(text, from, end, token, out int words, out int han);
                var row = new SubmissionCheck(SubmissionLevel.Info, heading, $"英文词 {words:N0}　汉字 {han:N0}", heading);
                if (Sections.Count < RowLimit) ChapterCounts.Add(row, (words, han));
                Add(Sections, row);
            }
            for (int start = 0; start < text.Length;)
            {
                token.ThrowIfCancellationRequested();
                int end = text.IndexOfAny(Breaks, start);
                if (end < 0) end = text.Length;
                if (end > start && end - start <= 100)
                {
                    string line = text.Substring(start, end - start).Trim();
                    if (line.Length != 0 && !SubmissionSections.ContentsLine(line) &&
                        SubmissionSections.IsStandardHeading(SubmissionSections.HeadingKey(line)))
                    {
                        Finish(start);
                        heading = line;
                        from = Math.Min(text.Length, end + 1);
                    }
                }
                start = end + 1;
            }
            Finish(text.Length);
        }

        // Keep the matched label in a short context. Repeated "Fig. 1" labels by
        // themselves are rarely unique enough to navigate to safely in Word.
        private static string Context(string text, ManuscriptConsistencyScanner.Marker marker)
        {
            int from = marker.Start, end = marker.Start + marker.Length;
            while (from > 0 && marker.Start - from < 40 && Array.IndexOf(Breaks, text[from - 1]) < 0) from--;
            if (from > 0 && char.IsLetterOrDigit(text[from - 1]))
                while (from < marker.Start && char.IsLetterOrDigit(text[from])) from++;
            while (end < text.Length && end - from < 96 && Array.IndexOf(Breaks, text[end]) < 0) end++;
            end = Math.Min(end, from + 96);
            if (end < text.Length && char.IsLowSurrogate(text[end])) end--;
            return text.Substring(from, end - from).Trim();
        }

        private void ReadFigures(string text, bool inspect, CancellationToken token)
        {
            var groups = ManuscriptConsistencyScanner.ReadCaptionSeries(text, token);
            var labels = new[] { "图 ", "表 ", "图 S", "表 S" };
            for (int i = 0; i < groups.Length; i++)
            {
                var group = groups[i];
                if (i % 2 == 0) { Figures += group.Captions.Count; CitedFigures += group.References.Count; }
                else { Tables += group.Captions.Count; CitedTables += group.References.Count; }
                if (!inspect) continue;
                string label = labels[i];
                void Flag(ManuscriptConsistencyScanner.Marker marker, string reason)
                {
                    string context = Context(text, marker);
                    Add(Problems, new SubmissionCheck(SubmissionLevel.Review, label + marker.Number + " · " + reason,
                        context, context));
                }
                foreach (var marker in group.Duplicates) Flag(marker, "题注编号重复");
                if (group.AmbiguousRange)
                    Add(Problems, new SubmissionCheck(SubmissionLevel.Unknown, label.TrimEnd() + " · 引用范围不明确",
                        "请手动核对倒序或跨度过大的编号范围，未据此推断题注缺引。"));
                int last = 0;
                foreach (var marker in group.OrderedCaptions)
                {
                    token.ThrowIfCancellationRequested();
                    int n = marker.Number;
                    string context = Context(text, marker);
                    bool cited = group.References.ContainsKey(n) || group.VisibleReferences.Contains(n);
                    Add(Inventory, new SubmissionCheck(SubmissionLevel.Info, label + n +
                        (cited ? " · 有正文提及" : " · 未识别到提及"), context, context));
                    if (n < last) Flag(marker, $"编号倒序，前一项为 {last}");
                    else if (last > 0 && n > last + 1 && !group.Captions.ContainsKey(n - 1))
                        Flag(marker, $"编号跳跃，前一项为 {last}");
                    last = n;
                    if (!cited && !group.AmbiguousRange) Flag(marker, "未识别到正文引用");
                }
                var duplicates = new HashSet<int>(group.Duplicates.Select(d => d.Number));
                foreach (var pair in group.References.OrderBy(p => p.Value.Start))
                {
                    token.ThrowIfCancellationRequested();
                    bool matched = group.Captions.TryGetValue(pair.Key, out var caption);
                    if (!matched) Flag(pair.Value, "未找到对应题注");
                    string target = Context(text, pair.Value);
                    bool ambiguous = matched && duplicates.Contains(pair.Key);
                    var link = new SubmissionCheck(matched && !ambiguous ? SubmissionLevel.Info : SubmissionLevel.Review,
                        label + pair.Key + (ambiguous ? " · 多个题注" : matched ? " · 已匹配题注" : " · 缺少题注"),
                        target, target);
                    if (matched && !ambiguous && Links.Count < RowLimit)
                        LinkedCaption.Add(link, Context(text, caption));
                    Add(Links, link);
                }
            }
        }
    }
}
