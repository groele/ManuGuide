using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Models;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    // Read only paragraphs containing actionable matches, once per paragraph.
    // This information must never be recovered from a text-only scan cache.
    internal sealed class WordTitleProtection
    {
        private readonly Word.Document document;
        private readonly DocumentSnapshot snapshot;
        private readonly Dictionary<int, bool?> paragraphs = new Dictionary<int, bool?>();
        private readonly string titleStyle;
        private readonly HashSet<string> aliases = new HashSet<string>(StringComparer.Ordinal);
        private int previousStart = -1, previousEnd = -1;

        private WordTitleProtection(Word.Document doc, DocumentSnapshot source)
        {
            document = doc;
            snapshot = source;
            var policy = JournalStandards.Active(SettingsManager.Current)?.PolicyForSubmission();
            if (policy != null)
                foreach (var section in policy.Sections)
                    foreach (string alias in section.Aliases)
                        aliases.Add(SubmissionSections.HeadingKey(alias));
            try { titleStyle = doc.Styles[Word.WdBuiltinStyle.wdStyleTitle].NameLocal; }
            catch (COMException ex) { Debug.WriteLine(ex); }
        }

        internal static async Task MarkAsync(Word.Document doc, DocumentSnapshot source,
            IEnumerable<IssueItem> items, CancellationToken token)
        {
            WordTitleProtection reader = null;
            var slice = Stopwatch.StartNew();
            foreach (var item in items)
            {
                token.ThrowIfCancellationRequested();
                if (item == null || (!item.CanAutoFix && !item.CanConfirmInBatch)) continue;
                if (reader == null) reader = new WordTitleProtection(doc, source);
                bool? heading = reader.Classify(item);
                item.IsHeading = heading == true;
                item.TitleUnknown = !heading.HasValue;
                if (slice.ElapsedMilliseconds < 32) continue;
                await System.Windows.Threading.Dispatcher.Yield(System.Windows.Threading.DispatcherPriority.Background);
                token.ThrowIfCancellationRequested();
                slice.Restart();
            }
        }

        // Word can change a paragraph style without changing any text, even in
        // a document which already had pending edits when the scan started.
        internal static void Validate(Word.Document doc, DocumentSnapshot source, IEnumerable<IssueItem> items)
        {
            var reader = new WordTitleProtection(doc, source);
            foreach (var item in items)
                if (item.TitleUnknown || reader.Classify(item) != item.IsHeading)
                    throw new InvalidOperationException("标题样式或位置已变化，请重新检查后核对批量范围。");
        }

        private bool? Classify(IssueItem item)
        {
            string text = snapshot.FullText;
            if (item.Start < 0 || item.End <= item.Start || text == null || item.End > text.Length) return null;
            if (item.Start >= previousStart && item.End <= previousEnd)
                return paragraphs[previousStart];
            if (text.IndexOf('\r', item.Start, item.End - item.Start) >= 0) return null;
            int start = item.Start == 0 ? 0 : text.LastIndexOf('\r', item.Start - 1) + 1;
            if (paragraphs.TryGetValue(start, out var known)) return known;
            int end = text.IndexOf('\r', item.Start);
            if (end < 0) end = text.Length;
            previousStart = start;
            previousEnd = end;
            bool? value = null;
            try
            {
                int at = snapshot.ContentStart + item.Start;
                var paragraph = document.Range(at, at + 1).Paragraphs.First;
                var level = paragraph.OutlineLevel;
                if (level >= Word.WdOutlineLevel.wdOutlineLevel1 && level <= Word.WdOutlineLevel.wdOutlineLevel9)
                    value = true;
                else if (level == Word.WdOutlineLevel.wdOutlineLevelBodyText)
                {
                    var style = paragraph.get_Style() as Word.Style;
                    bool isTitleStyle = style != null && titleStyle != null && style.NameLocal == titleStyle;
                    value = isTitleStyle || LooksLikeHeading(text, start, end, aliases) ||
                        IsBoldHeading(paragraph, text, start, end);
                }
            }
            catch (COMException ex) { Debug.WriteLine(ex); }
            paragraphs[start] = value;
            return value;
        }

        // A short, wholly bold standalone line may be a manually formatted
        // heading. Exclude the paragraph mark, which can have a different font.
        private static bool IsBoldHeading(Word.Paragraph paragraph, string text, int start, int end)
        {
            if (end - start > 256) return false;
            while (end > start && char.IsWhiteSpace(text[end - 1])) end--;
            if (end == start || ".!?。！？".IndexOf(text[end - 1]) >= 0) return false;
            var range = paragraph.Range;
            if (range.End <= range.Start + 1) return false;
            range.End--;
            return range.Bold == -1;
        }

        internal static bool LooksLikeHeading(string text, int start, int end, ISet<string> aliases = null)
        {
            if (end <= start || end - start > 256) return false;
            string line = text.Substring(start, end - start).Trim();
            if (line.Length == 0) return false;
            string key = SubmissionSections.HeadingKey(line);
            if (SubmissionSections.IsStandardHeading(key) || aliases?.Contains(key) == true) return true;
            // An unstyled title-case opening line is a candidate, not an
            // instruction to overwrite all occurrences of the same term.
            if (start != 0 || ".!?。！？".IndexOf(line[line.Length - 1]) >= 0) return false;
            int capitals = 0;
            for (int i = 0; i < line.Length; i++)
                if ((i == 0 || char.IsWhiteSpace(line[i-1])) && char.IsUpper(line[i]) && ++capitals >= 3) return true;
            return false;
        }
    }
}
