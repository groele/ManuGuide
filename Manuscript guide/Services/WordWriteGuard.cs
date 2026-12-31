using System;
using System.Collections.Generic;
using Manuscript_guide.Models;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    // These scopes belong to one synchronous Word STA write. Never carry one
    // across a dispatcher yield, or fall through to another document's proof.
    internal static class WordWriteGuard
    {
        [ThreadStatic] private static ProtectionScope current;

        private sealed class ProtectionScope : IDisposable
        {
            internal readonly Word.Document Document;
            internal readonly IReadOnlyList<ProtectedTextRange> Ranges;
            private readonly ProtectionScope previous;
            private bool disposed;

            internal ProtectionScope(Word.Document doc, IReadOnlyList<ProtectedTextRange> ranges)
            {
                Document = doc ?? throw new ArgumentNullException(nameof(doc));
                Ranges = ranges ?? throw new ArgumentNullException(nameof(ranges));
                previous = current;
                current = this;
            }

            public void Dispose()
            {
                if (disposed) return;
                disposed = true;
                while (current != null && current.disposed) current = current.previous;
            }
        }

        internal static IDisposable UseProtection(Word.Document doc, IReadOnlyList<ProtectedTextRange> ranges) =>
            new ProtectionScope(doc, ranges);

        internal static bool TryValidateDocument(Word.Document doc, out string reason)
        {
            reason = "当前文稿已切换或关闭，请重新检查。";
            if (doc == null) return false;
            try
            {
                var app = doc.Application;
                // A hidden automation document may have no active window.
                if (app.Documents.Count != 1 && !ReferenceEquals(doc, app.ActiveDocument)) return false;
                if (doc.ReadOnly || doc.ProtectionType != Word.WdProtectionType.wdNoProtection)
                {
                    reason = "文稿为只读或设有编辑限制，无法安全修改。";
                    return false;
                }
                if (doc.TrackRevisions || doc.Final)
                {
                    reason = "文稿已开启修订模式或已标记为最终状态，请先关闭修订并处理未决修订后再自动修改。";
                    return false;
                }
                reason = null;
                return true;
            }
            catch (Exception)
            {
                reason = "无法核实 Word 文稿的可编辑状态，已停止修改。";
                return false;
            }
        }

        private static bool IsProtected(Word.Document doc, int start, string expected)
        {
            int end = start + expected.Length;
            if (current != null)
                return !ReferenceEquals(current.Document, doc) ||
                    ProtectedRangeService.IntersectsAnyRange(current.Ranges, start, end);

            var context = DocumentScanContext.Current;
            if (context != null)
            {
                var snapshot = context.Snapshot;
                if (!ReferenceEquals(context.Document, doc) || snapshot == null || !snapshot.IsComplete ||
                    (snapshot.Features & SnapshotFeatures.ProtectedRanges) == 0 ||
                    !DocumentStateManager.BelongsTo(snapshot, doc)) return true;
                return ProtectedRangeService.IntersectsAnyRange(context.ProtectedRanges, start, end);
            }
            return LiveTargetProtection.TryCheck(doc, start, expected, out bool blocked)
                ? blocked : ProtectedRangeService.IsRangeProtected(doc, start, end);
        }

        internal static bool TryValidateTarget(Word.Document doc, Word.Range range,
            int expectedStart, string expectedText, out string reason)
        {
            if (!TryValidateDocument(doc, out reason)) return false;
            reason = "定位书签已移动或内容已变化，请重新检查。";
            if (range == null || expectedStart < 0 || string.IsNullOrEmpty(expectedText)) return false;
            try
            {
                if (!ReferenceEquals(range.Document, doc) || range.StoryType != Word.WdStoryType.wdMainTextStory ||
                    range.Start != expectedStart || range.End - expectedStart != expectedText.Length ||
                    !string.Equals(range.Text, expectedText, StringComparison.Ordinal)) return false;
                if (range.Fields.Count != 0 || range.OMaths.Count != 0 || range.InlineShapes.Count != 0 ||
                    range.ContentControls.Count != 0 || range.ParentContentControl != null ||
                    range.Revisions.Count != 0 ||
                    InField(range, Word.WdInformation.wdInFieldCode) ||
                    InField(range, Word.WdInformation.wdInFieldResult) ||
                    IsProtected(doc, expectedStart, expectedText))
                {
                    reason = range.Revisions.Count != 0
                        ? "目标区域包含未决修订，请先接受或拒绝修订后再修改。"
                        : "目标涉及受保护的文字、域、公式或内容控件，已停止修改。";
                    return false;
                }
                reason = null;
                return true;
            }
            catch (Exception)
            {
                reason = "无法核实 Word 定位或保护范围，已停止修改。";
                return false;
            }
        }

        // Coordinate shifts alone cannot reveal a newly completed heading or
        // equation delimiter. Inspect only the affected paragraph, after the edit,
        // so multiple edits to different parts of the same heading are covered.
        internal static bool NeedsProtectionRefresh(Word.Document doc, int start, string previous, string replacement)
        {
            try
            {
                return NeedsProtectionRefresh(previous, replacement, () =>
                    doc.Range(start, start + replacement.Length).Paragraphs.First.Range.Text);
            }
            catch (Exception) { return true; }
        }

        internal static bool NeedsProtectionRefresh(string previous, string replacement, Func<string> readParagraph)
        {
            if (previous == replacement) return false;
            if (string.IsNullOrEmpty(previous) || string.IsNullOrEmpty(replacement)) return true;
            bool references = ProtectedRangeService.IsReferenceProtectionEnabled();
            bool formula = ProtectedRangeService.IsFormulaProtectionEnabled();
            if (formula && (previous.IndexOf('$') >= 0 || replacement.IndexOf('$') >= 0 ||
                previous.IndexOf('\\') >= 0 || replacement.IndexOf('\\') >= 0)) return true;

            // An insertion of a unit separator (300K -> 300 K) cannot create a
            // heading, close a delimiter or bring a long inline equation below
            // the scanner's length limit. Keep this frequent case COM-free.
            bool heading = references && ProtectedRangeService.CouldCompleteReferenceHeading(replacement);
            bool delimiter = false;
            foreach (char c in replacement)
                if ("[](){}*".IndexOf(c) >= 0) { delimiter = true; break; }
            bool shorter = previous.Length > replacement.Length;
            bool command = formula && (shorter || delimiter || TouchesCommand(previous, replacement));
            if (!heading && !command) return false;
            string line = readParagraph();
            if (line == null) return true;
            if (heading && ProtectedRangeService.FindReferencesSectionInText(
                line, 0, System.Threading.CancellationToken.None) != null) return true;
            if (!formula) return false;
            // A change can complete a split command such as \\end{align}.
            // No new symbol needs to be present in the replacement itself.
            if (command && line.IndexOf('\\') >= 0) return true;
            return shorter && line.IndexOf('$') >= 0 && line.Length + previous.Length - replacement.Length > 500;
        }

        private static bool TouchesCommand(string previous, string replacement)
        {
            int first = 0;
            while (first < previous.Length && first < replacement.Length && previous[first] == replacement[first]) first++;
            int tail = 0, limit = Math.Min(previous.Length, replacement.Length);
            while (first + tail < limit && previous[previous.Length - tail - 1] == replacement[replacement.Length - tail - 1])
                tail++;
            for (int i = first; i < replacement.Length - tail; i++)
                if (char.IsLetter(replacement[i])) return true;
            return false;
        }

        private static bool InField(Word.Range range, Word.WdInformation kind)
        {
            object value = range.Information[kind];
            return value == null || Convert.ToInt32(value) != 0;
        }
    }
}
