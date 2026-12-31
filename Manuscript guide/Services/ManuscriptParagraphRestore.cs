using System;
using System.Globalization;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    // A preview contains immutable values only. Never keep a live Word selection
    // across the confirmation dialog or preparation of a recovery point.
    internal sealed class ManuscriptParagraphRestore
    {
        internal string DocumentPath { get; }
        internal string Original { get; }
        internal string Candidate { get; }
        private readonly int window, start, end, paragraphStart;
        private readonly string paragraph;

        private const string Changed = "活动稿件、选区或原文已变化。请重新选择文字并预览。";
        private const string SelectText = "请先在 Word 正文的同一段中选中文字，再打开稿件版本。";

        private ManuscriptParagraphRestore(string path, string candidate, int window, int start, int end,
            string original, string paragraph, int paragraphStart)
        {
            DocumentPath = path;
            Candidate = candidate;
            this.window = window;
            this.start = start;
            this.end = end;
            Original = original;
            this.paragraph = paragraph;
            this.paragraphStart = paragraphStart;
        }

        internal static bool IsPlainText(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (char.IsSurrogatePair(text, i)) { i++; continue; }
                if (char.IsSurrogate(c) || (char.IsControl(c) && c != '\t') || c == '\u2028' || c == '\u2029' ||
                    c == '\uFFFC' || c == '\uFFFE' || c == '\uFFFF') return false;
            }
            return true;
        }

        // Word and the comparison index use UTF-16 positions. Keep a base and its
        // diacritics, variation selectors, emoji modifiers and joined glyphs together.
        internal static int Boundary(string text, int offset)
        {
            if (offset >= text.Length) return text.Length;
            while (offset > 0)
            {
                if (char.IsLowSurrogate(text[offset])) { offset--; continue; }
                var kind = CharUnicodeInfo.GetUnicodeCategory(text, offset);
                if (kind != UnicodeCategory.NonSpacingMark && kind != UnicodeCategory.SpacingCombiningMark &&
                    kind != UnicodeCategory.EnclosingMark && text[offset] != '\u200D' && text[offset - 1] != '\u200D' &&
                    !(text[offset] == '\uD83C' && offset + 1 < text.Length &&
                      text[offset + 1] >= '\uDFFB' && text[offset + 1] <= '\uDFFF')) break;
                offset--;
            }
            return offset;
        }

        internal static string ExpectedParagraph(string paragraph, int offset, string original, string candidate)
        {
            int end = offset + original.Length;
            if (offset < 0 || end > paragraph.Length || string.CompareOrdinal(paragraph, offset, original, 0, original.Length) != 0)
                throw new InvalidOperationException(Changed);
            if (Boundary(paragraph, offset) != offset || Boundary(paragraph, end) != end)
                throw new InvalidOperationException("选区截断了组合字符，请重新选择完整文字。");
            var expected = paragraph.Substring(0, offset) + candidate + paragraph.Substring(end);
            if (Boundary(expected, offset) != offset || Boundary(expected, offset + candidate.Length) != offset + candidate.Length)
                throw new InvalidOperationException("来源文字会改变选区外的组合字符，请改用复制本段。");
            return expected;
        }

        private static bool HasBookmark(Word.Range area)
        {
            // Cross-reference targets such as _Ref123 are hidden by default.
            // Word's transient navigation bookmark does not describe manuscript content.
            var marks = area.Bookmarks;
            bool shown = marks.ShowHidden;
            try
            {
                if (!shown) marks.ShowHidden = true;
                foreach (Word.Bookmark mark in marks)
                    if (!string.Equals(mark.Name, "_GoBack", StringComparison.OrdinalIgnoreCase)) return true;
                return false;
            }
            finally { if (!shown) marks.ShowHidden = false; }
        }

        private static ManuscriptParagraphRestore Inspect(Word.Document doc, string path, string candidate)
        {
            if (doc == null || !ReferenceEquals(doc.Application.ActiveDocument, doc) ||
                !string.Equals(doc.FullName, path, StringComparison.OrdinalIgnoreCase)) throw new InvalidOperationException(Changed);
            if (!WordWriteGuard.TryValidateDocument(doc, out string reason)) throw new InvalidOperationException(reason);
            if (string.IsNullOrEmpty(doc.Path) || !path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
                DocumentBackupService.IsCloudPath(path) || path.StartsWith(@"\\") || !File.Exists(path) ||
                !new DocumentBackupService.WordSource(doc).CanExportDocx)
                throw new InvalidOperationException("请使用已保存到本机、可创建恢复点的普通 DOCX 稿件。");
            if (doc.TrackRevisions || doc.Final)
                throw new InvalidOperationException("修订模式或标记为最终状态的文档不能直接恢复选区。");
            var selection = doc.Application.Selection;
            if (selection.Type != Word.WdSelectionType.wdSelectionNormal ||
                selection.StoryType != Word.WdStoryType.wdMainTextStory) throw new InvalidOperationException(SelectText);
            var range = selection.Range.Duplicate;
            int start = range.Start, end = range.End;
            string original = range.Text;
            if (string.IsNullOrWhiteSpace(original) || end - start != original.Length)
                throw new InvalidOperationException(SelectText);
            // Word often selects the paragraph mark with a complete paragraph.
            // Keep the actual selection endpoints for validation, but never replace that mark.
            if (original.EndsWith("\r", StringComparison.Ordinal))
            {
                original = original.Substring(0, original.Length - 1);
                range.End = end - 1;
            }
            if (!IsPlainText(original) || range.Paragraphs.Count != 1) throw new InvalidOperationException(SelectText);
            if (original == candidate) throw new InvalidOperationException("来源文字与当前选区相同，无需恢复。");
            var area = range.Paragraphs.First.Range;
            if (area.Tables.Count != 0 || area.Fields.Count != 0 || area.OMaths.Count != 0 ||
                area.InlineShapes.Count != 0 || (doc.Shapes.Count != 0 && area.ShapeRange.Count != 0) ||
                area.ContentControls.Count != 0 || area.Hyperlinks.Count != 0 ||
                area.Footnotes.Count != 0 || area.Endnotes.Count != 0 || area.Comments.Count != 0 ||
                HasBookmark(area) || area.Revisions.Count != 0 || range.Font.Hidden != 0 || area.Font.Hidden != 0 ||
                doc.Range(start, start + 1).ParentContentControl != null ||
                doc.Range(range.End - 1, range.End).ParentContentControl != null)
                throw new InvalidOperationException("选区所在段落含表格、批注、修订、书签、隐藏文字或其他复杂结构。请改用复制本段。");
            const int mixed = (int)Word.WdConstants.wdUndefined;
            var font = range.Font;
            if (font.Italic == mixed || font.Bold == mixed || font.Subscript == mixed || font.Superscript == mixed ||
                (int)font.Underline == mixed || font.Size == mixed || (int)font.Color == mixed ||
                (int)range.HighlightColorIndex == mixed || string.IsNullOrEmpty(font.Name))
                throw new InvalidOperationException("选区包含混合字符格式（如斜体、角标或高亮），纯文本恢复会丢失原格式。请改用复制本段。");
            var safety = new PluginSettings();
            safety.EnabledRules["global.filter_references_and_citations"] = true;
            safety.EnabledRules["global.skip_latex_formula_regions"] = true;
            using (SettingsManager.UseReadSnapshot(safety))
            {
                ProtectedRangeService.InvalidateCache();
                if (!WordWriteGuard.TryValidateTarget(doc, range, start, original, out reason))
                    throw new InvalidOperationException(reason);
            }
            return new ManuscriptParagraphRestore(path, candidate, doc.Application.ActiveWindow.Hwnd, start, end,
                original, area.Text, area.Start);
        }

        private void Recheck(Word.Document doc)
        {
            var current = Inspect(doc, DocumentPath, Candidate);
            if (window != current.window || start != current.start || end != current.end || paragraphStart != current.paragraphStart ||
                Original != current.Original || paragraph != current.paragraph) throw new InvalidOperationException(Changed);
        }

        internal static async Task<bool> RestoreAsync(Word.Document doc, string path, string candidate,
            Func<ManuscriptParagraphRestore, bool> confirm, Func<CancellationToken, Task<bool>> createPoint,
            CancellationToken token, Action writing = null)
        {
            token.ThrowIfCancellationRequested();
            if (!IsPlainText(candidate)) throw new InvalidOperationException("请选择单段纯文本。");
            if (confirm == null || createPoint == null) throw new InvalidOperationException("恢复前必须预览并创建恢复点。");
            var preview = Inspect(doc, path, candidate);
            string expected = ExpectedParagraph(preview.paragraph, preview.start - preview.paragraphStart, preview.Original, candidate);
            if (!confirm(preview)) return false;
            token.ThrowIfCancellationRequested();
            preview.Recheck(doc);
            if (!await createPoint(token))
                throw new InvalidOperationException("未能创建恢复点，选区未改动。");
            token.ThrowIfCancellationRequested();
            preview.Recheck(doc);
            token.ThrowIfCancellationRequested();
            var undo = doc.Application.UndoRecord;
            if (undo.IsRecordingCustomRecord) throw new InvalidOperationException("Word 正在执行其他操作，请稍后重试。");
            // One synchronous assignment in one user-visible undo record. Never
            // automatically undo an unknown earlier edit on a COM failure.
            undo.StartCustomRecord("ManuGuide 恢复选区");
            try
            {
                try
                {
                    writing?.Invoke();
                    doc.Range(preview.start, preview.start + preview.Original.Length).Text = candidate;
                    // A successful COM setter alone cannot prove that a long or mixed
                    // script insertion reached Word intact or preserved adjacent text.
                    var actual = doc.Range(preview.start, preview.start).Paragraphs.First.Range;
                    if (actual.Start != preview.paragraphStart || !string.Equals(actual.Text, expected, StringComparison.Ordinal))
                        throw new InvalidOperationException("写入后的段落与预览不一致。");
                }
                finally { undo.EndCustomRecord(); }
            }
            catch (Exception error)
            {
                throw new InvalidOperationException("Word 未能完成恢复。请核对选区，必要时撤销“ManuGuide 恢复选区”或使用恢复点。", error);
            }
            finally
            {
                DocumentStateManager.InvalidateDocument(doc);
                ProtectedRangeService.InvalidateCache();
            }
            return true;
        }
    }
}
