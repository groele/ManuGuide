using System;
using System.Runtime.InteropServices;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    /// <summary>Read only properties that the selection formatter can reproduce losslessly.</summary>
    internal static class SelectionFormatSampler
    {
        internal static SelectionFormatOptions Read(Word.Document doc)
        {
            if (doc == null || !ReferenceEquals(doc, doc.Application.ActiveDocument))
                throw new InvalidOperationException("请先激活要取样的文稿。");
            var selection = doc.Application.Selection;
            if (selection.Type != Word.WdSelectionType.wdSelectionNormal ||
                selection.StoryType != Word.WdStoryType.wdMainTextStory)
                throw new InvalidOperationException("请在正文中连续选择要取样的文字。");

            var range = selection.Range.Duplicate;
            string text = range.Text;
            if (range.Start >= range.End || string.IsNullOrWhiteSpace(text))
                throw new InvalidOperationException("请先选择要取样的正文文字。");
            // Fields.Count can be zero inside a field's displayed result. Check the two
            // endpoints as well as complete objects, without walking the document or runs.
            if (range.Tables.Count != 0 || range.OMaths.Count != 0 || range.InlineShapes.Count != 0 ||
                range.Fields.Count != 0 || range.ContentControls.Count != 0 ||
                IsNested(doc.Range(range.Start, range.Start + 1)) || IsNested(doc.Range(range.End - 1, range.End)))
                throw new InvalidOperationException("取样范围含表格、对象、公式、域或内容控件。请只选择普通正文。");

            // Mirror ApplyFont's exclusion of the trailing paragraph mark on a duplicate.
            // Aggregate Range properties return wdUndefined / blank for mixed selections.
            if (text.EndsWith("\r", StringComparison.Ordinal)) range.End--;
            var font = range.Font;
            var paragraph = range.ParagraphFormat;
            return new SelectionFormatOptions
            {
                LatinFont = Sample(() =>
                {
                    string name = font.NameAscii;
                    // ApplyFont writes both names. Do not collapse two distinct font slots.
                    return string.Equals(name, font.NameOther, StringComparison.OrdinalIgnoreCase) ? name : null;
                }, n => new SelectionFormatOptions { LatinFont = n }),
                EastAsianFont = Sample(() => font.NameFarEast, n => new SelectionFormatOptions { EastAsianFont = n }),
                FontSize = Sample<float?>(() => font.Size, n => new SelectionFormatOptions { FontSize = n }),
                LineSpacing = Sample(() => LineSpacing(paragraph), n => new SelectionFormatOptions { LineSpacing = n }),
                SpaceBefore = Sample(() => paragraph.SpaceBeforeAuto == 0 && paragraph.LineUnitBefore == 0
                    ? (float?)paragraph.SpaceBefore : null,
                    n => new SelectionFormatOptions { SpaceBefore = n }),
                SpaceAfter = Sample(() => paragraph.SpaceAfterAuto == 0 && paragraph.LineUnitAfter == 0
                    ? (float?)paragraph.SpaceAfter : null,
                    n => new SelectionFormatOptions { SpaceAfter = n }),
                FirstLineChars = Sample(() => FirstLine(paragraph), n => new SelectionFormatOptions { FirstLineChars = n }),
                Alignment = Sample(() => Alignment(paragraph.Alignment)),
                KeepTogether = Sample(() => Toggle(paragraph.KeepTogether)),
                WidowControl = Sample(() => Toggle(paragraph.WidowControl)),
                KeepWithNext = Sample(() => Toggle(paragraph.KeepWithNext))
            };
        }

        private static bool IsNested(Word.Range point) =>
            point.ParentContentControl != null ||
            Convert.ToBoolean(point.Information[Word.WdInformation.wdInFieldCode]) ||
            Convert.ToBoolean(point.Information[Word.WdInformation.wdInFieldResult]) ||
            Convert.ToBoolean(point.Information[Word.WdInformation.wdWithInTable]);

        // Each property is independent. Reuse the formatter's exact step, range and font
        // validation so an unavailable theme font cannot invalidate a usable paragraph.
        private static T Sample<T>(Func<T> read, Func<T, SelectionFormatOptions> option = null)
        {
            try
            {
                T value = read();
                if (option != null && !ReferenceEquals(value, null)) option(value).Validate();
                return value;
            }
            catch (COMException) { return default(T); }
            catch (InvalidOperationException) { return default(T); }
        }

        private static float? FirstLine(Word.ParagraphFormat paragraph)
        {
            float points = paragraph.FirstLineIndent;
            if (points < 0 || points == (int)Word.WdConstants.wdUndefined) return null;
            float characters = paragraph.CharacterUnitFirstLineIndent;
            return characters == 0 && points > 0 ? null : (float?)characters;
        }

        private static float? LineSpacing(Word.ParagraphFormat paragraph)
        {
            switch (paragraph.LineSpacingRule)
            {
                case Word.WdLineSpacing.wdLineSpaceSingle: return 1;
                case Word.WdLineSpacing.wdLineSpace1pt5: return 1.5f;
                case Word.WdLineSpacing.wdLineSpaceDouble: return 2;
                case Word.WdLineSpacing.wdLineSpaceMultiple: return paragraph.LineSpacing / 12f;
                default: return null; // Mixed, exact or at-least point spacing.
            }
        }

        private static SelectionAlignment? Alignment(Word.WdParagraphAlignment value)
        {
            switch (value)
            {
                case Word.WdParagraphAlignment.wdAlignParagraphLeft: return SelectionAlignment.Left;
                case Word.WdParagraphAlignment.wdAlignParagraphCenter: return SelectionAlignment.Center;
                case Word.WdParagraphAlignment.wdAlignParagraphRight: return SelectionAlignment.Right;
                case Word.WdParagraphAlignment.wdAlignParagraphJustify: return SelectionAlignment.Justify;
                default: return null;
            }
        }

        private static bool? Toggle(int value) => value == 0 ? false : value == -1 ? (bool?)true : null;
    }
}
