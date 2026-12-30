using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Media;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    // Keep the dropdowns and Word's localized font names on the same installed set.
    internal sealed class LocalFontFamilies
    {
        private static readonly Lazy<LocalFontFamilies> installed = new Lazy<LocalFontFamilies>(() => new LocalFontFamilies());
        internal static LocalFontFamilies Current => installed.Value;
        private readonly Dictionary<string, string> aliases = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        internal IReadOnlyList<string> Names { get; }

        private LocalFontFamilies()
        {
            var chinese = System.Windows.Markup.XmlLanguage.GetLanguage("zh-CN");
            var english = System.Windows.Markup.XmlLanguage.GetLanguage("en-US");
            foreach (var family in Fonts.SystemFontFamilies)
            {
                // WPF also supplies virtual fallback families such as Global Sans Serif.
                if (family.FamilyMaps.Count != 0) continue;
                var names = family.FamilyNames;
                if (!names.TryGetValue(chinese, out string display) && !names.TryGetValue(english, out display))
                    display = names.Values.FirstOrDefault();
                if (string.IsNullOrWhiteSpace(display) || display.StartsWith("@", StringComparison.Ordinal)) continue;
                foreach (var name in names.Values)
                    if (!string.IsNullOrWhiteSpace(name)) aliases[name] = display;
            }
            Names = aliases.Values.Distinct(StringComparer.OrdinalIgnoreCase)
                .OrderBy(name => name, StringComparer.CurrentCultureIgnoreCase).ToList().AsReadOnly();
        }

        internal string Resolve(string name) =>
            name != null && aliases.TryGetValue(name, out string display) ? display : null;
    }

    internal sealed partial class SelectionFormatOptions
    {
        partial void ValidateInstalledFonts()
        {
            foreach (string family in new[] { LatinFont, EastAsianFont })
                if (family != null && LocalFontFamilies.Current.Resolve(family) == null)
                    throw new InvalidOperationException("请使用本机已安装的字体。");
        }
    }

    internal sealed class SelectionFormatPreview
    {
        public int Start { get; }
        public int End { get; }
        public int ParagraphCount { get; }
        public string Summary { get; }
        internal int AreaStart { get; }
        internal int AreaEnd { get; }
        private readonly Word.Document owner;
        private readonly string text;
        private readonly SelectionFormatOptions settings;

        internal SelectionFormatPreview(Word.Document doc, Word.Range selected, Word.Range area, SelectionFormatOptions options)
        {
            owner = doc;
            Start = selected.Start;
            End = selected.End;
            AreaStart = area.Start;
            AreaEnd = area.End;
            text = area.Text;
            settings = options.Copy();
            ParagraphCount = area.Paragraphs.Count;
            Summary = settings.Describe(ParagraphCount);
        }

        internal bool Matches(SelectionFormatPreview other) =>
            other != null && ReferenceEquals(owner, other.owner) && Start == other.Start && End == other.End &&
            AreaStart == other.AreaStart && AreaEnd == other.AreaEnd && text == other.text &&
            ParagraphCount == other.ParagraphCount && settings.Matches(other.settings);
    }

    internal static class SelectionFormatting
    {
        private const string Changed = "文稿、选区或排版设置已变化，请重新预览。";

        private static SelectionFormatPreview Inspect(Word.Document doc, SelectionFormatOptions options)
        {
            if (doc == null || !ReferenceEquals(doc, doc.Application.ActiveDocument))
                throw new InvalidOperationException("请先激活要排版的文稿。");
            if (doc.ReadOnly || doc.ProtectionType != Word.WdProtectionType.wdNoProtection)
                throw new InvalidOperationException("文稿只读或已启用编辑限制。");
            var selection = doc.Application.Selection;
            if (selection.Type != Word.WdSelectionType.wdSelectionNormal ||
                selection.StoryType != Word.WdStoryType.wdMainTextStory)
                throw new InvalidOperationException("请在正文中连续选择要排版的文字。");
            var selected = selection.Range.Duplicate;
            if (selected.Start >= selected.End || string.IsNullOrWhiteSpace(selected.Text))
                throw new InvalidOperationException("请先选择正文文字。");

            // Word applies paragraph properties to every touched paragraph. Inspect the full
            // affected area, even where the user selected just the middle of one sentence.
            Word.Range area = selected;
            if (options.HasParagraph)
            {
                int first = doc.Range(selected.Start, selected.Start).Paragraphs.First.Range.Start;
                int last = doc.Range(selected.End - 1, selected.End).Paragraphs.First.Range.End;
                area = doc.Range(first, last);
            }
            if (area.Tables.Count != 0 || area.InlineShapes.Count != 0 || area.OMaths.Count != 0 ||
                area.Fields.Count != 0 || area.ContentControls.Count != 0 ||
                doc.Range(area.Start, area.Start + 1).ParentContentControl != null ||
                doc.Range(area.End - 1, area.End).ParentContentControl != null)
                throw new InvalidOperationException("排版范围内含表格、嵌入对象、公式、域或内容控件，请缩小选区。");
            return new SelectionFormatPreview(doc, selected, area, options);
        }

        public static async Task<SelectionFormatPreview> PreviewAsync(Word.Document doc,
            SelectionFormatOptions options, CancellationToken token)
        {
            token.ThrowIfCancellationRequested();
            var plan = options?.Copy() ?? throw new InvalidOperationException("请选择排版设置。");
            plan.Validate();
            var before = Inspect(doc, plan);
            // Word Range.Text omits field instructions. Use the scanner's positioned text
            // even when a selection is strictly inside a citation's displayed result.
            var safety = new PluginSettings();
            safety.EnabledRules["global.filter_references_and_citations"] = true;
            safety.EnabledRules["global.skip_latex_formula_regions"] = true;
            using (SettingsManager.UseReadSnapshot(safety))
            {
                var ranges = await ProtectedRangeService.GetProtectedRangesAsync(doc, doc.Content.Text, token);
                token.ThrowIfCancellationRequested();
                if (ProtectedRangeService.IntersectsAnyRange(ranges, before.AreaStart, before.AreaEnd))
                    throw new InvalidOperationException("排版范围包含域、公式或参考文献，请缩小选区。");
            }
            if (!plan.Matches(options) || !before.Matches(Inspect(doc, plan)))
                throw new InvalidOperationException(Changed);
            return before;
        }

        public static async Task ApplyAsync(Word.Document doc, SelectionFormatOptions options,
            SelectionFormatPreview preview, CancellationToken token, Action writing = null)
        {
            if (preview == null) throw new InvalidOperationException("请先预览排版范围。");
            var current = await PreviewAsync(doc, options, token);
            token.ThrowIfCancellationRequested();
            if (!preview.Matches(current)) throw new InvalidOperationException(Changed);

            // No yielding or cancellation beyond this point. Word's undo stack has no
            // reliable transaction ID, so never call Undo on an unknown previous edit.
            var undo = doc.Application.UndoRecord;
            if (undo.IsRecordingCustomRecord)
                throw new InvalidOperationException("Word 正在执行其他操作，请稍后重试。");
            undo.StartCustomRecord("ManuCheck 选区排版");
            try
            {
                try
                {
                    writing?.Invoke();
                    if (options.HasFont) ApplyFont(doc.Range(current.Start, current.End), options);
                    if (options.HasParagraph)
                        ApplyParagraph(doc.Range(current.AreaStart, current.AreaEnd).ParagraphFormat, options);
                }
                finally { undo.EndCustomRecord(); }
            }
            catch (Exception error)
            {
                throw new InvalidOperationException("Word 未能完成排版。请检查选区，若已有部分更改，可在 Word 中撤销“ManuCheck 选区排版”。", error);
            }
            finally
            {
                DocumentStateManager.InvalidateDocument(doc);
                ProtectedRangeService.InvalidateCache();
            }
        }

        private static void ApplyFont(Word.Range range, SelectionFormatOptions options)
        {
            // Exclude a trailing paragraph mark so subsequent typing keeps its prior font.
            if (range.Text.EndsWith("\r", StringComparison.Ordinal)) range.End--;
            var font = range.Font;
            if (options.LatinFont != null)
            {
                font.NameAscii = options.LatinFont;
                font.NameOther = options.LatinFont;
            }
            if (options.EastAsianFont != null) font.NameFarEast = options.EastAsianFont;
            if (options.FontSize.HasValue) font.Size = options.FontSize.Value;
        }

        private static void ApplyParagraph(Word.ParagraphFormat format, SelectionFormatOptions options)
        {
            if (options.Alignment.HasValue)
                format.Alignment = new[] { Word.WdParagraphAlignment.wdAlignParagraphLeft,
                    Word.WdParagraphAlignment.wdAlignParagraphCenter, Word.WdParagraphAlignment.wdAlignParagraphRight,
                    Word.WdParagraphAlignment.wdAlignParagraphJustify }[(int)options.Alignment.Value];
            if (options.LineSpacing.HasValue)
            {
                float lines = options.LineSpacing.Value;
                if (lines == 1) format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceSingle;
                else if (lines == 1.5f) format.LineSpacingRule = Word.WdLineSpacing.wdLineSpace1pt5;
                else if (lines == 2) format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceDouble;
                else
                {
                    format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                    format.LineSpacing = 12f * lines; // Word defines one line as 12 points here.
                }
            }
            if (options.SpaceBefore.HasValue)
            {
                // Word gives line-based spacing priority over a point value.
                format.SpaceBeforeAuto = 0;
                format.LineUnitBefore = 0;
                format.SpaceBefore = options.SpaceBefore.Value;
            }
            if (options.SpaceAfter.HasValue)
            {
                format.SpaceAfterAuto = 0;
                format.LineUnitAfter = 0;
                format.SpaceAfter = options.SpaceAfter.Value;
            }
            if (options.FirstLineChars.HasValue) format.CharacterUnitFirstLineIndent = options.FirstLineChars.Value;
            if (options.KeepWithNext.HasValue) format.KeepWithNext = options.KeepWithNext.Value ? -1 : 0;
            if (options.KeepTogether.HasValue) format.KeepTogether = options.KeepTogether.Value ? -1 : 0;
            if (options.WidowControl.HasValue) format.WidowControl = options.WidowControl.Value ? -1 : 0;
        }
    }
}
