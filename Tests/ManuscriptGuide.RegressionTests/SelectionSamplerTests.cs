using System;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunWordSamplerTests()
        {
            Run("Word read-only formatting sample rejects mixed, unsupported and nested selections", () =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                try
                {
                    word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                    doc = word.Documents.Add();
                    doc.Content.Text = "alpha 中文\rsecond line";
                    var all = doc.Content;
                    all.Font.NameAscii = "Times New Roman";
                    all.Font.NameOther = "Times New Roman";
                    all.Font.NameFarEast = "宋体";
                    all.Font.Size = 13.5f;
                    var p = all.ParagraphFormat;
                    p.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                    p.LineSpacing = 15f;
                    p.SpaceBeforeAuto = 0;
                    p.SpaceAfterAuto = 0;
                    p.SpaceBefore = 3f;
                    p.SpaceAfter = 0;
                    p.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                    p.CharacterUnitFirstLineIndent = 2f;
                    p.KeepTogether = -1;
                    p.KeepWithNext = 0;
                    p.WidowControl = -1;
                    var first = doc.Paragraphs.First.Range;
                    int end = first.End;
                    doc.Range(end - 1, end).Font.Size = 10; // excluded trailing paragraph mark
                    first.Select();
                    string original = all.Text;
                    doc.Saved = true; // test fixture remains unsaved on disk
                    var sample = SelectionFormatSampler.Read(doc);
                    sample.Validate();
                    AssertTrue(sample.LatinFont == "Times New Roman" &&
                        (sample.EastAsianFont == "宋体" || sample.EastAsianFont == "SimSun") &&
                        sample.FontSize == 13.5f && sample.LineSpacing == 1.25f &&
                        sample.SpaceBefore == 3 && sample.SpaceAfter == 0 && sample.FirstLineChars == 2 &&
                        sample.Alignment == SelectionAlignment.Justify && sample.KeepTogether == true &&
                        sample.KeepWithNext == false && sample.WidowControl == true, "uniform font or paragraph information was lost: " + sample.Describe(1));
                    AssertTrue(doc.Saved && doc.Content.Text == original && word.Selection.Start == 0 &&
                        word.Selection.End == end && doc.Range(end - 1, end).Font.Size == 10,
                        "sampling changed the manuscript or moved the selection");

                    doc.Range(0, 2).Font.Size = 9;
                    doc.Range(0, 2).Font.NameAscii = "Arial";
                    doc.Range(0, 2).Font.NameOther = "Arial";
                    var second = doc.Paragraphs[2].Range.ParagraphFormat;
                    second.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                    second.KeepTogether = 0;
                    second.WidowControl = 0;
                    second.SpaceBefore = 6;
                    second.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceDouble;
                    doc.Range(0, doc.Content.End - 1).Select();
                    sample = SelectionFormatSampler.Read(doc);
                    AssertTrue(sample.LatinFont == null && sample.FontSize == null && sample.Alignment == null &&
                        sample.KeepTogether == null && sample.WidowControl == null && sample.SpaceBefore == null && sample.LineSpacing == null &&
                        sample.SpaceAfter == 0 && sample.KeepWithNext == false,
                        "a mixed field was flattened or a uniform field discarded: " + sample.Describe(2));

                    var initial = doc.Paragraphs.First.Range.ParagraphFormat;
                    initial.SpaceBeforeAuto = -1;
                    initial.SpaceAfterAuto = -1;
                    initial.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceExactly;
                    initial.LineSpacing = 18;
                    initial.LeftIndent = 18;
                    // Word keeps a character indent in preference to a subsequent point value.
                    initial.CharacterUnitFirstLineIndent = 0;
                    initial.FirstLineIndent = -12;
                    doc.Range(0, 5).Select();
                    AssertTrue(doc.Range(0, 5).ParagraphFormat.FirstLineIndent < 0, "hanging indent fixture");
                    sample = SelectionFormatSampler.Read(doc);
                    AssertTrue(sample.LineSpacing == null && sample.FirstLineChars == null &&
                        sample.SpaceBefore == null && sample.SpaceAfter == null,
                        "automatic spacing, exact leading or hanging indent converted to a different format: " + sample.Describe(1));
                    initial.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceAtLeast;
                    AssertTrue(SelectionFormatSampler.Read(doc).LineSpacing == null, "at-least spacing sampled as a multiple");
                    initial.SpaceBeforeAuto = 0;
                    initial.SpaceAfterAuto = 0;
                    initial.LineUnitBefore = 5;
                    initial.LineUnitAfter = 5;
                    initial.CharacterUnitFirstLineIndent = -1;
                    sample = SelectionFormatSampler.Read(doc);
                    AssertTrue(sample.SpaceBefore == null && sample.SpaceAfter == null && sample.FirstLineChars == null,
                        "line-based paragraph spacing or character hanging indent sampled as point spacing or first-line indent");

                    void MustReject(string description)
                    {
                        try { SelectionFormatSampler.Read(doc); }
                        catch (InvalidOperationException) { return; }
                        throw new InvalidOperationException("sampled " + description);
                    }
                    doc.Range(1, 1).Select();
                    MustReject("insertion point");
                    var field = doc.Fields.Add(doc.Range(0, 0), Word.WdFieldType.wdFieldQuote, "\"abcdef\"", false);
                    field.Update();
                    doc.Range(field.Result.Start + 1, field.Result.Start + 4).Select();
                    MustReject("partial field result");
                    field.Delete();
                    var table = doc.Tables.Add(doc.Range(0, 0), 1, 1);
                    table.Cell(1, 1).Range.Text = "abc";
                    doc.Range(0, 2).Select();
                    MustReject("table contents");
                }
                finally
                {
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }
    }
}
