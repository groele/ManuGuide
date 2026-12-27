using System;
using System.Threading;
using System.Threading.Tasks;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunSelectionFormattingTests()
        {
            Run("Widow control preserves explicit false and displays paragraph scope", () =>
            {
                var off = new SelectionFormatOptions { WidowControl = false };
                off.Validate();
                AssertTrue(!off.HasFont && off.HasParagraph && off.Describe(2).Contains("关闭孤行控制") &&
                    off.Describe(2).Contains("2 段") && !off.Matches(new SelectionFormatOptions()) &&
                    !off.Matches(new SelectionFormatOptions { WidowControl = true }), "invalid pagination option");
            });
            Run("Selection formatting validates only the requested properties", () =>
            {
                foreach (var invalid in new[]
                {
                    new SelectionFormatOptions(),
                    new SelectionFormatOptions { FontSize = float.NaN },
                    new SelectionFormatOptions { FontSize = 11.1f },
                    new SelectionFormatOptions { SpaceBefore = -1 },
                    new SelectionFormatOptions { SpaceAfter = float.PositiveInfinity },
                    new SelectionFormatOptions { FirstLineChars = 11 },
                    new SelectionFormatOptions { LineSpacing = 1.01f },
                    new SelectionFormatOptions { Alignment = (SelectionAlignment)99 },
                    new SelectionFormatOptions { LatinFont = "ManuCheck__missing__font" }
                })
                {
                    try { invalid.Validate(); }
                    catch (InvalidOperationException) { continue; }
                    throw new InvalidOperationException("invalid format option passed validation");
                }
                var options = new SelectionFormatOptions { KeepWithNext = false, SpaceAfter = 0, LineSpacing = 1.15f };
                options.Validate();
                string summary = options.Describe(2);
                AssertTrue(summary.Contains("2 段") && summary.Contains("关闭与下段同页") &&
                    summary.Contains("1.15 倍行距") && summary.Contains("段后 0 磅") &&
                    !summary.Contains("段前") && !summary.Contains("西文"), "incomplete or misleading scope");
            });
        }

        private static async Task RejectFormatting(Func<Task> action, string message)
        {
            try { await action(); }
            catch (InvalidOperationException) { return; }
            throw new InvalidOperationException(message);
        }

        private static void RunWordSelectionFormattingTests()
        {
            Run("Word selection typography, paragraph boundaries, one undo and safety checks",
                () => RunDispatcherOperation(async () =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                try
                {
                    word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                    doc = word.Documents.Add();
                    const string original = "alpha beta\rsecond line\rthird line\r";
                    doc.Content.Text = original.TrimEnd('\r');
                    doc.Content.Font.Size = 11;
                    doc.Content.Font.NameAscii = "Calibri";
                    doc.Content.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                    doc.Content.ParagraphFormat.SpaceAfter = 3;
                    doc.Content.ParagraphFormat.WidowControl = 0;
                    doc.Range(0, 1).ParagraphFormat.LineUnitBefore = 1.5f;
                    doc.Range(6, 8).Font.Italic = -1;
                    doc.Range(8, 10).Font.Bold = -1;
                    doc.Range(6, 11).Select();
                    var options = new SelectionFormatOptions
                    {
                        LatinFont = "Times New Roman", FontSize = 13.5f, SpaceAfter = 8, SpaceBefore = 6,
                        LineSpacing = 1.25f, FirstLineChars = 2, Alignment = SelectionAlignment.Justify,
                        KeepWithNext = true, KeepTogether = true, WidowControl = true
                    };
                    var token = CancellationToken.None;
                    var preview = await SelectionFormatting.PreviewAsync(doc, options, token);
                    AssertTrue(preview.Start == 6 && preview.End == 11 && preview.ParagraphCount == 1 &&
                        preview.Summary.Contains("Times New Roman") && preview.Summary.Contains("开启孤行控制"), "wrong selection scope");
                    AssertTrue(doc.Range(6, 10).Font.Size == 11, "preview applied font size");
                    await SelectionFormatting.ApplyAsync(doc, options, preview, token);
                    var para = doc.Range(0, 1).ParagraphFormat;
                    AssertTrue(para.Alignment == Word.WdParagraphAlignment.wdAlignParagraphJustify &&
                        Math.Abs(para.LineSpacing - 15f) < 0.01f && para.SpaceAfter == 8 && para.SpaceBefore == 6 &&
                        Math.Abs(para.CharacterUnitFirstLineIndent - 2) < 0.01f &&
                        para.KeepWithNext == -1 && para.KeepTogether == -1 && para.WidowControl == -1 &&
                        doc.Range(11, 17).ParagraphFormat.WidowControl == 0, "wrong paragraph format");
                    AssertTrue(doc.Range(6, 10).Font.Size == 13.5f && doc.Range(6, 10).Font.NameAscii == "Times New Roman" &&
                        doc.Range(6, 8).Font.Italic == -1 && doc.Range(8, 10).Font.Bold == -1 &&
                        doc.Range(0, 5).Font.Size == 11 && doc.Range(10, 11).Font.Size == 11 &&
                        doc.Range(11, 17).ParagraphFormat.SpaceAfter == 3 && doc.Content.Text == original,
                        "format escaped selection or lost mixed runs");
                    AssertTrue(doc.Undo() && doc.Range(6, 10).Font.Size == 11 &&
                        doc.Range(6, 10).Font.NameAscii == "Calibri" && doc.Range(0, 1).ParagraphFormat.SpaceAfter == 3 &&
                        doc.Range(0, 1).ParagraphFormat.WidowControl == 0 &&
                        doc.Range(0, 1).ParagraphFormat.LineUnitBefore == 1.5f &&
                        doc.Range(0, 1).ParagraphFormat.Alignment == Word.WdParagraphAlignment.wdAlignParagraphLeft &&
                        doc.Content.Text == original, "one native undo did not restore font and paragraph");

                    doc.Range(3, 15).Select();
                    var paragraphs = new SelectionFormatOptions { KeepTogether = false, SpaceAfter = 0 };
                    var multi = await SelectionFormatting.PreviewAsync(doc, paragraphs, token);
                    AssertTrue(multi.ParagraphCount == 2, "wrong paragraph count");
                    await SelectionFormatting.ApplyAsync(doc, paragraphs, multi, token);
                    AssertTrue(doc.Range(0, 1).ParagraphFormat.SpaceAfter == 0 &&
                        doc.Range(12, 13).ParagraphFormat.SpaceAfter == 0 && doc.Range(25, 26).ParagraphFormat.SpaceAfter == 3 &&
                        doc.Range(6, 8).Font.Italic == -1 && doc.Range(8, 10).Font.Bold == -1 && doc.Undo(),
                        "paragraph-only options changed other formatting");

                    doc.Range(6, 10).Select();
                    preview = await SelectionFormatting.PreviewAsync(doc, options, token);
                    options.WidowControl = false;
                    await RejectFormatting(() => SelectionFormatting.ApplyAsync(doc, options, preview, token), "changed widow control");
                    options.WidowControl = true;
                    options.FontSize = 14;
                    await RejectFormatting(() => SelectionFormatting.ApplyAsync(doc, options, preview, token), "changed options");
                    options.FontSize = 13.5f;
                    doc.Range(0, 5).Select();
                    await RejectFormatting(() => SelectionFormatting.ApplyAsync(doc, options, preview, token), "changed selection");
                    doc.Range(0, 1).Text = "x";
                    doc.Range(6, 10).Select();
                    await RejectFormatting(() => SelectionFormatting.ApplyAsync(doc, options, preview, token), "changed paragraph");
                    AssertTrue(doc.Content.Text.StartsWith("xlpha") && doc.Range(6, 10).Font.Size == 11,
                        "rejection modified prior user action");
                    var other = word.Documents.Add();
                    try
                    {
                        other.Content.Text = original.TrimEnd('\r');
                        other.Range(6, 10).Select();
                        await RejectFormatting(() => SelectionFormatting.ApplyAsync(doc, options, preview, token), "inactive document");
                        await RejectFormatting(() => SelectionFormatting.ApplyAsync(other, options, preview, token), "other document");
                    }
                    finally { other.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }

                    doc.Activate();
                    var fontOnly = new SelectionFormatOptions { FontSize = 12 };
                    Func<Task> inspect = () => SelectionFormatting.PreviewAsync(doc, fontOnly, token);
                    doc.Range(0, 0).Select();
                    await RejectFormatting(inspect, "insertion point");
                    doc.Content.Text = "Sample $xy$\rReferences\rExample reference";
                    doc.Range(8, 9).Select();
                    await RejectFormatting(inspect, "LaTeX interior");
                    doc.Range(24, 27).Select();
                    await RejectFormatting(inspect, "reference section");
                    doc.Range(0, 3).Select();
                    await RejectFormatting(() => SelectionFormatting.PreviewAsync(doc, paragraphs, token),
                        "paragraph included protected formula");
                    await inspect(); // Font-only action does not include the rest of its paragraph.
                    var field = doc.Fields.Add(doc.Range(0, 0), Word.WdFieldType.wdFieldQuote, "\"abcdef\"", false);
                    field.Update();
                    AssertTrue(field.Result.Text.Length >= 4, "field fixture");
                    doc.Range(field.Result.Start + 1, field.Result.Start + 4).Select();
                    await RejectFormatting(inspect, "partial selection inside a field");
                    field.Delete();
                    doc.Content.Text = "inside a control";
                    var control = doc.ContentControls.Add(Word.WdContentControlType.wdContentControlRichText, doc.Range(0, 10));
                    doc.Range(1, 3).Select();
                    await RejectFormatting(inspect, "content control interior");
                    control.Delete(false);
                    var table = doc.Tables.Add(doc.Range(0, 0), 1, 1);
                    table.Cell(1, 1).Range.Text = "abc";
                    doc.Range(0, 2).Select();
                    await RejectFormatting(inspect, "table cell");
                    table.Delete();
                    doc.Content.Text = "x+y denotes a sum";
                    var math = doc.OMaths.Add(doc.Range(0, 3));
                    doc.Range(math.Start + 1, math.Start + 2).Select();
                    await RejectFormatting(inspect, "native equation interior");
                    doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges);
                    doc = word.Documents.Add();
                    doc.Content.Text = "中文 and Latin";
                    doc.Range(0, 2).Select();
                    var asian = new SelectionFormatOptions { EastAsianFont = "宋体", LineSpacing = 1.5f };
                    var oriental = await SelectionFormatting.PreviewAsync(doc, asian, token);
                    using (var cancellation = new CancellationTokenSource())
                    {
                        cancellation.Cancel();
                        bool cancelled = false;
                        try { await SelectionFormatting.ApplyAsync(doc, asian, oriental, cancellation.Token); }
                        catch (OperationCanceledException) { cancelled = true; }
                        AssertTrue(cancelled, "cancelled plan was applied");
                    }
                    var record = word.UndoRecord;
                    record.StartCustomRecord("External operation");
                    try
                    {
                        await RejectFormatting(() => SelectionFormatting.ApplyAsync(doc, asian, oriental, token),
                            "nested undo transaction");
                        AssertTrue(record.IsRecordingCustomRecord, "closed external transaction");
                    }
                    finally { record.EndCustomRecord(); }
                    doc.TrackRevisions = true;
                    await SelectionFormatting.ApplyAsync(doc, asian, oriental, token);
                    string farEast = doc.Range(0, 2).Font.NameFarEast;
                    AssertTrue((farEast == "宋体" || farEast == "SimSun") &&
                        doc.Range(0, 1).ParagraphFormat.LineSpacingRule == Word.WdLineSpacing.wdLineSpace1pt5 &&
                        doc.TrackRevisions && doc.Content.Text == "中文 and Latin\r", "East Asian font or revision mode");
                    doc.TrackRevisions = false;
                    doc.Content.Text = "uneditable text";
                    doc.Range(0, 3).Select();
                    doc.Protect(Word.WdProtectionType.wdAllowOnlyReading, NoReset: true);
                    await RejectFormatting(inspect, "protected document");
                }
                finally
                {
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            }));
        }
    }
}
