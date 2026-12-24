using System;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunCorrectionTests()
        {
            Run("Mixed Unicode formula normalization", () =>
            {
                AssertEqual("SO42-", SubscriptFormatter.ConvertToAsciiText("SO₄²⁻", "unit"), "sulfate charge");
                AssertEqual("MoSx", SubscriptFormatter.ConvertToAsciiText("MoSₓ", "chemical"), "variable stoichiometry");
                AssertEqual("3cm⁻²", SubscriptFormatter.ConvertToUnicodeSubSup("3cm-2", "unit"), "exponent prefix");
                AssertEqual("Al₁₂O₃", SubscriptFormatter.ConvertToUnicodeSubSup("Al12O3", "chemical"), "formula digits");
            });
        }

        private static void RunWordCorrectionTests()
        {
            Run("Word edit conflicts, mixed fonts and exact script markers", () =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                var tracker = CorrectionTracker.Instance;
                try
                {
                    doc = app.Documents.Add();
                    using (SettingsManager.UseReadSnapshot(new PluginSettings { UseNativeSubscript = true }))
                    {
                        doc.Content.Text = "300K tail";
                        string id = Guid.NewGuid().ToString("N");
                        string name = tracker.CreateBookmark(doc, id, doc.Range(0, 4), "data", true);
                        AssertTrue(name != null, "data bookmark");
                        doc.Range(1, 2).Text = "5";
                        doc.Bookmarks.Add(name, doc.Range(0, 4));
                        AssertTrue(!tracker.ExecuteTextCorrection(doc, id, "data", "300 K"), "overwrote edited source");
                        AssertEqual("350K", doc.Range(0, 4).Text, "edited source changed");
                        doc.Range(1, 2).Text = "0";
                        doc.Bookmarks.Add(name, doc.Range(0, 4));
                        AssertTrue(tracker.ExecuteTextCorrection(doc, id, "data", "300 K"), "space insertion");
                        AssertTrue(!tracker.ExecuteTextCorrection(doc, id, "data", "300  K"), "overwrote backup");
                        doc.Range(1, 2).Text = "7";
                        doc.Bookmarks.Add(name, doc.Range(0, 5));
                        AssertTrue(!tracker.ExecuteUndo(doc, id, "data", true), "overwrote manual change");
                        AssertEqual("370 K", doc.Range(0, 5).Text, "manual edit lost");
                        AssertTrue(tracker.CanUndo(doc, id), "failed undo consumed backup");
                        doc.Range(1, 2).Text = "0";
                        doc.Bookmarks.Add(name, doc.Range(0, 5));
                        AssertTrue(tracker.ExecuteUndo(doc, id, "data", true), "retry after conflict");
                        AssertEqual("300K tail\r", doc.Content.Text, "undo changed neighboring text");

                        doc.Content.Text = "SO₄²⁻ MoSₓ V_{th} Al12O3";
                        doc.Content.Font.Subscript = 0;
                        doc.Content.Font.Superscript = 0;
                        doc.Content.Font.Italic = 0;
                        string originalText = doc.Content.Text;
                        string sulfate = ApplyScriptIssue(doc, "SO₄²⁻", "SO42-", "UnicodeSubscript");
                        AssertTrue(doc.Range(2, 3).Font.Subscript != 0 && doc.Range(2, 3).Font.Superscript == 0 &&
                            doc.Range(3, 5).Font.Superscript != 0 && doc.Range(3, 5).Font.Subscript == 0, "mixed charge");
                        AssertTrue(tracker.ExecuteUndo(doc, sulfate, "sub", true), "charge undo");
                        string variable = ApplyScriptIssue(doc, "MoSₓ", "MoSx", "UnicodeSubscript");
                        AssertTrue(doc.Range(9, 10).Font.Subscript != 0, "variable subscript missing");
                        AssertTrue(tracker.ExecuteUndo(doc, variable, "sub", true), "variable undo");
                        string desc = ApplyScriptIssue(doc, "V_{th}", "Vth", "LaTeXStyleClean");
                        AssertTrue(doc.Range(11, 12).Font.Subscript == 0 && doc.Range(12, 14).Font.Subscript != 0,
                            "LaTeX subscript suffix");
                        AssertTrue(tracker.ExecuteUndo(doc, desc, "sub", true), "LaTeX undo");
                        AssertEqual(originalText, doc.Content.Text, "script undo changed text");

                        int offset = originalText.IndexOf("Al12O3", StringComparison.Ordinal);
                        doc.Range(offset, offset + 2).Font.Italic = 1;
                        doc.Range(offset + 2, offset + 3).Font.Subscript = 1;
                        doc.Range(offset + 4, offset + 5).Font.Bold = 1;
                        string mixed = ApplyScriptIssue(doc, "Al12O3", "Al12O3", "ChemicalSubscriptMissing");
                        doc.Range(offset + 5, offset + 6).Font.Subscript = 0;
                        AssertTrue(!tracker.ExecuteUndo(doc, mixed, "sub", true), "ignored format conflict");
                        doc.Range(offset + 5, offset + 6).Font.Subscript = 1;
                        AssertTrue(tracker.ExecuteUndo(doc, mixed, "sub", true), "mixed font undo");
                        AssertTrue(doc.Range(offset, offset + 2).Font.Italic != 0 &&
                            doc.Range(offset + 2, offset + 3).Font.Subscript != 0 &&
                            doc.Range(offset + 3, offset + 6).Font.Subscript == 0 &&
                            doc.Range(offset + 4, offset + 5).Font.Bold != 0, "lost original runs");
                        AssertEqual(originalText, doc.Content.Text, "format-only rewrite");
                    }
                }
                finally
                {
                    if (doc != null) tracker.Clear(doc);
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }

        private static string ApplyScriptIssue(Word.Document doc, string source, string replacement, string subtype)
        {
            int start = doc.Content.Text.IndexOf(source, StringComparison.Ordinal);
            var issue = new IssueItem
            {
                IssueId = Guid.NewGuid().ToString("N"), Type = "sub", Subtype = subtype,
                Start = start, End = start + source.Length, OriginalText = source, RecommendFix = replacement
            };
            var tracker = CorrectionTracker.Instance;
            AssertTrue(start >= 0 && tracker.CreateBookmark(doc, issue.IssueId, doc.Range(start, issue.End), "sub", true) != null,
                "missing subscript anchor");
            // The VSTO assembly embeds the Word interop types used in Action<Range>.
            var action = typeof(CorrectionActionResolver).GetMethod("Resolve").Invoke(null, new object[] { issue, doc });
            bool success = (bool)typeof(CorrectionTracker).GetMethod("ExecuteCorrection").Invoke(tracker,
                new object[] { doc, issue.IssueId, issue.Type, replacement, action, true });
            AssertTrue(success, "subscript correction " + subtype);
            return issue.IssueId;
        }
    }
}
