using System;
using System.Runtime.InteropServices;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunCorrectionTests()
        {
            Run("Text replacements preserve short runs, bound fragmentation and probe only long spans", () =>
            {
                bool Unexpected(int offset, int count) => throw new Exception("Unnecessary COM formatting probe");
                var shortParts = CorrectionTracker.PlanEqualLengthChanges("afm-xy", "AFM-XY", Unexpected);
                AssertEqual(5, shortParts.Count, "short token boundaries");
                for (int i = 0; i < shortParts.Count; ++i)
                    AssertTrue(shortParts[i].Item1 == (i < 3 ? i : i + 1) && shortParts[i].Item2 == 1,
                        "overwrote an unchanged character or combined two styles");
                int calls = 0;
                var split = CorrectionTracker.PlanEqualLengthChanges("abcdefghij", "ABCDEFGHIJ", (offset, length) =>
                {
                    calls++;
                    return offset == 0;
                });
                AssertTrue(calls == 3 && split.Count == 6 && split[5].Item1 == 5 && split[5].Item2 == 5,
                    "uniform half should remain one edit");
                var uniform = CorrectionTracker.PlanEqualLengthChanges(new string('a', 128), new string('A', 128),
                    (offset, length) => false);
                AssertTrue(uniform.Count == 1 && uniform[0].Item2 == 128, "uniform bulk replacement split");
                bool refused = false;
                try { CorrectionTracker.PlanEqualLengthChanges(new string('a', 33), new string('A', 33), (i, n) => true); }
                catch (InvalidOperationException) { refused = true; }
                AssertTrue(refused, "too many mixed changes allowed");
            });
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

                        doc.Content.Text = "afmprobe tail";
                        doc.Content.Font.Bold = 0;
                        doc.Content.Font.Italic = 0;
                        doc.Content.Font.Subscript = 0;
                        doc.Range(1, 2).Font.Italic = 1;
                        doc.Range(2, 3).Font.Bold = 1;
                        doc.Range(5, 6).Font.Subscript = 1;
                        void VerifyStyles()
                        {
                            AssertTrue(doc.Range(0, 1).Font.Italic == 0 && doc.Range(1, 2).Font.Italic != 0 &&
                                doc.Range(2, 8).Font.Italic == 0 && doc.Range(2, 3).Font.Bold != 0 &&
                                doc.Range(3, 8).Font.Bold == 0 && doc.Range(5, 6).Font.Subscript != 0 &&
                                doc.Range(6, 8).Font.Subscript == 0, "mixed text replacement lost native styles");
                        }
                        string term = Guid.NewGuid().ToString("N");
                        AssertTrue(tracker.CreateBookmark(doc, term, doc.Range(0, 8), "custom", true) != null,
                            "mixed term bookmark");
                        AssertTrue(!tracker.ExecuteTextCorrection(doc, term, "custom", "NEW") &&
                            doc.Content.Text == "afmprobe tail\r" && !tracker.CanUndo(doc, term), "unsafe style collapse");
                        VerifyStyles();
                        AssertTrue(tracker.ExecuteTextCorrection(doc, term, "custom", "AFMPROBE") &&
                            doc.Content.Text == "AFMPROBE tail\r", "full term conversion");
                        VerifyStyles();
                        AssertTrue(tracker.ExecuteUndo(doc, term, "custom") && doc.Content.Text == "afmprobe tail\r",
                            "mixed term undo");
                        VerifyStyles();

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
