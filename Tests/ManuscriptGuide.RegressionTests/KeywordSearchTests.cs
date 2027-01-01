using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Windows.Controls;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static KeywordSearch.Result FindKeywords(string text, string[] terms, bool whole = false,
            bool sensitive = true) => KeywordSearch.Find(
                CreateSnapshot(text, new SnapshotTextSpan { End = text.Length }),
                terms, false, sensitive, whole, CancellationToken.None);

        private static void RunWordTermStatisticsTests()
        {
            RunBackupTest("Word term statistics preserve selections, reject stale text and append without marks", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    doc = word.Documents.Add();
                    doc.Content.Text = "AFM afm Raman graphene";
                    var inputRange = doc.Range(0, 7);
                    inputRange.Select();
                    var before = doc.Content.Text;
                    var color = inputRange.Shading.BackgroundPatternColor;
                    int marks = doc.Bookmarks.Count;
                    pane = new TaskPaneWPFControl(word, s => { });
                    var input = (TextBox)pane.FindName("txtKeywordInput");
                    input.Text = "existing";
                    TermStatistics.Result selection = null, body = null;
                    await pane.ShowTermStatsAsync(list => { selection = list; return "AFM"; });
                    CheckBackup(selection?.Selection == true && selection.Rows.Single().Count == 2 &&
                        input.Text == "existing" + Environment.NewLine + "AFM" && word.Selection.Start == 0 &&
                        word.Selection.End == 7 && doc.Content.Text == before && inputRange.Shading.BackgroundPatternColor == color &&
                        doc.Bookmarks.Count == marks, "selection or manuscript changed");
                    string draft = input.Text;
                    doc.Range(0, 0).Select();
                    await pane.ShowTermStatsAsync(list => { body = list; return null; });
                    CheckBackup(body?.Selection == false && body.Rows.Length == 3 && input.Text == draft, "body or dismissal");
                    bool edit = false;
                    await pane.ShowTermStatsAsync(list =>
                    {
                        edit = true;
                        doc.Range(8, 13).Text = "Words";
                        return "Raman";
                    });
                    CheckBackup(edit && input.Text == draft && doc.Bookmarks.Count == marks, "stale term was appended");
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }

        private static void RunTermStatisticsTests()
        {
            TermStatistics.Result Count(string text, ReviewScope selection = null) =>
                TermStatistics.Measure(CreateSnapshot(text, new SnapshotTextSpan { End = text.Length }),
                    selection, CancellationToken.None);

            Run("Term candidates rank frequency, retain spelling and reject numeric and common words", () =>
            {
                var result = Count("The 300K 123 2D MoS₂ AFM afm AFM 拉曼光谱和激子。拉曼光谱 in the Raman.");
                AssertTrue(!result.Limited && result.Rows.Length == 6 && result.Total == 9 &&
                    result.Rows[0].Word == "AFM" && result.Rows[0].Count == 3 &&
                    result.Rows[0].Forms["afm"] == 1 && result.Rows[1].Word == "拉曼光谱" &&
                    result.Rows.Any(r => r.Word == "MoS₂"), "unexpected term ranks");
                AssertTrue(Count("graphene Raman", new ReviewScope(3, 14)).Rows.Single().Word == "Raman",
                    "included partial word");
                var many = Count(string.Join(" ", Enumerable.Range(0, 8300).Select(i => "sample" + i)));
                AssertTrue(many.Limited && many.Rows.Length == 8192, "unbounded vocabulary");
            });

            Run("Term statistics honor protected intervals, cancellation and incomplete snapshots", () =>
            {
                var snapshot = CreateSnapshot("alphaSECRETomega", new SnapshotTextSpan { End = 5 },
                    new SnapshotTextSpan { Start = 11, End = 16 });
                snapshot.ProtectedRanges = new ProtectedRangeIndex(new List<ProtectedTextRange> {
                    new ProtectedTextRange { Start = 5, End = 11 } });
                var rows = TermStatistics.Measure(snapshot, null, CancellationToken.None).Rows;
                AssertTrue(rows.Length == 2 && rows.All(row => row.Word == "alpha" || row.Word == "omega"), "protected text leaked");
                snapshot.IsComplete = false;
                try { TermStatistics.Measure(snapshot, null, CancellationToken.None); }
                catch (InvalidOperationException)
                {
                    snapshot.IsComplete = true;
                    try { TermStatistics.Measure(snapshot, null, new CancellationToken(true)); }
                    catch (OperationCanceledException) { return; }
                }
                throw new InvalidOperationException("accepted partial or cancelled input");
            });

            Run("Term statistics narrow view filters spelling variants and clears stale choices", () =>
            {
                var result = Count("AFM afm AFM AFM AFM 拉曼光谱和激子。拉曼光谱 Raman Raman Raman Raman " +
                    "MoS₂ MoS₂ MoS₂ graphene graphene SHG shg 柔性器件 valley polarization");
                var view = new TermStatisticsView(result);
                var host = new Border { Background = System.Windows.SystemColors.WindowBrush, Child = view };
                RenderProfileElement(host, 340, 540, "term-stats");
                AssertTrue(view.Terms.ActualHeight >= 90 && view.Selected == "AFM", "narrow results clipped");
                view.Variants.IsChecked = true;
                AssertTrue(view.Terms.Items.Count == 2, "variant filter");
                view.Filter.Text = "shG";
                AssertTrue(view.Terms.Items.Count == 1 && view.Selected == "SHG", "case-insensitive search");
                view.Filter.Text = "missing";
                AssertTrue(view.Terms.Items.Count == 0 && view.Selected == null, "stale selection");
            });
        }

        private static void RunKeywordSearchTests()
        {
            RunTermStatisticsTests();
            Run("Matcher agrees with a literal oracle on randomized suffixes, ranges and output order", () =>
            {
                var random = new Random(632);
                string Text(int n) => new string(Enumerable.Range(0, n).Select(_ => "aAbcΩ中"[random.Next(6)]).ToArray());
                for (int trial = 0; trial < 120; ++trial)
                {
                    string text = Text(110);
                    bool sensitive = (trial & 1) == 1;
                    var terms = Enumerable.Range(0, 30).Select(_ => Text(1 + random.Next(5)))
                        .Concat(new[] { "a", "Aa", "aa", "aAa", "aAaA" })
                        .Distinct(sensitive ? StringComparer.Ordinal : StringComparer.OrdinalIgnoreCase)
                        .OrderByDescending(v => v.Length).ToArray();
                    int start = random.Next(0, 32), end = random.Next(73, 111);
                    var actual = MultiPatternTextMatcher.Build(terms, sensitive).FindInRange(text, start, end,
                        CancellationToken.None).Select(m => m.Start + "/" + m.Term);
                    var expected = new List<string>();
                    for (int j = start + 1; j <= end; j++)
                    foreach (string term in terms)
                        if (j - term.Length >= start && string.Compare(text, j - term.Length, term, 0, term.Length,
                            sensitive ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase) == 0)
                            expected.Add((j - term.Length) + "/" + term);
                    AssertTrue(actual.SequenceEqual(expected), "mismatch in trial " + trial);
                }
            });
            Run("Keyword input trims terms, preserves phrases and enforces limits before deduplication", () =>
            {
                string[] terms = KeywordSearch.ParseTerms("  A+B， PL ;  thin  film；中文\r\n PL,\u3000 \t", out bool clipped);
                AssertTrue(!clipped && terms.SequenceEqual(new[] { "A+B", "PL", "thin  film", "中文", "PL" }),
                    "separator, whitespace or duplicate handling changed");
                terms = KeywordSearch.ParseTerms(null, out clipped);
                AssertTrue(!clipped && terms.Length == 0, "null input");
                string limit = new string('x', 256);
                terms = KeywordSearch.ParseTerms(new string('z', 100000) + "," + limit + " , tail", out clipped);
                AssertTrue(clipped && terms.SequenceEqual(new[] { limit, "tail" }), "overlong input hid a valid term");
                string many = string.Concat(Enumerable.Repeat("abc;", 2000));
                terms = KeywordSearch.ParseTerms(many, out clipped);
                AssertTrue(!clipped && terms.Length == 2000, "exact input limit");
                terms = KeywordSearch.ParseTerms(many + "last", out clipped);
                AssertTrue(clipped && terms.Length == 2000 && !terms.Contains("last"), "input cap or deduplication");
            });

            Run("Keyword literal overlaps, case folding and whole-word boundaries retain original semantics", () =>
            {
                var hits = FindKeywords("ababa", new[] { "AbA", "ba", "A", "a" }, sensitive: false);
                AssertTrue(hits.TotalCount == 7 && hits.FoundByTerm.Count == 3 && hits.FoundByTerm["A"] == 3 &&
                    hits.MatchesToMark.Select(x => x.Term + x.Start).SequenceEqual(
                        new[] { "A0", "AbA0", "ba1", "A2", "AbA2", "ba3", "A4" }), "overlap order or canonical spelling");
                var words = FindKeywords("PL PL2 xPL _PL PL-3 中文PL PL中文 pl （PL）", new[] { "PL" }, true, false);
                AssertEqual(3, words.TotalCount, "letters, digits, hyphen, underscore and Han boundaries");
                AssertEqual(1, FindKeywords("A+B a+b AAAB", new[] { "A+B" }).TotalCount, "literal or case-sensitive term");
            });

            Run("Keyword spans preserve offsets across protected gaps and long spans", () =>
            {
                const string text = "alphaSECRETalpha";
                var snap = CreateSnapshot(text, new SnapshotTextSpan { End = 5 }, new SnapshotTextSpan { Start = 11, End = 16 });
                snap.ContentStart = 23;
                snap.ContentEnd = 23 + text.Length;
                snap.ProtectedRanges = new ProtectedRangeIndex(new List<ProtectedTextRange> {
                    new ProtectedTextRange { Start = 28, End = 34 } });
                var hits = KeywordSearch.Find(snap, new[] { "alpha", "SECRET", "aS", "alphaalpha", "\u0001" },
                    true, true, true, CancellationToken.None);
                AssertTrue(hits.TermsWereTruncated && hits.TotalCount == 2 &&
                    hits.MatchesToMark.Select(x => x.Start).SequenceEqual(new[] { 0, 11 }), "protected gap or relative offset");
                snap.ScannableRanges = Array.Empty<SnapshotTextSpan>();
                AssertEqual(0, KeywordSearch.Find(snap, new[] { "alpha" }, false, true, false,
                    CancellationToken.None).TotalCount, "all-protected text scanned");
                string body = "!" + new string('z', 16381) + "abcde" + new string('z', 16380) + "abcde";
                snap = CreateSnapshot(body, new SnapshotTextSpan { Start = 1, End = body.Length });
                hits = KeywordSearch.Find(snap, new[] { "abcde", "cde" }, false, true, false, CancellationToken.None);
                AssertTrue(hits.TotalCount == 4 && hits.MatchesToMark.All(m => body.Substring(m.Start, m.Length) == m.Term) &&
                    hits.MatchesToMark.Select(m => m.Start).Distinct().Count() == 4, "absolute offsets inside a long span");
            });

            Run("Keyword marker, accepted match and raw candidate limits remain independent", () =>
            {
                var terms = new[] { "a" };
                var lots = FindKeywords(new string('a', 19999), terms);
                AssertTrue(lots.TotalCount == 19999 && !lots.WasTruncated && lots.MatchesToMark.Count == 300 &&
                    lots.MatchesToMark.Last().Start == 299, "marker budget truncated statistics");
                lots = FindKeywords(new string('a', 20000), terms);
                AssertTrue(lots.TotalCount == 20000 && lots.WasTruncated && lots.FoundByTerm["a"] == 20000, "accepted count");
                lots = FindKeywords(new string('a', 100000), terms, true);
                AssertTrue(!lots.WasTruncated && lots.TotalCount == 0, "candidate cap triggered too early");
                lots = FindKeywords(new string('a', 100000) + " a", terms, true);
                AssertTrue(lots.WasTruncated && lots.TotalCount == 0, "candidate cap applied after filtering");
            });

            Run("Keyword search rejects partial, inconsistent or cancelled snapshots", () =>
            {
                var snap = CreateSnapshot("alpha", new SnapshotTextSpan { End = 5 });
                var terms = new[] { "alpha" };
                bool Refused()
                {
                    try { KeywordSearch.Find(snap, terms, false, true, false, CancellationToken.None); }
                    catch (InvalidOperationException) { return true; }
                    return false;
                }
                snap.IsComplete = false;
                AssertTrue(Refused(), "incomplete snapshot");
                snap.IsComplete = true;
                snap.Features = SnapshotFeatures.Text;
                AssertTrue(Refused(), "missing protection index");
                snap.Features = SnapshotFeatures.All;
                snap.ProtectedRanges = new ProtectedRangeIndex(new List<ProtectedTextRange> {
                    new ProtectedTextRange { Start = 1, End = 3 } });
                AssertTrue(Refused(), "spans crossing protected content");
                try { KeywordSearch.Find(snap, terms, false, true, false, new CancellationToken(true)); }
                catch (OperationCanceledException) { return; }
                throw new InvalidOperationException("search ignored cancellation");
            });
        }
    }
}
