using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static JournalRule CustomRule(string source, string replacement, string category = "术语")
        {
            return new JournalRule { Id = Guid.NewGuid().ToString("N"), Category = category,
                Source = source, Replacement = replacement, Enabled = true, MatchCase = true,
                WholeWord = false, AllowFix = true, Note = "请按期刊要求检查。" };
        }

        private static PluginSettings CustomJournal(params JournalRule[] rules)
        {
            var journal = new JournalStandard { Id = Guid.NewGuid().ToString("N"), Name = "试验期刊",
                Rules = new List<JournalRule>(rules) };
            var options = new PluginSettings { ActiveJournalId = journal.Id };
            options.JournalStandards.Add(journal);
            return options;
        }

        private static List<IssueItem> CustomScan(string text)
        {
            using (DocumentScanContext.Begin(null, CreateSnapshot(text, new SnapshotTextSpan { End = text.Length })))
                return IssueMetadataService.EnrichAll(new JournalScanner().Scan(null));
        }

        private static void RunJournalScannerTests()
        {
            Run("Journal literal phrases preserve Chinese, mixed-case and whole-word boundaries", () =>
            {
                var word = CustomRule("PL", "luminescence");
                word.WholeWord = true;
                word.MatchCase = false;
                var chinese = CustomRule("光谱", "", "图注");
                chinese.WholeWord = true;
                var plain = CustomRule("A+B", "C");
                var disabled = CustomRule("sample", "bad");
                disabled.Enabled = false;
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    AssertEqual(0, CustomScan("PL sample").Count, "no active journal");
                using (SettingsManager.UseReadSnapshot(CustomJournal(word, chinese, plain, disabled)))
                {
                    var rows = CustomScan("测得pl光谱和PL。 PL2 xPL PL_1 A+B AAAB a+b sample");
                    AssertTrue(rows.Count == 4 && rows.Count(i => i.Subtype == word.Id) == 2 &&
                        rows.Count(i => i.Subtype == plain.Id) == 1 &&
                        rows.All(i => i.RuleId == "custom." + i.RuleTitle && i.Desc.Contains("试验期刊") &&
                            i.Desc.Contains("期刊要求")), "case, boundary, category or literal treatment");
                    var tip = rows.Single(i => i.Subtype == chinese.Id);
                    AssertTrue(!tip.CanAutoFix && tip.RecommendFix == "" && tip.RuleTitle == "图注", "advice became editable");
                    AssertTrue(rows.Count(i => i.CanAutoFix) == 3, "valid fixes missing");
                }
            });

            Run("Journal overlaps, protected spans, chunk boundaries, budgets and scope", () =>
            {
                var a = CustomRule("ABC", "xyz", "标签");
                var b = CustomRule("ABC", "def", "用词");
                var c = CustomRule("BC", "qq");
                using (SettingsManager.UseReadSnapshot(CustomJournal(a, b, c)))
                {
                    string text = new string('x', 8191) + "ABC";
                    var rows = CustomScan(text);
                    var plan = ReviewPlan.Create(rows, "", ReviewFilter.All);
                    AssertTrue(rows.Count == 3 && plan.ConflictCount == 3 && plan.Changes.Count == 0,
                        "overlapping alternatives escaped review, were lost or repeated across blocks");
                    var clipped = CreateSnapshot("ABC ABC ABC",
                        new SnapshotTextSpan { Start = 0, End = 1 }, new SnapshotTextSpan { Start = 2, End = 4 },
                        new SnapshotTextSpan { Start = 8, End = 11 });
                    using (DocumentScanContext.Begin(null, clipped))
                    {
                        rows = new JournalScanner().Scan(null);
                        AssertTrue(rows.Count == 3 && rows.All(i => i.Start >= 8), "protected span leaked");
                    }
                }
                using (SettingsManager.UseReadSnapshot(CustomJournal(a)))
                {
                    string text = string.Concat(Enumerable.Repeat("ABC ", 532));
                    var snap = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                    using (var full = DocumentScanContext.Begin(null, snap))
                        AssertTrue(new JournalScanner().Scan(null).Count == 500 && full.SuppressedIssueCount == 32, "rule budget");
                    using (var late = DocumentScanContext.BeginScopedBatch(snap, CancellationToken.None, 0,
                        new ReviewScope(text.Length - 4, text.Length)))
                        AssertTrue(new JournalScanner().Scan(null).Single().Start == text.Length - 4 &&
                            late.SuppressedIssueCount == 0, "selection budget");
                    using (var cancel = new CancellationTokenSource())
                    using (DocumentScanContext.Begin(null, snap, cancel.Token))
                    {
                        cancel.Cancel();
                        try { new JournalScanner().Scan(null); }
                        catch (OperationCanceledException) { return; }
                        throw new InvalidOperationException("custom scan ignored cancellation");
                    }
                }
            });

            Run("Journal preferred expressions remain stable across repeated checks", () =>
            {
                var figure = CustomRule("Fig", "Figure");
                var film = CustomRule("film", "thin film");
                film.WholeWord = true;
                var english = CustomRule("in this study", "In this study");
                english.MatchCase = false;
                var chinese = CustomRule("发光", "光致发光");
                var repeated = CustomRule("abc", "abc abc");
                var phrase = CustomRule("phase map", "local phase map");
                phrase.MatchCase = false;
                using (SettingsManager.UseReadSnapshot(CustomJournal(figure, film, english, chinese, repeated, phrase)))
                {
                    string text = "Fig Figure film thin film Thin film In this study IN THIS STUDY " +
                        "测得发光以及光致发光。 abc abc / abc local phase map PHASE MAP";
                    var rows = CustomScan(text);
                    AssertTrue(rows.Count == 6 && rows.Select(i => i.Subtype).Distinct().Count() == 6 &&
                        rows.Single(i => i.Subtype == english.Id).OriginalText == "IN THIS STUDY",
                        "preferred wording was flagged or case-only change was missed");
                    foreach (var row in rows.OrderByDescending(i => i.Start))
                        text = text.Remove(row.Start, row.OriginalText.Length).Insert(row.Start, row.RecommendFix);
                    AssertEqual(0, CustomScan(text).Count, "second run would expand the same expression again");
                    AssertEqual(0, CustomScan(new string('x', 8189) + "Figure thin film").Count,
                        "preferred phrase crossing a scan block");
                    AssertEqual(0, CustomScan(string.Concat(Enumerable.Repeat("Figure thin film 光致发光 ", 5000))).Count,
                        "dense preferred phrases used up the result budget");
                }
            });

            Run("Journal style-only edits require a complete font index and preserve actual text", () =>
            {
                var italic = CustomRule("ABC", "");
                italic.Italic = true;
                italic.MatchCase = false;
                var upright = CustomRule("DNA", "");
                upright.Italic = false;
                var settings = CustomJournal(italic, upright);
                const string text = "abc ABC DNA DNA";
                var snap = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                var index = new FormattingIndex();
                index.AddRange(0, 2);
                index.AddRange(4, 7);
                index.AddRange(9, 10);
                index.SortAndMerge();
                snap.Italics = index;
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    List<IssueItem> rows;
                    using (DocumentScanContext.Begin(null, snap))
                        rows = new JournalScanner().Scan(null);
                    IssueMetadataService.EnrichAll(rows);
                    AssertTrue(rows.Count == 2 && rows.All(i => i.CanAutoFix && i.OriginalText == i.RecommendFix) &&
                        rows[0].Start == 0 && rows[0].JournalItalic == true && rows[0].MatchReason.Contains("斜体") &&
                        rows[1].Start == 8 && rows[1].JournalItalic == false && rows[1].Desc.Contains("正体"),
                        "partial formatting, target font or original casing was lost");
                    rows[0].JournalItalic = false;
                    AssertTrue(!IssueMetadataService.Enrich(rows[0]).CanAutoFix, "tampered style was authorized");
                    upright.Italic = true;
                    AssertTrue(!IssueMetadataService.Enrich(rows[1]).CanAutoFix, "changed style rule was authorized");
                    snap.FormattingScope = "ital";
                    using (DocumentScanContext.Begin(null, snap))
                        AssertEqual(0, new JournalScanner().Scan(null).Count, "unrelated sparse index used");
                    snap.FormattingScope = "custom";
                    snap.IsComplete = false;
                    using (DocumentScanContext.Begin(null, snap))
                        AssertEqual(0, new JournalScanner().Scan(null).Count, "partial index used");
                    snap.IsComplete = true;
                    snap.Features = SnapshotFeatures.StandardText;
                    using (DocumentScanContext.Begin(null, snap))
                        AssertEqual(0, new JournalScanner().Scan(null).Count, "missing font information treated as upright");
                }
            });

            Run("Journal font queries cover case changes and preferred phrases in both directions", () =>
            {
                var expand = CustomRule("film", "thin film");
                var shorten = CustomRule("图表标题", "标题");
                var casing = CustomRule("pl", "PL");
                expand.Italic = shorten.Italic = casing.Italic = true;
                casing.MatchCase = false;
                var settings = CustomJournal(expand, shorten, casing, CustomRule("other", "OTHER"));
                const string text = "film thin film 图表标题 标题 pl PL other";
                var snap = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                var ranges = JournalScanner.ItalicCandidates(text, snap.ScannableRanges, settings, CancellationToken.None)
                    .Select(i => text.Substring(i.Start, i.End - i.Start)).ToArray();
                AssertTrue(ranges.SequenceEqual(new[] { "film", "thin film", "图表标题", "标题", "pl", "PL" }),
                    "font query missed preferred phrase, included a nested hit or included a plain-text rule");
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    var rows = CustomScan(text).Where(i => i.JournalItalic == true).ToList();
                    AssertTrue(rows.Count == 6 && rows.All(i => i.CanAutoFix) &&
                        rows.Count(i => i.OriginalText == i.RecommendFix) == 3 &&
                        rows.Single(i => i.OriginalText == "pl").RecommendFix == "PL",
                        "combined edit or style-only correction missing");
                    snap.Italics = new FormattingIndex();
                    snap.Italics.AddRange(0, text.Length);
                    snap.Italics.SortAndMerge();
                    using (DocumentScanContext.Begin(null, snap))
                        AssertTrue(new JournalScanner().Scan(null).Count(i => i.JournalItalic == true) == 3,
                            "correct style should suppress only style-only corrections");
                }
            });

            Run("Journal inverse expressions, casing and long cycles cannot alternate on rescan", () =>
            {
                var upper = CustomRule("pl", "PL", "大写");
                var lower = CustomRule("PL", "pl", "小写");
                upper.MatchCase = lower.MatchCase = false;
                var settings = CustomJournal(upper, lower, CustomRule("film", "thin film"),
                    CustomRule("thin film", "film"), CustomRule("red", "green"), CustomRule("green", "blue"),
                    CustomRule("blue", "red"), CustomRule("alpha", "beta"), CustomRule("beta", "gamma"),
                    CustomRule("US", "USA"), CustomRule("us", "we"));
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    foreach (string value in new[] { "pl", "PL", "film", "thin film", "red", "green", "blue" })
                    {
                        var row = CustomScan(value).Single();
                        AssertTrue(row.JournalConflict && !row.CanAutoFix && row.AutoFixReason.Contains("循环") &&
                            ReviewPlan.Create(new[] { row }, "", ReviewFilter.All).Changes.Count == 0, value);
                    }
                    var ordinary = CustomScan("alpha beta US us");
                    AssertTrue(ordinary.Count == 4 && ordinary.All(x => x.CanAutoFix && !x.JournalConflict),
                        "ordinary chain or case-sensitive homographs suppressed");
                    lower.Enabled = false;
                    var eligible = CustomScan("pl").Single();
                    AssertTrue(eligible.CanAutoFix, "disabled inverse retained as a conflict");
                    lower.Enabled = true;
                    AssertTrue(!IssueMetadataService.Enrich(eligible).CanAutoFix && eligible.JournalConflict,
                        "stale conflict cache permitted inverse on existing finding");
                    lower.AllowFix = false;
                    AssertTrue(IssueMetadataService.Enrich(eligible).CanAutoFix && !eligible.JournalConflict,
                        "manual-only alternative blocked a non-cyclic automatic rule");
                }
            });

            Run("Journal opposite fonts and competing alternatives remain blocked across filters", () =>
            {
                var slant = CustomRule("PL", "", "斜体");
                var plain = CustomRule("PL", "", "正体");
                slant.Italic = true;
                plain.Italic = false;
                var settings = CustomJournal(slant, plain, CustomRule("ABC", "xxx", "甲"),
                    CustomRule("ABC", "yyy", "乙"), CustomRule("BC", "zz", "丙"));
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    var rows = CustomScan("PL ABC");
                    AssertTrue(rows.Count == 4 && rows.Count(i => i.JournalConflict) == 3 &&
                        ReviewPlan.Create(rows, "", ReviewFilter.All, "custom.丙").Changes.Count == 0,
                        "a hidden contradictory rule did not protect the overlapping edit");
                    var snap = CreateSnapshot("PL", new SnapshotTextSpan { End = 2 });
                    snap.Italics = new FormattingIndex();
                    snap.Italics.AddRange(0, 2);
                    snap.Italics.SortAndMerge();
                    using (DocumentScanContext.Begin(null, snap))
                    {
                        var row = new JournalScanner().Scan(null).Single();
                        AssertTrue(row.JournalConflict && !row.CanAutoFix && row.JournalItalic == false,
                            "opposite style became automatic after rescan");
                    }
                }
            });

            Run("Journal write permission expires on changed journal, source or policy", () =>
            {
                var edit = CustomRule("abc", "XYZ");
                var safe = CustomJournal(edit);
                IssueItem item;
                using (SettingsManager.UseReadSnapshot(safe))
                {
                    item = CustomScan("abc").Single();
                    AssertTrue(item.CanAutoFix, "valid custom edit blocked");
                }
                using (SettingsManager.UseReadSnapshot(CustomJournal(edit)))
                    AssertTrue(!IssueMetadataService.Enrich(item).CanAutoFix, "same rule ID in another journal");
                using (SettingsManager.UseReadSnapshot(safe))
                {
                    edit.AllowFix = false;
                    AssertTrue(!IssueMetadataService.Enrich(item).CanAutoFix, "permission ignored");
                    edit.AllowFix = true;
                    edit.Source = "abd";
                    AssertTrue(!IssueMetadataService.Enrich(item).CanAutoFix, "changed source");
                    edit.Source = "abc";
                    edit.Replacement = "other";
                    AssertTrue(!IssueMetadataService.Enrich(item).CanAutoFix, "changed replacement");
                    edit.Replacement = "XYZ";
                    item.OriginalText = "ABC";
                    AssertTrue(!IssueMetadataService.Enrich(item).CanAutoFix, "changed original");
                }
                var preview = CustomRule("foo", "bar");
                preview.AllowFix = false;
                using (SettingsManager.UseReadSnapshot(CustomJournal(preview, CustomRule("A\rB","C"),
                    CustomRule("bad","line\rbreak"), CustomRule("word", "\u202eunsafe"), CustomRule("same","same"))))
                {
                    var rows = CustomScan("foo A\rB bad word same");
                    AssertTrue(rows.All(i => !i.CanAutoFix && !i.OriginalText.Contains("\r")) &&
                        rows.Single(i => i.OriginalText == "foo").RecommendFix == "bar", "unsafe or disabled write");
                }
            });
        }
    }
}
