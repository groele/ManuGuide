using System;
using System.Linq;
using System.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunScannerSpeedTests()
        {
            Run("Word scanning respects Unicode boundaries, paragraph starts, spelling and protected gaps", () =>
            {
                var settings = new PluginSettings { WhitelistAcronyms = "ABC", WhitelistCasing = "oxide" };
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    const string text = "αQQ RH中 \u0301ZX QY\u203f WZ\u200C \u200DYZ 3AA AB_ " +
                        "ABCDEFG QQa ABC /QZX/ ↔QR!" +
                        "\rSignal signal signal signal signal.  Signal!\u00a0Signal\rSignal, Signal oxide oxide oxide Oxide";
                    var rows = ScanText("cap", text);
                    AssertTrue(rows.Where(i => i.Subtype == "UndefinedAcronym")
                        .Select(i => i.OriginalText).SequenceEqual(new[] { "QZX", "QR" }), "Unicode acronym boundary");
                    var change = rows.Single(i => i.Subtype == "CasingInconsistency");
                    AssertTrue(change.Start == text.LastIndexOf("Signal", StringComparison.Ordinal) &&
                        change.RecommendFix == "signal", "syntax-only capitalization contributed to the majority");
                    const string clipped = "xQDRz HIDDENxQEPz";
                    var snapshot = CreateSnapshot(clipped, new SnapshotTextSpan { Start = 1, End = 4 },
                        new SnapshotTextSpan { Start = clipped.Length - 4, End = clipped.Length - 1 });
                    using (DocumentScanContext.Begin(null, snapshot))
                        AssertTrue(new CapitalizationScanner().Scan(null).Select(i => i.OriginalText)
                            .SequenceEqual(new[] { "QDR", "QEP" }), "span-local word boundary");
                }
            });

            Run("Mixed-script transitions preserve rule order, exact ranges and independent switches", () =>
            {
                var settings = new PluginSettings();
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    const string text = "中A文 B中C 龥z 龦A é文 中文Ａ spin-orbit";
                    AssertTrue(ScanText("dash", text).Select(i => i.OriginalText).SequenceEqual(
                        new[] { "中A", "中C", "龥z", "A文", "B中", "spin-orbit" }), "ordered CJK transitions");
                    settings.EnabledRules["dash.cjk_latin_spacing"] = false;
                    var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = 2 },
                        new SnapshotTextSpan { Start = 2, End = 7 });
                    using (DocumentScanContext.Begin(null, snapshot))
                        AssertEqual("B中", new DashSpacingScanner().Scan(null).Single().OriginalText,
                            "hidden span boundary or disabled direction");
                }
            });

            Run("Variable detection and upright checks agree with the formatting plan and nearby Unicode text", () =>
            {
                const string text = "where x = y, αx x₁ y-a ox a I O 300 K sin [x] in situ";
                var snapshot = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var plan = FormattingQueryPlan.Create(snapshot, "ital", CancellationToken.None);
                    AssertTrue(plan.Italics.Select(i => text.Substring(i.Start, i.End - i.Start))
                        .SequenceEqual(new[] { "x", "y", "sin", "x", "in situ" }), "lost or extra Word font queries");
                    using (DocumentScanContext.Begin(null, snapshot))
                        AssertTrue(new ItalicsScanner().Scan(null).Select(i => i.OriginalText)
                            .SequenceEqual(new[] { "x", "y", "x" }), "missing or extraneous variable");
                    var italic = new FormattingIndex();
                    italic.AddRange(text.IndexOf("sin", StringComparison.Ordinal), text.Length);
                    italic.SortAndMerge();
                    snapshot.Italics = italic;
                    using (DocumentScanContext.Begin(null, snapshot))
                        AssertTrue(new ItalicsScanner().Scan(null).Select(i => i.OriginalText)
                            .SequenceEqual(new[] { "in situ", "sin", "x", "y" }), "italic range or function order");
                }
            });

            Run("Fast scan paths keep cancellation and late scoped matches", () =>
            {
                const string line = "中a where x = y ";
                string text = string.Concat(Enumerable.Repeat(line, 620));
                var snap = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                var scope = new ReviewScope(text.Length - line.Length, text.Length);
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                foreach (var scanner in new ISpecializedScanner[] { new DashSpacingScanner(), new ItalicsScanner(),
                    new CapitalizationScanner(), new ManuscriptConsistencyScanner() })
                {
                    if (scanner is DashSpacingScanner || scanner is ItalicsScanner)
                    using (var bound = DocumentScanContext.BeginScopedBatch(snap, CancellationToken.None, 0, scope))
                    {
                        var issues = scanner.Scan(null);
                        AssertTrue(issues.Count == (scanner is ItalicsScanner ? 2 : 1) &&
                            issues.All(scope.Contains) && bound.SuppressedIssueCount == 0, "selection budget");
                    }
                    using (var cancel = new CancellationTokenSource())
                    using (DocumentScanContext.Begin(null, snap, cancel.Token))
                    {
                        cancel.Cancel();
                        try { scanner.Scan(null); }
                        catch (OperationCanceledException) { continue; }
                        throw new InvalidOperationException("cancelled scan continued " + scanner.ModuleType);
                    }
                }
            });

            Run("Punctuation preserves non-overlap, literal ASCII boundaries and protected gaps", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    const string text = "a,b,c 1!Z 8?x A:b F;K é,x 中?x x,界 z:w";
                    var matches = ScanText("punc", text).Where(i => i.Subtype == "MissingSpaceAfterPunctuation").ToList();
                    AssertTrue(matches.Select(i => i.OriginalText).SequenceEqual(
                        new[] { "a,b", "1!Z", "8?x", "A:b", "F;K", "z:w" }) &&
                        matches.All(i => i.RecommendFix == i.OriginalText.Insert(2, " ")), "three-character matching changed");
                    const string clipped = "a,b,c xyz;a";
                    var snapshot = CreateSnapshot(clipped, new SnapshotTextSpan { End = 2 },
                        new SnapshotTextSpan { Start = 2, End = 5 }, new SnapshotTextSpan { Start = 7, End = 10 });
                    using (DocumentScanContext.Begin(null, snapshot))
                        AssertEqual("b,c", new PunctuationScanner().Scan(null).Single().OriginalText,
                            "matched across a protected gap or consumed the next span");
                    AssertEqual(0, ScanText("punc", "https://example.com/a,b").Count, "URL exclusion lost");
                }
            });

            Run("Numeric fast paths preserve scientific notation, label exceptions and mixed dash types", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    foreach (string label in new[] { "Fig.", "Figure", "FIGS", "table", "Tables", "Panel", "Schemes" })
                        AssertEqual(0, ScanText("data", label + " 300K").Count, "figure suffix " + label);
                    foreach (string value in new[] { "300K", "1.20nm", "２３mA", "10µm" })
                        AssertEqual(value, ScanText("data", "foo. " + value).Single().OriginalText, "unit " + value);
                    AssertEqual(0, ScanText("data", "normal 20 K and 2 nm").Count, "proper spacing");
                    AssertTrue(ScanText("data", "1.5X 10^{-4}").Any(i => i.Subtype == "ScientificNotation") &&
                        ScanText("data", "from 2–4").Any(i => i.Subtype == "RangeExpression") &&
                        ScanText("data", "2 — 4").Any(i => i.Subtype == "RangeEnDash") &&
                        ScanText("data", " +/- ").Any(i => i.Subtype == "PlusMinusSign") &&
                        ScanText("data", " -3").Any(i => i.Subtype == "NegativeMinusSign"),
                        "a necessary-character guard dropped a valid numeric rule");
                }
            });

            Run("Sparse punctuation and data preserve late selections and prompt cancellation", () =>
            {
                string text = string.Concat(Enumerable.Repeat("a,b 300K ", 601));
                var snap = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                foreach (var scanner in new ISpecializedScanner[] { new DataValueScanner(), new PunctuationScanner() })
                {
                    using (var context = DocumentScanContext.BeginScopedBatch(snap, CancellationToken.None, 0,
                        new ReviewScope(text.Length - 9, text.Length)))
                        AssertTrue(scanner.Scan(null).Single().Start >= text.Length - 9 && context.SuppressedIssueCount == 0,
                            "late selection lost " + scanner.ModuleType);
                    using (var cancel = new CancellationTokenSource())
                    using (DocumentScanContext.Begin(null, snap, cancel.Token))
                    {
                        cancel.Cancel();
                        try { scanner.Scan(null); }
                        catch (OperationCanceledException) { continue; }
                        throw new InvalidOperationException("cancelled sparse scan continued " + scanner.ModuleType);
                    }
                }
            });

            Run("Subscript tokens keep Unicode runs, inline marker boundaries and rule order", () =>
            {
                var settings = new PluginSettings { UseNativeSubscript = true };
                settings.EnabledRules["sub.element_formula_subscript"] = false;
                settings.EnabledRules["sub.descriptive_subscript"] = false;
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    const string text = "energy a^b^c, abcde_{12345678}, abcdef_x, _E_g, V_{th}, cm^-2. " +
                        "αMoS₂β a₁_B⁺x cm⁻² 甲ₓ乙 ⁱⁿ₌ ⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼ ₀₁₂₃₄₅₆₇₈₉ₓ";
                    var rows = ScanText("sub", text);
                    var tokens = new[] { "MoS₂", "a₁_B⁺x", "cm⁻²", "ₓ", "⁰¹²³⁴⁵⁶⁷⁸⁹⁺⁻⁼", "₀₁₂₃₄₅₆₇₈₉ₓ",
                        "a^b", "abcde_{12345678}", "V_{th}", "cm^-2" };
                    AssertTrue(rows.Select(i => i.OriginalText).SequenceEqual(tokens) &&
                        rows.All(i => i.OriginalText == text.Substring(i.Start, i.End - i.Start)),
                        "token boundary or order changed: " + string.Join(" | ", rows.Select(i => i.OriginalText)));
                    AssertEqual("MoS2", rows[0].RecommendFix, "Unicode recommendation");
                    AssertEqual("Vth", rows[8].RecommendFix, "inline recommendation");

                    const string clipped = "hidden WSe₂ prefixcm⁻²x OtherE_g suffix Q_{2}";
                    int cm = clipped.IndexOf("cm", StringComparison.Ordinal);
                    int gap = clipped.IndexOf("E_g", StringComparison.Ordinal);
                    int q = clipped.IndexOf("Q_", StringComparison.Ordinal);
                    var snap = CreateSnapshot(clipped,
                        new SnapshotTextSpan { Start = cm, End = cm + 4 },
                        new SnapshotTextSpan { Start = gap, End = gap + 3 },
                        new SnapshotTextSpan { Start = q, End = q + 1 },
                        new SnapshotTextSpan { Start = q + 1, End = clipped.Length });
                    using (DocumentScanContext.Begin(null, snap))
                    {
                        var scoped = new SubscriptScanner().Scan(null);
                        AssertTrue(scoped.Select(i => i.Start).SequenceEqual(new[] { cm, gap }),
                            "marker crossed a protected boundary or borrowed a hidden character");
                    }
                }
            });

            Run("Subscript candidate enumeration keeps cancellation, result budgets and late selections", () =>
            {
                const string line = "MoS₂ E_g ";
                string text = string.Concat(Enumerable.Repeat(line, 521));
                var snap = CreateSnapshot(text, new SnapshotTextSpan { End = text.Length });
                var settings = new PluginSettings { UseNativeSubscript = true };
                settings.EnabledRules["sub.element_formula_subscript"] = false;
                settings.EnabledRules["sub.descriptive_subscript"] = false;
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    using (var full = DocumentScanContext.Begin(null, snap))
                    {
                        var items = new SubscriptScanner().Scan(null);
                        AssertTrue(items.Count == 1000 && full.SuppressedIssueCount == 42, "per-rule budget changed");
                    }
                    var scope = new ReviewScope(text.Length - line.Length, text.Length);
                    using (var late = DocumentScanContext.BeginScopedBatch(snap, CancellationToken.None, 0, scope))
                    {
                        var items = new SubscriptScanner().Scan(null);
                        AssertTrue(items.Count == 2 && items.All(scope.Contains) && late.SuppressedIssueCount == 0,
                            "earlier matches consumed the selection budget");
                    }
                    using (var cancel = new CancellationTokenSource())
                    using (DocumentScanContext.Begin(null, snap, cancel.Token))
                    {
                        cancel.Cancel();
                        try { new SubscriptScanner().Scan(null); }
                        catch (OperationCanceledException) { return; }
                        throw new InvalidOperationException("cancelled marker scan continued");
                    }
                }
            });
        }
    }
}
