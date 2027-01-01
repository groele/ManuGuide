using System;
using System.Linq;
using System.Text;
using System.Threading;
using Manuscript_guide.Scanners;
using Manuscript_guide.Services;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunAuditRemediationPart2Tests()
        {
            Run("ManuscriptConsistencyScanner detects first-citation order, figure label style, unit variants and US/UK spelling mixes", () =>
            {
                // 1. First-citation order
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var outOfOrder = ScanText("consistency", "See Fig. 3 and then Fig. 1. Later Fig. 2 is shown.\rFigure 1. A\rFigure 2. B\rFigure 3. C\r");
                    var firstOrderHits = outOfOrder.Where(i => i.Subtype == "citation_first_order").Select(i => i.OriginalText).ToArray();
                    AssertTrue(firstOrderHits.SequenceEqual(new[] { "Fig. 1", "Fig. 2" }),
                        "expected Fig. 1 and Fig. 2 out-of-order, got: " + string.Join(", ", firstOrderHits));
                    AssertEqual(0, ScanText("consistency", "See Fig. 1, Fig. 2, and Fig. 3.\rFigure 1. A\rFigure 2. B\rFigure 3. C\r")
                        .Count(i => i.Subtype == "citation_first_order"), "ascending citations should not flag");
                }

                // 2. Mid-sentence figure label consistency
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var styleHits = ScanText("consistency", "Figure 1 shows the setup. As seen in Fig. 1 and Fig. 2, the trend in Figure 3 is clear.")
                        .Where(i => i.Subtype == "figure_label_consistency").ToArray();
                    AssertEqual(1, styleHits.Length, "only mid-sentence minority Figure 3 should flag");
                    AssertEqual("Figure", styleHits[0].OriginalText, "expected minority label Figure");
                    AssertTrue(styleHits[0].Desc.Contains("Fig."), "expected majority suggestion Fig.");
                }

                // 3. Unit variant consistency (plus XPS C 1s and decade 1990s guards)
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var unitHits = ScanText("consistency", "We added 5 mL, 10 mL, and 2 ml of solvent for 2 h, 4 h, and 3 hr.")
                        .Where(i => i.Subtype == "unit_variant_consistency").Select(i => i.OriginalText).ToArray();
                    AssertTrue(unitHits.Contains("ml") && unitHits.Contains("hr") && unitHits.Length == 2,
                        "expected ml and hr unit mismatches, got: " + string.Join(", ", unitHits));
                    AssertEqual(0, ScanText("consistency", "In the 1990s, C 1s peaks were measured after 2 sec and 4 sec in 5 mL and 10 mL for 2 h and 4 h.")
                        .Count(i => i.Subtype == "unit_variant_consistency"), "consistent units, decades and XPS orbitals should not flag");
                }

                // 4. US/UK spelling consistency
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var spellingHits = ScanText("consistency", "We analyze the behavior and characterize the color, whereas another group studied characterisation.")
                        .Where(i => i.Subtype == "spelling_variant_consistency").ToArray();
                    AssertEqual(1, spellingHits.Length, "only minority UK spelling should flag");
                    AssertEqual("characterisation", spellingHits[0].OriginalText, "expected characterisation hit");
                    AssertTrue(spellingHits[0].Desc.Contains("characterization"), "expected US counterpart suggestion");
                    AssertEqual(0, ScanText("consistency", "We analyze the behavior and characterize the color.")
                        .Count(i => i.Subtype == "spelling_variant_consistency"), "pure US spelling should not flag");
                    AssertEqual(0, ScanText("consistency", "We analyse the behaviour and characterise the colour.")
                        .Count(i => i.Subtype == "spelling_variant_consistency"), "pure UK spelling should not flag");
                }

                // 5. Individual rule switches
                var disabled = new PluginSettings();
                disabled.EnabledRules["consistency.citation_first_order"] = false;
                disabled.EnabledRules["consistency.figure_label_consistency"] = false;
                disabled.EnabledRules["consistency.unit_variant_consistency"] = false;
                disabled.EnabledRules["consistency.spelling_variant_consistency"] = false;
                using (SettingsManager.UseReadSnapshot(disabled))
                {
                    var combined = ScanText("consistency",
                        "Figure 1 shows it. See Fig. 3, Fig. 1, and Figure 2. Added 5 mL and 2 ml for 2 h and 3 hr. We analyze and characterise.");
                    AssertTrue(!combined.Any(i =>
                        i.Subtype == "citation_first_order" ||
                        i.Subtype == "figure_label_consistency" ||
                        i.Subtype == "unit_variant_consistency" ||
                        i.Subtype == "spelling_variant_consistency"),
                        "disabled internal consistency rule still fired");
                }
            });

            Run("ManuscriptConsistencyScanner detects main, supplementary and subfigure numbering omissions", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    // 1. Main, Supporting/SI, Chinese 支撑材料, and Extended Data citation sequence gaps
                    var mainGap = ScanText("consistency", "See Fig. 1 and Fig. 3.")
                        .Where(i => i.Subtype == "citation_sequence_gap").ToArray();
                    AssertTrue(mainGap.Length == 1 && mainGap[0].Desc.Contains("2"),
                        "expected main figure gap 2");

                    var siGap = ScanText("consistency", "See Supporting Fig. 1 and SI Fig. 3.")
                        .Where(i => i.Subtype == "citation_sequence_gap").ToArray();
                    AssertTrue(siGap.Length == 1 && siGap[0].Desc.Contains("S2"),
                        "expected Supporting/SI figure gap S2");

                    var cnSuppGap = ScanText("consistency", "见支撑材料图 1 与 支撑图 3。")
                        .Where(i => i.Subtype == "citation_sequence_gap").ToArray();
                    AssertTrue(cnSuppGap.Length == 1 && cnSuppGap[0].Desc.Contains("S2"),
                        "expected Chinese supporting figure gap S2");

                    var extGap = ScanText("consistency", "See Extended Data Fig. 1 and Extended Data Fig. 3.")
                        .Where(i => i.Subtype == "citation_sequence_gap").ToArray();
                    AssertTrue(extGap.Length == 1 && extGap[0].Desc.Contains("Extended Data 2"),
                        "expected Extended Data figure gap 2");

                    AssertEqual(0, ScanText("consistency", "See Supporting Fig. 1, SI Fig. 2, and Fig. S3.")
                        .Count(i => i.Subtype == "citation_sequence_gap"),
                        "consistent Supporting/SI/Fig. S series should not flag");

                    // 2. Subfigure / panel omissions in body and captions
                    var bodySubGap = ScanText("consistency", "As shown in Fig. 1a, c and Fig. S1(a), (b), (d), the results agree.")
                        .Where(i => i.Subtype == "subfigure_sequence").ToArray();
                    AssertTrue(bodySubGap.Any(i => i.Desc.Contains("Fig. 1") && i.Desc.Contains("(b)")) &&
                        bodySubGap.Any(i => i.Desc.Contains("Fig. S1") && i.Desc.Contains("(c)")),
                        "expected body subfigure gaps (b) for Fig. 1 and (c) for Fig. S1");

                    var cnSubGap = ScanText("consistency", "如图 1(a) 和图 1(c) 所示。")
                        .Where(i => i.Subtype == "subfigure_sequence").ToArray();
                    AssertTrue(cnSubGap.Length == 1 && cnSubGap[0].Desc.Contains("(b)"),
                        "expected Chinese subfigure gap (b)");

                    var capSubGap = ScanText("consistency", "Figure 1. (a) SEM; (c) XRD.")
                        .Where(i => i.Subtype == "subfigure_sequence").ToArray();
                    AssertTrue(capSubGap.Length == 1 && capSubGap[0].Desc.Contains("(b)"),
                        "expected caption internal subfigure gap (b)");

                    var uncitedPanel = ScanText("consistency", "See Fig. 1a and Fig. 1b.\rFigure 1. (a) SEM; (b) TEM; (c) XPS.")
                        .Where(i => i.Subtype == "subfigure_sequence").ToArray();
                    AssertTrue(uncitedPanel.Length == 1 && uncitedPanel[0].Desc.Contains("(c)"),
                        "expected uncited caption panel (c)");

                    var missingPanelInCap = ScanText("consistency", "See Fig. 1a, b, d.\rFigure 1. (a) SEM; (b) TEM; (c) XPS.")
                        .Where(i => i.Subtype == "subfigure_sequence").ToArray();
                    AssertTrue(missingPanelInCap.Any(i => i.Desc.Contains("(d)")) &&
                        missingPanelInCap.Any(i => i.Desc.Contains("(c)")),
                        "expected caption-missing panel (d) and uncited panel (c)");

                    AssertEqual(0, ScanText("consistency", "See Fig. 1.\rFigure 1. (a) SEM; (b) TEM.")
                        .Count(i => i.Subtype == "subfigure_sequence"),
                        "whole-figure citation should not trigger uncited panel warnings");

                    AssertEqual(0, ScanText("consistency", "See Fig. 1(a–c) and Fig. S1a–d.\rFigure 1. (a) A; (b) B; (c) C.")
                        .Count(i => i.Subtype == "subfigure_sequence"),
                        "continuous panels should not flag");
                }

                // 3. Independent rule switches
                var disabled = new PluginSettings();
                disabled.EnabledRules["consistency.citation_sequence_gap"] = false;
                disabled.EnabledRules["consistency.subfigure_sequence"] = false;
                using (SettingsManager.UseReadSnapshot(disabled))
                {
                    var hits = ScanText("consistency", "See Fig. 1 and Fig. 3. Also Fig. 1a, c.\rFigure 1. (a) SEM; (c) XRD.");
                    AssertTrue(!hits.Any(i => i.Subtype == "citation_sequence_gap" || i.Subtype == "subfigure_sequence"),
                        "disabled omission rules still fired");
                }
            });

            Run("ManuscriptInsights builds 6-series figure/subfigure numbering board and renders interactive chips", () =>
            {
                const string sample =
                    "See Fig. 1(a), (b) and Fig. 3. Also check Supporting Fig. 1 and SI Fig. 3. See Extended Data Fig. 1.\r" +
                    "Figure 1. (a) SEM; (b) TEM; (c) XPS.\r" +
                    "Figure 3. Summary.\r" +
                    "Extended Data Figure 1. Overview.\r";
                var data = ManuscriptInsights.Read(sample, true, false, CancellationToken.None);
                AssertEqual(3, data.FigureBoards.Count, "expected 3 active series boards (main, supporting, extended data)");

                var mainBoard = data.FigureBoards.Single(b => b.SeriesName == "主图");
                AssertEqual(3, mainBoard.Slots.Count, "expected main slots 1, 2(gap), 3");
                AssertTrue(mainBoard.Slots[0].Number == 1 && mainBoard.Slots[0].Status == ManuscriptInsights.FigureSlotStatus.Warning &&
                    mainBoard.Slots[0].BadgeText == "子图!" && mainBoard.Slots[0].Subfigures.UncitedCaptionPanels.Contains('c'),
                    "expected Fig. 1 subfigure uncited warning for (c)");
                AssertTrue(mainBoard.Slots[1].Number == 2 && mainBoard.Slots[1].IsGap &&
                    mainBoard.Slots[1].Status == ManuscriptInsights.FigureSlotStatus.Missing && mainBoard.Slots[1].BadgeText == "缺",
                    "expected Fig. 2 gap slot");
                AssertTrue(mainBoard.Slots[2].Number == 3 && mainBoard.Slots[2].Status == ManuscriptInsights.FigureSlotStatus.Complete,
                    "expected Fig. 3 complete slot");

                var suppBoard = data.FigureBoards.Single(b => b.SeriesName == "支撑图");
                AssertEqual(3, suppBoard.Slots.Count, "expected supporting slots S1, S2(gap), S3");
                AssertTrue(suppBoard.Slots[1].DisplayLabel == "S2" && suppBoard.Slots[1].IsGap,
                    "expected S2 gap slot in supporting board");

                var extBoard = data.FigureBoards.Single(b => b.SeriesName == "Extended Data 图");
                AssertTrue(extBoard.Slots.Count == 1 && extBoard.Slots[0].DisplayLabel == "ED 1" &&
                    extBoard.Slots[0].Status == ManuscriptInsights.FigureSlotStatus.Complete,
                    "expected ED 1 complete slot");

                AssertEqual(2, data.BoardMissingCount, "expected 2 missing gap slots (Fig. 2 + S2)");
                AssertEqual(1, data.SubfigureIssueCount, "expected 1 subfigure issue (Fig. 1 uncited c)");
                AssertTrue(data.Problems.Any(p => p.Title.Contains("子图") && p.Title.Contains("(c)")),
                    "expected uncited subfigure problem entry");
                AssertTrue(data.Problems.Any(p => p.Title.Contains("S2")),
                    "expected supporting gap S2 problem entry");

                // Exercise WPF XAML layout, board chip generation, and subfigure detail panel on an STA thread.
                Exception wpfError = null;
                var sta = new System.Threading.Thread(() =>
                {
                    try
                    {
                        var pane = new Manuscript_guide.UI.TaskPaneWPFControl();
                        try
                        {
                            pane.DisplayFiguresForTest(data);
                            var boardRows = (System.Windows.Controls.StackPanel)pane.FindName("figuresBoardRows");
                            var detail = (System.Windows.Controls.Border)pane.FindName("figuresSlotDetail");
                            var kpiMissing = (System.Windows.Controls.TextBlock)pane.FindName("figuresKpiMissing");
                            var kpiWarn = (System.Windows.Controls.TextBlock)pane.FindName("figuresKpiWarning");
                            var panelsHost = (System.Windows.Controls.StackPanel)pane.FindName("figuresSlotPanelsHost");
                            AssertEqual(3, boardRows.Children.Count, "expected 3 rendered series board cards");
                            AssertEqual("2", kpiMissing.Text, "KPI missing count mismatch");
                            AssertEqual("1", kpiWarn.Text, "KPI warning count mismatch");
                            AssertTrue(detail.Visibility == System.Windows.Visibility.Visible, "auto-selected issue slot detail should be visible");

                            // Click Fig. 1 chip to verify subfigure panel chips render.
                            var firstCard = (System.Windows.Controls.Border)boardRows.Children[0];
                            var cardStack = (System.Windows.Controls.StackPanel)firstCard.Child;
                            var wrap = (System.Windows.Controls.WrapPanel)cardStack.Children[1];
                            var fig1Chip = (System.Windows.Controls.Button)wrap.Children[0];
                            fig1Chip.RaiseEvent(new System.Windows.RoutedEventArgs(System.Windows.Controls.Button.ClickEvent));
                            var panelsWrap = (System.Windows.Controls.WrapPanel)pane.FindName("figuresSlotPanels");
                            AssertTrue(panelsHost.Visibility == System.Windows.Visibility.Visible && panelsWrap.Children.Count == 3,
                                "expected 3 clickable subfigure panel chips (a)(b)(c) for Fig. 1");
                        }
                        finally { pane.Shutdown(); }
                    }
                    catch (Exception ex) { wpfError = ex; }
                });
                sta.SetApartmentState(System.Threading.ApartmentState.STA);
                sta.Start();
                sta.Join();
                if (wpfError != null) throw new InvalidOperationException("WPF figure board test failed: " + wpfError.Message, wpfError);
            });

            Run("Statistical p-value, plus-minus precision, percent/thousand consistency and degree homoglyphs", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var pHits = ScanText("data", "Results showed p = 0.000, p = 1.4, p<0.05, and P < 0.01 vs p < 0.01, plus power P = 100 W.")
                        .Where(i => i.Subtype == "StatisticalPValue").ToArray();
                    AssertTrue(pHits.Any(i => i.OriginalText == "p = 0.000" && i.Desc.Contains("0.001")), "missing p = 0.000 warning");
                    AssertTrue(pHits.Any(i => i.OriginalText == "p = 1.4" && i.Desc.Contains("[0, 1]")), "missing p > 1 warning");
                    AssertTrue(pHits.Any(i => i.OriginalText == "p<0.05"), "missing p<0.05 spacing warning");
                    AssertTrue(!pHits.Any(i => i.OriginalText.Contains("100")), "physics power P = 100 W misflagged as p-value");

                    var pmHits = ScanText("data", "Mean values were 12.5 ± 0.34 and 15 ± 0.2, while 12.5 ± 0.3 is aligned.")
                        .Where(i => i.Subtype == "PlusMinusPrecision").Select(i => i.OriginalText).ToArray();
                    AssertTrue(pmHits.Contains("12.5 ± 0.34") && pmHits.Contains("15 ± 0.2") && !pmHits.Contains("12.5 ± 0.3"),
                        "plus-minus precision mismatch check failed: " + string.Join(", ", pmHits));

                    var pctHits = ScanText("data", "Yield was 10–20%, 30–40%, and once 50%–60%.")
                        .Where(i => i.Subtype == "PercentRangeConsistency").ToArray();
                    AssertTrue(pctHits.Length == 1 && pctHits[0].OriginalText == "50%–60%", "expected minority percent range 50%–60%");

                    var thHits = ScanText("data", "Counts reached 10,000, 20,000, and 50000.")
                        .Where(i => i.Subtype == "ThousandSeparatorConsistency").ToArray();
                    AssertTrue(thHits.Length == 1 && thHits[0].OriginalText == "50000", "expected minority ungrouped number 50000");

                    var degHits = ScanText("punc", "The angle was 90º and temperature was 25 ºC and 300℃ in air.")
                        .Where(i => i.Subtype == "DegreeHomoglyph").ToArray();
                    AssertTrue(degHits.Count(i => i.RecommendFix == "\u00B0") == 2 &&
                        degHits.Any(i => i.OriginalText == "℃" && i.RecommendFix == "°C"),
                        "expected degree homoglyph fixes for º and ℃");
                }
            });

            Run("Abstract acronym independence and abstract citation ban", () =>
            {
                const string text =
                    "Abstract\r" +
                    "We used scanning electron microscopy (SEM) and atomic force microscopy (AFM) in this work. SEM images were clear. See Fig. 1 and [1].\r" +
                    "Keywords: microscopy\r" +
                    "Introduction\r" +
                    "Here SEM is applied again without redefinition.\r";
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var capHits = ScanText("cap", text).Where(i => i.Subtype == "AbstractAcronymIndependence").ToArray();
                    AssertTrue(capHits.Any(i => i.OriginalText.Contains("(AFM)") && i.Desc.Contains("仅出现 1 次")),
                        "expected single-use abstract acronym AFM warning");
                    AssertTrue(capHits.Any(i => i.OriginalText == "SEM" && i.Desc.Contains("重新定义")),
                        "expected missing body redefinition warning for SEM");

                    var banHits = ScanText("consistency", text).Where(i => i.Subtype == "abstract_citation_ban").ToArray();
                    AssertTrue(banHits.Any(i => i.OriginalText == "[1]") && banHits.Any(i => i.OriginalText == "Fig. 1"),
                        "expected abstract citation ban warnings for [1] and Fig. 1");
                }
            });

            Run("Equation numbering closure/board, bracket citation compression and duplicate bibliography detection", () =>
            {
                const string eqText =
                    "As shown in Eq. (1), Eq. (2), Eq. 4, and Eq. (5):\r" +
                    "E = m c^2\t(1)\r" +
                    "F = m a\t(3)\r" +
                    "V = I R\t(3)\r" +
                    "G = k T\t(4)\r" +
                    "See also [1, 2, 3] and [5, 2, 8] and [1, 2].\r" +
                    "References\r" +
                    "[1] Smith A. Highly accurate synthesis of layered transition metal dichalcogenides. Nature. 2024.\r" +
                    "[2] Smith A. Highly accurate synthesis of layered transition metal dichalcogenides. Nature. 2024.\r";
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    var issues = ScanText("consistency", eqText);
                    var eqHits = issues.Where(i => i.Subtype == "equation_numbering").ToArray();
                    AssertTrue(eqHits.Any(i => i.Desc.Contains("重复")), "expected duplicate equation (3)");
                    AssertTrue(eqHits.Any(i => i.Desc.Contains("跳至")), "expected skipped equation (1)->(3)");
                    AssertTrue(eqHits.Any(i => i.Desc.Contains("(5)")), "expected missing equation (5)");
                    AssertTrue(eqHits.Any(i => i.Desc.Contains("混用")), "expected mixed Eq. (n) vs Eq. n style");

                    var citeHits = issues.Where(i => i.Subtype == "citation_bracket_format").ToArray();
                    AssertTrue(citeHits.Any(i => i.OriginalText == "[1, 2, 3]" && i.Desc.Contains("[1–3]")),
                        "expected [1, 2, 3] -> [1–3] compression warning");
                    AssertTrue(citeHits.Any(i => i.OriginalText == "[5, 2, 8]" && i.Desc.Contains("[2, 5, 8]")),
                        "expected [5, 2, 8] -> [2, 5, 8] sort warning");
                    AssertTrue(!citeHits.Any(i => i.OriginalText == "[1, 2]"), "[1, 2] pair should not be flagged");

                    var dupHits = ManuscriptConsistencyScanner.FindDuplicateBibliographyEntries(eqText, CancellationToken.None);
                    AssertTrue(dupHits.Count == 1 && dupHits[0].FirstNum == 1 && dupHits[0].DupNum == 2 && !dupHits[0].SameDoi,
                        "expected title-based duplicate bibliography entry [1] & [2]");

                    var insights = ManuscriptInsights.Read(eqText, true, false, CancellationToken.None);
                    AssertTrue(insights.FigureBoards.Any(b => b.SeriesName == "公式" &&
                        b.Slots.Any(s => s.Number == 2 && s.BadgeText == "无式") &&
                        b.Slots.Any(s => s.Number == 3 && s.BadgeText == "重") &&
                        b.Slots.Any(s => s.Number == 5 && s.BadgeText == "无式")),
                        "expected equation board with missing-equation slots (2),(5) and duplicate slot (3)");
                    AssertTrue(insights.Citations.Any(c => c.Title.Contains("重复收录")),
                        "expected duplicate bibliography finding in ManuscriptInsights citations");
                }
            });
        }
    }
}
