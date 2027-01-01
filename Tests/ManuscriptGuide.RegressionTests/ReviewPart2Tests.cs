using System;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunReviewPart2Tests()
        {
            Run("Batch preview counts protected and overlapping rows, skips individual items and rejects stale edits", () =>
            {
                const string text = " A₂ B₂ C₂ D₂ E₂ F₂";
                var snapshot = CreateSnapshot(text);
                snapshot.ContentStart = 100;
                snapshot.ContentEnd += 100;
                snapshot.ProtectedRanges = new ProtectedRangeIndex(new List<ProtectedTextRange>
                {
                    new ProtectedTextRange { Start = 104, End = 106 }
                });
                var first = Row(1, "A₂", "A2");
                var blocked = Row(4, "B₂", "B2");
                var overlap = Row(7, "C₂", "C2");
                var hidden = Row(8, "₂", "2");
                hidden.RuleId = "hidden";
                var manual = Row(10, "D₂", "D2", false);
                manual.AutoFixReason = "需核对含义。";
                var last = Row(13, "E₂", "E2");
                var outside = Row(16, "F₂", "F2");
                var plan = ReviewPlan.Create(new[] { last, hidden, overlap, first, blocked, outside, manual },
                    "", ReviewFilter.All, first.RuleId, new ReviewScope(1, 15));
                var picker = new BatchRulePicker();
                int requests = 0;
                picker.ApplyRequested += (s, e) => requests++;
                picker.Display(plan, "选区校对", snapshot);
                var preview = picker.Preview;
                var rows = preview.Rows;
                AssertTrue(rows.Length == 5 && rows[0].Position == "正文第 2–3 位" &&
                    rows[0].Before == "A₂" && rows[0].After == "A2（角标）" && rows[0].Rule == first.RuleTitle &&
                    rows[1].Reason.Contains("保护") && rows[2].Reason.Contains("重叠") && rows[3].Reason == manual.AutoFixReason &&
                    preview.Changes.SequenceEqual(new[] { last, first }), "reading order, hidden conflict, protection or scope");
                var apply = (Button)picker.FindName("applyRules");
                var filter = (ComboBox)picker.FindName("previewFilter");
                var list = (ListBox)picker.FindName("previewList");
                ((Expander)picker.FindName("preview")).IsExpanded = true;
                var host = new Border { Background = SystemColors.WindowBrush, Child = picker };
                RenderProfileElement(host, 248, 820, "batch-scope");
                AssertTrue(list.Items.Count == 5 && apply.Content.ToString().Contains("2 处"), "preview count");
                BatchToggle(list, "本次跳过").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                AssertTrue(requests == 0 && preview.Select(picker.SelectedRules(plan), picker.Omitted).Single() == last &&
                    apply.Content.ToString().Contains("1 处"), "single omission changed the wrong range");
                filter.SelectedIndex = 2;
                host.UpdateLayout();
                AssertTrue(list.Items.Count == 4 &&
                    ((TextBlock)picker.FindName("previewHint")).Text.Contains("1 处未显示的建议仍将修复"),
                    "skipped filter did not count omission or explain the hidden repair in a small list");
                BatchToggle(list, "重新加入").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                filter.SelectedIndex = 1;
                AssertTrue(list.Items.Count == 2 && preview.Select(picker.SelectedRules(plan), picker.Omitted)
                    .SequenceEqual(new[] { last, first }) && requests == 0, "re-include widened the review or wrote to Word");
                AssertTrue(!preview.IsCurrent(plan, CreateSnapshot(text)), "accepted a different document snapshot");
                last.RecommendFix = "changed";
                apply.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                AssertTrue(requests == 0 && !apply.IsEnabled && picker.SelectedRules(plan).Count == 0 &&
                    rows.Last().After == "E2（角标）", "stale replacement authorized or rewrote the preview");
            });

            Run("Batch primary action stays fixed across long lists, filters, detached Word panes and high contrast", () =>
            {
                var text = new System.Text.StringBuilder();
                var rows = new List<IssueItem>();
                for (int i = 0; i < 200; i++)
                {
                    string token = $"Sample{i:D3}₂";
                    rows.Add(Row(text.Length, token, token.Replace('₂', '2')));
                    text.Append(token).Append(" ");
                }
                var snapshot = CreateSnapshot(text.ToString());
                var plan = ReviewPlan.Create(rows, "", ReviewFilter.All);
                void Exercise(BatchRulePicker picker, FrameworkElement view, ScrollViewer scroll, string key)
                {
                    var apply = (Button)picker.FindName("applyRules");
                    var groups = (ListBox)picker.FindName("rules");
                    var list = (ListBox)picker.FindName("previewList");
                    var filter = (ComboBox)picker.FindName("previewFilter");
                    var search = (TextBox)picker.FindName("previewSearch");
                    int requests = 0;
                    picker.ApplyRequested += (s, e) => requests++;
                    ((Expander)picker.FindName("preview")).IsExpanded = true;
                    RenderProfileElement(view, 260, 350, key + "-top");
                    double CheckAction(int count)
                    {
                        view.UpdateLayout();
                        var at = apply.TranslatePoint(new Point(), view);
                        AssertTrue(view.IsAncestorOf(apply) && !scroll.IsAncestorOf(apply) &&
                            apply.ActualHeight >= 34 && at.X >= 0 && at.X + apply.ActualWidth <= view.ActualWidth + 1 &&
                            at.Y >= view.ActualHeight - 100 && at.Y + apply.ActualHeight <= view.ActualHeight + 1 &&
                            apply.IsEnabled == (count > 0) && apply.Content.ToString() == $"修复所选项（{count} 处）",
                            key + " action clipped, scrolled or counted incorrectly at " + at);
                        return at.Y;
                    }
                    double top = CheckAction(200);
                    AssertTrue(scroll.ScrollableHeight > 0 && groups.Items.Count == 200 && list.Items.Count == 200 &&
                        groups.ItemContainerGenerator.ContainerFromIndex(199) == null, key + " unbounded group list");
                    groups.ScrollIntoView(groups.Items[199]);
                    list.ScrollIntoView(list.Items[199]);
                    scroll.ScrollToBottom();
                    RenderProfileElement(view, 260, 350, key + "-end");
                    AssertTrue(scroll.VerticalOffset > 0 && Math.Abs(CheckAction(200) - top) < 1,
                        key + " action moved with the list");
                    search.Text = "Sample127";
                    view.UpdateLayout();
                    AssertTrue(list.Items.Count == 1, key + " preview filter");
                    BatchToggle(list, "本次跳过").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    filter.SelectedIndex = 2;
                    AssertTrue(Math.Abs(CheckAction(199) - top) < 1 && picker.Omitted.Single() == rows[127],
                        key + " scoped omission moved the button or hid its count");
                    ((Button)picker.FindName("clearRules")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    AssertTrue(Math.Abs(CheckAction(0) - top) < 1 && requests == 0, key + " empty selection");
                    ((Button)picker.FindName("allRules")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    AssertTrue(Math.Abs(CheckAction(199) - top) < 1 && requests == 0, key + " restored selection");
                    RenderProfileElement(view, 320, 620, key + "-filtered");
                    CheckAction(199);
                }

                var standalone = new BatchRulePicker();
                standalone.Display(plan, "角标", snapshot);
                Exercise(standalone, standalone, (ScrollViewer)standalone.FindName("pickerScroll"), "batch-fixed");
                FrameworkElement module = null;
                var pane = new TaskPaneWPFControl(null, _ => { }, (key, title, view) => module = view, () => true);
                try
                {
                    const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
                    var type = pane.GetType();
                    type.GetField("currentIssues", flags).SetValue(pane, rows);
                    type.GetField("currentModuleType", flags).SetValue(pane, "sub");
                    type.GetField("currentSnapshot", flags).SetValue(pane, snapshot);
                    type.GetField("scanComplete", flags).SetValue(pane, true);
                    type.GetMethod("RefreshReview", flags).Invoke(pane, null);
                    pane.RunReviewCommandAsync(ReviewCommand.OpenRepairs).GetAwaiter().GetResult();
                    var picker = (BatchRulePicker)pane.FindName("batchPicker");
                    var apply = (Button)picker.FindName("applyRules");
                    Exercise(picker, module, (ScrollViewer)pane.FindName("repairScroll"), "batch-fixed-module");
                    pane.ApplyPanePalette(true);
                    RenderProfileElement(module, 280, 420, "batch-fixed-contrast");
                    AssertTrue(apply.Background == SystemColors.HighlightBrush && apply.Foreground == SystemColors.HighlightTextBrush,
                        "docked action lost the live high-contrast palette");
                    picker.Display(null, "");
                    module.UpdateLayout();
                    AssertTrue(!apply.IsEnabled && ((Border)pane.FindName("repairActionHost")).ActualHeight == 0,
                        "closing a review left the action bar mounted and actionable");
                }
                finally
                {
                    pane.ApplyPanePalette(SystemParameters.HighContrast);
                    pane.Shutdown();
                }
            });

            Run("Large journal preview filters 5000 findings without losing scope or rebuilding rows on a single omission", () =>
            {
                // Literal, configurable manuscript conventions, not a publisher's
                // complete style guide. These 2,000 rows go through the scanner.
                var settings = CustomJournal(CustomRule("Fig.", "Figure", "图号"),
                    CustomRule("colour", "color", "拼写"), CustomRule("wt.%", "wt%", "单位"),
                    CustomRule("sulphate", "sulfate", "术语"));
                using (SettingsManager.UseReadSnapshot(settings))
                {
                    const string sentence = "Fig. 4 shows the colour of a 5 wt.% sulphate solution. ";
                    var text = new System.Text.StringBuilder(string.Concat(Enumerable.Repeat(sentence, 500)));
                    var findings = CustomScan(text.ToString());
                    AssertTrue(findings.Count == 2000 && findings.All(i => i.CanAutoFix), "journal scanner fixture");
                    void Add(string original, string replacement, string id)
                    {
                        var item = Row(text.Length, original, replacement);
                        item.RuleId = id;
                        item.RuleTitle = DiagnosticRuleRegistry.FindByKey(id).Title;
                        item.Type = id.Split('.')[0];
                        item.Subtype = id.Substring(id.IndexOf('.') + 1);
                        findings.Add(item);
                        text.Append(original).Append(" ");
                    }
                    for (int i = 0; i < 500; ++i)
                    {
                        Add("MoSe₂", "MoSe2", "sub.unicode_subsup_to_native");
                        Add("300K", "300 K", "data.value_unit_spacing");
                        Add("2x10", "2×10", "data.scientific_notation");
                        Add("，", ",", "punc.fullwidth_punctuation");
                        Add(",a", ", a", "punc.punctuation_spacing");
                        Add("µ", "μ", "punc.greek_mu_encoding");
                    }
                    var source = CreateSnapshot(text.ToString());
                    var plan = ReviewPlan.Create(findings, "", ReviewFilter.All);
                    var picker = new BatchRulePicker();
                    var watch = System.Diagnostics.Stopwatch.StartNew();
                    picker.Display(plan, "全文校对", source);
                    var filter = (ComboBox)picker.FindName("previewFilter");
                    var query = (TextBox)picker.FindName("previewSearch");
                    var list = (ListBox)picker.FindName("previewList");
                    ((Expander)picker.FindName("preview")).IsExpanded = true;
                    var host = new Border { Background = SystemColors.WindowBrush, Child = picker };
                    RenderProfileElement(host, 280, 1040, "batch-journal-large");
                    double firstMs = watch.Elapsed.TotalMilliseconds;
                    AssertTrue(list.Items.Count == 5000 && picker.Preview.Changes.Length == 5000 &&
                        list.ItemContainerGenerator.ContainerFromIndex(4999) == null, "all preview controls were materialized");
                    var view = list.ItemsSource;
                    var summary = (TextBlock)picker.FindName("searchSummary");
                    query.Text = "COLOUR";
                    host.UpdateLayout();
                    var first = list.Items[0];
                    var skip = BatchToggle(list, "本次跳过");
                    AssertTrue(list.Items.Count == 500 && skip != null && summary.Text.Contains("4500 处未显示的建议仍将修复") &&
                        System.Windows.Automation.AutomationProperties.GetName(skip).Contains("拼写"), "search or accessible toggle");
                    skip.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    AssertTrue(ReferenceEquals(first, list.Items[0]) && ReferenceEquals(view, list.ItemsSource) &&
                        summary.Text.Contains("4500 处未显示的建议仍将修复") &&
                        picker.Preview.Select(picker.SelectedRules(plan), picker.Omitted).Count == 4999,
                        "search changed the write list or a toggle rebuilt the view");
                    watch.Restart();
                    for (int i = 0; i < 10; ++i)
                    {
                        filter.SelectedIndex = 1;
                        AssertTrue(list.Items.Count == 499 && summary.Text.Contains("4500 处未显示"), "ready query");
                        filter.SelectedIndex = 3;
                        AssertTrue(list.Items.Count == 1 && ReferenceEquals(first, list.Items[0]), "restore filter");
                        query.Text = "不存在";
                        AssertTrue(list.Items.Count == 0 && summary.Text.Contains("4999 处未显示"), "empty search");
                        query.Text = "colour";
                        filter.SelectedIndex = 0;
                    }
                    Console.WriteLine($"BATCH PREVIEW rows=5000 journal=2000 first={firstMs:F1}ms " +
                        $"filters50={watch.Elapsed.TotalMilliseconds:F1}ms");
                    AssertTrue(ReferenceEquals(view, list.ItemsSource) && picker.Omitted.Count == 1 &&
                        !findings.Any(i => i.IsFixed), "filter cycle changed the selection or triggered repair");
                    if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1")
                    {
                        var pane = new TaskPaneWPFControl(null, _ => { });
                        try
                        {
                            host.Resources.MergedDictionaries.Add(pane.Resources);
                            host.SetResourceReference(Border.BackgroundProperty, "PaneSurface");
                            host.Padding = new Thickness(14);
                            picker.FontFamily = pane.FontFamily;
                            picker.FontSize = pane.FontSize;
                            picker.UseLayoutRounding = true;
                            RenderProfileElement(host, 360, 940, "batch-journal-search");
                        }
                        finally { pane.Shutdown(); }
                    }
                    query.Text = "不存在";
                    AssertTrue(summary.Text.Contains("4999 处未显示"), "empty all-items search hid the repair scope");
                    ((Button)picker.FindName("clearRules")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    AssertTrue(!summary.Text.Contains("未显示"), "no selected rules but a repair warning remained");
                    ((Button)picker.FindName("allRules")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    AssertTrue(summary.Text.Contains("4999 处未显示"), "reselecting rules lost the single omission");
                    query.Clear();
                    AssertTrue(list.Items.Count == 5000 && !summary.Text.Contains("未显示"), "clearing search kept a false warning");
                    var narrowed = ReviewPlan.Create(findings, "colour", ReviewFilter.All);
                    picker.Display(null, "", source);
                    picker.Display(narrowed, "全文校对", source);
                    AssertTrue(picker.Preview.Select(picker.SelectedRules(narrowed), picker.Omitted).Count == 499,
                        "return from an empty review lost the draft");
                    picker.Display(plan, "全文校对", source);
                    AssertTrue(picker.Preview.Select(picker.SelectedRules(plan), picker.Omitted).Count == 4999,
                        "restoring the previous filter lost hidden choices");
                    var newScan = CreateSnapshot(source.FullText);
                    picker.Display(plan, "全文校对", newScan);
                    AssertTrue(picker.Omitted.Count == 0 && !picker.HasPendingScope(plan, newScan),
                        "an identical new scan inherited a previous omission");
                }
            });
        }
    }
}
