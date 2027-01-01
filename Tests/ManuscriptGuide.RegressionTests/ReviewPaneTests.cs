using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void TestIgnoredAnchors()
        {
            var pane = new TaskPaneWPFControl();
            try
            {
                const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
                var type = pane.GetType();
                var rows = (List<IssueItem>)type.GetField("currentIssues", flags).GetValue(pane);
                var history = (Stack<IssueItem>)type.GetField("ignoredSuggestions", flags).GetValue(pane);
                var adjust = type.GetMethod("AdjustIssueOffsetsAfterMutation", flags);
                var before = Row(0, "300K", "300 K");
                var edited = Row(4, "300K", "300 K");
                var crossing = Row(3, "K30", "other");
                var nested = Row(5, "00", "other");
                var after = Row(8, "300K", "300 K");
                rows.Add(edited);
                foreach (var row in new[] { before, crossing, after, nested })
                {
                    row.IsIgnored = true;
                    rows.Add(row);
                    history.Push(row);
                }
                adjust.Invoke(pane, new object[] { edited, 5, 1 });
                AssertTrue(history.SequenceEqual(new[] { after, before }) && crossing.IsIgnored && nested.IsIgnored,
                    "overlap remained restorable or ignored order changed");
                AssertTrue(before.End == 4 && after.Start == 9 && after.End == 13,
                    "adjacent ignored spans were invalidated or not shifted");
                adjust.Invoke(pane, new object[] { edited, 4, -1 });
                AssertTrue(after.Start == 8 && after.End == 12 && history.SequenceEqual(new[] { after, before }),
                    "undo brought back a stale overlap or lost the offset");
                var sameLength = Row(4, "300K", "300k");
                sameLength.IsIgnored = true;
                rows.Add(sameLength);
                history.Push(sameLength);
                adjust.Invoke(pane, new object[] { edited, 4, 0 });
                AssertTrue(sameLength.IsIgnored && history.SequenceEqual(new[] { after, before }),
                    "same-length overlapping edit remained restorable");
            }
            finally { pane.Shutdown(); }
        }

        private static void TestReviewPane()
        {
            var pane = new TaskPaneWPFControl();
            try
            {
                const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
                var type = pane.GetType();
                var rows = new List<IssueItem> { Row(0, "MoSe₂", "MoSe2"), Row(20, "CuInP₂S₆", "CuInP2S6"), Row(45, "MoSₓ", "MoSx", false) };
                rows[2].RuleTitle = "描述性物理角标";
                rows[2].RuleId = "sub.descriptive_subscript";
                rows[2].Subtype = "DescriptiveSubscript";
                rows[2].OriginalText = "Vth";
                rows[2].End = rows[2].Start + 3;
                rows[2].RecommendFix = "Vth";
                rows[2].Context = "The threshold voltage 【Vth】 was extracted from the transfer curve.";
                rows[2].Desc = "请结合上下文确认描述性下标。";
                rows[2].AutoFixReason = "需人工确认变量含义。";
                type.GetField("currentIssues", flags).SetValue(pane, rows);
                type.GetField("currentModuleType", flags).SetValue(pane, "sub");
                type.GetField("currentSnapshot", flags).SetValue(pane, CreateSnapshot("MoSe₂".PadRight(20) +
                    "CuInP₂S₆".PadRight(25) + "Vth"));
                type.GetField("scanComplete", flags).SetValue(pane, true);
                type.GetMethod("ShowPanel", flags).Invoke(pane, new object[] { "active" });
                type.GetMethod("PopulateModuleConfigPanel", flags).Invoke(pane, new object[] { "sub" });
                type.GetMethod("RebuildRuleChoices", flags).Invoke(pane, new object[] {false});
                type.GetMethod("RefreshReview", flags).Invoke(pane, null);
                ((TextBlock)pane.FindName("txtTitleText")).Text = "角标与改写";
                ((TextBlock)pane.FindName("txtFooterStatus")).Text = "共发现 3 处建议。点击建议可定位原文。";
                var query = (TextBox)pane.FindName("txtIssueFilter");
                var state = (ListBox)pane.FindName("cmbIssueState");
                var fix = (Button)pane.FindName("btnFixAllModule");
                var export = (Button)pane.FindName("btnExportReview");
                var list = (ListBox)pane.FindName("itemsIssueList");
                AssertTrue(fix.IsEnabled && list.Items.Count == 3 && fix.Content.ToString().Contains("(2)"), "initial state");
                fix.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                var picker = (BatchRulePicker)pane.FindName("batchPicker");
                AssertTrue(picker.Visibility == Visibility.Visible &&
                    ((Grid)pane.FindName("panelRepairs")).Visibility == Visibility.Visible, "rule chooser not opened");
                RenderProfilePage(pane, "batch-rules", "batchPicker");
                var preview = (Expander)picker.FindName("preview");
                preview.IsExpanded = true;
                RenderProfilePage(pane, "batch-preview", "batchPicker");
                ((ComboBox)picker.FindName("previewFilter")).SelectedIndex = 2;
                RenderProfilePage(pane, "batch-skipped", "batchPicker");
                preview.IsExpanded = false;
                ((Button)pane.FindName("btnQuickResults")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                AssertTrue(((Grid)pane.FindName("panelActiveScan")).Visibility == Visibility.Visible &&
                    list.Items.Count == 3, "results shortcut lost list");
                if (Environment.GetEnvironmentVariable("MANUCHECK_RENDER_TEST") == "1" && Directory.Exists("work"))
                {
                    foreach (string panel in new[] { "overview", "keyword", "rules", "rule-search", "format", "compact", "active" })
                    foreach (int width in new[] { 280, 320, 376, 460 })
                    {
                        pane.CompactReview = panel == "compact";
                        list.SelectedIndex = panel == "compact" ? 1 : -1;
                        type.GetMethod("ShowPanel", flags).Invoke(pane, new object[] { panel == "compact" ? "active" : panel == "rule-search" ? "rules" : panel });
                        if (panel == "rule-search") ((TextBox)pane.FindName("ruleSearch")).Text = "空格";
                        if (panel == "format") ((ComboBox)pane.FindName("formatPreset")).SelectedIndex = 2;
                        if (panel == "active" || panel == "compact") ((TextBlock)pane.FindName("txtTitleText")).Text = "角标与改写";
                        pane.Measure(new Size(width, 780));
                        pane.Arrange(new Rect(0, 0, width, 780));
                        pane.UpdateLayout();
                        if (panel == "active")
                        {
                            var label = (TextBlock)pane.FindName("rescanLabel");
                            AssertTrue((label.Visibility == Visibility.Visible) == (width >= 376),
                                "review action label at " + width);
                            var rescan = (Button)pane.FindName("btnRescan");
                            var choose = (Button)pane.FindName("btnFixAllModule");
                            AssertTrue(choose.TranslatePoint(new Point(), pane).Y == rescan.TranslatePoint(new Point(), pane).Y,
                                "review actions wrapped at " + width);
                        }
                        if (panel == "format")
                        {
                            AssertTrue(((ComboBox)pane.FindName("formatPreset")).SelectedIndex == 2 &&
                                pane.ReadFormatOptions().FirstLineChars == 2, "layout lost preset at " + width);
                            foreach (string name in new[] { "btnSample", "btnFormatPreview", "btnFormatApply", "currentFunction", "formatPreset", "fmtLatin" })
                            {
                                var control = (FrameworkElement)pane.FindName(name);
                                Point left = control.TranslatePoint(new Point(), pane);
                                AssertTrue(left.X >= 0 && left.X + control.ActualWidth <= width + 1 && control.ActualWidth > 24,
                                    "clipped " + name + " at " + width);
                            }
                        }
                        var image = new RenderTargetBitmap(width, 780, 96, 96, PixelFormats.Pbgra32);
                        image.Render(pane);
                        var encoder = new PngBitmapEncoder();
                        encoder.Frames.Add(BitmapFrame.Create(image));
                        using (var stream = File.Create("work/" + panel + "-" + width + ".png")) encoder.Save(stream);
                    }
                }
                var rule = (ComboBox)pane.FindName("cmbIssueRule");
                rule.SelectedIndex = 2;
                AssertTrue(list.Items.Count == 1 && !fix.IsEnabled && list.Items[0] == rows[2], "manual rule");
                rule.SelectedIndex = 1;
                AssertTrue(list.Items.Count == 2 && fix.IsEnabled && EventBus.CurrentReviewState.CanFix, "rule narrowing");
                rows.RemoveAt(2);
                type.GetMethod("RebuildRuleChoices", flags).Invoke(pane, new object[] {true});
                type.GetMethod("RefreshReview", flags).Invoke(pane, null);
                AssertEqual(2, list.Items.Count, "rule rescan");
                rows.Add(Row(45, "manual", "manual", false));
                rows[2].RuleId = "sub.descriptive_subscript";
                type.GetMethod("RebuildRuleChoices", flags).Invoke(pane, new object[] {false});
                type.GetMethod("RefreshReview", flags).Invoke(pane, null);
                rule.SelectedIndex = 2;
                var restored = rows[2];
                rows.RemoveAt(2);
                type.GetMethod("RebuildRuleChoices", flags).Invoke(pane, new object[] {true});
                type.GetMethod("RefreshReview", flags).Invoke(pane, null);
                AssertTrue(list.Items.Count == 0 && !fix.IsEnabled, "disappearing rule broadened scope");
                rows.Add(restored);
                type.GetMethod("RebuildRuleChoices", flags).Invoke(pane, new object[] {false});
                type.GetMethod("RefreshReview", flags).Invoke(pane, null);
                query.Text = "CuInP";
                AssertTrue(list.Items.Count == 1 && list.Items[0] == rows[1] && fix.IsEnabled && fix.Content.ToString().Contains("(1)"), "query");
                state.SelectedIndex = 2;
                AssertTrue(list.Items.Count == 0 && !fix.IsEnabled && !export.IsEnabled, "empty filter");
                query.Clear();
                AssertTrue(list.Items.Count == 1 && !fix.IsEnabled && export.IsEnabled, "manual filter");
                ((Button)pane.FindName("btnBatchReason")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                AssertTrue(preview.IsExpanded && !((Button)picker.FindName("applyRules")).IsEnabled &&
                    ((ListBox)picker.FindName("previewList")).Items.Count == 1, "manual-only preview disappeared or enabled repair");
                ((Button)pane.FindName("btnQuickResults")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                state.SelectedIndex = 0;
                type.GetField("scanTruncated", flags).SetValue(pane, true);
                type.GetMethod("RefreshReview", flags).Invoke(pane, null);
                AssertTrue(!fix.IsEnabled && export.IsEnabled, "truncated result");
            }
            finally { pane.Shutdown(); }
        }
    }
}
