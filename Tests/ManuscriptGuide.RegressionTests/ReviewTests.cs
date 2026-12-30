using System;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Media.Imaging;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static IssueItem Row(int start, string text, string suggestion, bool auto = true)
        {
            return new IssueItem
            {
                Start = start, End = start + text.Length, OriginalText = text, RecommendFix = suggestion,
                RuleId = "sub.unicode_subsup_to_native", Type = "sub", Subtype = "UnicodeSubscript",
                RuleTitle = "Unicode 角标识别与规范", Context = "The spectrum of 【" + text + "】 was recorded at 77 K.",
                Desc = "保留原有数字，改用 Word 原生上下标格式。", CanAutoFix = auto
            };
        }

        private static Button BatchToggle(DependencyObject parent, string label)
        {
            if (parent is Button button && button.Content as string == label) return button;
            for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
            {
                var found = BatchToggle(VisualTreeHelper.GetChild(parent, i), label);
                if (found != null) return found;
            }
            return null;
        }

        private static T GroupControl<T>(BatchRulePicker picker, int index) where T : FrameworkElement
        {
            T Find(DependencyObject parent)
            {
                if (parent is T control) return control;
                for (int i = 0; i < VisualTreeHelper.GetChildrenCount(parent); i++)
                {
                    var found = Find(VisualTreeHelper.GetChild(parent, i));
                    if (found != null) return found;
                }
                return null;
            }
            var groups = (ListBox)picker.FindName("rules");
            groups.ScrollIntoView(groups.Items[index]);
            groups.UpdateLayout();
            return Find(groups.ItemContainerGenerator.ContainerFromIndex(index));
        }

        private static void CheckGroup(BatchRulePicker picker, int index, bool value)
        {
            var box = GroupControl<CheckBox>(picker, index);
            box.SetCurrentValue(CheckBox.IsCheckedProperty, value);
            box.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        }

        private static void RunReviewTests()
        {
            Run("Embedded ribbon images match the custom artwork and command sizes", () =>
            {
                var resources = new System.Resources.ResourceManager("Manuscript_guide.Ribbon1", typeof(ReviewPlan).Assembly);
                int large = 0, small = 0;
                var icons = resources.GetResourceSet(System.Globalization.CultureInfo.InvariantCulture, true, true);
                foreach (System.Collections.DictionaryEntry item in icons)
                {
                    var key = (string)item.Key;
                    if (!key.EndsWith(".Image", StringComparison.Ordinal)) continue;
                    var bitmap = item.Value as System.Drawing.Bitmap;
                    AssertTrue(bitmap != null && bitmap.Height == bitmap.Width, "missing icon " + key);
                    if (bitmap.Width == 32) large++;
                    else if (bitmap.Width == 16) small++;
                    else throw new Exception("incorrect size " + key);
                    using (var drawn = RibbonIcons.Create(key.Substring(0, key.Length - 6), bitmap.Width))
                    {
                        int ink = 0;
                        for (int y = 0; y < bitmap.Height; y++)
                            for (int x = 0; x < bitmap.Width; x++)
                            {
                                var pixel = bitmap.GetPixel(x, y);
                                if (pixel.A > 16) ink++;
                                AssertTrue(pixel.ToArgb() == drawn.GetPixel(x, y).ToArgb(), "stale resource " + key);
                                if (x == 0 || y == 0 || x == bitmap.Width - 1 || y == bitmap.Height - 1)
                                    AssertTrue(pixel.A <= 16, "clipped icon " + key);
                            }
                        AssertTrue(ink >= 18, "empty icon " + key);
                    }
                }
                AssertTrue(large == 9 && small == 27, "wrong number of custom images");
            });
            Run("Ribbon artwork is distinct and unclipped at Word display scales", () =>
            {
                var resources = new System.Resources.ResourceManager("Manuscript_guide.Ribbon1", typeof(ReviewPlan).Assembly);
                var icons = resources.GetResourceSet(System.Globalization.CultureInfo.InvariantCulture, true, true);
                foreach (var dpi in new[] { 96, 120, 144, 168, 192 })
                {
                    var images = new HashSet<string>();
                    foreach (System.Collections.DictionaryEntry item in icons)
                    {
                        var key = (string)item.Key;
                        if (!key.EndsWith(".Image", StringComparison.Ordinal)) continue;
                        var source = (System.Drawing.Bitmap)item.Value;
                        int size = RibbonIcons.PixelSize(source.Width == 32, dpi);
                        AssertTrue(size == source.Width * dpi / 96, "wrong scaled size " + key);
                        using (var icon = RibbonIcons.Create(key.Substring(0, key.Length - 6), size))
                        using (var stream = new MemoryStream())
                        {
                            AssertTrue(icon.Width == size && icon.Height == size, "unexpected raster size");
                            for (int i = 0; i < size; i++)
                                AssertTrue(icon.GetPixel(0, i).A <= 16 && icon.GetPixel(size - 1, i).A <= 16 &&
                                    icon.GetPixel(i, 0).A <= 16 && icon.GetPixel(i, size - 1).A <= 16,
                                    "clipped edge " + key + " at " + dpi);
                            icon.Save(stream, System.Drawing.Imaging.ImageFormat.Png);
                            AssertTrue(images.Add(Convert.ToBase64String(stream.ToArray())), "duplicate artwork " + key);
                        }
                    }
                    AssertTrue(images.Count == 36, "incomplete scaled icon set");
                }
            });
            Run("Filtered batch excludes hidden rows, manual rows and conflicts", () =>
            {
                var original = Row(8, "MoSe₂", "MoSe2");
                var hidden = Row(20, "CuInP₂S₆", "CuInP2S6");
                var overlap = Row(10, "Se₂", "Se2");
                var manual = Row(23, "InP", "InP", false);
                var done = Row(38, "Cu₂", "Cu2"); done.IsFixed = true;
                var ignored = Row(24, "P₂", "P2"); ignored.IsIgnored = true;
                var rows = new[] { original, hidden, overlap, manual, done, ignored, null };
                var narrow = ReviewPlan.Create(rows, "mOSe", ReviewFilter.All);
                AssertTrue(narrow.Visible.Count == 1 && narrow.Changes.Count == 0 && narrow.ConflictCount == 1, "hidden overlap");
                var fixes = ReviewPlan.Create(rows, "sub.unicode", ReviewFilter.Automatic);
                AssertTrue(fixes.Visible.SequenceEqual(new[] { hidden }) && fixes.Changes.SequenceEqual(fixes.Visible), "batch selection drift");
                AssertEqual(3, ReviewPlan.Create(rows, "", ReviewFilter.Manual).Visible.Count, "manual scope");
                AssertEqual(1, ReviewPlan.Create(rows, "Cu", ReviewFilter.Fixed).Visible.Count, "fixed scope");
                overlap.IsIgnored = true;
                var plan = ReviewPlan.Create(rows, "", ReviewFilter.All);
                AssertTrue(plan.Changes.SequenceEqual(new[] { hidden, original }), "descending order or manual masking");
                AssertEqual(0, ReviewPlan.Create(rows, "no such text", ReviewFilter.All).Changes.Count, "empty search widened");
            });
            Run("Batch rule choices only narrow the current review and preserve write order", () =>
            {
                var first = Row(0, "A₂", "A2");
                var second = Row(4, "B₂", "B2");
                second.RuleId = "data.value_unit_spacing";
                var last = Row(8, "C₂", "C2");
                var conflict = Row(12, "D₂", "D2");
                var hidden = Row(13, "₂", "2");
                hidden.RuleId = "hidden";
                var outside = Row(16, "E₂", "E2");
                var manual = Row(20, "F₂", "F2", false);
                var rows = new[] { first, second, last, conflict, hidden, outside, manual };
                var plan = ReviewPlan.Create(rows, "", ReviewFilter.All, null, new ReviewScope(0, 15));
                var selected = new HashSet<string> { first.RuleId };
                AssertTrue(plan.ChangesForRules(selected).SequenceEqual(new[] { last, first }), "hidden overlap or scope");
                selected.Clear();
                AssertTrue(plan.ChangesForRules(selected).Count == 0, "empty selection widened");
                var picker = new BatchRulePicker();
                picker.Display(plan, "选区校对");
                var apply = (Button)picker.FindName("applyRules");
                AssertTrue(apply.IsEnabled && picker.SelectedRules(plan).Count == 2 &&
                    apply.Content.ToString().Contains("3 处"), "batch preview count");
                RenderProfileElement(picker, 284, 520, "batch-options");
                AssertEqual(3, ((ListBox)picker.FindName("rules")).Items.Count, "distinct replacements shared a group");
                CheckGroup(picker, 0, false);
                AssertTrue(picker.Preview.SelectApproved(picker.Approved(plan, null)).SequenceEqual(new[] { last, second }),
                    "unchecking a group disabled or authorized the wrong original");
                CheckGroup(picker, 2, false);
                AssertTrue(plan.ChangesForRules(picker.SelectedRules(plan)).Single() == second &&
                    apply.Content.ToString().Contains("1 处"), "individual choice failed");
                ((Button)picker.FindName("clearRules")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                AssertTrue(!apply.IsEnabled && picker.SelectedRules(plan).Count == 0, "cleared rules enabled");
                ((Button)picker.FindName("allRules")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                AssertTrue(apply.IsEnabled && plan.ChangesForRules(picker.SelectedRules(plan)).SequenceEqual(plan.Changes),
                    "select all changed scope");
                var filtered = ReviewPlan.Create(rows, "B₂", ReviewFilter.Automatic);
                AssertTrue(picker.SelectedRules(filtered).Count == 0, "stale batch accepted after filter change");
                picker.Display(filtered, "全文校对");
                AssertTrue(filtered.ChangesForRules(picker.SelectedRules(filtered)).Single() == second, "filtered batch");
            });
            Run("Fifty casing suggestions require explicit group consent and never inherit automatic permissions", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings { CasingRatioThreshold = 70 }))
                {
                    string text = "We study " + string.Concat(Enumerable.Repeat("signal ", 200)) +
                        string.Join(" ", Enumerable.Repeat("Signal", 50)) + ".";
                    var rows = IssueMetadataService.EnrichAll(ScanText("cap", text));
                    var snapshot = CreateSnapshot(text);
                    var plan = ReviewPlan.Create(rows, "", ReviewFilter.All);
                    AssertTrue(rows.Count == 50 && plan.Confirmable.Count == 50 && plan.Changes.Count == 0 &&
                        rows.All(i => i.CanConfirmInBatch && !i.CanAutoFix), "casing fixture");
                    var ids = new HashSet<string> { "cap.casing_consistency" };
                    var automatic = new BatchPreview(plan, snapshot);
                    AssertTrue(automatic.Select(ids).Count == 0 && automatic.SelectApproved(new HashSet<IssueItem>(rows)).Count == 0 &&
                        new BatchPreview(plan, null, true).Changes.Length == 0, "automatic or absent snapshot accepted manual fixes");
                    var picker = new BatchRulePicker();
                    picker.Display(plan, "大小写", snapshot);
                    int requests = 0;
                    picker.ApplyRequested += (s, e) => requests++;
                    var apply = (Button)picker.FindName("applyRules");
                    var preview = picker.Preview;
                    var host = new Border { Background = SystemColors.WindowBrush, Child = picker };
                    RenderProfileElement(host, 288, 900, "batch-case-confirm");
                    ((Button)picker.FindName("allRules")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    AssertTrue(!apply.IsEnabled && GroupControl<CheckBox>(picker, 0).IsChecked == false &&
                        !preview.Select(ids).Any() && picker.Approved(plan, snapshot).Count == 0, "implicit casing approval");
                    CheckGroup(picker, 0, true);
                    AssertTrue(apply.IsEnabled && apply.Content.ToString().Contains("50 处") &&
                        !((Button)picker.FindName("newProfile")).IsEnabled && !picker.Preview.Select(null).Any() &&
                        preview.SelectApproved(picker.Approved(plan, snapshot)).Count == 50 && requests == 0,
                        "group checkbox did not grant only this batch");
                    CheckGroup(picker, 0, false);
                    AssertTrue(!picker.HasPendingScope(plan, snapshot) && !apply.IsEnabled, "unchecked group retained permission");
                    CheckGroup(picker, 0, true);
                    rows[0].RecommendFix = "sIgNaL";
                    var filtered = ReviewPlan.Create(rows, "Signal", ReviewFilter.Manual);
                    picker.Display(filtered, "大小写", snapshot);
                    var retained = picker.Approved(filtered, snapshot);
                    AssertTrue(retained.Count == 49 && !retained.Contains(rows[0]), "changed recommendation inherited consent");
                    rows[0].RecommendFix = "signal";
                    picker.Display(plan, "大小写", CreateSnapshot(text));
                    AssertTrue(!apply.IsEnabled && requests == 0, "fresh scan inherited a manual choice");
                    picker.Display(null, "");
                    snapshot.ProtectedRanges = new ProtectedRangeIndex(new List<ProtectedTextRange>
                    {
                        new ProtectedTextRange { Start = rows[0].Start, End = rows[0].End }
                    });
                    var hidden = Row(rows[1].Start, "S", "s");
                    var narrow = ReviewPlan.Create(rows.Concat(new[] { hidden }), "", ReviewFilter.All, rows[0].RuleId);
                    var allowed = new BatchPreview(narrow, snapshot, true).Changes;
                    AssertTrue(allowed.Length == 48 && !allowed.Contains(rows[0]) && !allowed.Contains(rows[1]),
                        "confirmation bypassed protection or hidden conflict");
                    rows[2].RecommendFix = "other";
                    AssertTrue(!rows[2].CanConfirmInBatch && !preview.IsCurrent(plan, snapshot), "invalid casing accepted");
                    AssertTrue(ScanText("cap", "We measured QRS in the sample.").Any(i =>
                        i.Subtype == "UndefinedAcronym" && !IssueMetadataService.Enrich(i).CanConfirmInBatch),
                        "acronym descriptions treated as corrections");
                }
            });
            Run("One pending occurrence can be added without approving its group, then explicitly expanded", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings { CasingRatioThreshold = 70 }))
                {
                    string text = "We study " + string.Concat(Enumerable.Repeat("signal ", 40)) + "Signal Signal Signal.";
                    var rows = IssueMetadataService.EnrichAll(ScanText("cap", text));
                    var source = CreateSnapshot(text);
                    var plan = ReviewPlan.Create(rows, "", ReviewFilter.All);
                    var picker = new BatchRulePicker();
                    picker.Display(plan, "大小写", source);
                    var host = new Border { Background = SystemColors.WindowBrush, Child = picker };
                    var list = (ListBox)picker.FindName("previewList");
                    var groups = (ListBox)picker.FindName("rules");
                    int requests = 0;
                    picker.ApplyRequested += (s, e) => requests++;
                    RenderProfileElement(host, 300, 1000, "batch-one-pending");
                    AssertTrue(rows.Count == 3 && picker.Approved(plan, source).Count == 0, "pending fixture");
                    BatchToggle(list, "仅加入此处").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    RenderProfileElement(host, 300, 1000, "batch-one-added");
                    AssertTrue(picker.Approved(plan, source).SetEquals(new[] { rows[0] }) &&
                        picker.Omitted.Count == 2 && requests == 0, "single opt in widened the write set");
                    BatchToggle(groups, "加入整组").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    AssertTrue(picker.Approved(plan, source).SetEquals(rows) && requests == 0, "whole group selection wrote text");
                }
            });
            Run("Limit preview to displayed matches never adds a skipped row, hidden title or unchecked group", () =>
            {
                string text = "A₂ A₂ A₂ B₂ B₂ B₂ C₂ C₂ C₂";
                var source = CreateSnapshot(text);
                var rows = Enumerable.Range(0, 9).Select(i => Row(i * 3, text.Substring(i * 3, 2), text[i * 3] + "2")).ToArray();
                rows[8].IsHeading = true;
                var picker = new BatchRulePicker();
                var plan = ReviewPlan.Create(rows, "", ReviewFilter.All);
                picker.Display(plan, "角标", source);
                var list = (ListBox)picker.FindName("previewList");
                var limit = (Button)picker.FindName("limitToShown");
                var hidden = (TextBlock)picker.FindName("hiddenSummary");
                var search = (TextBox)picker.FindName("previewSearch");
                var host = new Border { Background = SystemColors.WindowBrush, Child = picker };
                int requests = 0;
                picker.ApplyRequested += (s, e) => requests++;
                RenderProfileElement(host, 320, 1050, "batch-limit-start");
                ((Button)picker.FindName("viewTitles")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                host.UpdateLayout();
                BatchToggle(list, "加入标题").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                ((ComboBox)picker.FindName("previewFilter")).SelectedIndex = 0;
                search.Text = "A₂";
                host.UpdateLayout();
                BatchToggle(list, "本次跳过").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                RenderProfileElement(host, 320, 1050, "batch-limit-visible");
                AssertTrue(limit.Visibility == Visibility.Visible && hidden.Text.Contains("6 处") &&
                    picker.Approved(plan, source).Count == 8 && list.Items.Count == 3, "hidden warning or search changed selection");
                limit.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                search.Clear();
                AssertTrue(requests == 0 && picker.Approved(plan, source).SetEquals(rows.Skip(1).Take(2)) &&
                    hidden.Visibility == Visibility.Collapsed && limit.Visibility == Visibility.Collapsed, "narrowing granted a new item");
                search.Text = "Nothing";
                limit.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                AssertTrue(picker.Approved(plan, source).Count == 2 && limit.Visibility == Visibility.Collapsed,
                    "zero results silently cleared or expanded the batch");
                search.Clear();
                picker.Display(ReviewPlan.Create(rows, "A₂", ReviewFilter.All), "角标", source);
                picker.Display(plan, "角标", source);
                AssertTrue(picker.Approved(plan, source).SetEquals(rows.Skip(1).Take(2)), "filter reset widened narrowed draft");
            });
            Run("Only exact body groups are granted and headings require individual opt in", () =>
            {
                var source = CreateSnapshot("A₂ A₂ A₂ A₂ A₂ A₂ a₂");
                var rows = Enumerable.Range(0, 7).Select(i => Row(i * 3, i == 6 ? "a₂" : "A₂", i == 5 ? "B2" : "A2")).ToArray();
                rows[0].IsHeading = rows[1].IsHeading = true;
                rows[2].TitleUnknown = true;
                var index = new ReviewPlan.Index(rows);
                var plan = ReviewPlan.FromIndex(index, "", ReviewFilter.All);
                var automatic = new BatchPreview(plan, source);
                AssertTrue(plan.Changes.Count == 4 && plan.Confirmable.Count == 2 &&
                    automatic.Select(null).SequenceEqual(rows.Skip(3).Reverse()), "unsafe automatic title write");
                var picker = new BatchRulePicker();
                picker.Display(plan, "角标", source);
                var preview = picker.Preview;
                var list = (ListBox)picker.FindName("previewList");
                var filter = (ComboBox)picker.FindName("previewFilter");
                var host = new Border { Background = SystemColors.WindowBrush, Child = picker };
                RenderProfileElement(host, 320, 1000, "batch-title");
                AssertTrue(((ListBox)picker.FindName("rules")).Items.Count == 3 && preview.Rows[2].Reason.Contains("无法核实") &&
                    preview.SelectApproved(picker.Approved(plan, source)).SequenceEqual(rows.Skip(3).Reverse()),
                    "different casing, fixes or title eligibility merged");
                var titlesLink = (Button)picker.FindName("viewTitles");
                AssertTrue(titlesLink.Visibility == Visibility.Visible && titlesLink.Content.ToString().Contains("2 处"),
                    "title positions are not discoverable");
                titlesLink.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                host.UpdateLayout();
                AssertTrue(filter.SelectedIndex == 4 && list.Items.Count == 2 && picker.Approved(plan, source).Count == 4,
                    "title shortcut changed permissions or failed to isolate eligible titles");
                BatchToggle(list, "加入标题").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                var selected = picker.Approved(plan, source);
                AssertTrue(selected.Count == 5 && selected.Contains(rows[0]) && !selected.Contains(rows[1]) &&
                    !selected.Contains(rows[2]), "one title grant leaked into another title");
                filter.SelectedIndex = 1;
                host.UpdateLayout();
                var group = GroupControl<Button>(picker, 0);
                var granted = new List<IssueItem>();
                picker.ApplyRequested += (s, e) => granted.AddRange(preview.SelectApproved(picker.Approved(plan, source)));
                group.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                AssertTrue(granted.SequenceEqual(new[] { rows[4], rows[3] }) &&
                    !((Button)picker.FindName("newProfile")).IsEnabled, "single group action applied another group or a title");
                rows[3].IsHeading = true;
                AssertTrue(!index.Matches(rows) && !preview.IsCurrent(plan, source) && picker.Approved(plan, source).Count == 0,
                    "stale heading state accepted");
                rows[3].IsHeading = false;
                var titles = ReviewPlan.Create(rows.Take(2), "", ReviewFilter.All);
                picker.Display(titles, "仅标题", CreateSnapshot(source.FullText));
                host.UpdateLayout();
                var apply = (Button)picker.FindName("applyRules");
                AssertTrue(!apply.IsEnabled && list.Items.Count == 2 && apply.Visibility == Visibility.Visible, "title-only preview missing");
                BatchToggle(list, "加入标题").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                AssertTrue(apply.IsEnabled && apply.Content.ToString().Contains("1 处"), "title-only authorization blocked");
            });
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
            Run("Ribbon and module repair commands reopen narrowed previews without losing skipped rows or rule choices", () =>
            {
                var pane = new TaskPaneWPFControl();
                try
                {
                    const BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
                    var rows = new List<IssueItem> { Row(0, "A₂", "A2"), Row(3, "A₂", "A2"), Row(6, "A₂", "A2") };
                    var snapshot = CreateSnapshot("A₂ A₂ A₂");
                    var type = pane.GetType();
                    type.GetField("currentIssues", flags).SetValue(pane, rows);
                    type.GetField("currentModuleType", flags).SetValue(pane, "sub");
                    type.GetField("currentSnapshot", flags).SetValue(pane, snapshot);
                    type.GetField("scanComplete", flags).SetValue(pane, true);
                    type.GetMethod("RefreshReview", flags).Invoke(pane, null);
                    var query = (TextBox)pane.FindName("txtIssueFilter");
                    rows[0].Desc = rows[1].Desc = "命中";
                    query.Text = "命中";
                    var plan = (ReviewPlan)type.GetField("displayedReview", flags).GetValue(pane);
                    var picker = (BatchRulePicker)pane.FindName("batchPicker");
                    var panel = (Grid)pane.FindName("panelRepairs");
                    var preview = (Expander)picker.FindName("preview");
                    var list = (ListBox)picker.FindName("previewList");
                    int requests = 0;
                    picker.ApplyRequested += (s, e) => requests++;
                    pane.RunReviewCommandAsync(ReviewCommand.OpenRepairs).GetAwaiter().GetResult();
                    AssertTrue(!picker.HasPendingScope(plan, snapshot), "unchanged selection intercepted normal repair");
                    preview.IsExpanded = true;
                    RenderProfileElement(pane, 320, 780, "batch-command");
                    BatchToggle(list, "本次跳过").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    preview.IsExpanded = false;
                    pane.ShowReviewPanel();
                    query.Text = "没有这样的结果";
                    pane.RunReviewCommandAsync(ReviewCommand.FixVisible).GetAwaiter().GetResult();
                    AssertTrue(((TextBlock)pane.FindName("txtToastMessage")).Text.Contains("调整筛选") && requests == 0,
                        "empty filter discarded the draft or started another operation");
                    query.Clear();
                    plan = (ReviewPlan)type.GetField("displayedReview", flags).GetValue(pane);
                    pane.RunReviewCommandAsync(ReviewCommand.FixVisible).GetAwaiter().GetResult();
                    AssertTrue(panel.Visibility == Visibility.Visible && preview.IsExpanded &&
                        picker.Preview.Select(picker.SelectedRules(plan), picker.Omitted).Single() == rows[1] && picker.Omitted.Count == 2 &&
                        requests == 0, "ribbon widened a single omission");
                    pane.UpdateLayout();
                    BatchToggle(list, "重新加入").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    ((ComboBox)picker.FindName("previewFilter")).SelectedIndex = 3;
                    pane.UpdateLayout();
                    BatchToggle(list, "重新加入").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    ((Button)picker.FindName("clearRules")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    pane.ShowReviewPanel();
                    pane.FixCurrentIssuesAsync(false).GetAwaiter().GetResult();
                    AssertTrue(panel.Visibility == Visibility.Visible && picker.SelectedRules(plan).Count == 0 &&
                        !((Button)picker.FindName("applyRules")).IsEnabled && requests == 0,
                        "module repair reset clear-all or confirmed a write");
                    ((Button)picker.FindName("allRules")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                    AssertTrue(!picker.HasPendingScope(plan, snapshot) && rows.All(row => !row.IsFixed),
                        "restoring all choices left a stale interception");
                }
                finally { pane.Shutdown(); }
            });
            RunBackupTest("A journal switch blocks mixed profiles and an edited rule invalidates a displayed batch", root =>
            {
                var rule = CustomRule("ABC", "XYZ");
                var journal = CustomJournal(rule);
                var other = CustomJournal(rule);
                var store = new BatchRuleProfiles(root);
                var picker = new BatchRulePicker(store);
                var first = Row(4, "A₂", "A2");
                var snapshot = CreateSnapshot("ABC A₂");
                int requests = 0;
                picker.ApplyRequested += (s, e) => requests++;
                void Click(string id) => ((Button)picker.FindName(id)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                ReviewPlan Plan() => ReviewPlan.Create(new[] { CustomScan("ABC").Single(), first }, "", ReviewFilter.All);
                using (SettingsManager.UseReadSnapshot(journal))
                {
                    picker.Display(Plan(), "全文校对", snapshot);
                    ((Expander)picker.FindName("profiles")).IsExpanded = true;
                    Click("newProfile");
                    ((TextBox)picker.FindName("profileName")).Text = "期刊方案";
                    Click("confirmProfile");
                    AssertTrue(store.Read().Single().Keys.Length == 2, "missing journal rule");
                    Click("useProfile");
                    rule.Replacement = "QRS";
                    Click("applyRules");
                    AssertTrue(requests == 0 && !((Button)picker.FindName("applyRules")).IsEnabled,
                        "same ID with changed replacement authorized an old entry");
                }
                using (SettingsManager.UseReadSnapshot(other))
                {
                    var next = Plan();
                    picker.Display(next, "全文校对", snapshot);
                    ((Expander)picker.FindName("profiles")).IsExpanded = true;
                    Click("useProfile");
                    AssertTrue(picker.SelectedRules(next).Count == 0 && requests == 0 &&
                        ((TextBlock)picker.FindName("profileStatus")).Text.Contains("期刊"), "cross-journal partial selection");
                }
                return System.Threading.Tasks.Task.CompletedTask;
            });
            RunBackupTest("Batch profiles persist only rule keys, narrow filtered reviews and never trigger a repair", root =>
            {
                var store = new BatchRuleProfiles(root);
                var picker = new BatchRulePicker(store);
                int requests = 0;
                picker.ApplyRequested += (s, e) => requests++;
                void Click(string id) => ((Button)picker.FindName(id)).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                var expander = (Expander)picker.FindName("profiles");
                var editor = (TextBox)picker.FindName("profileName");
                var apply = (Button)picker.FindName("applyRules");
                var list = (ComboBox)picker.FindName("profileList");
                var a = Row(0, "PRIVATE_A", "replace_A");
                var b = Row(11, "PRIVATE_B", "replace_B");
                b.RuleId = "data.value_unit_spacing";
                var plan = ReviewPlan.Create(new[] { a, b }, "", ReviewFilter.All);
                picker.Display(plan, "全文校对");
                expander.IsExpanded = true;
                Click("newProfile");
                AssertTrue(!apply.IsEnabled && picker.SelectedRules(plan).Count == 0, "editor enabled a repair");
                editor.Text = "   ";
                Click("confirmProfile");
                AssertTrue(store.Read().Count == 0, "blank profile name persisted");
                editor.Text = "  投稿前  ";
                Click("confirmProfile");
                var profile = new BatchRuleProfiles(root).Read().Single();
                AssertTrue(profile.Name == "投稿前" && profile.Keys.Length == 2 &&
                    !File.ReadAllText(Path.Combine(root, "rules.xml")).Contains("PRIVATE_"), "profile leaked manuscript text");
                Click("newProfile");
                editor.Text = "投稿前";
                Click("confirmProfile");
                AssertTrue(!apply.IsEnabled && store.Read().Single().Revision == profile.Revision, "duplicate replaced a profile");
                Click("cancelProfile");

                // Same caption, another rule: only stable IDs can authorize a selection.
                var c = Row(22, "PRIVATE_C", "replace_C");
                c.RuleId = "punc.fullwidth_punctuation";
                var conflict = Row(12, "R", "r");
                conflict.RuleId = c.RuleId;
                var limited = ReviewPlan.Create(new[] { a, b, c, conflict }, "PRIVATE_", ReviewFilter.All);
                picker.Display(limited, "全文校对");
                expander.IsExpanded = true;
                Click("useProfile");
                var host = new Border { Background = SystemColors.WindowBrush, Child = picker };
                RenderProfileElement(host, 248, 680, "batch-saved-rules");
                AssertTrue(limited.ChangesForRules(picker.SelectedRules(limited)).SequenceEqual(new[] { a }) &&
                    ((Expander)picker.FindName("unmatched")).Visibility == Visibility.Visible && requests == 0,
                    "profile admitted hidden overlap or wrote to Word");
                Click("updateProfile");
                editor.Text = "送审";
                Click("confirmProfile");
                AssertTrue(store.Read().Single().Name == "送审" && store.Read().Single().Keys.Single() == a.RuleId,
                    "rename or update did not preserve the checked subset");
                var none = ReviewPlan.Create(new[] { c }, "", ReviewFilter.All);
                picker.Display(none, "全文校对");
                expander.IsExpanded = true;
                Click("useProfile");
                AssertTrue(!apply.IsEnabled && picker.SelectedRules(none).Count == 0 && picker.SelectedRules(limited).Count == 0,
                    "empty match widened to all or accepted a stale review");
                Click("deleteProfile");
                Click("cancelProfile");
                AssertTrue(store.Read().Count == 1, "delete did not require confirmation");
                Click("deleteProfile");
                Click("confirmProfile");
                AssertTrue(list.Items.Count == 0 && store.Read().Count == 0 && requests == 0, "delete or explicit confirmation boundary");
                return System.Threading.Tasks.Task.CompletedTask;
            });
            RunBackupTest("Batch profiles reject stale changes, damaged storage and overlapping custom categories", root =>
            {
                var store = new BatchRuleProfiles(root);
                var before = store.Save("单位", new[] { "data.value_unit_spacing" });
                var picker = new BatchRulePicker(store);
                var plan = ReviewPlan.Create(new[] { Row(0, "A", "B") }, "", ReviewFilter.All);
                picker.Display(plan, "全文校对");
                ((Expander)picker.FindName("profiles")).IsExpanded = true;
                var another = new BatchRuleProfiles(root);
                var after = another.Save("单位", new[] { "data.scientific_notation" }, before);
                ((Button)picker.FindName("useProfile")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                AssertTrue(!((Button)picker.FindName("applyRules")).IsEnabled && picker.SelectedRules(plan).Count == 0,
                    "stale profile left a full repair enabled");
                bool rejected = false;
                try { store.Delete(before); }
                catch (InvalidOperationException) { rejected = true; }
                AssertTrue(rejected && store.Read().Single().Revision == after.Revision, "stale delete removed revised profile");
                string Key(string journal, params string[] ids)
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings { ActiveJournalId = journal }))
                    {
                        var items = ids.Select(id => new IssueItem { RuleId = "custom.缩写", Type = "custom",
                            Subtype = id, JournalRuleStamp = journal + "\u001Fexample" });
                        return BatchRuleProfiles.KeyFor(items.GroupBy(i => i.RuleId).Single());
                    }
                }
                string group = Key("first", "A", "B");
                AssertTrue(group != null && group == Key("first", "B", "A", "A") &&
                    group != Key("second", "A", "B") && group != Key("first", "A"),
                    "category match changed with order or leaked across journals");
                string file = Path.Combine(root, "rules.xml");
                File.WriteAllText(file, "<profiles version='2'/>");
                rejected = false;
                try { store.Save("新方案", new[] { "data.scientific_notation" }); }
                catch (InvalidDataException) { rejected = true; }
                AssertTrue(rejected && File.ReadAllText(file) == "<profiles version='2'/>", "unknown format was overwritten");
                return System.Threading.Tasks.Task.CompletedTask;
            });
            Run("HTML review escapes manuscript fragments and respects selection", () =>
            {
                var visible = Row(0, "<script>unsafe()</script> &", "A<B");
                var hidden = Row(60, "PRIVATE_HIDDEN_FRAGMENT", "hidden");
                var plan = ReviewPlan.Create(new[] { visible, hidden }, "<script>", ReviewFilter.All);
                string page = plan.ExportHtml("sub", "complete");
                AssertTrue(!page.Contains("<script>") && !page.Contains("PRIVATE_HIDDEN_FRAGMENT") &&
                    page.Contains("&lt;script&gt;") && page.Contains("A&lt;B") && page.Contains("default-src 'none'"), "unsafe HTML");
            });
            Run("Unicode output skips redundant conversion and unknown rules are manual", () =>
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings { UseNativeSubscript = false }))
                {
                    AssertTrue(!ScanText("sub", "MoSe₂ and CuInP₂S₆.").Any(i => i.Subtype == "UnicodeSubscript"), "Unicode no-op");
                    AssertTrue(!IssueMetadataService.Enrich(Row(0, "MoSe₂", "MoSe₂")).CanAutoFix, "stale suggestion");
                }
                var unknown = Row(0, "AB", "CD"); unknown.RuleId = "unknown.rule";
                AssertTrue(!IssueMetadataService.Enrich(unknown).CanAutoFix, "unregistered rule permitted");
                AssertTrue(!ShadingManager.IsPluginBookmark("mg_sub_keep") &&
                    ShadingManager.IsPluginBookmark("mg_sub_" + Guid.NewGuid().ToString("N")), "bookmark ownership");
            });
            Run("Native positions agree in preview cards and exported HTML", () =>
            {
                var ion = Row(0, "SO₄²⁻", "SO42-");
                var label = new TextBlock();
                SuggestionPreview.SetIssue(label, ion);
                var runs = label.Inlines.Cast<System.Windows.Documents.Run>().ToArray();
                AssertTrue(runs.Length == 3 && runs[1].Text == "4" && runs[1].BaselineAlignment == BaselineAlignment.Subscript &&
                    runs[2].Text == "2-" && runs[2].BaselineAlignment == BaselineAlignment.Superscript, "mixed positions");
                AssertTrue(ReviewPlan.Create(new[] { ion }, "", ReviewFilter.All).ExportHtml("sub", "OK")
                    .Contains("SO<sub>4</sub><sup>2-</sup>"), "HTML positions");
                SuggestionPreview.SetIssue(label, null);
                AssertEqual(0, label.Inlines.Count, "recycled runs");
            });
            Run("Review exclusions only accept supported source tokens, never descriptions or replacement text", () =>
            {
                IssueItem Candidate(string text, string subtype = "UndefinedAcronym") => new IssueItem
                {
                    Type = "cap", RuleId = subtype == "CasingInconsistency" ? "cap.casing_consistency" : "cap.acronym_definition",
                    Subtype = subtype, OriginalText = text, Start = 2, End = 2 + text.Length,
                    RecommendFix = "A different term (NOT)", Desc = "Word,another"
                };
                var word = Candidate("PhotoCell", "CasingInconsistency");
                AssertTrue(word.TryGetExclusion(out string term, out bool acronym) && !acronym && term == "PhotoCell" &&
                    Candidate("QRS", "DefinitionLag").TryGetExclusion(out term, out acronym) && acronym && term == "QRS" &&
                    Candidate("QRS").ExclusionVisibility == Visibility.Visible, "safe token unavailable");
                foreach (var row in new[] { Candidate("AB,CD"), Candidate("AB CD"), Candidate("Ab"), Candidate("A"),
                    Candidate("ABCDEFG"), Candidate("QRS", "RedundantDefinition"), Candidate("QRS", "CrossRefCapitalization"),
                    Candidate("ABC\n"), Candidate("a,b", "CasingInconsistency"), Candidate("Al2", "CasingInconsistency"),
                    Candidate("іon", "CasingInconsistency"), Row(0, "QRS", "QRS") })
                    AssertTrue(row.ExclusionVisibility == Visibility.Collapsed, "unsafe token offered");
                word.IsFixed = true;
                AssertTrue(word.ExclusionVisibility == Visibility.Collapsed, "fixed token offered");
                word.IsFixed = false;
                word.IsIgnored = true;
                AssertTrue(word.ExclusionVisibility == Visibility.Collapsed, "ignored token offered");
                word.IsIgnored = false;
                word.RuleId = "cap.acronym_definition";
                AssertTrue(word.ExclusionVisibility == Visibility.Collapsed, "wrong rule accepted");
                var badSpan = Candidate("QRS");
                badSpan.End++;
                AssertTrue(badSpan.ExclusionVisibility == Visibility.Collapsed, "inconsistent span accepted");
            });
            Run("Review exclusion link targets its own row, preserves existing text and supports one-step undo", () =>
            {
                const string draft = " Existing ,  macOS ,  ";
                var box = new TextBox { Text = draft };
                // WPF only records native undo when a TextBox has an active presentation source.
                var window = new Window { Content = box, Opacity = 0, ShowActivated = false, ShowInTaskbar = false };
                try
                {
                    window.Show();
                    AssertTrue(TaskPaneWPFControl.InsertExclusion(box, "silicon") && box.Text == draft + "silicon" &&
                        box.SelectedText == "silicon" && box.CanUndo, "draft was reformatted or not selected");
                    AssertTrue(!TaskPaneWPFControl.InsertExclusion(box, "MACOS") && box.SelectedText == "macOS" &&
                        box.Text == draft + "silicon", "case-insensitive duplicate");
                    box.Undo();
                    AssertTrue(box.Text == draft, "undo damaged the earlier draft");
                    box.Text = "QRS";
                    AssertTrue(TaskPaneWPFControl.InsertExclusion(box, "RST") && box.Text == "QRS, RST", "comma missing");
                    box.Undo();
                    AssertTrue(box.Text == "QRS", "undo left a separator");
                }
                finally { window.Close(); }

                var pane = new TaskPaneWPFControl();
                try
                {
                    var list = (ListBox)pane.FindName("itemsIssueList");
                    var row = new IssueItem { Type = "cap", RuleId = "cap.acronym_definition", Subtype = "UndefinedAcronym",
                        Start = 0, End = 3, OriginalText = "QRS", IsExplanationOpen = true };
                    var card = new ContentPresenter { ContentTemplate = list.ItemTemplate, Content = row };
                    card.Measure(new Size(244, 600));
                    card.Arrange(new Rect(0, 0, 244, card.DesiredSize.Height));
                    card.UpdateLayout();
                    var link = (Button)list.ItemTemplate.FindName("addExclusion", card);
                    AssertTrue(link != null && link.Tag == row && link.Visibility == Visibility.Visible &&
                        link.ActualWidth > 45 && link.ActualWidth <= 244 && link.Content.ToString().Contains("缩写"), "row link or layout");
                    row.IsFixed = true;
                    AssertTrue(link.Visibility == Visibility.Collapsed, "recycled row retained link");
                    card.Content = Row(1, "ABC", "DEF");
                    card.UpdateLayout();
                    link = (Button)list.ItemTemplate.FindName("addExclusion", card);
                    AssertTrue(link.Visibility == Visibility.Collapsed && link.Tag != row, "recycled unrelated suggestion");
                }
                finally { pane.Shutdown(); }
            });
            Run("Ignored anchors track edits and reject overlapping restores", TestIgnoredAnchors);
            Run("WPF filter, status, count and disabled actions agree", TestReviewPane);
        }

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

        private static void RunWordReviewTests()
        {
            RunBackupTest("Word rechecks a single unit fix, then applies only checked casing groups and explicit headings", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings { CasingRatioThreshold = 70 }))
                    {
                        word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = word.Documents.Add();
                        doc.Content.Text = "300K and 300K and 300K.";
                        doc.SaveAs2(Path.Combine(root, "batch.docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add) { TimelineDirectory = Path.Combine(root, "Backups") };
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        var query = (TextBox)pane.FindName("txtIssueFilter");
                        var picker = (BatchRulePicker)pane.FindName("batchPicker");
                        var status = (TextBlock)pane.FindName("txtFooterStatus");
                        var apply = (Button)picker.FindName("applyRules");
                        string Body() => doc.Content.Text.TrimEnd('\r');
                        CheckBackup(await pane.RunScanAsync("data") && list.Items.Count == 3, "initial unit scan " + status.Text);
                        pane.ShowReviewPanel();
                        query.Text = "300K";
                        var first = list.Items.Cast<IssueItem>().OrderBy(i => i.Start).First();
                        typeof(TaskPaneWPFControl).GetMethod("AcceptIssue_Click", BindingFlags.Instance | BindingFlags.NonPublic)
                            .Invoke(pane, new object[] { new Button { Tag = first.IssueId }, null });
                        const string once = "300 K and 300K and 300K.";
                        CheckBackup(Body() == once && first.IsFixed && ((Button)pane.FindName("btnRefreshBatch")).IsEnabled,
                            "single acceptance did not offer recheck " + status.Text);
                        await pane.PrepareBatchAsync();
                        CheckBackup(Body() == once && query.Text == "300K" && list.Items.Count == 2 &&
                            picker.Preview?.Changes.Length == 2 && picker.Preview.Changes.Last().Start == "300 K and ".Length &&
                            apply.IsEnabled, "recheck widened scope, wrote changes or used stale offsets " + status.Text);
                        await pane.ApplySelectedBatchAsync();
                        CheckBackup(Body() == "300 K and 300 K and 300 K." && notices.Count == 0,
                            "unit batch failed " + status.Text + string.Join(" ", notices));

                        // One accepted negative voltage must not strand the remaining twelve matches.
                        string voltages = string.Join(" and ", Enumerable.Repeat("-5 V", 13)) + ".";
                        doc.Content.Text = voltages;
                        CheckBackup(await pane.RunScanAsync("data"), "voltage scan " + status.Text);
                        pane.ShowReviewPanel();
                        query.Text = "-5";
                        var negatives = list.Items.Cast<IssueItem>().OrderBy(i => i.Start).ToArray();
                        CheckBackup(negatives.Length == 13 && negatives.All(i => i.RecommendFix == "−5"), "voltage count " + negatives.Length);
                        typeof(TaskPaneWPFControl).GetMethod("AcceptIssue_Click", BindingFlags.Instance | BindingFlags.NonPublic)
                            .Invoke(pane, new object[] { new Button { Tag = negatives[0].IssueId }, null });
                        string firstVoltage = "−" + voltages.Substring(1);
                        CheckBackup(Body() == firstVoltage && ((Button)pane.FindName("btnRefreshBatch")).IsEnabled,
                            "voltage refresh missing " + status.Text);
                        await pane.PrepareBatchAsync();
                        CheckBackup(Body() == firstVoltage && picker.Preview?.Changes.Length == 12 && apply.IsEnabled &&
                            query.Text == "-5", "did not preserve remaining 12 negatives " + status.Text);
                        RenderProfileElement(pane, 400, 820, "batch-word-voltage");
                        await pane.ApplySelectedBatchAsync();
                        CheckBackup(Body() == voltages.Replace("-5", "−5") && notices.Count == 0, "voltage batch " + status.Text);

                        const string body = "We study signal signal signal signal signal signal signal signal Signal Signal.";
                        const string title = "Strong Signal";
                        doc.Content.Text = body + "\r" + title;
                        doc.Paragraphs[2].OutlineLevel = Word.WdOutlineLevel.wdOutlineLevel1;
                        doc.Save();
                        CheckBackup(await pane.RunScanAsync("cap") && list.Items.Count == 3 &&
                            list.Items.Cast<IssueItem>().Count(i => i.IsHeading) == 1, "Word heading not isolated " + status.Text);
                        await pane.RunReviewCommandAsync(ReviewCommand.OpenRepairs);
                        RenderProfileElement(pane, 340, 920, "batch-word-confirm");
                        CheckBackup(!apply.IsEnabled && GroupControl<CheckBox>(picker, 0).IsChecked == false,
                            "Word preselected a manual replacement");
                        CheckGroup(picker, 0, true);
                        CheckBackup(apply.IsEnabled && apply.Content.ToString().Contains("2 处") && Body() == body + "\r" + title,
                            "checking a group wrote to Word or included the heading");
                        await pane.ApplySelectedBatchAsync();
                        string corrected = body.Replace("Signal", "signal");
                        CheckBackup(Body() == corrected + "\r" + title && !doc.Saved && notices.Count == 0 &&
                            File.Exists((string)((Button)pane.FindName("btnOpenBackup")).Tag),
                            "Word failed to apply confirmed group or changed the heading " + status.Text + string.Join(" ", notices));
                        await pane.PrepareBatchAsync();
                        RenderProfileElement(pane, 340, 920, "batch-word-heading");
                        CheckBackup(!apply.IsEnabled && picker.Preview?.Changes.Length == 1 &&
                            picker.Preview.Changes[0].IsHeading, "title-only recheck granted a write");
                        BatchToggle((ListBox)picker.FindName("previewList"), "加入标题").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        await pane.ApplySelectedBatchAsync();
                        CheckBackup(Body() == corrected + "\rStrong signal" && notices.Count == 0,
                            "explicit heading not applied " + status.Text + string.Join(" ", notices));
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
            RunBackupTest("Two Word windows isolate reviews and share filters with their own repairs pane", async root =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document first = null, second = null;
                TaskPaneWPFControl a = null, b = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    {
                        app.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        first = app.Documents.Add();
                        first.Content.Text = "MoSe₂ and CuInP₂S₆.";
                        int id = app.ActiveWindow.Hwnd;
                        var views = new Dictionary<string, FrameworkElement>();
                        a = new TaskPaneWPFControl(app, _ => { }, (key, title, view) => views[key] = view,
                            () => TaskPaneWPFControl.IsActiveFrame(app, id, first))
                            { TimelineDirectory = Path.Combine(root, "Backups") };
                        await a.RunReviewCommandAsync(ReviewCommand.OpenRepairs);
                        await a.RunReviewCommandAsync(ReviewCommand.OpenSearch);
                        await a.RunReviewCommandAsync(ReviewCommand.OpenReview);
                        CheckBackup(await a.RunScanAsync("sub"), "first window scan");
                        await a.RunReviewCommandAsync(ReviewCommand.Panel);
                        ((TextBox)a.FindName("txtIssueFilter")).Text = "MoSe";
                        var picker = (BatchRulePicker)a.FindName("batchPicker");
                        var repairs = views["repairs"];
                        repairs.Measure(new Size(340, 700));
                        repairs.Arrange(new Rect(0, 0, 340, 700));
                        repairs.UpdateLayout();
                        CheckBackup(views.Count == 3 && repairs.IsAncestorOf(picker), "missing repair window");
                        CheckBackup(picker.Visibility == Visibility.Visible &&
                            ((TextBlock)picker.FindName("scopeSummary")).Text.Contains("MoSe"), "repair filter mismatch");
                        a.DeactivateWindow();
                        second = app.Documents.Add();
                        second.Content.Text = "Second document.";
                        int secondId = app.ActiveWindow.Hwnd;
                        CheckBackup(id != secondId && !TaskPaneWPFControl.IsActiveFrame(app, secondId, first),
                            "incorrect frame or document association");
                        b = new TaskPaneWPFControl(app, _ => { }, (key, title, view) => { },
                            () => TaskPaneWPFControl.IsActiveFrame(app, secondId, second))
                            { TimelineDirectory = Path.Combine(root, "Backups") };
                        CheckBackup(!EventBus.CurrentReviewState.CanFix && !await a.RunScanAsync("sub"),
                            "inactive window read a different document");
                        await a.FixCurrentIssuesAsync(false);
                        CheckBackup(second.Content.Text.TrimEnd('\r') == "Second document." &&
                            first.Content.Text.TrimEnd('\r') == "MoSe₂ and CuInP₂S₆.", "inactive window wrote to Word");
                        b.DeactivateWindow();
                        first.Activate();
                        a.RefreshWindow();
                        CheckBackup(EventBus.CurrentReviewState.CanFix &&
                            ((ListBox)a.FindName("itemsIssueList")).Items.Count == 1, "lost original review");
                    }
                }
                finally
                {
                    a?.Shutdown();
                    b?.Shutdown();
                    app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges);
                }
            });
            RunBackupTest("Word pane filters, backs up, applies, rescans and rejects stale results", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    {
                        word.AutomationSecurity = Microsoft.Office.Core.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        doc = word.Documents.Add();
                        const string original = "MoSe₂ and CuInP₂S₆. MoSe₂.";
                        doc.Content.Text = original;
                        doc.SaveAs2(Path.Combine(root, "pane.docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add) { TimelineDirectory = Path.Combine(root, "Backups") };
                        var query = (TextBox)pane.FindName("txtIssueFilter");
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        var button = (Button)pane.FindName("btnFixAllModule");
                        var status = (TextBlock)pane.FindName("txtFooterStatus");
                        CheckBackup(await pane.RunScanAsync("sub") && list.Items.Count == 3, "initial scan failed " + status.Text);
                        var rules = (ComboBox)pane.FindName("cmbIssueRule");
                        CheckBackup(rules.Items.Count == 2, "rule summary");
                        rules.SelectedIndex = 1;
                        await pane.RunReviewCommandAsync(ReviewCommand.AutoOnly);
                        CheckBackup(EventBus.CurrentReviewState.AutoOnly, "auto-only did not propagate");
                        await pane.RunReviewCommandAsync(ReviewCommand.AutoOnly);
                        query.Text = "MoSe";
                        CheckBackup(button.IsEnabled && list.Items.Count == 2, "scope");
                        var resume = (Button)pane.FindName("btnResume");
                        EventBus.TriggerReview(ReviewCommand.OpenReview);
                        CheckBackup(resume.Visibility == Visibility.Visible &&
                            ((Grid)pane.FindName("panelOverview")).Visibility == Visibility.Visible, "home or resume unavailable");
                        resume.RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                        CheckBackup(((Grid)pane.FindName("panelActiveScan")).Visibility == Visibility.Visible &&
                            query.Text == "MoSe" && rules.SelectedIndex == 1 && list.Items.Count == 2, "home lost scope");
                        await pane.RunReviewCommandAsync(ReviewCommand.Next);
                        CheckBackup(list.SelectedIndex == 0 && word.Selection.Start == 0, "next navigation");
                        await pane.RunReviewCommandAsync(ReviewCommand.Previous);
                        CheckBackup(list.SelectedIndex == 1 && word.Selection.Start == original.LastIndexOf("MoSe", StringComparison.Ordinal), "previous wrap");
                        var ignored = (IssueItem)list.Items[0];
                        typeof(TaskPaneWPFControl).GetMethod("IgnoreIssue_Click", BindingFlags.Instance | BindingFlags.NonPublic)
                            .Invoke(pane, new object[] { new Button { Tag = ignored.IssueId }, null });
                        CheckBackup(list.Items.Count == 1 && EventBus.CurrentReviewState.CanRestoreIgnored, "ignored row still available");
                        await pane.RunReviewCommandAsync(ReviewCommand.RestoreIgnored);
                        CheckBackup(list.Items.Count == 2 && !EventBus.CurrentReviewState.CanRestoreIgnored, "restore");
                        var originalUpdates = word.ScreenUpdating;
                        await PreviewAndApplyBatchAsync(pane, doc);
                        CheckBackup(notices.Count == 0, "unexpected refusal " + notices.FirstOrDefault());
                        CheckBackup(doc.Content.Text.TrimEnd('\r') == "MoSe2 and CuInP₂S₆. MoSe2.", "filtered edit failed " + status.Text);
                        CheckBackup(word.ScreenUpdating == originalUpdates && !button.IsEnabled, "Word or control state not restored");
                        var open = (Button)pane.FindName("btnOpenBackup");
                        CheckBackup(open.Visibility == Visibility.Visible && File.Exists((string)open.Tag), "backup missing");
                        string backup = (string)open.Tag;
                        var folders = CheckBackupHome(doc.FullName, pane.TimelineDirectory);
                        CheckBackup(Path.GetDirectoryName(backup) == folders.Points, "filtered repair did not create an operation point");
                        await pane.RunReviewCommandAsync(ReviewCommand.Rescan);
                        CheckBackup(list.Items.Count == 0 && rules.SelectedIndex == 1 &&
                            query.Text == "MoSe" && !button.IsEnabled, "successful rescan changed filter or re-reported fixed items");
                        query.Clear();
                        CheckBackup(list.Items.Count == 1 && button.IsEnabled, "remaining item");
                        doc.Range(0, 1).Text = "X";
                        string edited = doc.Content.Text;
                        await pane.FixCurrentIssuesAsync(false);
                        int backupCount = Directory.GetFiles(pane.TimelineDirectory, "*.docx", SearchOption.AllDirectories).Length;
                        CheckBackup(doc.Content.Text == edited && notices.Count == 1 && backupCount == 1 && !button.IsEnabled,
                            $"stale guard: unchanged={doc.Content.Text == edited}, notices={notices.Count}, backups={backupCount}, button={button.IsEnabled}");
                        await pane.RunReviewCommandAsync(ReviewCommand.Backup);
                        string manual = (string)open.Tag;
                        CheckBackup(doc.Content.Text == edited && !doc.Saved && File.Exists(manual) && manual != backup,
                            "manual backup changed or saved open source " + status.Text);
                        CheckBackup(Path.GetDirectoryName(manual) == folders.Manual &&
                            Directory.GetFiles(pane.TimelineDirectory, "*.docx", SearchOption.AllDirectories).Length == 2 &&
                            !Directory.EnumerateFiles(root, "*.part", SearchOption.AllDirectories).Any() &&
                            !Directory.EnumerateFiles(root, "*_backup_*.docx").Any(),
                            "repair and manual snapshots did not stay in separate folders under one manuscript home");
                        var dirtyCopy = word.Documents.Open(manual, ConfirmConversions: false, ReadOnly: true, AddToRecentFiles: false, Visible: false);
                        try { CheckBackup(dirtyCopy.Content.Text == edited, "manual snapshot missing dirty contents"); }
                        finally { dirtyCopy.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                        var saved = word.Documents.Open(backup, ConfirmConversions: false, ReadOnly: true, AddToRecentFiles: false, Visible: false);
                        try { CheckBackup(saved.Content.Text.TrimEnd('\r') == original, "wrong backup payload"); }
                        finally { saved.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }

                        // Five inserted spaces put the sixth token at the seventh
                        // token's old anchor. Matching literal text alone is unsafe.
                        doc.Content.Text = string.Join(" ", Enumerable.Repeat("300K", 7));
                        CheckBackup(await pane.RunScanAsync("data") && list.Items.Count == 7, "repeated unit fixture");
                        var units = list.Items.Cast<IssueItem>().ToArray();
                        void ClickIssue(string method, IssueItem row) =>
                            typeof(TaskPaneWPFControl).GetMethod(method, BindingFlags.Instance | BindingFlags.NonPublic)
                                .Invoke(pane, new object[] { new Button { Tag = row.IssueId }, null });
                        ClickIssue("IgnoreIssue_Click", units[6]);
                        for (int i = 0; i < 5; i++) ClickIssue("AcceptIssue_Click", units[i]);
                        await pane.RunReviewCommandAsync(ReviewCommand.RestoreIgnored);
                        CheckBackup(!units[6].IsIgnored && units[5].Start == 30 && units[6].Start == 35,
                            "restored issue points at the preceding identical token");
                        ClickIssue("AcceptIssue_Click", units[6]);
                        CheckBackup(doc.Content.Text.TrimEnd('\r') == "300 K 300 K 300 K 300 K 300 K 300K 300 K" &&
                            !units[5].IsFixed && units[6].IsFixed, "wrong repeated token was changed");

                        var settingsHost = new Window { Content = pane, Width = 320, Height = 780,
                            Opacity = 0, ShowInTaskbar = false, ShowActivated = false };
                        try
                        {
                            settingsHost.Show();
                            // A suggestion must not save settings, dismiss the row or edit the manuscript.
                            doc.Content.Text = "We measured QRS in the sample.";
                            CheckBackup(await pane.RunScanAsync("cap"), "cannot scan exception sample");
                            var abbreviation = list.Items.Cast<IssueItem>().Single(i => i.Subtype == "UndefinedAcronym" && i.OriginalText == "QRS");
                            var casing = (TextBox)pane.FindName("txtWhitelistCasing");
                            var acronyms = (TextBox)pane.FindName("txtWhitelistAcronyms");
                            var lag = (TextBox)pane.FindName("txtAcronymLag");
                            var settings = (FrameworkElement)pane.FindName("panelRules");
                            void ReturnToResults() => ((Button)pane.FindName("btnQuickResults")).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                            void Exclude(IssueItem row) =>
                                typeof(TaskPaneWPFControl).GetMethod("AddExclusion_Click", BindingFlags.Instance | BindingFlags.NonPublic)
                                    .Invoke(pane, new object[] { new Button { DataContext = row, Tag = row }, null });
                            EventBus.TriggerReview(ReviewCommand.OpenTools);
                            casing.Text = "provisional";
                            acronyms.Text = "ABC";
                            lag.Text = "1250";
                            ReturnToResults();
                            string before = doc.Content.Text, published = SettingsManager.Current.WhitelistAcronyms;
                            Exclude(abbreviation);
                            CheckBackup(settings.Visibility == Visibility.Visible && acronyms.Text == "ABC, QRS" &&
                                acronyms.SelectedText == "QRS" && lag.Text == "1250" && casing.Text == "provisional" &&
                                SettingsManager.Current.WhitelistAcronyms == published && !abbreviation.IsIgnored && !abbreviation.IsFixed &&
                                doc.Content.Text == before, "exception did not preserve draft, issue or document");
                            ReturnToResults();
                            Exclude(abbreviation);
                            CheckBackup(acronyms.Text == "ABC, QRS", "duplicate exception");
                            bool undoReady = acronyms.CanUndo;
                            acronyms.Undo();
                            CheckBackup(undoReady && acronyms.Text == "ABC" && lag.Text == "1250",
                                $"cancel changed older drafts (undo={undoReady}, length={acronyms.Text.Length}, loaded={acronyms.IsLoaded}, visible={acronyms.IsVisible})");
                            ReturnToResults();
                            doc.Range(0, 1).Text = "Z";
                            Exclude(abbreviation);
                            CheckBackup(acronyms.Text == "ABC" && settings.Visibility != Visibility.Visible,
                                "stale Word suggestion changed settings");
                        }
                        finally { settingsHost.Close(); }
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
            RunBackupTest("Word keywords preserve old marks and respect temporary colors", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                TaskPaneWPFControl pane = null;
                try
                {
                    var settings = new PluginSettings();
                    const string color = "#ADD8E6";
                    settings.Colors["keyword"] = color;
                    using (SettingsManager.UseReadSnapshot(settings))
                    {
                        doc = word.Documents.Add();
                        doc.Content.Text = "alpha beta";
                        var notices = new List<string>();
                        pane = new TaskPaneWPFControl(word, notices.Add) { TimelineDirectory = Path.Combine(root, "Backups") };
                        var input = (TextBox)pane.FindName("txtKeywordInput");
                        var output = (TextBlock)pane.FindName("txtSearchStatsResult");
                        ((RadioButton)pane.FindName("radColorPink")).IsChecked = true;
                        input.Text = "alpha";
                        await pane.StartKeywordSearchAsync();
                        var pink = SettingsManager.HexToWdColor(ShadingManager.KeywordPink);
                        CheckBackup(doc.Range(0, 5).Shading.BackgroundPatternColor == pink && doc.Bookmarks.Count == 1 &&
                            settings.Colors["keyword"] == color, "temporary color " + output.Text + notices.FirstOrDefault());
                        foreach (var term in new[] { "  , ;  ", new string('x', 5000), "absent" })
                        {
                            input.Text = term;
                            await pane.StartKeywordSearchAsync();
                            CheckBackup(doc.Bookmarks.Count == 1 && doc.Range(0, 5).Shading.BackgroundPatternColor == pink &&
                                output.Text.Contains("保留原标记"), "old mark removed " + output.Text);
                        }
                        input.Text = "beta";
                        await pane.StartKeywordSearchAsync();
                        CheckBackup(doc.Range(0, 5).Shading.BackgroundPatternColor != pink && doc.Bookmarks.Count == 1 &&
                            doc.Range(6, 10).Shading.BackgroundPatternColor == SettingsManager.HexToWdColor(color) &&
                            notices.Count == 0, "default color not restored " + output.Text + notices.FirstOrDefault());
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
            RunBackupTest("Word pane cancellation and external edit between batches", async root =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                var notices = new List<string>();
                TaskPaneWPFControl pane = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    {
                        doc = word.Documents.Add();
                        pane = new TaskPaneWPFControl(word, notices.Add) { TimelineDirectory = Path.Combine(root, "Backups") };
                        var list = (ListBox)pane.FindName("itemsIssueList");
                        var status = (TextBlock)pane.FindName("txtFooterStatus");
                        for (int mode = 0; mode < 2; mode++)
                        {
                            int total = mode == 0 ? 400 : 27;
                            doc.Content.Text = "X " + string.Concat(Enumerable.Repeat("MoSe₂. ", total));
                            doc.SaveAs2(Path.Combine(root, "interrupt" + mode + ".docx"), Word.WdSaveFormat.wdFormatXMLDocument, AddToRecentFiles: false);
                            CheckBackup(await pane.RunScanAsync("sub") && list.Items.Count == total, "cannot scan interrupt fixture");
                            bool triggered = false;
                            var items = list.Items.Cast<IssueItem>().ToList();
                            foreach (var item in items)
                            {
                                item.PropertyChanged += (sender, args) =>
                                {
                                    if (triggered || args.PropertyName != "IsFixed") return;
                                    triggered = true;
                                    pane.Dispatcher.BeginInvoke(System.Windows.Threading.DispatcherPriority.Input, new Action(() =>
                                    {
                                        if (mode == 0) EventBus.TriggerReview(ReviewCommand.Cancel);
                                        else doc.Range(0, 1).Text = "Y";
                                    }));
                                };
                            }
                            await PreviewAndApplyBatchAsync(pane, doc);
                            int done = items.Count(i => i.IsFixed);
                            CheckBackup(triggered && done > 0 && done <= 8 && !EventBus.CurrentReviewState.Busy &&
                                !EventBus.CurrentReviewState.CanFix, "partial write controls " + mode + " done=" + done + " " + status.Text);
                            CheckBackup(doc.Content.Text.StartsWith(mode == 0 ? "X " : "Y ") &&
                                doc.Content.Text.Count(c => c == '₂') == total - done, "external edit or pending rows overwritten");
                            CheckBackup(status.Text.Contains(mode == 0 ? "取消" : "改动") &&
                                status.Text.Contains($"已修复 {done} 处") && status.Text.Contains($"未处理 {total - done} 处"),
                                "wrong stop reason or count " + status.Text);
                            CheckBackup(File.Exists((string)((Button)pane.FindName("btnOpenBackup")).Tag), "verified backup lost after interrupt");
                        }
                    }
                }
                finally
                {
                    pane?.Shutdown();
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
            Run("Word cleanup preserves user bookmarks, comments and custom shading", () =>
            {
                var word = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                try
                {
                    doc = word.Documents.Add(Visible: false);
                    doc.Content.Text = "MoSe2 and CuInP2S6.";
                    doc.Bookmarks.Add("mg_sub_keep", doc.Range(0, 5));
                    doc.Bookmarks.Add("mg_note", doc.Range(0, 2));
                    string owned = CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString(), "sub");
                    doc.Bookmarks.Add(owned, doc.Range(10, 18));
                    doc.Range(10, 18).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                    AssertTrue(!ShadingManager.CanMarkRange(doc.Range(10, 18)), "marker would overwrite red shading");
                    doc.Comments.Add(doc.Range(0, 5), "Manuscript Guide is the topic of this review.");
                    // A hidden comment reference can shift all subsequent story offsets.
                    // Follow the original characters even after the owned bookmark is removed.
                    var shaded = doc.Bookmarks[owned].Range.Duplicate;
                    AssertTrue(shaded.Text == "CuInP2S6" && shaded.Shading.BackgroundPatternColor == Word.WdColor.wdColorRed,
                        "comment moved the test fixture away from the user's shading");
                    RunDispatcherOperation(() => ShadingManager.ClearPluginTracesAsync(doc, "all", System.Threading.CancellationToken.None));
                    AssertTrue(doc.Bookmarks.Exists("mg_sub_keep") && doc.Bookmarks.Exists("mg_note") && !doc.Bookmarks.Exists(owned), "bookmark identity");
                    AssertTrue(doc.Comments.Count == 1 && shaded.Text == "CuInP2S6" &&
                        shaded.Shading.BackgroundPatternColor == Word.WdColor.wdColorRed, "user formatting removed");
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
