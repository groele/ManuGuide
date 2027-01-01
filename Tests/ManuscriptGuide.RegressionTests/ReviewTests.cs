using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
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
            RunReviewPart2Tests();
            RunReviewPart3Tests();
        }
    }
}
