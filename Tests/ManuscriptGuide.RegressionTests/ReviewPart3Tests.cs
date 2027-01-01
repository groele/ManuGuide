using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Manuscript_guide.UI;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunReviewPart3Tests()
        {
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
    }
}
