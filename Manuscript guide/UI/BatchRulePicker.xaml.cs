using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using System.Windows.Input;
using Manuscript_guide.Models;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class BatchRulePicker : UserControl
    {
        private sealed class Choice : INotifyPropertyChanged
        {
            internal IssueItem[] Items { get; set; }
            internal string Id => Items[0].RuleId;
            internal string ProfileKey { get; set; }
            public string Label { get; set; }
            public string Original { get; set; }
            public string Suggestion { get; set; }
            public string Description { get; set; }
            public int Count => Items.Length;
            public int Remaining => Count - skipped;
            public string CountLabel => skipped == 0 ? $"{Count} 处" : $"{Remaining}/{Count} 处";
            public Visibility RestoreVisibility => skipped == 0 ? Visibility.Collapsed : Visibility.Visible;
            public string Action => $"仅修复此组（{Remaining} 处）";
            public string AccessibleName => $"{Label}，{Original} 改为 {Suggestion}，共 {Count} 处";
            public bool CanApply => Remaining > 0;
            private int skipped;
            public event PropertyChangedEventHandler PropertyChanged;
            internal void Skip(int delta)
            {
                skipped += delta;
                PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(""));
            }
            public bool Selected { get; set; }
            internal bool Confirm { get; set; }
        }

        private List<Choice> choices = new List<Choice>();

        private ReviewPlan review;

        private DocumentSnapshot snapshot;

        private readonly HashSet<IssueItem> omitted = new HashSet<IssueItem>();

        private readonly HashSet<IssueItem> headings = new HashSet<IssueItem>();

        private int titleCount;

        private ListCollectionView previewView;

        private string search = "";

        private string previewGuide;

        private int selectedCount;

        private HashSet<IssueItem> draftChecked;

        private Dictionary<IssueItem, BatchPreview.Entry> draftRows;

        private ReviewPlan draftOrigin;

        private BatchRuleProfiles.Profile appliedProfile;

        internal BatchPreview Preview { get; private set; }

        internal HashSet<IssueItem> Omitted => new HashSet<IssueItem>(omitted);

        private readonly BatchRuleProfiles store;

        private BatchRuleProfiles.Profile Current => profileList.SelectedItem as BatchRuleProfiles.Profile;

        private BatchRuleProfiles.Profile editing;

        private bool deleting;

        private bool Editing => profileEditor.Visibility == Visibility.Visible;

        public event RoutedEventHandler ApplyRequested;

        public BatchRulePicker() : this(new BatchRuleProfiles()) { }

        internal BatchRulePicker(BatchRuleProfiles store)
        {
            this.store = store;
            InitializeComponent();
        }

        // The full repairs page already owns a scroll viewer for the picker
        // and cleanup commands. Share the standalone button and its handlers,
        // without nesting scroll viewers or maintaining a second selection.
        internal void DockActionBar(Border host)
        {
            if (ReferenceEquals(host.Child, actionBar)) return;
            pickerScroll.Content = null;
            pickerLayout.Children.Remove(pickerScroll);
            pickerLayout.Children.Add(pickerBody);
            pickerLayout.Children.Remove(actionBar);
            host.Child = actionBar;
        }

        internal void Display(ReviewPlan plan, string title, DocumentSnapshot source = null)
        {
            if (plan != null)
                backupSummary.Text = SettingsManager.IsRuleEnabled("global", "auto_backup_before_bulk_fix")
                    ? "批量修复前将自动建立恢复点。" : "批量修复前自动备份已关闭。";
            if (ReferenceEquals(review, plan) && ReferenceEquals(snapshot, source)) return;
            bool resume = source != null && ReferenceEquals(snapshot, source) && draftRows != null;
            preview.IsExpanded = false;
            hiddenSummary.Visibility = limitToShown.Visibility = Visibility.Collapsed;
            previewView = null;
            previewFilter.SelectedIndex = 0;
            previewSearch.Clear();
            staleMessage.Visibility = Visibility.Collapsed;
            if (!resume) ClearDraft();
            omitted.Clear();
            headings.Clear();
            review = plan;
            snapshot = source;
            Preview = plan == null ? null : new BatchPreview(plan, source, interactive: true);
            titleCount = Preview?.Changes.Count(i => i.IsHeading) ?? 0;
            int confirmCount = Preview == null ? 0 : Preview.Changes.Count(Preview.RequiresConfirmation) - titleCount;
            confirmationHint.Visibility = confirmCount > 0 ? Visibility.Visible : Visibility.Collapsed;
            confirmationHint.Text = $"{confirmCount} 处需确认，请核对上下文后勾选对应组。";
            viewTitles.Visibility = titleCount > 0 ? Visibility.Visible : Visibility.Collapsed;
            viewTitles.Content = $"查看标题（{titleCount} 处，默认保留）";
            choices.Clear();
            profiles.IsExpanded = false;
            profiles.Header = "常用方案";
            profileList.ItemsSource = null;
            EndEdit();
            Visibility = plan == null ? Visibility.Collapsed : Visibility.Visible;
            if (plan == null)
            {
                applyRules.IsEnabled = false;
                actionBar.Visibility = Visibility.Collapsed;
                scopeSummary.Text = skipDetails.Text = "";
                rules.ItemsSource = null;
                return;
            }

            string scope = plan.Scope == null ? "全文" : "仅选区";
            scopeSummary.Text = (title == "全文校对" || title == "选区校对" ? title : title + " · " + scope) +
                (plan.Filtered ? " · 当前筛选" : "") + $" · 可自动修复 {Preview.Changes.Length - confirmCount - titleCount} 处";
            if (plan.Scope != null) scopeSummary.Text += " · " + BatchPreview.Range(plan.Scope.Start, plan.Scope.End);
            if (plan.Query.Length > 0) scopeSummary.Text += $" · 搜索「{plan.Query}」";
            int fixedCount = Preview.Rows.Count(r => r.Issue.IsFixed);
            int skippedCount = plan.Visible.Count - Preview.Changes.Length - fixedCount;
            var summary = new List<string>();
            if (skippedCount > 0) summary.Add($"{skippedCount} 处无法批量修复");
            if (plan.ConflictCount > 0) summary.Add($"其中 {plan.ConflictCount} 处重叠");
            if (fixedCount > 0) summary.Add($"已修复 {fixedCount} 处");
            skipSummary.Text = string.Join("，", summary);
            skipNote.Visibility = summary.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
            var skipped = Preview.Rows.Where(r => !r.Issue.IsFixed && r.Reason != null)
                .GroupBy(row => row.Reason)
                .OrderByDescending(group => group.Count())
                .Select(group => $"{group.Count()} 处 · {group.Key}");
            skipDetails.Text = string.Join(Environment.NewLine, skipped);
            skipReasons.IsExpanded = false;
            skipReasons.Visibility = skipDetails.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
            // Keep the journal's complete rule-set identity for profiles. Text,
            // format and explicit permissions are scoped to this preview only.
            var body = Preview.Changes.Where(i => !i.IsHeading).ToArray();
            var profileKeys = body.GroupBy(i => i.RuleId).ToDictionary(g => g.Key, BatchRuleProfiles.KeyFor);
            choices = body.GroupBy(i => new { i.RuleId, i.Type, i.Subtype, i.OriginalText, i.RecommendFix,
                    i.JournalItalic, i.JournalRuleStamp, i.CanAutoFix })
                .OrderByDescending(group => group.Count()).ThenBy(group => group.Last().Start)
                .Select(group =>
                {
                    var first = group.Last();
                    bool confirm = Preview.RequiresConfirmation(first);
                    return new Choice
                    {
                        Items = group.ToArray(),
                        Confirm = confirm,
                        ProfileKey = confirm ? null : profileKeys[first.RuleId],
                        Label = (first.RuleTitle ?? first.RuleId) + (confirm ? " · 需确认" : ""),
                        Original = first.ShowSpacing(first.OriginalText, false),
                        Suggestion = FormatSuggestion(first),
                        Description = DiagnosticRuleRegistry.FindByKey(first.RuleId)?.Description ?? first.MatchReason ?? first.RuleId,
                        Selected = resume ? group.Any(draftChecked.Contains) : !confirm
                    };
                }).ToList();
            if (resume)
            {
                bool PreviouslyApproved(IssueItem issue) => draftRows.TryGetValue(issue, out var entry) && entry.Unchanged;
                foreach (var choice in choices.Where(c => c.Selected))
                    foreach (var row in choice.Items)
                        if (!PreviouslyApproved(row) && omitted.Add(row)) choice.Skip(1);
                headings.UnionWith(Preview.Changes.Where(i => i.IsHeading && PreviouslyApproved(i)));
                scopeSummary.Text += "。已保留本次选择，未自动加入新显示的建议。";
            }
            rules.ItemsSource = choices;
            previewSearchBar.Visibility = Preview.Rows.Length >= 8 ? Visibility.Visible : Visibility.Collapsed;
            profiles.Visibility = choices.Any(c => !c.Confirm) ? Visibility.Visible : Visibility.Collapsed;
            choiceList.Visibility = choices.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
            actionBar.Visibility = applyRules.Visibility = Visibility.Visible;
            choiceSummary.Visibility = backupSummary.Visibility =
                Preview.Changes.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
            previewTitles.Visibility = titleCount > 0 ? Visibility.Visible : Visibility.Collapsed;
            previewTitles.Content = $"标题（{titleCount}）";
            previewGuide = Preview.Rows.Any(r => r.Issue.Type == "cleanup")
                ? "位置从正文第 1 位起算。· 表示普通空格，⍽ 表示不间断空格。"
                : "正文从第 1 位起算。跳过仅本次有效。";
            UpdateSelection();
            preview.IsExpanded = choices.Count == 0 || confirmCount + titleCount > 0;
        }

        private static string FormatSuggestion(IssueItem item)
        {
            string format = "";
            if (item.JournalItalic.HasValue) format = item.JournalItalic.Value ? "斜体" : "正体";
            else if (item.Type == "ital")
                format = item.Subtype == "LatinUpright" || item.Subtype == "MathFunctionUpright" ? "正体" : "斜体";
            else if (item.Type == "sub") format = "角标";
            string suggestion = item.ShowSpacing(item.RecommendFix, false);
            if (format.Length > 0) suggestion += "（" + format + "）";
            return suggestion;
        }

        private void SelectRules_Click(object sender, RoutedEventArgs e)
        {
            if (Editing) return;
            if (sender == clearRules) headings.Clear();
            foreach (var choice in choices)
                if (sender != allRules || !choice.Confirm) choice.Selected = sender == allRules && choice.CanApply;
            rules.Items.Refresh();
            Choice_Click(sender, e);
        }

        // A partial group is still a single group. Never grant permissions
        // to headings or to items that were excluded by the scan itself.
        private void SelectGroupRows(Choice group, IssueItem only)
        {
            group.Selected = true;
            foreach (var item in group.Items)
            {
                if (only == null || ReferenceEquals(item, only)) omitted.Remove(item);
                else omitted.Add(item);
            }
            group.Skip(group.Remaining - (only == null ? group.Count : 1));
            rules.Items.Refresh();
            Choice_Click(null, null);
        }

        private void RestoreGroup_Click(object sender, RoutedEventArgs e)
        {
            var group = (sender as Button)?.DataContext as Choice;
            if (Editing || group == null || !choices.Contains(group) || !Ready(review, snapshot)) return;
            SelectGroupRows(group, null);
        }

        private void ApplyGroup_Click(object sender, RoutedEventArgs e)
        {
            var group = (sender as Button)?.DataContext as Choice;
            if (Editing || group?.CanApply != true || !choices.Contains(group) || !Ready(review, snapshot)) return;
            // This button authorizes exactly one body group. In particular,
            // other checked groups and individually enabled titles stay out.
            headings.Clear();
            foreach (var choice in choices) choice.Selected = ReferenceEquals(group, choice);
            rules.Items.Refresh();
            Choice_Click(sender, e);
            Apply_Click(sender, e);
        }

        private void Choice_Click(object sender, RoutedEventArgs e)
        {
            if (sender is CheckBox box && box.DataContext is Choice group && group.Selected && group.Remaining == 0)
            {
                SelectGroupRows(group, null);
                return;
            }
            appliedProfile = null;
            RememberDraft();
            profiles.Header = "常用方案";
            if (profiles.IsExpanded) Report("仅本次勾选已更改。已保存的方案保持不变。");
            UpdateSelection();
        }

        private void ClearDraft()
        {
            appliedProfile = null;
            draftOrigin = null;
            draftRows = null;
            draftChecked = null;
        }

        // A filter is a view over one scan. Keep exact issue references, even
        // through an empty result. A newly revealed match is never pre-approved.
        private void RememberDraft(BatchPreview.Entry toggled = null)
        {
            if (review == null) return;
            if (omitted.Count == 0 && headings.Count == 0 && choices.All(c => c.Selected == !c.Confirm) && appliedProfile == null &&
                (draftRows == null || ReferenceEquals(review, draftOrigin) || !review.Filtered && review.Scope == null))
            {
                ClearDraft();
                return;
            }

            if (draftRows == null)
            {
                draftRows = new Dictionary<IssueItem, BatchPreview.Entry>();
                draftChecked = new HashSet<IssueItem>();
                draftOrigin = review;
            }
            else if (toggled != null)
            {
                var item = toggled.Issue;
                if (item.IsHeading ? !headings.Contains(item) : omitted.Contains(item)) draftRows.Remove(item);
                else draftRows[item] = toggled;
                return;
            }
            foreach (var choice in choices)
                foreach (var issue in choice.Items)
                    if (choice.Selected) draftChecked.Add(issue); else draftChecked.Remove(issue);
            foreach (var entry in Preview.Rows)
            {
                var issue = entry.Issue;
                if (entry.Reason == null && (issue.IsHeading ? headings.Contains(issue) :
                    draftChecked.Contains(issue) && !omitted.Contains(issue))) draftRows[issue] = entry;
                else draftRows.Remove(issue);
            }
        }

        private bool Reusable()
        {
            if (headings.Count != 0 || choices.Any(c => c.Selected && c.ProfileKey == null)) return false;
            var keys = CheckedIds();
            return keys.Count > 0 && !choices.Any(c => !c.Selected && keys.Contains(c.Id));
        }

        private HashSet<string> CheckedIds() =>
            new HashSet<string>(choices.Where(choice => choice.Selected).Select(choice => choice.Id), StringComparer.Ordinal);

        private void Preview_Expanded(object sender, RoutedEventArgs e) => RefreshPreview();

        private void PreviewFilter_Changed(object sender, SelectionChangedEventArgs e) => RefreshPreview();

        private void ToggleItem_Click(object sender, RoutedEventArgs e) =>
            ToggleRow((sender as Button)?.DataContext as PreviewRow);
    }
}
