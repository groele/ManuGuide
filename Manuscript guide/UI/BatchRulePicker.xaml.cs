using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.IO;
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

        private sealed class PreviewRow : INotifyPropertyChanged
        {
            public BatchPreview.Entry Item { get; set; }
            internal Choice Rule { get; set; }
            internal HashSet<IssueItem> Excluded { get; set; }
            internal HashSet<IssueItem> Headings { get; set; }
            internal bool Editable => Item.Reason == null && (Item.Issue.IsHeading || Rule?.Selected == true);
            internal bool Included => Editable && (Item.Issue.IsHeading ? Headings.Contains(Item.Issue) : !Excluded.Contains(Item.Issue));
            public string Status => Included ? "将修复" :
                "跳过 · " + (Item.Reason ?? (Item.Issue.IsHeading ? "标题默认保留" : Editable ? "本次已跳过" : "未勾选此组"));
            internal bool CanJoin => Item.Reason == null && Rule?.Selected == false;
            public string Action => CanJoin ? "仅加入此处" :
                !Editable ? null : Included ? "本次跳过" : Item.Issue.IsHeading ? "加入标题" : "重新加入";
            public string AccessibleAction => $"{Action}，{Item.Position}，{Item.Rule}";
            public string Description => $"{Item.Position}，{Item.Rule}。原文 {Item.Before}，建议 {Item.After}。{Status}";
            public Visibility ActionVisibility => Action == null ? Visibility.Collapsed : Visibility.Visible;
            public event PropertyChangedEventHandler PropertyChanged;
            internal void Refresh() => PropertyChanged?.Invoke(this, new PropertyChangedEventArgs(""));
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

        private void UpdateSelection(PreviewRow changed = null)
        {
            int selected = choices.Count(c => c.Selected && c.Remaining > 0);
            int count = choices.Where(c => c.Selected).Sum(c => c.Remaining) + headings.Count;
            selectedCount = count;
            selectionSummary.Text = (choices.Count == 0 ? "" : $"已选 {selected} / {choices.Count} 组") +
                (titleCount == 0 ? "" : (choices.Count == 0 ? "" : " · ") + $"标题 {headings.Count} / {titleCount} 处");
            allRules.Visibility = choices.Any(c => !c.Confirm) ? Visibility.Visible : Visibility.Collapsed;
            allRules.Content = choices.Any(c => c.Confirm) ? "选自动项" : "全选";
            allRules.IsEnabled = !Editing && choices.Any(c => !c.Confirm && !c.Selected && c.CanApply);
            clearRules.IsEnabled = !Editing && (choices.Any(c => c.Selected) || headings.Count > 0);
            applyRules.Content = $"修复所选项（{count} 处）";
            applyRules.IsEnabled = !Editing && count > 0 && staleMessage.Visibility != Visibility.Visible;
            preview.IsEnabled = !Editing;
            hiddenSummary.Visibility = limitToShown.Visibility = Visibility.Collapsed;
            int total = Preview?.Rows.Length ?? 0;
            preview.Header = $"逐项预览 · 修复 {count} · 跳过 {total - count}";
            previewAll.Content = $"全部建议（{total}）";
            previewReady.Content = $"将修复（{count}）";
            previewSkipped.Content = $"将跳过（{total - count}）";
            previewOmitted.Content = $"可加入（{choices.Where(c => c.Selected).Sum(c => c.Count) + titleCount - count}）";
            RefreshPreview(changed);
            bool reusable = Reusable();
            newProfile.IsEnabled = reusable;
            updateProfile.IsEnabled = reusable && Current != null;
            useProfile.IsEnabled = deleteProfile.IsEnabled = Current != null;
            updateProfile.Visibility = deleteProfile.Visibility = profileSelect.Visibility =
                profileList.Items.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
        }

        private HashSet<string> CheckedIds() =>
            new HashSet<string>(choices.Where(choice => choice.Selected).Select(choice => choice.Id), StringComparer.Ordinal);

        private void Preview_Expanded(object sender, RoutedEventArgs e) => RefreshPreview();
        private void Preview_Collapsed(object sender, RoutedEventArgs e)
        {
            previewList.ItemsSource = null;
            hiddenSummary.Visibility = limitToShown.Visibility = Visibility.Collapsed;
        }
        private void PreviewFilter_Changed(object sender, SelectionChangedEventArgs e) => RefreshPreview();

        private void ViewTitles_Click(object sender, RoutedEventArgs e)
        {
            if (Editing || titleCount == 0) return;
            previewSearch.Clear();
            previewFilter.SelectedItem = previewTitles;
            preview.IsExpanded = true;
            if (previewList.Items.Count > 0) previewList.ScrollIntoView(previewList.Items[0]);
            preview.BringIntoView();
        }

        private void PreviewSearch_Changed(object sender, TextChangedEventArgs e)
        {
            search = previewSearch.Text.Trim();
            clearPreviewSearch.IsEnabled = search.Length > 0;
            RefreshPreview();
        }

        private void ClearPreviewSearch_Click(object sender, RoutedEventArgs e)
        {
            previewSearch.Clear();
            previewSearch.Focus();
        }

        private bool MatchesPreview(object item)
        {
            var row = (PreviewRow)item;
            switch (previewFilter.SelectedIndex)
            {
                case 1: if (!row.Included) return false; break;
                case 2: if (row.Included) return false; break;
                case 3: if (!row.Editable || row.Included) return false; break;
                case 4: if (!row.Item.Issue.IsHeading || row.Item.Reason != null) return false; break;
            }
            bool Contains(string text) => text?.IndexOf(search, StringComparison.OrdinalIgnoreCase) >= 0;
            return search.Length == 0 || Contains(row.Item.Rule) || Contains(row.Item.Issue.OriginalText) ||
                Contains(row.Item.Issue.RecommendFix) || Contains(row.Item.Reason);
        }

        private void RefreshPreview(PreviewRow changed = null)
        {
            if (Preview == null || !preview.IsExpanded) return;
            if (previewView == null)
            {
                var groups = new Dictionary<IssueItem, Choice>();
                foreach (var choice in choices)
                    foreach (var item in choice.Items) groups[item] = choice;
                var rows = Preview.Rows.Select(row =>
                {
                    groups.TryGetValue(row.Issue, out var rule);
                    return new PreviewRow { Item = row, Rule = rule, Excluded = omitted, Headings = headings };
                }).ToList();
                previewView = new ListCollectionView(rows) { Filter = MatchesPreview };
            }
            else if (changed != null && previewFilter.SelectedIndex == 0)
            {
                // The toggled item is visible. Keep the virtualized list and focus.
                changed.Refresh();
            }
            else previewView.Refresh();
            previewList.ItemsSource = previewView;
            previewEmpty.Visibility = previewView.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            int hidden = previewFilter.SelectedIndex == 4 ? selectedCount - previewView.Cast<PreviewRow>().Count(row => row.Included) :
                previewFilter.SelectedIndex >= 2 ? selectedCount :
                previewFilter.SelectedIndex == 1 ? selectedCount - previewView.Count :
                search.Length == 0 ? 0 : selectedCount - previewView.Cast<PreviewRow>().Count(row => row.Included);
            string warning = hidden > 0 ? $"{hidden} 处未显示的建议仍将修复。" : "";
            hiddenSummary.Visibility = hidden > 0 ? Visibility.Visible : Visibility.Collapsed;
            hiddenSummary.Text = hidden > 0 ? $"含 {hidden} 处筛选外的修改" : "";
            int visible = selectedCount - hidden;
            limitToShown.Visibility = hidden > 0 && visible > 0 ? Visibility.Visible : Visibility.Collapsed;
            limitToShown.Content = $"仅保留显示的 {visible} 处";
            searchSummary.Text = $"显示 {previewView.Count} / {Preview.Rows.Length} 处。" +
                (hidden > 0 ? warning : "查找不会改变勾选。");
            searchSummary.SetResourceReference(TextBlock.ForegroundProperty, hidden > 0 ? "PaneWarning" : "PaneSecondary");
            previewHint.Text = previewSearchBar.Visibility == Visibility.Visible ? previewGuide : warning + previewGuide;
        }

        private void LimitToShown_Click(object sender, RoutedEventArgs e)
        {
            if (Editing || !preview.IsExpanded || previewView == null || !Ready(review, snapshot)) return;
            // Intersect with existing grants, never select a visible but unapproved row.
            var keep = new HashSet<IssueItem>(previewView.Cast<PreviewRow>().Where(r => r.Included)
                .Select(r => r.Item.Issue));
            if (keep.Count == 0 || keep.Count >= selectedCount) return;
            headings.IntersectWith(keep);
            foreach (var group in choices.Where(c => c.Selected))
            {
                int removed = 0;
                foreach (var issue in group.Items)
                    if (!keep.Contains(issue) && omitted.Add(issue)) ++removed;
                if (removed > 0)
                {
                    if (group.Remaining == removed) group.Selected = false;
                    group.Skip(removed);
                }
            }
            appliedProfile = null;
            profiles.Header = "常用方案";
            rules.Items.Refresh();
            RememberDraft();
            UpdateSelection();
        }

        private void ToggleItem_Click(object sender, RoutedEventArgs e) =>
            ToggleRow((sender as Button)?.DataContext as PreviewRow);

        private void PreviewList_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key != Key.Space || !(e.OriginalSource is ListBoxItem) || e.IsRepeat) return;
            e.Handled = true;
            ToggleRow(previewList.SelectedItem as PreviewRow);
        }

        private void ToggleRow(PreviewRow row)
        {
            if (Editing || row == null || !previewList.Items.Contains(row)) return;
            var issue = row.Item.Issue;
            if (row.CanJoin)
            {
                if (Ready(review, snapshot)) SelectGroupRows(row.Rule, issue);
                return;
            }
            if (!row.Editable || !Ready(review, snapshot, row.Item)) return;
            if (issue.IsHeading)
            {
                if (!headings.Remove(issue)) headings.Add(issue);
            }
            else if (omitted.Remove(issue)) row.Rule.Skip(-1);
            else { omitted.Add(issue); row.Rule.Skip(1); }
            appliedProfile = null;
            profiles.Header = "常用方案";
            RememberDraft(row.Item);
            int position = previewList.Items.IndexOf(row);
            UpdateSelection(row);
            if (previewList.Items.Count > 0)
            {
                previewList.SelectedIndex = Math.Min(position, previewList.Items.Count - 1);
                previewList.ScrollIntoView(previewList.SelectedItem);
            }
            else previewFilter.Focus();
        }

        private void Report(string message, bool warning = false)
        {
            profileStatus.Text = message;
            profileStatus.SetResourceReference(TextBlock.ForegroundProperty, warning ? "PaneWarning" : "PaneSecondary");
            unmatched.IsExpanded = false;
            unmatched.Visibility = Visibility.Collapsed;
            unmatchedDetails.Text = "";
        }

        private void WithStorage(Action action)
        {
            try { action(); }
            catch (InvalidOperationException error) { Report(error.Message, true); }
            catch (Exception error) when (error is InvalidDataException || error is System.Xml.XmlException ||
                error is UnauthorizedAccessException || error is IOException || error is System.Security.SecurityException ||
                error is ArgumentException)
            {
                Report("无法读写常用方案。请检查本机文件后，折叠并重新展开常用方案。", true);
            }
        }

        private void LoadProfiles(string revision)
        {
            var items = store.Read();
            profileList.ItemsSource = items;
            profileList.SelectedItem = items.FirstOrDefault(p => p.Revision == revision) ?? items.FirstOrDefault();
            if (items.Count == 0) Report("先勾选规则，再保存为方案。方案仅保存在本机。");
            UpdateSelection();
        }

        private void Profiles_Expanded(object sender, RoutedEventArgs e)
        {
            if (e.OriginalSource != profiles) return;
            string revision = Current?.Revision;
            profileList.ItemsSource = null;
            WithStorage(() => LoadProfiles(revision));
        }

        private void Profiles_Collapsed(object sender, RoutedEventArgs e)
        {
            if (e.OriginalSource == profiles && Editing) EndEdit();
        }

        private void ProfileList_Changed(object sender, SelectionChangedEventArgs e)
        {
            profiles.Header = "常用方案";
            if (Current != null)
            {
                profileList.ToolTip = Current.Name;
                Report($"方案含 {Current.Keys.Length} 条规则。套用仅改变勾选，修复前请核对。");
            }
            UpdateSelection();
        }

        private void UseProfile_Click(object sender, RoutedEventArgs e)
        {
            var selected = Current;
            if (review == null || selected == null || Editing) return;
            // A stale or unreadable profile must not leave the default "all"
            // selection enabled after the user tries to narrow the scope.
            SelectRules_Click(clearRules, e);
            if (!Ready(review, snapshot)) return;
            WithStorage(() =>
            {
                store.Verify(selected);
                if (!BatchRuleProfiles.MatchesJournal(selected))
                {
                    Report("期刊与方案不符或规则无法核实。已清空勾选，请切换期刊后重新扫描。", true);
                    return;
                }
                var remaining = new HashSet<string>(selected.Keys, StringComparer.Ordinal);
                var keys = new HashSet<string>(remaining, StringComparer.Ordinal);
                foreach (var choice in choices)
                {
                    choice.Selected = choice.ProfileKey != null && keys.Contains(choice.ProfileKey);
                    if (choice.Selected) remaining.Remove(choice.ProfileKey);
                }
                appliedProfile = selected;
                RememberDraft();
                rules.Items.Refresh();
                UpdateSelection();
                int matched = selected.Keys.Length - remaining.Count;
                profiles.Header = $"常用方案 · 已匹配 {matched}/{selected.Keys.Length} 条";
                Report(remaining.Count == 0 ? "已勾选方案中的全部规则，请核对下方示例。" :
                    $"已勾选 {matched} 条，另有 {remaining.Count} 条未匹配。", remaining.Count > 0);
                if (remaining.Count == 0) return;
                unmatchedDetails.Text = string.Join(Environment.NewLine, remaining.Select(BatchRuleProfiles.UnmatchedReason));
                unmatched.Visibility = Visibility.Visible;
            });
        }

        private void EditProfile_Click(object sender, RoutedEventArgs e)
        {
            if (review == null || Editing) return;
            editing = sender == newProfile ? null : Current;
            deleting = sender == deleteProfile;
            if (sender != newProfile && editing == null) return;
            int count = CheckedIds().Count;
            if (!deleting && !Reusable()) return;
            profilePrompt.Text = deleting ? $"删除方案“{editing.Name}”？本次勾选将保留。" :
                editing == null ? $"为选中的 {count} 条规则命名" :
                $"将原有 {editing.Keys.Length} 条规则替换为本次勾选的 {count} 条。";
            profileName.Text = editing?.Name ?? "";
            profileName.Visibility = deleting ? Visibility.Collapsed : Visibility.Visible;
            confirmProfile.Content = deleting ? "确认删除" : editing == null ? "保存" : "确认更新";
            profileEditor.Visibility = Visibility.Visible;
            profileActions.Visibility = Visibility.Collapsed;
            rules.IsEnabled = false;
            UpdateSelection();
            Report(deleting ? "删除后无法撤销。" : "仅保存名称和规则标识。筛选条件和单项跳过仅本次有效。");
            if (deleting) cancelProfile.Focus();
            else { profileName.Focus(); profileName.SelectAll(); }
        }

        private void EndEdit()
        {
            editing = null;
            deleting = false;
            profileName.Clear();
            profileEditor.Visibility = Visibility.Collapsed;
            profileActions.Visibility = Visibility.Visible;
            rules.IsEnabled = true;
            UpdateSelection();
        }

        private void CancelProfile_Click(object sender, RoutedEventArgs e)
        {
            EndEdit();
            Report("未更改方案。");
            newProfile.Focus();
        }

        private void ProfileEditor_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Escape) { e.Handled = true; CancelProfile_Click(sender, e); }
            else if (e.Key == Key.Enter && profileName.IsKeyboardFocused)
            { e.Handled = true; ConfirmProfile_Click(sender, e); }
        }

        private void ConfirmProfile_Click(object sender, RoutedEventArgs e)
        {
            if (!Editing || review == null) return;
            WithStorage(() =>
            {
                BatchRuleProfiles.Profile saved = null;
                if (deleting) store.Delete(editing);
                else
                {
                    if (!Ready(review, snapshot) || !Reusable()) return;
                    saved = store.Save(profileName.Text, choices.Where(c => c.Selected).Select(c => c.ProfileKey)
                        .Distinct(StringComparer.Ordinal), editing);
                }
                appliedProfile = null;
                EndEdit();
                profiles.Header = "常用方案";
                LoadProfiles(saved?.Revision);
                Report(saved == null ? "已删除方案，本次勾选保持不变。" : $"已保存“{saved.Name}”。");
                if (saved == null) newProfile.Focus(); else profileList.Focus();
            });
        }

        internal bool Ready(ReviewPlan current, DocumentSnapshot source, BatchPreview.Entry toggled = null)
        {
            if (current == null || !ReferenceEquals(current, review) || staleMessage.Visibility == Visibility.Visible)
                return false;
            if (!Preview.IsCurrent(current, source, toggled))
            {
                staleMessage.Text = "原文、建议或规则已变化。请重新扫描，再核对预览。";
                staleMessage.Visibility = Visibility.Visible;
                applyRules.IsEnabled = false;
                return false;
            }
            if (appliedProfile == null || toggled != null) return true;
            bool valid = false;
            WithStorage(() =>
            {
                store.Verify(appliedProfile);
                valid = BatchRuleProfiles.MatchesJournal(appliedProfile);
            });
            if (!valid)
            {
                profiles.IsExpanded = true;
                SelectRules_Click(clearRules, null);
                Report("方案已变化或无法核实。已清空勾选，请重新套用。", true);
            }
            return valid;
        }

        internal HashSet<string> SelectedRules(ReviewPlan current) =>
            !Editing && Ready(current, snapshot) ? CheckedIds() : new HashSet<string>();

        internal HashSet<IssueItem> Approved(ReviewPlan current, DocumentSnapshot source)
        {
            var rows = new HashSet<IssueItem>();
            if (Editing || !Ready(current, source)) return rows;
            rows.UnionWith(headings);
            foreach (var group in choices.Where(c => c.Selected))
                foreach (var issue in group.Items)
                    if (!omitted.Contains(issue)) rows.Add(issue);
            return rows;
        }

        internal bool HasPendingScope(ReviewPlan current, DocumentSnapshot source) =>
            current != null && ReferenceEquals(snapshot, source) &&
            (draftRows != null || ReferenceEquals(review, current) && (Editing || appliedProfile != null ||
                staleMessage.Visibility == Visibility.Visible));

        internal void RevealPendingScope()
        {
            if (Editing) profileEditor.BringIntoView();
            else if (omitted.Count > 0)
            {
                preview.IsExpanded = true;
                previewFilter.SelectedIndex = 0;
                previewSearch.Clear();
                preview.BringIntoView();
            }
            else choiceSummary.BringIntoView();
        }

        private void Apply_Click(object sender, RoutedEventArgs e)
        {
            if (applyRules.IsEnabled && !Editing && Ready(review, snapshot)) ApplyRequested?.Invoke(this, e);
        }
    }
}
