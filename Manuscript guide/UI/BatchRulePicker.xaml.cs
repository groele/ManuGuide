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
        private sealed class Choice
        {
            public string Id { get; set; }
            internal string ProfileKey { get; set; }
            public string Label { get; set; }
            public string Original { get; set; }
            public string Suggestion { get; set; }
            public string Description { get; set; }
            public int Count { get; set; }
            public bool Selected { get; set; }
        }

        private sealed class PreviewRow : INotifyPropertyChanged
        {
            public BatchPreview.Entry Item { get; set; }
            internal Choice Rule { get; set; }
            internal HashSet<IssueItem> Excluded { get; set; }
            internal bool Editable => Item.Reason == null && Rule?.Selected == true;
            internal bool Included => Editable && !Excluded.Contains(Item.Issue);
            public string Status => Included ? "将修复" :
                "跳过 · " + (Item.Reason ?? (Editable ? "本次已跳过" : "未勾选此规则"));
            public string Action => !Editable ? null : Included ? "本次跳过" : "重新加入";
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
        private ListCollectionView previewView;
        private string search = "";
        private string previewGuide;
        private int selectedCount;
        private HashSet<string> draftRules;
        private HashSet<IssueItem> draftRows;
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

        internal void Display(ReviewPlan plan, string title, DocumentSnapshot source = null)
        {
            if (plan != null)
                backupSummary.Text = SettingsManager.IsRuleEnabled("global", "auto_backup_before_bulk_fix")
                    ? "批量修复前将自动建立恢复点。" : "批量修复前自动备份已关闭。";
            if (ReferenceEquals(review, plan) && ReferenceEquals(snapshot, source)) return;
            bool resume = source != null && ReferenceEquals(snapshot, source) && draftRows != null;
            preview.IsExpanded = false;
            previewView = null;
            previewFilter.SelectedIndex = 0;
            previewSearch.Clear();
            staleMessage.Visibility = Visibility.Collapsed;
            if (!resume) ClearDraft();
            omitted.Clear();
            review = plan;
            snapshot = source;
            Preview = plan == null ? null : new BatchPreview(plan, source);
            choices.Clear();
            profiles.IsExpanded = false;
            profiles.Header = "常用方案";
            profileList.ItemsSource = null;
            EndEdit();
            Visibility = plan == null ? Visibility.Collapsed : Visibility.Visible;
            if (plan == null)
            {
                applyRules.IsEnabled = false;
                scopeSummary.Text = skipDetails.Text = "";
                rules.ItemsSource = null;
                return;
            }

            string scope = plan.Scope == null ? "全文" : "仅选区";
            scopeSummary.Text = (title == "全文校对" || title == "选区校对" ? title : title + " · " + scope) +
                (plan.Filtered ? " · 当前筛选" : "") + $" · 可修复 {Preview.Changes.Length} 处";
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
            choices = Preview.Changes.GroupBy(item => item.RuleId, StringComparer.Ordinal)
                .OrderByDescending(group => group.Count()).ThenBy(group => group.Key, StringComparer.Ordinal)
                .Select(group =>
                {
                    var first = group.Last();
                    return new Choice
                    {
                        Id = group.Key,
                        ProfileKey = BatchRuleProfiles.KeyFor(group),
                        Label = first.RuleTitle ?? group.Key ?? first.Subtype,
                        Original = first.ShowSpacing(first.OriginalText, false),
                        Suggestion = FormatSuggestion(first),
                        Description = DiagnosticRuleRegistry.FindByKey(group.Key)?.Description ?? first.MatchReason ?? group.Key,
                        Count = group.Count(),
                        Selected = !resume || draftRules.Contains(group.Key)
                    };
                }).ToList();
            if (resume)
            {
                foreach (var row in Preview.Changes)
                    if (draftRules.Contains(row.RuleId) && !draftRows.Contains(row)) omitted.Add(row);
                scopeSummary.Text += "。已保留本次选择，未自动加入新显示的建议。";
            }
            rules.ItemsSource = choices;
            previewSearchBar.Visibility = Preview.Rows.Length >= 30 ? Visibility.Visible : Visibility.Collapsed;
            profiles.Visibility = choiceSummary.Visibility = choiceList.Visibility = applyRules.Visibility = backupSummary.Visibility =
                choices.Count > 0 ? Visibility.Visible : Visibility.Collapsed;
            previewGuide = Preview.Rows.Any(r => r.Issue.Type == "cleanup")
                ? "位置从正文第 1 位起算。· 表示普通空格，⍽ 表示不间断空格。"
                : "位置从正文第 1 位起算。单项跳过仅对本次有效。";
            UpdateSelection();
            preview.IsExpanded = choices.Count == 0;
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
            foreach (var choice in choices) choice.Selected = sender == allRules;
            rules.Items.Refresh();
            Choice_Click(sender, e);
        }

        private void Choice_Click(object sender, RoutedEventArgs e)
        {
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
            draftRules = null;
        }

        // A filter is a view over one scan. Keep exact issue references, even
        // through an empty result. A newly revealed match is never pre-approved.
        private void RememberDraft(IssueItem toggled = null)
        {
            if (review == null) return;
            if (omitted.Count == 0 && choices.All(c => c.Selected) && appliedProfile == null &&
                (draftRows == null || ReferenceEquals(review, draftOrigin) || !review.Filtered && review.Scope == null))
            {
                ClearDraft();
                return;
            }

            if (draftRows == null)
            {
                draftRows = new HashSet<IssueItem>();
                draftRules = new HashSet<string>(StringComparer.Ordinal);
                draftOrigin = review;
            }
            else if (toggled != null)
            {
                if (omitted.Contains(toggled)) draftRows.Remove(toggled);
                else draftRows.Add(toggled);
                return;
            }
            foreach (var rule in choices)
                if (rule.Selected) draftRules.Add(rule.Id); else draftRules.Remove(rule.Id);
            foreach (var issue in Preview.Changes)
                if (draftRules.Contains(issue.RuleId) && !omitted.Contains(issue)) draftRows.Add(issue);
                else draftRows.Remove(issue);
        }

        private void UpdateSelection(PreviewRow changed = null)
        {
            var ids = CheckedIds();
            int selected = ids.Count;
            int count = choices.Where(choice => choice.Selected).Sum(choice => choice.Count) -
                omitted.Count(i => ids.Contains(i.RuleId));
            selectedCount = count;
            selectionSummary.Text = $"已选 {selected} / {choices.Count} 条规则";
            allRules.IsEnabled = !Editing && selected < choices.Count;
            clearRules.IsEnabled = !Editing && selected > 0;
            applyRules.Content = $"修复所选项（{count} 处）";
            applyRules.IsEnabled = !Editing && count > 0 && staleMessage.Visibility != Visibility.Visible;
            preview.IsEnabled = !Editing;
            int total = Preview?.Rows.Length ?? 0;
            preview.Header = $"逐项预览 · 修复 {count} · 跳过 {total - count}";
            previewAll.Content = $"全部建议（{total}）";
            previewReady.Content = $"将修复（{count}）";
            previewSkipped.Content = $"将跳过（{total - count}）";
            previewOmitted.Content = $"可重新加入（{choices.Where(c => c.Selected).Sum(c => c.Count) - count}）";
            RefreshPreview(changed);
            newProfile.IsEnabled = selected > 0;
            updateProfile.IsEnabled = selected > 0 && Current != null;
            useProfile.IsEnabled = deleteProfile.IsEnabled = Current != null;
            updateProfile.Visibility = deleteProfile.Visibility = profileSelect.Visibility =
                profileList.Items.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
        }

        private HashSet<string> CheckedIds() =>
            new HashSet<string>(choices.Where(choice => choice.Selected).Select(choice => choice.Id), StringComparer.Ordinal);

        private void Preview_Expanded(object sender, RoutedEventArgs e) => RefreshPreview();
        private void Preview_Collapsed(object sender, RoutedEventArgs e) => previewList.ItemsSource = null;
        private void PreviewFilter_Changed(object sender, SelectionChangedEventArgs e) => RefreshPreview();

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
                var byId = choices.ToDictionary(c => c.Id, StringComparer.Ordinal);
                var rows = Preview.Rows.Select(row =>
                {
                    byId.TryGetValue(row.Issue.RuleId ?? "", out var rule);
                    return new PreviewRow { Item = row, Rule = rule, Excluded = omitted };
                }).ToList();
                previewView = new ListCollectionView(rows) { Filter = MatchesPreview };
            }
            else if (changed != null && previewFilter.SelectedIndex == 0)
            {
                // The toggled item is visible, so the hidden repair count is unchanged.
                changed.Refresh();
                return;
            }
            else previewView.Refresh();
            previewList.ItemsSource = previewView;
            previewEmpty.Visibility = previewView.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
            int hidden = previewFilter.SelectedIndex >= 2 ? selectedCount :
                previewFilter.SelectedIndex == 1 ? selectedCount - previewView.Count :
                search.Length == 0 ? 0 : selectedCount - previewView.Cast<PreviewRow>().Count(row => row.Included);
            string warning = hidden > 0 ? $"{hidden} 处未显示的建议仍将修复。" : "";
            searchSummary.Text = $"显示 {previewView.Count} / {Preview.Rows.Length} 处。" +
                (hidden > 0 ? warning : "查找不会改变勾选。");
            searchSummary.SetResourceReference(TextBlock.ForegroundProperty, hidden > 0 ? "PaneWarning" : "PaneSecondary");
            previewHint.Text = previewSearchBar.Visibility == Visibility.Visible ? previewGuide : warning + previewGuide;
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
            if (Editing || row?.Editable != true || !previewList.Items.Contains(row) || !Ready(review, snapshot, row.Item)) return;
            var issue = row.Item.Issue;
            if (!omitted.Remove(issue)) omitted.Add(issue);
            RememberDraft(issue);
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
                if (!BatchRuleProfiles.MatchesJournal(selected, choices.Select(c => c.ProfileKey)))
                {
                    Report("期刊与方案不符或规则无法核实。已清空勾选，请切换期刊后重新扫描。", true);
                    return;
                }
                var remaining = new HashSet<string>(selected.Keys, StringComparer.Ordinal);
                foreach (var choice in choices)
                    choice.Selected = BatchRuleProfiles.TakeKey(remaining, choice.ProfileKey);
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
            int count = choices.Count(c => c.Selected);
            if (!deleting && count == 0) return;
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
                    if (!Ready(review, snapshot)) return;
                    saved = store.Save(profileName.Text, choices.Where(c => c.Selected).Select(c => c.ProfileKey), editing);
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
                valid = BatchRuleProfiles.MatchesJournal(appliedProfile, choices.Select(c => c.ProfileKey));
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
