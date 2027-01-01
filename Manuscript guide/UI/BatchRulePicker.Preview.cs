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
    public partial class BatchRulePicker
    {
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

        private void Preview_Collapsed(object sender, RoutedEventArgs e)
        {
            previewList.ItemsSource = null;
            hiddenSummary.Visibility = limitToShown.Visibility = Visibility.Collapsed;
        }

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
