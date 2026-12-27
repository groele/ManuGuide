using System;
using System.Collections.ObjectModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Threading;
using Manuscript_guide.Models;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        public static readonly DependencyProperty CompactReviewProperty = DependencyProperty.Register(
            nameof(CompactReview), typeof(bool), typeof(TaskPaneWPFControl), new PropertyMetadata(false));
        public bool CompactReview
        {
            get => (bool)GetValue(CompactReviewProperty);
            set => SetValue(CompactReviewProperty, value);
        }

        private void LoadReviewOptions(PluginSettings settings)
        {
            compactOption.IsChecked = CompactReview = settings.CompactReview;
            advanceOption.IsChecked = settings.AdvanceReview;
        }

        private void SaveReviewOptions_Click(object sender, RoutedEventArgs e)
        {
            if (!SettingsManager.TrySaveReviewPreferences(compactOption.IsChecked, advanceOption.IsChecked, out string error))
            {
                LoadReviewOptions(SettingsManager.Current);
                ShowToast("视图设置未保存。" + error);
                return;
            }
            CompactReview = compactOption.IsChecked;
            if (itemsIssueList.SelectedItem != null) itemsIssueList.ScrollIntoView(itemsIssueList.SelectedItem);
        }

        private void OpenReviewOptions_Click(object sender, RoutedEventArgs e)
        {
            reviewOptions.PlacementTarget = btnReviewOptions;
            reviewOptions.Placement = PlacementMode.Bottom;
            reviewOptions.IsOpen = true;
        }

        private void ReviewOptions_Opened(object sender, RoutedEventArgs e)
        {
            var selected = itemsIssueList.SelectedItem as IssueItem;
            bool pending = IsIdle && selected != null &&
                !selected.IsIgnored && !selected.IsFixed && displayedReview?.Visible.Contains(selected) == true;
            acceptNextOption.IsEnabled = pending && scanComplete && !scanTruncated && displayedReview.Changes.Contains(selected);
            ignoreNextOption.IsEnabled = pending;
            nextPendingOption.IsEnabled = IsIdle &&
                displayedReview?.Visible.Exists(item => !item.IsIgnored && !item.IsFixed) == true;
        }

        private void NextPending_Click(object sender, RoutedEventArgs e) => MoveToPending();
        private void AcceptNext_Click(object sender, RoutedEventArgs e) => ProcessSelectedIssue(false);
        private void IgnoreNext_Click(object sender, RoutedEventArgs e) => ProcessSelectedIssue(true);

        internal void ProcessSelectedIssue(bool ignore)
        {
            if (!IsIdle || displayedReview == null) return;
            var issue = itemsIssueList.SelectedItem as IssueItem;
            if (issue == null || issue.IsIgnored || issue.IsFixed || !displayedReview.Visible.Contains(issue))
            {
                ShowToast("请先选择一条待处理的建议。");
                return;
            }
            if (ignore) IgnoreIssue(issue, true);
            else if (scanComplete && !scanTruncated && displayedReview.Changes.Contains(issue)) AcceptIssue(issue, true);
            else ShowToast("请核对原文。此项不支持快捷修复。");
        }

        internal void MoveToPending()
        {
            if (!IsIdle || displayedReview == null) return;
            FocusPending(displayedReview, itemsIssueList.SelectedItem as IssueItem);
        }

        // The old plan identifies the successor even when the current row and
        // several overlapping diagnoses disappear after an edit.
        private void FocusPending(ReviewPlan before, IssueItem anchor)
        {
            var next = FindNextPending(before, displayedReview, anchor);
            if (next == null)
            {
                ShowToast("当前列表没有其他待处理的建议。");
                return;
            }
            itemsIssueList.SelectedItem = next;
            itemsIssueList.ScrollIntoView(next);
            LocateIssue(next, true);
            var plan = displayedReview;
            Dispatcher.BeginInvoke(DispatcherPriority.Loaded, new Action(() =>
            {
                if (IsIdle && ReferenceEquals(displayedReview, plan) &&
                    itemsIssueList.IsVisible && ReferenceEquals(itemsIssueList.SelectedItem, next) &&
                    !txtIssueFilter.IsKeyboardFocusWithin &&
                    itemsIssueList.ItemContainerGenerator.ContainerFromItem(next) is ListBoxItem container)
                    container.Focus();
            }));
        }

        internal static IssueItem FindNextPending(ReviewPlan before, ReviewPlan after, IssueItem anchor)
        {
            if (before == null || after == null || after.Visible.Count == 0) return null;
            int index = anchor == null ? -1 : before.Visible.IndexOf(anchor);
            if (anchor != null && index < 0) return null;
            // An edit may remove the row from an automatic-only or rule-filtered
            // view. Use row identity, never a shifted numeric list position.
            var survivors = ReferenceEquals(before, after) ? null :
                new System.Collections.Generic.HashSet<IssueItem>(after.Visible);
            for (int step = 1; step <= before.Visible.Count; step++)
            {
                var row = before.Visible[(index + step) % before.Visible.Count];
                if (!ReferenceEquals(row, anchor) && !row.IsFixed && !row.IsIgnored &&
                    (survivors == null || survivors.Contains(row))) return row;
            }
            return after.Visible.Find(row => !ReferenceEquals(row, anchor) && !row.IsFixed && !row.IsIgnored);
        }

        // A filtered single accept, ignore, undo or restore normally changes at
        // most one row. Keep realized containers, selection and scroll position.
        internal static bool UpdateVisibleRows(ObservableCollection<IssueItem> current,
            System.Collections.Generic.IList<IssueItem> next)
        {
            if (current == null || Math.Abs(current.Count - next.Count) > 1) return false;
            int common = Math.Min(current.Count, next.Count);
            int i = 0;
            while (i < common && ReferenceEquals(current[i], next[i])) i++;
            if (current.Count == next.Count) return i == common;
            bool remove = current.Count > next.Count;
            for (int j = i; j < common; ++j)
                if (!ReferenceEquals(current[remove ? j + 1 : j], next[remove ? j : j + 1])) return false;
            if (remove) current.RemoveAt(i);
            else current.Insert(i, next[i]);
            return true;
        }
    }
}
