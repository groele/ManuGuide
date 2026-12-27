using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Input;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        // Indices belong to one verified, ordered snapshot. Identical titles must not
        // share a check mark. A changed snapshot invalidates all indices at once.
        private readonly HashSet<int> reviewedSubmission = new HashSet<int>();
        private readonly List<QueueEntry> submissionQueue = new List<QueueEntry>();
        private TextBlock emptyQueue;
        private bool settingQueue;
        private bool CheckingQueue => submissionTools.Visibility == Visibility.Visible;

        private sealed class QueueEntry
        {
            internal int Group;
            internal string Search;
            internal SubmissionLevel Level;
            internal TextBlock Heading;
            internal CheckBox Mark;
            internal Border Row;
        }

        private void ResetSubmissionQueue(bool leave)
        {
            reviewedSubmission.Clear();
            if (leave || CheckingQueue) SetQueueMode(!leave);
            else InvalidateQueueRows();
        }

        private void InvalidateQueueRows()
        {
            submissionQueue.Clear();
            emptyQueue = null;
            submissionRows.Children.Clear();
        }

        private void SetQueueMode(bool active)
        {
            InvalidateQueueRows();
            submissionTools.Visibility = active ? Visibility.Visible : Visibility.Collapsed;
            btnSubmissionQueue.Content = active ? "退出核对" : "逐项核对";
            settingQueue = true;
            try
            {
                submissionFind.Clear();
                submissionState.SelectedIndex = 0;
                if (active && ShowingChanges) submissionGroup.SelectedIndex = 0;
            }
            finally { settingQueue = false; }
        }

        private void SubmissionQueue_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || submissionReport == null) return;
            SetQueueMode(!CheckingQueue);
            RenderSubmission();
            if (CheckingQueue) submissionFind.Focus();
        }

        private void SubmissionReset_Click(object sender, RoutedEventArgs e)
        {
            if (!CheckingQueue || !IsIdle || submissionReport == null) return;
            settingQueue = true;
            try
            {
                submissionFind.Clear();
                submissionState.SelectedIndex = 0;
                submissionGroup.SelectedIndex = 0;
            }
            finally { settingQueue = false; }
            RenderSubmission();
            submissionFind.Focus();
        }

        private void SubmissionState_Changed(object sender, SelectionChangedEventArgs e) => UpdateQueueFilter();
        private void SubmissionFind_Changed(object sender, TextChangedEventArgs e) => UpdateQueueFilter();

        private void UpdateQueueFilter()
        {
            if (!settingQueue && submissionReport != null && CheckingQueue && IsIdle) RenderQueue();
        }

        private void BuildQueueRows()
        {
            int index = 0;
            foreach (var group in submissionReport.Groups)
            {
                ++index;
                TextBlock heading = null;
                foreach (var row in group.Rows.Where(r => r.Level != SubmissionLevel.Info)
                    .OrderBy(r => r.Level == SubmissionLevel.Attention ? 0 : 1))
                {
                    if (heading == null)
                    {
                        heading = new TextBlock { Text = group.Name, FontWeight = FontWeights.SemiBold,
                            FontSize = 14, Margin = new Thickness(0, 9, 0, 4) };
                        heading.SetResourceReference(ForegroundProperty, "PaneAccent");
                        submissionRows.Children.Add(heading);
                    }
                    int key = submissionQueue.Count;
                    var mark = new CheckBox { IsChecked = reviewedSubmission.Contains(key),
                        Margin = new Thickness(0, 0, 5, 0), VerticalAlignment = VerticalAlignment.Center,
                        VerticalContentAlignment = VerticalAlignment.Center,
                        ToolTip = "标记已核看，不改变核验结论或导出清单。结果变化时清空。" };
                    AutomationProperties.SetName(mark, "已核看 · " + group.Name + " · " + row.Title + " · " + row.Label);
                    mark.Click += (sender, e) => ToggleQueueMark(key, mark);
                    submissionQueue.Add(new QueueEntry
                    {
                        Group = index, Heading = heading, Mark = mark, Level = row.Level,
                        Row = AddSubmissionRow(row, mark),
                        Search = row.CheckId + "\n" + group.Name + "\n" + row.Label + "\n" + row.Title + "\n" + row.Detail
                    });
                }
            }
            emptyQueue = new TextBlock { Margin = new Thickness(0, 12, 0, 0), TextWrapping = TextWrapping.Wrap };
            submissionRows.Children.Add(emptyQueue);
        }

        private void ToggleQueueMark(int key, CheckBox mark)
        {
            if (!CheckingQueue || key >= submissionQueue.Count || submissionQueue[key].Mark != mark) return;
            if (!IsIdle) { mark.IsChecked = reviewedSubmission.Contains(key); return; }
            if (mark.IsChecked == true) reviewedSubmission.Add(key);
            else reviewedSubmission.Remove(key);
            bool focused = mark.IsKeyboardFocusWithin;
            RenderQueue(false);
            if (focused && submissionQueue[key].Row.Visibility != Visibility.Visible) MoveQueueFocus(1, key);
        }

        private void RenderQueue(bool resetScroll = true)
        {
            if (emptyQueue == null) BuildQueueRows();
            string[] tokens = submissionFind.Text.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
            int group = submissionGroup.SelectedIndex;
            int state = submissionState.SelectedIndex;
            int shown = 0;
            TextBlock prior = null;
            foreach (var item in submissionQueue)
            {
                if (prior != item.Heading)
                {
                    prior = item.Heading;
                    prior.Visibility = Visibility.Collapsed;
                }
                bool viewed = item.Mark.IsChecked == true;
                bool include = (group <= 0 || group == item.Group) &&
                    (state <= 0 || (state == 1 && !viewed) || (state == 2 && item.Level == SubmissionLevel.Attention) ||
                        (state == 3 && item.Level == SubmissionLevel.Review) ||
                        (state == 4 && item.Level == SubmissionLevel.Unknown) || (state == 5 && viewed));
                if (include)
                    foreach (var token in tokens)
                        if (item.Search.IndexOf(token, StringComparison.OrdinalIgnoreCase) < 0) { include = false; break; }
                item.Row.Visibility = include ? Visibility.Visible : Visibility.Collapsed;
                if (!include) continue;
                prior.Visibility = Visibility.Visible;
                ++shown;
            }
            submissionProgress.Text = $"全稿已看 {reviewedSubmission.Count}/{submissionReport.Pending} · 当前 {shown} 项";
            emptyQueue.Visibility = shown == 0 ? Visibility.Visible : Visibility.Collapsed;
            emptyQueue.Text = submissionReport.Pending == 0 ? "本次没有待办项。" :
                state == 1 && reviewedSubmission.Count == submissionReport.Pending ? "所有待办都已核看。修改稿件后请重新核验。" :
                "当前筛选没有匹配的待办。可清除筛选查看全部。";
            submissionScope.Text = "勾选只记录本次核看进度，不改变核验结论和导出清单。文稿或结果有变，重新核验后进度会清空。";
            if (resetScroll) submissionScroll.ScrollToTop();
        }

        private void MoveQueueFocus(int step, int from)
        {
            int count = submissionQueue.Count;
            if (from < 0) from = step < 0 ? 0 : -1;
            for (int i = 0; i < count; i++)
            {
                from = (from + step + count) % count;
                var item = submissionQueue[from];
                if (item.Row.Visibility != Visibility.Visible) continue;
                item.Mark.Focus();
                item.Row.BringIntoView();
                return;
            }
            submissionFind.Focus();
        }

        private void HandleSubmissionKey(KeyEventArgs e)
        {
            if (submissionReport == null || submissionGroup.IsDropDownOpen || submissionState.IsDropDownOpen) return;
            var keys = Keyboard.Modifiers;
            if (keys == ModifierKeys.Control && e.Key == Key.F)
            {
                if (!CheckingQueue) { SetQueueMode(true); RenderSubmission(); }
                submissionFind.Focus();
                submissionFind.SelectAll();
            }
            else if (CheckingQueue && keys == ModifierKeys.None && e.Key == Key.Escape)
            {
                if (submissionFind.Text.Length != 0) submissionFind.Clear();
                else { SetQueueMode(false); RenderSubmission(); btnSubmissionQueue.Focus(); }
            }
            else if (CheckingQueue && e.Key == Key.F8 && (keys == ModifierKeys.None || keys == ModifierKeys.Shift))
                MoveQueueFocus(keys == ModifierKeys.Shift ? -1 : 1, submissionQueue.FindIndex(r => r.Row.IsKeyboardFocusWithin));
            else return;
            e.Handled = true;
        }
    }
}
