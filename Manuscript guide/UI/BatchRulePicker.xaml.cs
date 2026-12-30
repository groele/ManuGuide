using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using Manuscript_guide.Models;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class BatchRulePicker : UserControl
    {
        private sealed class Choice
        {
            public string Id { get; set; }
            public string Label { get; set; }
            public string Original { get; set; }
            public string Suggestion { get; set; }
            public string Description { get; set; }
            public int Count { get; set; }
            public bool Selected { get; set; }
        }

        private List<Choice> choices = new List<Choice>();
        private ReviewPlan review;
        public event RoutedEventHandler ApplyRequested;

        public BatchRulePicker()
        {
            InitializeComponent();
        }

        internal void Display(ReviewPlan plan, string title)
        {
            if (plan != null)
                backupSummary.Text = SettingsManager.IsRuleEnabled("global", "auto_backup_before_bulk_fix")
                    ? "自动备份已开启，本地改动会先保存。" : "自动备份已关闭。";
            if (ReferenceEquals(review, plan)) return;
            review = plan;
            Visibility = plan == null ? Visibility.Collapsed : Visibility.Visible;
            if (plan == null)
            {
                applyRules.IsEnabled = false;
                scopeSummary.Text = skipDetails.Text = "";
                choices.Clear();
                rules.ItemsSource = null;
                return;
            }

            string scope = plan.Scope == null ? "全文" : "仅选区";
            scopeSummary.Text = (title == "全文校对" || title == "选区校对" ? title : title + " · " + scope) +
                (plan.Filtered ? " · 当前筛选" : "") + $" · 可修复 {plan.Changes.Count} 处";
            if (plan.Query.Length > 0) scopeSummary.Text += $" · 搜索「{plan.Query}」";
            int fixedCount = plan.Visible.Count - plan.Changes.Count - plan.ManualCount;
            var summary = new List<string>();
            if (plan.ManualCount > 0) summary.Add($"{plan.ManualCount} 处需确认");
            if (plan.ConflictCount > 0) summary.Add($"其中 {plan.ConflictCount} 处重叠");
            if (fixedCount > 0) summary.Add($"已修复 {fixedCount} 处");
            skipSummary.Text = string.Join("，", summary);
            skipNote.Visibility = summary.Count == 0 ? Visibility.Collapsed : Visibility.Visible;
            var skipped = plan.Visible.Where(item => !item.IsFixed && !item.CanAutoFix && !plan.Conflicts.Contains(item))
                .GroupBy(item => item.AutoFixReason ?? "需逐条核对。")
                .OrderByDescending(group => group.Count())
                .Select(group => $"{group.Count()} 处 · {group.Key}");
            skipDetails.Text = string.Join(Environment.NewLine, skipped);
            if (plan.ConflictCount > 0)
                skipDetails.Text = $"{plan.ConflictCount} 处 · 与其他建议重叠，请逐条核对。" +
                    (skipDetails.Text.Length == 0 ? "" : Environment.NewLine + skipDetails.Text);
            skipReasons.IsExpanded = false;
            skipReasons.Visibility = skipDetails.Text.Length > 0 ? Visibility.Visible : Visibility.Collapsed;
            choices = plan.Changes.GroupBy(item => item.RuleId, StringComparer.Ordinal)
                .OrderByDescending(group => group.Count()).ThenBy(group => group.Key, StringComparer.Ordinal)
                .Select(group =>
                {
                    var first = group.Last();
                    return new Choice
                    {
                        Id = group.Key,
                        Label = first.RuleTitle ?? group.Key ?? first.Subtype,
                        Original = first.ShowSpacing(first.OriginalText, false),
                        Suggestion = FormatSuggestion(first),
                        Description = DiagnosticRuleRegistry.FindByKey(group.Key)?.Description ?? first.MatchReason ?? group.Key,
                        Count = group.Count(),
                        Selected = true
                    };
                }).ToList();
            rules.ItemsSource = choices;
            UpdateSelection();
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
            UpdateSelection();
        }

        private void Choice_Click(object sender, RoutedEventArgs e) => UpdateSelection();

        private void UpdateSelection()
        {
            int count = choices.Where(choice => choice.Selected).Sum(choice => choice.Count);
            int selected = choices.Count(choice => choice.Selected);
            selectionSummary.Text = $"已选 {selected} / {choices.Count} 条规则";
            allRules.IsEnabled = selected < choices.Count;
            clearRules.IsEnabled = selected > 0;
            applyRules.Content = $"修复所选规则（{count} 处）";
            applyRules.IsEnabled = count > 0;
        }

        internal HashSet<string> SelectedRules(ReviewPlan current)
        {
            if (current == null || !ReferenceEquals(current, review)) return new HashSet<string>();
            return new HashSet<string>(choices.Where(choice => choice.Selected).Select(choice => choice.Id), StringComparer.Ordinal);
        }

        private void Apply_Click(object sender, RoutedEventArgs e) => ApplyRequested?.Invoke(this, e);
    }
}
