using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    // A detached plan edited in the same transaction as the existing limits.
    internal sealed class SubmissionPlanEditor : StackPanel
    {
        internal readonly Dictionary<string, ComboBox> Choices = new Dictionary<string, ComboBox>();
        internal readonly Dictionary<string, (TextBox Min, TextBox Max)> Bounds =
            new Dictionary<string, (TextBox Min, TextBox Max)>();
        internal readonly Expander Study, Materials;

        internal SubmissionPlanEditor(SubmissionPolicy policy)
        {
            VersionAppearance.Apply(this);
            var study = new StackPanel();
            var files = new StackPanel();
            Study = Section("文章类型与条件声明", study, policy.HasStudy);
            Materials = Section("交稿材料与份数", files, policy.FileRules.Count > 0);
            Children.Add(Study);
            Children.Add(Materials);

            void Select(string key, string caption, IReadOnlyDictionary<string, string> options, string value)
            {
                var items = new List<KeyValuePair<string, string>> { new KeyValuePair<string, string>("", "不设置") };
                foreach (var pair in options) items.Add(pair);
                var field = new ComboBox { ItemsSource = items, DisplayMemberPath = "Value", SelectedValuePath = "Key",
                    SelectedValue = value ?? "", MinHeight = 28, Width = 134, VerticalContentAlignment = VerticalAlignment.Center };
                AutomationProperties.SetName(field, caption);
                var row = new DockPanel { Margin = new Thickness(0, 3, 0, 3) };
                DockPanel.SetDock(field, Dock.Right);
                row.Children.Add(field);
                row.Children.Add(Label(caption));
                study.Children.Add(row);
                Choices.Add(key, field);
            }
            study.Children.Add(Label("以下选择随期刊方案保存和分享。不同研究请分别建方案。尚不确定时选「待确认」。"));
            Select("article", "文章类型", SubmissionPolicy.Articles, policy.ArticleType);
            foreach (var item in SubmissionPolicy.StudyLabels)
            {
                policy.StudyFactors.TryGetValue(item.Key, out var state);
                Select(item.Key, item.Value, SubmissionPolicy.Applicability, state);
            }
            var note = Label("");
            void UpdateHint()
            {
                string article = Choices["article"].SelectedValue as string;
                note.Text = article == "clinical_trial" ? "临床试验会核对注册信息。请另行确认人体研究条件。" :
                    article == "case_report" ? "病例报告会核对发表同意。请另行确认研究伦理要求。" :
                    "「不设置」不添加条件。勾选的必需声明仍会核对。";
            }
            Choices["article"].SelectionChanged += (sender, args) => UpdateHint();
            UpdateHint();
            study.Children.Add(note);

            files.Children.Add(Label("主稿固定 1 份。两格留空表示不限制，最少填 0 表示可选，两格都填 0 表示不接收。"));
            Grid Row(string title)
            {
                var row = new Grid { Margin = new Thickness(0, 3, 0, 3) };
                row.ColumnDefinitions.Add(new ColumnDefinition());
                row.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(62) });
                row.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(62) });
                row.Children.Add(Label(title));
                files.Children.Add(row);
                return row;
            }
            var header = Row("附件");
            foreach (int index in new[] { 1, 2 })
            {
                var label = Label(index == 1 ? "最少" : "最多");
                label.HorizontalAlignment = HorizontalAlignment.Center;
                Grid.SetColumn(label, index);
                header.Children.Add(label);
            }
            void Bound(PackageRole role, string key, string caption)
            {
                var row = Row(caption);
                bool set = policy.FileRules.TryGetValue(role, out var range);
                TextBox Field(int index, int value)
                {
                    var box = new TextBox { Text = set ? value.ToString(CultureInfo.InvariantCulture) : "",
                        MinHeight = 28, Margin = new Thickness(3, 0, 3, 0), TextAlignment = TextAlignment.Center,
                        VerticalContentAlignment = VerticalAlignment.Center };
                    AutomationProperties.SetName(box, caption + (index == 1 ? "最少份数" : "最多份数"));
                    Grid.SetColumn(box, index);
                    row.Children.Add(box);
                    return box;
                }
                Bounds.Add(key, (Field(1, range.Min), Field(2, range.Max)));
            }
            Bound(PackageRole.Captions, "captions", "独立图注");
            Bound(PackageRole.Supplement, "supplement", "补充材料");
            Bound(PackageRole.Response, "response", "回复信");
            files.Children.Add(Label("在「多文件核对」中检查这些要求。每次最多 " + PackageAudit.MaxFiles + " 份文件，含主稿。"));
        }

        private static TextBlock Label(string text)
        {
            var label = new TextBlock
            {
                Text = text, TextWrapping = TextWrapping.Wrap, VerticalAlignment = VerticalAlignment.Center,
                Margin = new Thickness(0, 3, 0, 3), FontWeight = FontWeights.Normal
            };
            // The system Expander sets its own text brush, even inside a dark Office pane.
            label.SetResourceReference(TextBlock.ForegroundProperty, "PaneText");
            return label;
        }

        private static Expander Section(string title, StackPanel content, bool open)
        {
            content.Margin = new Thickness(3, 6, 3, 8);
            var header = Label(title);
            header.FontWeight = FontWeights.SemiBold;
            var expander = new Expander { Header = header,
                IsExpanded = open, Content = content, HorizontalContentAlignment = HorizontalAlignment.Stretch,
                Margin = new Thickness(0, 4, 0, 5) };
            expander.SetResourceReference(Control.ForegroundProperty, "PaneText");
            AutomationProperties.SetName(expander, title);
            return expander;
        }

        internal void ApplyTo(SubmissionPolicy next)
        {
            foreach (var item in Choices)
            {
                var value = item.Value.SelectedValue as string;
                if (value == null) throw new InvalidDataException("请确认文章类型和研究条件。");
                if (value.Length == 0) continue;
                if (item.Key == "article") next.AddArticle(value, 0);
                else next.AddStudy(item.Key, value, 0);
            }
            foreach (var item in Bounds)
            {
                var min = item.Value.Min;
                var max = item.Value.Max;
                if (string.IsNullOrWhiteSpace(min.Text) && string.IsNullOrWhiteSpace(max.Text)) continue;
                try { next.AddFile(item.Key, min.Text.Trim(), max.Text.Trim(), 0); }
                catch (InvalidDataException e)
                {
                    Materials.IsExpanded = true;
                    var field = string.IsNullOrWhiteSpace(max.Text) ? max : min;
                    field.Focus();
                    field.SelectAll();
                    throw new InvalidDataException(AutomationProperties.GetName(field) + " · " + e.Message);
                }
            }
        }
    }
}
