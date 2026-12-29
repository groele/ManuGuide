using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Interop;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    // The fields edit an isolated copy. The journal source is changed only after validation.
    internal sealed class SubmissionPolicyForm : StackPanel
    {
        private readonly Dictionary<string, TextBox> limits = new Dictionary<string, TextBox>();
        private readonly Dictionary<string, CheckBox> required = new Dictionary<string, CheckBox>();
        internal readonly SubmissionPlanEditor Plan;
        private readonly CheckBox excludeMethods, includeCaptions;
        private readonly string original;
        private readonly SubmissionPolicy policy;
        private readonly TextBlock warning;

        internal SubmissionPolicyForm(string source)
        {
            VersionAppearance.Apply(this);
            original = source;
            JournalScriptCompiler.CompilePlan(source, false, out policy);
            Margin = new Thickness(18, 12, 18, 14);
            TextBlock Label(string caption, bool heading = false)
            {
                var label = new TextBlock { Text = caption, TextWrapping = TextWrapping.Wrap,
                    Margin = new Thickness(0, heading ? 10 : 2, 0, 6),
                    FontWeight = heading ? FontWeights.SemiBold : FontWeights.Normal };
                Children.Add(label);
                return label;
            }
            void Limit(string key, string caption, int value)
            {
                var panel = new DockPanel { Margin = new Thickness(0, 3, 0, 3) };
                var field = new TextBox { Width = 82, Padding = new Thickness(6, 4, 4, 4),
                    VerticalContentAlignment = VerticalAlignment.Center,
                    Text = value > 0 ? value.ToString(CultureInfo.InvariantCulture) : "" };
                AutomationProperties.SetName(field, caption);
                DockPanel.SetDock(field, Dock.Right);
                panel.Children.Add(field);
                panel.Children.Add(new TextBlock { Text = caption, TextWrapping = TextWrapping.Wrap,
                    VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 0, 8, 0) });
                limits.Add(key, field);
                Children.Add(panel);
            }
            Plan = new SubmissionPlanEditor(policy);
            Children.Add(Plan);
            Label("摘要与关键词", true);
            Label("留空表示不设限。摘要长度按可识别文字估算。");
            Limit("abstract_words", "英文摘要最多（词）", policy.AbstractWords);
            Limit("abstract_han", "中文摘要最多（汉字）", policy.AbstractHan);
            Limit("keywords_min", "关键词最少（个）", policy.KeywordsMin);
            Limit("keywords_max", "关键词最多（个）", policy.KeywordsMax);
            Label("正文篇幅", true);
            Label("默认从引言后计至文后标题前。行内图注、表格文字和小标题随所在章节统计。");
            Limit("body_words", "英文正文最多（词）", policy.BodyWords);
            Limit("body_han", "中文正文最多（汉字）", policy.BodyHan);
            CheckBox Scope(string caption, bool enabled)
            {
                var option = new CheckBox { IsChecked = enabled, Margin = new Thickness(0, 6, 0, 3),
                    VerticalContentAlignment = VerticalAlignment.Center,
                    Content = new TextBlock { Text = caption, TextWrapping = TextWrapping.Wrap } };
                AutomationProperties.SetName(option, caption);
                Children.Add(option);
                return option;
            }
            excludeMethods = Scope("排除独立方法章节（含标题）", policy.ExcludeMethods);
            includeCaptions = Scope("计入独立图注和表注（不含总标题）", policy.IncludeCaptions);
            Label("勾选后即使没有上限也会统计。无法确认独立章节时会提示复核。");
            Label("需要在稿件中核对的声明", true);
            var grid = new System.Windows.Controls.Primitives.UniformGrid { Columns = 2 };
            void Require(string key, string name, bool value)
            {
                var option = new CheckBox { IsChecked = value, Content = name, Margin = new Thickness(0, 5, 0, 5),
                    VerticalContentAlignment = VerticalAlignment.Center };
                grid.Children.Add(option);
                required.Add(key, option);
            }
            Require("data", "数据可用性", policy.RequireData);
            Require("interests", "利益冲突", policy.RequireInterests);
            Require("contributions", "作者贡献", policy.RequireContributions);
            Require("funding", "资助信息", policy.RequireFunding);
            Children.Add(grid);
            Label("写入后请启用并保存脚本。修改源文会取消脚本修复授权。");
            warning = Label("");
            warning.Visibility = Visibility.Collapsed;
            warning.SetResourceReference(TextBlock.ForegroundProperty, "PanePriority");
            AutomationProperties.SetLiveSetting(warning, AutomationLiveSetting.Polite);
        }

        internal string EditedSource()
        {
            var next = new SubmissionPolicy();
            foreach (var pair in limits)
            {
                string raw = pair.Value.Text.Trim();
                if (raw.Length == 0) continue;
                try { next.Add("limit", pair.Key, raw, 0); }
                catch (InvalidDataException ex)
                {
                    pair.Value.Focus();
                    pair.Value.SelectAll();
                    throw new InvalidDataException(AutomationProperties.GetName(pair.Value) + " · " + ex.Message);
                }
            }
            if (excludeMethods.IsChecked == true) next.Add("scope", "exclude_methods", null, 0);
            if (includeCaptions.IsChecked == true) next.Add("scope", "include_captions", null, 0);
            foreach (var pair in required)
                if (pair.Value.IsChecked == true) next.Add("require", pair.Key, null, 0);
            Plan.ApplyTo(next);
            return policy.Rewrite(original, next);
        }

        internal string ShowEditor(DependencyObject owner) =>
            JournalEditorWindow.Show(owner, "期刊投稿要求", 440, 710, this, Plan.Study, warning, EditedSource);
    }

    internal static class JournalEditorWindow
    {
        internal static string Show(DependencyObject owner, string title, double width, double height,
            StackPanel form, Control initial, TextBlock warning, Func<string> editedSource)
        {
            var window = new Window
            {
                Title = title, Width = width, MinWidth = 318, Height = height, MinHeight = 320,
                MaxHeight = Math.Max(320, SystemParameters.WorkArea.Height - 30),
                ShowInTaskbar = false, WindowStartupLocation = WindowStartupLocation.CenterOwner,
                FontFamily = new FontFamily("Segoe UI, Microsoft YaHei UI"), FontSize = 13,
                Background = SystemColors.WindowBrush, Foreground = SystemColors.WindowTextBrush,
                UseLayoutRounding = true
            };
            var host = PresentationSource.FromDependencyObject(owner) as HwndSource;
            if (host != null) new WindowInteropHelper(window).Owner = host.Handle;
            var layout = new DockPanel();
            var actions = new StackPanel { Orientation = Orientation.Horizontal, HorizontalAlignment = HorizontalAlignment.Right,
                Margin = new Thickness(12, 8, 18, 14) };
            var save = new Button { Content = "写入脚本", IsDefault = true, MinWidth = 90, Padding = new Thickness(10, 5, 10, 5) };
            var cancel = new Button { Content = "取消", IsCancel = true, MinWidth = 72, Margin = new Thickness(8, 0, 0, 0) };
            VersionAppearance.Surface(window);
            VersionAppearance.Apply(layout, save);
            string edited = null;
            save.Click += (sender, args) =>
            {
                try { edited = editedSource(); window.DialogResult = true; }
                catch (InvalidDataException ex)
                {
                    warning.Text = ex.Message;
                    warning.Visibility = Visibility.Visible;
                    warning.BringIntoView();
                }
            };
            actions.Children.Add(save);
            actions.Children.Add(cancel);
            DockPanel.SetDock(actions, Dock.Bottom);
            layout.Children.Add(actions);
            layout.Children.Add(new ScrollViewer { Content = form, VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
                HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled });
            window.Content = layout;
            window.ContentRendered += (sender, args) => initial.Focus();
            return window.ShowDialog() == true ? edited : null;
        }
    }

    public partial class TaskPaneWPFControl
    {
        private async void JournalAudit_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || !IsPickedActive) return;
            if (HasScriptDraft) { ShowToast("请先保存脚本，再按最新投稿要求核验。"); return; }
            await RunSubmissionAsync();
        }

        private void EditSubmissionPolicy_Click(object sender, RoutedEventArgs e)
        {
            if (!IsIdle || displayedJournal == null) return;
            try
            {
                string source = journalScriptSource.Text;
                var journal = displayedJournal;
                var edited = ReferenceEquals(sender, btnManuscriptProfile)
                    ? new ManuscriptProfileForm(source).ShowEditor(this)
                    : new SubmissionPolicyForm(source).ShowEditor(this);
                if (edited == null || edited == source || operations.IsClosed) return;
                if (!ReferenceEquals(journal, displayedJournal) || source != journalScriptSource.Text)
                {
                    ShowToast("当前期刊或脚本已切换，请重新编辑投稿要求。");
                    return;
                }
                journalScriptSource.SelectAll();
                journalScriptSource.SelectedText = edited;
                journalScriptSource.CaretIndex = edited.Length;
                if (!string.IsNullOrWhiteSpace(edited)) PreviewScript();
                ShowToast("已更新脚本草稿，保存后生效。");
            }
            catch (InvalidDataException error) { ShowScriptError(error); }
            catch (Exception) { ShowToast("无法打开投稿要求，请检查当前期刊和脚本。"); }
        }
    }
}
