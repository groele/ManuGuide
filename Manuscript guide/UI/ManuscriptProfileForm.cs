using System;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using System.Windows.Media;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    // This editor and the limits editor own disjoint sets of script statements.
    internal sealed class ManuscriptProfileForm : StackPanel
    {
        private readonly string original;
        private readonly SubmissionPolicy policy;
        private readonly TextBlock warning;
        internal readonly TextBox Headings;
        internal readonly CheckBox Ordered, Configured;
        internal readonly ComboBox Citations;

        internal ManuscriptProfileForm(string source)
        {
            VersionAppearance.Apply(this);
            original = source;
            JournalScriptCompiler.CompilePlan(source, false, out policy);
            Margin = new Thickness(18, 10, 18, 12);
            TextBlock Label(string text, bool heading = false)
            {
                var label = new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap,
                    Margin = new Thickness(0, heading ? 10 : 3, 0, 5),
                    FontWeight = heading ? FontWeights.SemiBold : FontWeights.Normal };
                Children.Add(label);
                return label;
            }
            CheckBox Option(string text, bool selected)
            {
                var box = new CheckBox { Content = new TextBlock { Text = text, TextWrapping = TextWrapping.Wrap },
                    IsChecked = selected, VerticalContentAlignment = VerticalAlignment.Center, Margin = new Thickness(0, 5, 0, 4) };
                AutomationProperties.SetName(box, text);
                Children.Add(box);
                return box;
            }

            Label("必需章节", true);
            Label("每行一个章节，同一行用 | 分隔可接受的标题。最多 24 行，留空可关闭章节检查。");
            Headings = new TextBox { AcceptsReturn = true, TextWrapping = TextWrapping.Wrap,
                VerticalScrollBarVisibility = ScrollBarVisibility.Auto, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled,
                Height = 146, Padding = new Thickness(6, 4, 6, 4), VerticalContentAlignment = VerticalAlignment.Top,
                Text = string.Join("\r\n", policy.Sections.Select(section => string.Join(" | ", section.Aliases))) };
            AutomationProperties.SetName(Headings, "章节名与别名，每行一项，竖线分隔");
            Children.Add(Headings);
            Label("例如  方法 | Methods | Materials and methods");
            Ordered = Option("按上面的顺序核对章节", policy.OrderedSections);
            Label("正文引文与参考文献", true);
            Citations = new ComboBox
            {
                ItemsSource = new[] { "沿用默认 · 编号制", "编号制 · 方括号", "作者年份制 · 姓氏与年份", "人工核对 · 不自动比对" },
                SelectedIndex = policy.Entries.Any(e => e.Key == "citations") ? 1 + (int)policy.Citations : 0,
                MinHeight = 28, Padding = new Thickness(5, 4, 4, 4), VerticalContentAlignment = VerticalAlignment.Center
            };
            AutomationProperties.SetName(Citations, "引文核对方式");
            Children.Add(Citations);
            Label("摘要、关键词与声明", true);
            Configured = Option("仅对已设置要求的缺失项提醒", policy.ConfiguredOnly);
            Label("已有内容仍会检查。限额和必需声明在“投稿要求”中设置。");
            warning = Label("");
            warning.SetResourceReference(TextBlock.ForegroundProperty, "PanePriority");
            warning.Visibility = Visibility.Collapsed;
            AutomationProperties.SetLiveSetting(warning, AutomationLiveSetting.Polite);
        }

        internal string EditedSource()
        {
            var result = new SubmissionPolicy();
            if (Headings.Text.Length > JournalScriptCompiler.MaxSourceLength)
                throw new InvalidDataException("章节设置过长，请精简后重试。");
            var lines = Headings.Text.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.None);
            for (int i = 0; i < lines.Length; ++i)
            {
                if (string.IsNullOrWhiteSpace(lines[i])) continue;
                string[] values = lines[i].Split('|').Select(v => v.Trim()).ToArray();
                try { result.AddSection(values[0], values.Skip(1).ToArray(), i + 1); }
                catch (InvalidDataException ex)
                {
                    Headings.Focus();
                    string input = Headings.Text;
                    int offset = 0;
                    for (int j = 0; j < i; j++)
                    {
                        offset += lines[j].Length;
                        if (offset < input.Length && input[offset] == '\r') offset++;
                        if (offset < input.Length && input[offset] == '\n') offset++;
                    }
                    Headings.Select(offset, lines[i].Length);
                    throw new InvalidDataException($"章节第 {i + 1} 行 · " + ex.Message);
                }
            }
            if (Ordered.IsChecked == true)
            {
                if (result.Sections.Count < 2)
                    throw new InvalidDataException("至少输入两个章节，或关闭顺序核对。");
                result.AddOrder(0);
            }
            if (Configured.IsChecked == true) result.AddConfiguredOnly(0);
            if (Citations.SelectedIndex > 0)
                result.AddCitations(new[] { "numbered", "author_year", "manual" }[Citations.SelectedIndex - 1], 0);
            return policy.Rewrite(original, result, profile: true);
        }

        internal string ShowEditor(DependencyObject owner) =>
            JournalEditorWindow.Show(owner, "章节与引文", 454, 574, this, Headings, warning, EditedSource);
    }
}
