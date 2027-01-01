using System;
using System.Collections.Generic;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using System.Windows.Input;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    internal sealed class ManuscriptComparisonDialog : Window
    {
        internal ManuscriptComparisonDialog(ManuscriptComparison comparison, string left, string right,
            RestoreParagraphAction restoreParagraph = null)
        {
            VersionAppearance.Surface(this);
            Title = "并排比较稿件";
            WindowStartupLocation = WindowStartupLocation.CenterOwner;
            ShowInTaskbar = false;
            MinWidth = Math.Min(640, SystemParameters.WorkArea.Width);
            MinHeight = Math.Min(390, SystemParameters.WorkArea.Height);
            Width = Math.Min(1100, SystemParameters.WorkArea.Width * .94);
            Height = Math.Min(760, SystemParameters.WorkArea.Height * .90);
            var view = new ComparisonView(comparison, left, right, restoreParagraph: restoreParagraph);
            var layout = comparison.Layout;
            var tabs = new TabControl { Background = ComparisonView.Paper, BorderThickness = new Thickness(0) };
            void Changes(string label, List<ComparisonRow> rows)
            {
                if (rows.Count == 0) return;
                tabs.Items.Add(new TabItem
                {
                    Header = $"{label} ({rows.Count})",
                    Content = new ComparisonView(new ManuscriptComparison(label, rows), left, right, label)
                });
            }
            if (layout.Formats.Count != 0 || layout.Pictures.Count != 0)
            {
                tabs.ItemContainerStyle = VersionAppearance.ComparisonTabs();
                tabs.Items.Add(new TabItem { Header = $"正文 ({comparison.Changes.Count})", Content = view });
                Changes("格式", layout.Formats);
                Changes("图片", layout.Pictures);
                tabs.SelectedIndex = comparison.Changes.Count == 0 ? 1 : 0;
                Content = tabs;
            }
            else Content = view;
            PreviewKeyDown += (s, e) =>
            {
                if (e.Key != Key.Escape) return;
                e.Handled = true;
                var active = (tabs.SelectedItem as TabItem)?.Content as ComparisonView ?? view;
                if (!active.CloseFind()) Close();
            };
        }
    }
}
