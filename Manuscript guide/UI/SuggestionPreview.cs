using System.Windows;
using System.Windows.Controls;
using System.Windows.Documents;
using Manuscript_guide.Models;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public static class SuggestionPreview
    {
        public static readonly DependencyProperty IssueProperty = DependencyProperty.RegisterAttached(
            "Issue", typeof(IssueItem), typeof(SuggestionPreview), new PropertyMetadata(null, Render));

        public static IssueItem GetIssue(DependencyObject target) => (IssueItem)target.GetValue(IssueProperty);
        public static void SetIssue(DependencyObject target, IssueItem value) => target.SetValue(IssueProperty, value);

        private static void Render(DependencyObject target, DependencyPropertyChangedEventArgs change)
        {
            if (!(target is TextBlock label)) return;
            label.Inlines.Clear();
            if (!(change.NewValue is IssueItem issue)) return;
            foreach (var piece in SubscriptFormatter.PreviewRuns(issue))
            {
                var run = new Run(piece.Text);
                if (piece.Position != 0)
                {
                    run.BaselineAlignment = piece.Position < 0 ? BaselineAlignment.Subscript : BaselineAlignment.Superscript;
                    run.FontSize = 10;
                }
                label.Inlines.Add(run);
            }
        }
    }
}
