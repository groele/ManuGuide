using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Manuscript_guide.Services;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private bool OpenGroup(ReviewCommand command)
        {
            if (operations.IsClosed) return true;
            string destination;
            switch (command)
            {
                case ReviewCommand.OpenReview: destination = "overview"; break;
                case ReviewCommand.OpenManuscript: destination = "format"; break;
                case ReviewCommand.OpenLanguage: destination = "language"; break;
                case ReviewCommand.OpenScience: destination = "science"; break;
                case ReviewCommand.OpenSearch: destination = "keyword"; break;
                case ReviewCommand.OpenRepairs: destination = "repairs"; break;
                case ReviewCommand.OpenTools: destination = "rules"; break;
                default: return false;
            }
            Visibility = Visibility.Visible;
            if (IsIdle) ShowPanel(destination);
            return true;
        }

        private void ShowPanel(string panelName)
        {
            if (operations.IsClosed) return;
            if (panelName == "rules" && panelRules.Visibility == Visibility.Visible) return;
            if (panelName == "rules" || panelName == "overview") RefreshSettingsWarning();
            if (panelName != "format") InvalidateFormattingPreview();
            operationFooter.Visibility = panelName == "active" || !IsIdle ? Visibility.Visible : Visibility.Collapsed;
            foreach (Grid page in panePages.Children)
            {
                bool selected = (string)page.Tag == panelName;
                page.Visibility = selected ? Visibility.Visible : Visibility.Collapsed;
                if (selected) currentFunction.Text = AutomationProperties.GetName(page);
            }
            UpdateResultsShortcut();

            switch (panelName)
            {
                case "repairs":
                    RefreshRepairPage();
                    break;
                case "journal":
                    if (!ReferenceEquals(journalPicker.ItemsSource, SettingsManager.Current.JournalStandards))
                        RefreshJournalPage();
                    break;
                case "overview":
                    txtTitleText.Text = "论文校对";
                    break;
                case "keyword":
                    RefreshKeywordColor();
                    txtTitleText.Text = "关键词标记";
                    break;
                case "rules":
                    LoadSettingsToUI();
                    txtTitleText.Text = "高级设置";
                    break;
            }
        }

        private void UpdateResultsShortcut()
        {
            btnQuickResults.Content = displayedReview == null ? "返回首页" : "返回结果";
            btnQuickResults.Visibility = panelActiveScan.Visibility != Visibility.Visible && panelOverview.Visibility != Visibility.Visible
                ? Visibility.Visible : Visibility.Collapsed;
            btnQuickResults.IsEnabled = IsIdle;
        }
    }
}
