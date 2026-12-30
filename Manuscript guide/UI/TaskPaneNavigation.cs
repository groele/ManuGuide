using System;
using System.Collections.Generic;
using System.Linq;
using System.Windows;
using System.Windows.Automation;
using System.Windows.Controls;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private readonly Action<string, string, FrameworkElement> openModule;
        private readonly Func<bool> currentWindow;
        private readonly Dictionary<string, ModulePane> modules = new Dictionary<string, ModulePane>();
        private ModulePane lastModule;
        private bool IsCurrentWindow => !operations.IsClosed && (currentWindow == null || currentWindow());
        private bool HasVisiblePane => (IsLoaded && IsVisible) || modules.Values.Any(m => m.IsLoaded && m.IsVisible);

        internal static bool IsActiveFrame(Word.Application app, int handle, Word.Document doc)
        {
            try
            {
                var current = app.ActiveWindow;
                return current != null && current.Hwnd == handle && ReferenceEquals(current.Document, doc);
            }
            catch (System.Runtime.InteropServices.COMException) { return false; }
        }

        internal void ShowHome() => ShowPanel("overview");

        internal void DeactivateWindow()
        {
            operations.Cancel(true);
            InvalidateFormattingPreview();
        }

        internal void RefreshWindow()
        {
            if (!IsCurrentWindow) return;
            var document = GetActiveDocument();
            HandleActiveDocumentChanged(document);
            if (InTimeline) CheckTimelineSource(document?.FullName);
            if (panelRules.Visibility == Visibility.Visible) LoadTimedBackup();
            UpdateReviewControls();
        }

        private void RevealReview()
        {
            lastModule = null;
            Visibility = Visibility.Visible;
            if (IsCurrentWindow)
                openModule?.Invoke("overview", AutomationProperties.GetName(panelOverview), this);
        }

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
                case ReviewCommand.OpenStatistics: destination = "statistics"; break;
                case ReviewCommand.OpenFigures: destination = "figures"; break;
                case ReviewCommand.OpenSearch: destination = "keyword"; break;
                case ReviewCommand.OpenRepairs: destination = "repairs"; break;
                case ReviewCommand.OpenTools: destination = "rules"; break;
                default: return false;
            }
            Visibility = Visibility.Visible;
            if (IsIdle || (openModule != null && destination != "overview")) RevealPanel(destination);
            else RevealReview();
            return true;
        }

        private Grid ModulePage(string name)
        {
            switch (name)
            {
                case "format": return panelFormat;
                case "language": return panelLanguage;
                case "science": return panelScience;
                case "statistics": return panelStatistics;
                case "figures": return panelFigures;
                case "keyword": return panelKeyword;
                case "repairs": return panelRepairs;
                case "rules": return panelRules;
                default: return null;
            }
        }

        private void ShowPanel(string panelName)
        {
            if (operations.IsClosed) return;
            // Only an explicit settings command leaves the timeline. The group
            // launcher and the ribbon backup commands reopen the current view.
            if (panelName == "rules" && IsIdle)
            {
                if (ManagingBackups)
                {
                    RevealPanel(panelName);
                    ShowToast("请先完成当前备份操作或返回时间线，再打开设置。");
                    return;
                }
                CloseTimeline();
            }
            RevealPanel(panelName);
        }

        private void RevealPanel(string panelName)
        {
            if (operations.IsClosed) return;
            var module = openModule == null ? null : ModulePage(panelName);
            if (module != null)
            {
                if (!IsCurrentWindow) return;
                if (panelName == "format") EnsureFontChoices();
                // Transfer this page exactly once. It remains mounted in its own ElementHost
                // when Word hides the pane or the user opens another group.
                if (!modules.TryGetValue(panelName, out var view))
                {
                    panePages.Children.Remove(module);
                    view = new ModulePane(this, module, CancelCurrentOperation_Click);
                    modules.Add(panelName, view);
                    view.PreviewKeyDown += Pane_PreviewKeyDown;
                    WatchPane(view);
                }
                module.Visibility = Visibility.Visible;
                lastModule = view;
                openModule(panelName, AutomationProperties.GetName(module), view);
            }
            else
            {
                if (panelName == "rules" && panelRules.Visibility == Visibility.Visible) return;
                if (openModule == null && panelName != "format") InvalidateFormattingPreview();
                operationFooter.Visibility = panelName == "active" || !IsIdle ? Visibility.Visible : Visibility.Collapsed;
                foreach (Grid page in panePages.Children)
                {
                    bool selected = (string)page.Tag == panelName;
                    page.Visibility = selected ? Visibility.Visible : Visibility.Collapsed;
                    if (selected) currentFunction.Text = AutomationProperties.GetName(page);
                }
                pageHeader.Visibility = openModule != null && (panelName == "overview" || panelName == "active")
                    ? Visibility.Collapsed : Visibility.Visible;
                UpdateResultsShortcut();
                if (openModule != null) RevealReview();
            }

            if (panelName == "rules" || panelName == "overview") RefreshSettingsWarning();
            switch (panelName)
            {
                case "science":
                    RefreshScienceOptions();
                    break;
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
                    break;
                case "rules":
                    LoadTimedBackup();
                    LoadSettingsToUI();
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
