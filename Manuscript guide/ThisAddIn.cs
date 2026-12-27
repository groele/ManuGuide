using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Xml.Linq;
using System.Diagnostics;
using Word = Microsoft.Office.Interop.Word;
using Office = Microsoft.Office.Core;
using Microsoft.Office.Tools.Word;

namespace Manuscript_guide
{
    public partial class ThisAddIn
    {
        private bool stopped;
        private UI.TaskPaneHost taskPaneHost;
        private Microsoft.Office.Tools.CustomTaskPane taskPane;

        public Microsoft.Office.Tools.CustomTaskPane CustomPane
        {
            get { return taskPane; }
        }

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            try
            {
                // .NET Framework uses an infinite regex timeout by default.
                // Bound every scanner regex so one pathological near-match
                // cannot monopolize Word indefinitely.
                AppDomain.CurrentDomain.SetData(
                    "REGEX_DEFAULT_MATCH_TIMEOUT",
                    TimeSpan.FromSeconds(2));

                taskPaneHost = new UI.TaskPaneHost();
                taskPane = this.CustomTaskPanes.Add(taskPaneHost,
                    "ManuCheck · 论文校对  " + UI.TaskPaneWPFControl.RunningVersion);
                taskPane.Width = 376;
                taskPane.Visible = Services.SettingsManager.Current.OpenPaneOnStartup;

                // Keep taskpane visible when scans or settings are requested
                Services.EventBus.ScanTriggered += ShowTaskPaneForScan;
                Services.EventBus.FullScanRequested += ShowTaskPaneForSettings;
                Services.EventBus.FullFixRequested += ShowTaskPaneForSettings;
                Services.EventBus.ReviewRequested += ShowTaskPaneForReview;
                Services.EventBus.OpenSettingsRequested += ShowTaskPaneForSettings;
                Application.WindowActivate += Application_WindowActivate;
                Application.DocumentBeforeClose += Application_DocumentBeforeClose;
            }
            catch (Exception ex)
            {
                ThisAddIn_Shutdown(this, EventArgs.Empty);
                Debug.WriteLine("Manuscript Guide task pane initialization failed: " + ex);
            }
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            if (stopped) return;
            stopped = true;
            Services.HostCleanup.Run(
                () => Services.EventBus.ScanTriggered -= ShowTaskPaneForScan,
                () => Services.EventBus.FullScanRequested -= ShowTaskPaneForSettings,
                () => Services.EventBus.FullFixRequested -= ShowTaskPaneForSettings,
                () => Services.EventBus.ReviewRequested -= ShowTaskPaneForReview,
                () => Services.EventBus.OpenSettingsRequested -= ShowTaskPaneForSettings,
                () => Application.WindowActivate -= Application_WindowActivate,
                () => Application.DocumentBeforeClose -= Application_DocumentBeforeClose,
                () => taskPaneHost?.WpfControl?.Shutdown(),
                Services.DocumentStateManager.InvalidateAll,
                Services.ProtectedRangeService.InvalidateCache,
                Services.CorrectionTracker.Instance.ClearAll);
            taskPane = null;
            taskPaneHost = null;
        }

        private void ShowTaskPaneForReview(Services.ReviewCommand command)
        {
            if (command != Services.ReviewCommand.Backups && command != Services.ReviewCommand.Cancel)
                ShowTaskPaneForSettings();
        }

        private void ShowTaskPaneForScan(string module)
        {
            if (taskPane != null)
            {
                taskPane.Visible = true;
            }
        }

        private void ShowTaskPaneForSettings()
        {
            if (taskPane != null)
            {
                taskPane.Visible = true;
            }
        }

        private void Application_WindowActivate(Word.Document doc, Word.Window window)
        {
            taskPaneHost?.WpfControl?.HandleActiveDocumentChanged(doc);
        }

        private void Application_DocumentBeforeClose(Word.Document doc, ref bool cancel)
        {
            taskPaneHost?.WpfControl?.HandleDocumentClosing(doc);
        }

        #region VSTO 生成的代码

        /// <summary>
        /// 设计器支持所需的方法 - 不要修改
        /// 使用代码编辑器修改此方法的内容。
        /// </summary>
        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
