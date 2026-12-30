using Microsoft.Office.Tools.Ribbon;
using Manuscript_guide.Services;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Threading;

namespace Manuscript_guide
{
    public partial class Ribbon1
    {
        private readonly Dictionary<(string, int), Bitmap> ribbonImages = new Dictionary<(string, int), Bitmap>();
        private int ribbonDpi;
        private Dispatcher ribbonDispatcher;

        // Office renders the standard corner glyph and owns its focus,
        // hit area, theme and scaling. A launcher belongs to exactly one group.
        private void ConfigurePaneLauncher(RibbonGroup group, string keyTip, ReviewCommand destination)
        {
            var launcher = Factory.CreateRibbonDialogLauncher();
            launcher.KeyTip = keyTip;
            launcher.ScreenTip = "打开“" + group.Label + "”面板";
            launcher.SuperTip = destination == ReviewCommand.OpenRepairs
                ? "选择要批量修复的规则，预览改动，或整理选区空格。"
                : "在侧栏查看本组工具。任务运行时显示当前进度。";
            launcher.Visible = true;
            launcher.Enabled = true;
            group.DialogLauncher = launcher;
            group.DialogLauncherClick += (sender, args) => RevealPane_Click(destination);
        }

        private static void RevealPane_Click(ReviewCommand destination) => EventBus.TriggerReview(destination);

        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {
            if (ribbonDispatcher == null)
            {
                ribbonDispatcher = Dispatcher.CurrentDispatcher;
                EventBus.ReviewStateChanged += OnReviewStateChanged;
            }
            OnReviewStateChanged(EventBus.CurrentReviewState);
        }

        [DllImport("user32.dll")]
        private static extern IntPtr GetActiveWindow();

        [DllImport("user32.dll")]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        // Designer resources are the 96-DPI fallback. Resolve the active Office
        // window on its UI thread, including when review state switches frames.
        private void RefreshRibbonImages()
        {
            int dpi;
            try { dpi = (int)GetDpiForWindow(GetActiveWindow()); }
            catch (EntryPointNotFoundException) { dpi = 96; }
            if (dpi == 0) dpi = ribbonDpi == 0 ? 96 : ribbonDpi;
            if (ribbonDpi == dpi) return;
            bool useEmbedded = ribbonDpi == 0 && dpi == 96;
            ribbonDpi = dpi;
            foreach (RibbonGroup group in ManuCheck.Groups)
            foreach (RibbonControl control in group.Items)
            {
                try
                {
                    var button = control as RibbonButton;
                    var toggle = control as RibbonToggleButton;
                    if (button == null && toggle == null) continue;
                    if (!string.IsNullOrEmpty(button != null ? button.OfficeImageId : toggle.OfficeImageId)) continue;
                    if (useEmbedded && (button != null ? button.Image : toggle.Image) != null) continue;
                    bool large = (button != null ? button.ControlSize : toggle.ControlSize) ==
                        Microsoft.Office.Core.RibbonControlSize.RibbonControlSizeLarge;
                    int size = UI.RibbonIcons.PixelSize(large, dpi);
                    var key = (control.Name, size);
                    if (!ribbonImages.TryGetValue(key, out var image))
                    {
                        image = UI.RibbonIcons.Create(control.Name, size);
                        ribbonImages.Add(key, image);
                    }
                    if (button != null) button.Image = image;
                    else toggle.Image = image;
                }
                catch (Exception error)
                {
                    // Keep the designer image if Office rejects a replacement.
                    System.Diagnostics.Debug.WriteLine("Ribbon image " + control.Name + " " + error.Message);
                }
            }
        }

        private void Ribbon1_Close(object sender, EventArgs e)
        {
            ReleaseRibbonResources();
        }

        private void ReleaseRibbonResources()
        {
            if (ribbonDispatcher == null) return;
            EventBus.ReviewStateChanged -= OnReviewStateChanged;
            ribbonDispatcher = null;
            // Office can request the bitmaps repeatedly while the ribbon is open.
            ribbonDpi = 0;
            foreach (Bitmap image in ribbonImages.Values) image.Dispose();
            ribbonImages.Clear();
        }

        private void OnReviewStateChanged(ReviewState state)
        {
            var owner = ribbonDispatcher;
            if (owner == null || owner.HasShutdownStarted) return;
            if (!owner.CheckAccess())
            {
                // Do not apply a stale queued event after a document/window switch.
                owner.BeginInvoke(new Action(() =>
                {
                    if (ReferenceEquals(owner, ribbonDispatcher))
                        OnReviewStateChanged(EventBus.CurrentReviewState);
                }));
                return;
            }

            RefreshRibbonImages();
            state = state ?? new ReviewState();
            bool available = !state.Busy;
            SetEnabled(btnReview, true);
            SetEnabled(btnCancel, state.Busy);
            SetEnabled(btnDetectAll, available);
            SetEnabled(btnRescan, available && state.CanRescan);
            SetEnabled(btnExport, available && state.CanExport);
            SetEnabled(btnFormatting, available);
            SetEnabled(btnCleanup, available);
            SetEnabled(btnConsistency, available);
            SetEnabled(btnPunc, available);
            SetEnabled(btnCap, available);
            SetEnabled(btnDash, available);
            SetEnabled(btnWord, available);
            SetEnabled(btnScience, available);
            SetEnabled(btnData, available);
            SetEnabled(btnItal, available);
            SetEnabled(btnSub, available);
            SetEnabled(btnStatistics, available);
            SetEnabled(btnFigures, available);
            SetEnabled(btnSelectionStats, available);
            SetEnabled(btnChapterStats, available);
            SetEnabled(btnLengthGoal, available);
            SetEnabled(btnCaptionIndex, available);
            SetEnabled(btnCrossLinks, available);
            SetEnabled(btnLiterature, available);
            SetEnabled(btnKeyword, available);
            SetEnabled(btnPrevious, available && state.CanNavigate);
            SetEnabled(btnNext, available && state.CanNavigate);
            SetEnabled(btnAutoOnly, available && (state.HasResults || state.AutoOnly));
            SetEnabled(btnFixVisible, available && state.CanFix);
            SetEnabled(btnFixAll, available);
            SetEnabled(btnRestoreIgnored, available && state.CanRestoreIgnored);
            SetEnabled(btnClear, available);
            SetEnabled(btnBackup, available);
            SetEnabled(btnBackups, available);
            SetEnabled(btnExportSettings, available);
            SetEnabled(btnSettings, available);

            if (btnAutoOnly.Checked != state.AutoOnly) btnAutoOnly.Checked = state.AutoOnly;
        }

        private void AutoOnly_Click(object sender, RibbonControlEventArgs e)
        {
            if (!btnAutoOnly.Enabled) return;
            EventBus.TriggerReview(ReviewCommand.AutoOnly);
            // Word toggles Checked before Click. A stale document can reject the command.
            OnReviewStateChanged(EventBus.CurrentReviewState);
        }

        private static void SetEnabled(RibbonControl button, bool enabled)
        {
            // Avoid invalidating Office's layout for unchanged commands.
            if (button.Enabled != enabled) button.Enabled = enabled;
        }

        private void ReviewButton_Click(object sender, RibbonControlEventArgs e)
        {
            if (!(sender is RibbonButton button) || !button.Enabled) return;
            switch (button.Name)
            {
                case "btnStatistics": EventBus.TriggerReview(ReviewCommand.RefreshStatistics); break;
                case "btnFigures": EventBus.TriggerReview(ReviewCommand.RefreshFigures); break;
                case "btnSelectionStats": EventBus.TriggerReview(ReviewCommand.SelectionStats); break;
                case "btnChapterStats": EventBus.TriggerReview(ReviewCommand.ChapterStats); break;
                case "btnLengthGoal": EventBus.TriggerReview(ReviewCommand.LengthGoal); break;
                case "btnCaptionIndex": EventBus.TriggerReview(ReviewCommand.CaptionIndex); break;
                case "btnCrossLinks": EventBus.TriggerReview(ReviewCommand.CrossLinks); break;
                case "btnLiterature": EventBus.TriggerReview(ReviewCommand.Literature); break;
                case "btnFormatting": EventBus.TriggerReview(ReviewCommand.Formatting); break;
                case "btnReview": EventBus.TriggerReview(ReviewCommand.Panel); break;
                case "btnRescan": EventBus.TriggerReview(ReviewCommand.Rescan); break;
                case "btnExport": EventBus.TriggerReview(ReviewCommand.Export); break;
                case "btnCancel": EventBus.TriggerReview(ReviewCommand.Cancel); break;
                case "btnPrevious": EventBus.TriggerReview(ReviewCommand.Previous); break;
                case "btnNext": EventBus.TriggerReview(ReviewCommand.Next); break;
                case "btnFixVisible": EventBus.TriggerReview(ReviewCommand.FixVisible); break;
                case "btnRestoreIgnored": EventBus.TriggerReview(ReviewCommand.RestoreIgnored); break;
                case "btnBackup": EventBus.TriggerReview(ReviewCommand.Backup); break;
                case "btnBackups": EventBus.TriggerReview(ReviewCommand.Backups); break;
                case "btnExportSettings": EventBus.TriggerReview(ReviewCommand.ExportSettings); break;
            }
        }

        private void DiagnosticButton_Click(object sender, RibbonControlEventArgs e)
        {
            RibbonButton button = sender as RibbonButton;
            if (button == null || !button.Enabled)
            {
                return;
            }

            switch (button.Name)
            {
                case "btnCleanup": EventBus.TriggerScan("cleanup"); break;
                case "btnConsistency": EventBus.TriggerScan("consistency"); break;
                case "btnPunc":
                    EventBus.TriggerScan("punc");
                    break;
                case "btnCap":
                    EventBus.TriggerScan("cap");
                    break;
                case "btnDash":
                    EventBus.TriggerScan("dash");
                    break;
                case "btnScience": EventBus.TriggerScan(DiagnosticModuleRegistry.Science); break;
                case "btnData":
                    EventBus.TriggerScan("data");
                    break;
                case "btnItal":
                    EventBus.TriggerScan("ital");
                    break;
                case "btnSub":
                    EventBus.TriggerScan("sub");
                    break;
                case "btnWord":
                    EventBus.TriggerScan("word");
                    break;
            }
        }

        private void BtnKeyword_Click(object sender, RibbonControlEventArgs e)
        {
            EventBus.TriggerScan("keyword");
        }

        private void BtnDetectAll_Click(object sender, RibbonControlEventArgs e)
        {
            EventBus.TriggerFullScan();
        }

        private void BtnFixAll_Click(object sender, RibbonControlEventArgs e)
        {
            EventBus.TriggerFullFix();
        }

        private void BtnClear_Click(object sender, RibbonControlEventArgs e)
        {
            EventBus.TriggerClearHighlights("all");
        }

        private void BtnSettings_Click(object sender, RibbonControlEventArgs e)
        {
            EventBus.TriggerOpenSettings();
        }
    }
}
