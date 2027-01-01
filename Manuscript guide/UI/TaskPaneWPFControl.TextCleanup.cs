using System;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide.UI
{
    public partial class TaskPaneWPFControl
    {
        private const string SelectionCleanupModule = "选区空格整理";

        private async void TextCleanup_Click(object sender, RoutedEventArgs e) => await RunTextCleanupAsync();

        internal async Task<bool> RunTextCleanupAsync()
        {
            if (!IsIdle) return false;
            try
            {
                var session = CaptureSelection(GetActiveDocument());
                if (session == null) return false;
                ShowPanel("active");
                return await RunScanCoreAsync(SelectionCleanupModule, false, session, false);
            }
            catch (Exception) { ShowToast("无法读取选区，请重新选择正文。"); return false; }
        }

        private static async Task<ScanResult> ScanTextCleanupAsync(Word.Document doc, ReviewScope scope,
            IProgress<int> progress, CancellationToken token)
        {
            var watch = Stopwatch.StartNew();
            var snapshot = await DocumentSnapshotBuilder.BuildAsync(doc,
                SnapshotFeatures.StandardText | SnapshotFeatures.OMaths, progress, token);
            var elapsed = watch.Elapsed;
            var result = await Task.Run(() => SelectionTextCleanup.Scan(snapshot, scope, token), token);
            result.SnapshotDuration = elapsed;
            result.TotalDuration = watch.Elapsed;
            result.ScanDuration = result.TotalDuration - elapsed;
            return result;
        }
    }
}
