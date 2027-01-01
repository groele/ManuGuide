using System;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using Manuscript_guide.Models;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void TestLargeDocumentBenchmark()
        {
            int[] sizes = { 50000, 250000, 1000000 };
            long previousElapsed = 0;
            foreach (int size in sizes)
            {
                string text = BuildCorpus(size);
                DocumentSnapshot snapshot = CreateSnapshot(
                    text,
                    new SnapshotTextSpan { Start = 0, End = text.Length });
                Stopwatch watch = Stopwatch.StartNew();
                int issueCount;
                int suppressed;
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                using (DocumentScanContext context = DocumentScanContext.Begin(null, snapshot))
                {
                    issueCount = DiagnosticModuleRegistry.FullScanModules
                        .SelectMany(module => module.CreateScanner().Scan(null))
                        .Count();
                    suppressed = context.SuppressedIssueCount;
                }
                watch.Stop();
                previousElapsed = watch.ElapsedMilliseconds;
                AssertTrue(issueCount <= 5000, "result budget was exceeded");
                Console.WriteLine("      " + size + " chars: " + previousElapsed + " ms, " +
                    issueCount + " issues, " + suppressed + " suppressed");
            }

            AssertTrue(previousElapsed < 15000,
                "1,000,000-character scan exceeded the 15 s regression ceiling");
        }

        private static void TestWordShadingCleanup()
        {
            Word.Application word = null;
            Word.Document document = null;
            try
            {
                word = new Word.Application
                {
                    Visible = false,
                    DisplayAlerts = Word.WdAlertLevel.wdAlertsNone
                };
                document = word.Documents.Add();
                document.Content.Text = "WSe2 and MoS2";

                AddSubscriptMarker(document, 0, 4, "mg_sub_" + Guid.NewGuid().ToString("N"));
                AddSubscriptMarker(document, 9, 13, "mg_sub_" + Guid.NewGuid().ToString("N"));
                AssertEqual(2, document.Bookmarks.Count, "failed to create plugin bookmarks");

                ShadingManager.ClearPluginTraces(document, "all");
                AssertEqual(0, document.Bookmarks.Count, "plugin bookmark remained after cleanup");

                for (int i = 1; i <= document.Content.Characters.Count; i++)
                {
                    Word.Range character = document.Content.Characters[i];
                    int background = (int)character.Shading.BackgroundPatternColor;
                    AssertTrue(
                        background == (int)Word.WdColor.wdColorAutomatic || background == 0,
                        "character " + i + " retained shading color " + background);
                    AssertEqual(
                        Word.WdColorIndex.wdNoHighlight,
                        character.HighlightColorIndex,
                        "character " + i + " retained highlight");
                }

                // A single orphan on the last of 6,001 identical tokens used
                // to be missed after probing the first 5,000 unrelated matches.
                document.Content.Text = string.Concat(Enumerable.Repeat("x ", 6001));
                var last = document.Range(12000, 12001);
                ShadingManager.ApplyActiveShading(last, "sub", true);
                document.Range(0, 1).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                var untracked = last.Shading.BackgroundPatternColor;
                RunDispatcherOperation(() => ShadingManager.ClearPluginTracesAsync(
                    document, "sub", System.Threading.CancellationToken.None));
                AssertEqual(untracked, last.Shading.BackgroundPatternColor, "unowned shade was cleared");
                AssertEqual(Word.WdColor.wdColorRed, document.Range(0, 1).Shading.BackgroundPatternColor, "user fill lost");
            }
            finally
            {
                if (document != null)
                {
                    try { document.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (word != null)
                {
                    try { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (document != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(document); } catch { }
                }
                if (word != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(word); } catch { }
                }
            }
        }

        private static void TestWordNativeUnitExponentFormatting()
        {
            Word.Application word = null;
            Word.Document document = null;
            try
            {
                word = new Word.Application
                {
                    Visible = false,
                    DisplayAlerts = Word.WdAlertLevel.wdAlertsNone
                };
                document = word.Documents.Add();
                document.Content.Text = "cm+2";
                Word.Range range = document.Range(0, 4);
                SubscriptFormatter.ApplyCorrection(document, range, "cm+2", "unit", true);

                AssertEqual(0, document.Range(0, 2).Font.Superscript,
                    "unit prefix was incorrectly superscripted");
                AssertTrue(document.Range(2, 3).Font.Superscript != 0,
                    "positive exponent sign was not superscripted");
                AssertTrue(document.Range(3, 4).Font.Superscript != 0,
                    "positive exponent digit was not superscripted");
            }
            finally
            {
                if (document != null)
                {
                    try { document.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (word != null)
                {
                    try { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (document != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(document); } catch { }
                }
                if (word != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(word); } catch { }
                }
            }
        }

        private static void TestWordBookmarkBatchCleanup()
        {
            Word.Application word = null;
            Word.Document document = null;
            try
            {
                word = new Word.Application
                {
                    Visible = false,
                    DisplayAlerts = Word.WdAlertLevel.wdAlertsNone
                };
                document = word.Documents.Add();
                document.Content.Text = new string('x', 6000);
                const int markerCount = 300;
                for (int i = 0; i < markerCount; i++)
                {
                    int start = i * 10;
                    Word.Range range = document.Range(start, start + 1);
                    document.Bookmarks.Add("mg_sub_" + Guid.NewGuid().ToString("N"), range);
                    ShadingManager.ApplyActiveShading(range, "sub", true);
                }
                document.Range(0, 1).HighlightColorIndex = Word.WdColorIndex.wdYellow;
                AssertEqual(markerCount, document.Bookmarks.Count,
                    "failed to create the batch-cleanup fixture");

                int dispatcherHeartbeats = 0;
                var heartbeat = new System.Windows.Threading.DispatcherTimer(
                    System.Windows.Threading.DispatcherPriority.Input)
                {
                    Interval = TimeSpan.FromMilliseconds(25)
                };
                heartbeat.Tick += (sender, args) => dispatcherHeartbeats++;
                heartbeat.Start();
                Stopwatch watch = Stopwatch.StartNew();
                RunDispatcherOperation(() => ShadingManager.ClearPluginTracesAsync(
                    document,
                    "sub",
                    System.Threading.CancellationToken.None));
                watch.Stop();
                heartbeat.Stop();

                AssertEqual(Word.WdColorIndex.wdYellow, document.Range(0, 1).HighlightColorIndex, "manual highlight was lost");
                AssertEqual(0, document.Bookmarks.Count,
                    "batch cleanup left plugin bookmarks behind");
                Console.WriteLine("      Word cleanup 300 bookmarks: " + watch.ElapsedMilliseconds +
                    " ms, UI heartbeats " + dispatcherHeartbeats);
                AssertTrue(dispatcherHeartbeats >= 3,
                    "batch cleanup did not return control to the Word/WPF dispatcher");
                AssertTrue(watch.ElapsedMilliseconds < 60000,
                    "300-bookmark cleanup exceeded 60 seconds");
            }
            finally
            {
                if (document != null)
                {
                    try { document.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (word != null)
                {
                    try { word.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
                }
                if (document != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(document); } catch { }
                }
                if (word != null)
                {
                    try { System.Runtime.InteropServices.Marshal.FinalReleaseComObject(word); } catch { }
                }
            }
        }
    }
}
