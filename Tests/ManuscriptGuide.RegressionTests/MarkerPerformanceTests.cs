using System;
using System.Diagnostics;
using System.Threading;
using Manuscript_guide.Services;
using Word = Microsoft.Office.Interop.Word;

namespace ManuscriptGuide.RegressionTests
{
    internal static partial class Program
    {
        private static void RunWordMarkerPerformanceTests()
        {
            Run("Word cleanup reports live removal counts on cancellation and resume", CheckMarkerProgress);
            Run("Word cleanup respects the originating module and mixed fills during recovery", CheckMarkerOwnership);
            Run("Word orphan fill recovery remains scoped and preserves selection", CheckDenseOrphanFills);
            Run("Word bulk bookmark listing, cancellation and mixed ownership", () =>
            {
                var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
                Word.Document doc = null;
                try
                {
                    using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                    {
                        doc = app.Documents.Add();
                        const int count = 60;
                        string text = new string('x', count * 3);
                        doc.Content.Text = text;
                        var marks = doc.Bookmarks;
                        var names = new string[count];
                        bool screen = app.ScreenUpdating, hidden = marks.ShowHidden;
                        for (int i = 0; i < count; i++)
                        {
                            var range = doc.Range(3 * i, 3 * i + 1);
                            names[i] = i % 3 == 0 ? "mg_cle_author_" + i :
                                CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString("N"), i % 3 == 1 ? "cleanup" : "consistency");
                            marks.Add(names[i], range);
                            ShadingManager.ApplyActiveShading(range, i % 3 == 2 ? "consistency" : "cleanup", true);
                        }
                        doc.Range(3, 4).HighlightColorIndex = Word.WdColorIndex.wdYellow;
                        doc.Range(12, 13).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                        var authorColor = doc.Range(0, 1).Shading.BackgroundPatternColor;
                        var timer = Stopwatch.StartNew();
                        RunDispatcherOperation(async () =>
                        {
                            using (var cancel = new CancellationTokenSource())
                            {
                                cancel.Cancel();
                                try
                                {
                                    await ShadingManager.ClearModuleShadingAsync(doc, "cleanup", cancel.Token);
                                    throw new InvalidOperationException("pre-cancel ignored");
                                }
                                catch (OperationCanceledException) { }
                                AssertEqual(count, marks.Count, "pre-cancel removed bookmarks");
                            }
                            using (var cancel = new CancellationTokenSource())
                            {
                                var first = ShadingManager.ClearModuleShadingAsync(doc, "cleanup", cancel.Token);
                                // A fast in-process pass may finish without yielding at all.
                                if (!first.IsCompleted)
                                {
                                    cancel.Cancel();
                                    try { await first; throw new InvalidOperationException("mid-scan cancel ignored"); }
                                    catch (OperationCanceledException) { }
                                }
                                else await first;
                            }
                            int remaining = marks.Count - 2 * count / 3;
                            AssertEqual(remaining, await ShadingManager.ClearModuleShadingAsync(doc, "cleanup", CancellationToken.None),
                                "failed to resume interrupted cleanup");
                            AssertEqual(2 * count / 3, marks.Count, "module-specific pass lost other bookmarks");
                            AssertTrue(marks.Exists(names[2]) && marks.Exists(names[0]), "unrelated marker was removed");
                            AssertEqual(count / 3, await ShadingManager.ClearModuleShadingAsync(doc, "all", CancellationToken.None),
                                "remaining module not cleared");
                            AssertEqual(0, await ShadingManager.ClearModuleShadingAsync(doc, "all", CancellationToken.None),
                                "second pass should be a no-op");
                        });
                        Console.WriteLine("      Mixed 60-marker cancel/resume and cleanup: " + timer.ElapsedMilliseconds + " ms");
                        AssertEqual(count / 3, marks.Count, "missing author bookmarks");
                        for (int i = 0; i < count; i += 3)
                            AssertTrue(marks.Exists(names[i]) && doc.Range(i * 3, i * 3 + 1).Shading.BackgroundPatternColor == authorColor,
                                "manual bookmark or same-color fill removed");
                        AssertEqual(Word.WdColor.wdColorAutomatic, doc.Range(3, 4).Shading.BackgroundPatternColor, "tracked fill survived");
                        AssertEqual(Word.WdColor.wdColorRed, doc.Range(12, 13).Shading.BackgroundPatternColor, "custom fill removed");
                        AssertEqual(Word.WdColorIndex.wdYellow, doc.Range(3, 4).HighlightColorIndex, "manual highlight removed");
                        AssertEqual(text + "\r", doc.Content.Text, "cleanup changed manuscript text");
                        AssertTrue(app.ScreenUpdating == screen && marks.ShowHidden == hidden, "changed user preferences");
                    }
                }
                finally
                {
                    try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                    finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
                }
            });
        }

        private static void CheckMarkerOwnership()
        {
            var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
            Word.Document doc = null;
            try
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    doc = app.Documents.Add();
                    doc.Content.Text = "AB CD EF GH IJ";
                    string Add(int start)
                    {
                        var name = CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString("N"), "cleanup");
                        doc.Bookmarks.Add(name, doc.Range(start, start + 2));
                        return name;
                    }
                    string cross = Add(0), mixed = Add(3), manual = Add(6), owned = Add(9);
                    ShadingManager.ApplyActiveShading(doc.Range(0, 2), "consistency", true);
                    ShadingManager.ApplyActiveShading(doc.Range(3, 4), "cleanup", true);
                    doc.Range(4, 5).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                    doc.Range(6, 8).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                    ShadingManager.ApplyFadedShading(doc.Range(9, 11), "cleanup", true);
                    doc.Bookmarks.Add("author_palette", doc.Range(12, 14));
                    ShadingManager.ApplyActiveShading(doc.Range(12, 14), "consistency", true);
                    var crossColor = doc.Range(0, 2).Shading.BackgroundPatternColor;
                    var firstColor = doc.Range(3, 4).Shading.BackgroundPatternColor;
                    var observer = new MarkerObserver();
                    RunDispatcherOperation(async () =>
                    {
                        int removed = await ShadingManager.ClearPluginTracesAsync(doc, "all", CancellationToken.None, true, observer);
                        AssertTrue(removed == 2 && observer.Last.PreservedShading == 3 &&
                            observer.Last.RetainedBookmarks == 2, $"incorrect mixed ownership progress {removed}/{observer.Last.PreservedShading}/{observer.Last.RetainedBookmarks}");
                    });
                    AssertTrue(doc.Bookmarks.Exists(cross) && doc.Bookmarks.Exists(mixed) &&
                        !doc.Bookmarks.Exists(manual) && !doc.Bookmarks.Exists(owned), "wrong bookmarks retained");
                    AssertTrue(doc.Bookmarks.Exists("author_palette") && doc.Range(12, 14).Shading.BackgroundPatternColor == crossColor &&
                        doc.Range(0, 2).Shading.BackgroundPatternColor == crossColor &&
                        doc.Range(3, 4).Shading.BackgroundPatternColor == firstColor &&
                        doc.Range(4, 5).Shading.BackgroundPatternColor == Word.WdColor.wdColorRed &&
                        doc.Range(6, 8).Shading.BackgroundPatternColor == Word.WdColor.wdColorRed &&
                        doc.Range(9, 11).Shading.BackgroundPatternColor == Word.WdColor.wdColorAutomatic,
                        "cleanup removed unverified fills or missed the owned one");
                    AssertEqual("AB CD EF GH IJ\r", doc.Content.Text, "cleanup mutated text");
                    doc.Content.Text = "abcdef";
                    var longRange = doc.Range(0, 6);
                    // Replacing Content.Text can inherit the first character's old fill.
                    longRange.Shading.BackgroundPatternColor = Word.WdColor.wdColorAutomatic;
                    AssertTrue(ShadingManager.CanMarkRange(longRange), "plain run rejected " + longRange.Shading.BackgroundPatternColor);
                    doc.Range(3, 4).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                    AssertTrue(!ShadingManager.CanMarkRange(longRange), "hidden middle fill was not detected");
                    string longName = CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString("N"), "cleanup");
                    doc.Bookmarks.Add(longName, longRange);
                    ShadingManager.ApplyActiveShading(longRange, "cleanup", true);
                    doc.Range(3, 4).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                    ShadingManager.ClearModuleShading(doc, "cleanup");
                    AssertTrue(doc.Bookmarks.Exists(longName) && doc.Range(3, 4).Shading.BackgroundPatternColor ==
                        Word.WdColor.wdColorRed, "matching endpoints hid an author's fill");
                    // Word skips a whole-range assignment when the first character
                    // already has that color. Explicitly restore the middle run.
                    ShadingManager.ApplyActiveShading(doc.Range(3, 4), "cleanup", true);
                    AssertTrue(ShadingManager.TryReadUniformFill(longRange, out _), "uniform multi-run fixture");
                    ShadingManager.ClearModuleShading(doc, "cleanup");
                    AssertTrue(!doc.Bookmarks.Exists(longName) && ShadingManager.CanMarkRange(longRange),
                        "uniform fill split across runs could not be removed");
                    doc.Content.Text = "ABC DEF GHI xyz";
                    string AddWord(int start, string module)
                    {
                        var range = doc.Range(start, start + 3);
                        string name = CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString("N"), module);
                        doc.Bookmarks.Add(name, range);
                        ShadingManager.ApplyActiveShading(range, module, true);
                        return name;
                    }
                    string middle = AddWord(0, "cleanup");
                    string split = AddWord(4, "cleanup");
                    string protectedName = AddWord(8, "protected");
                    doc.Range(1, 2).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                    doc.Range(5, 6).Font.Bold = -1;
                    doc.Range(5, 6).HighlightColorIndex = Word.WdColorIndex.wdYellow;
                    var protectedFill = doc.Range(8, 9).Shading.BackgroundPatternColor;
                    RunDispatcherOperation(async () =>
                    {
                        AssertEqual(1, await ShadingManager.ClearModuleShadingAsync(doc, "cleanup", CancellationToken.None),
                            "short split run or mixed fill was misclassified");
                        AssertTrue(doc.Bookmarks.Exists(middle) && doc.Bookmarks.Exists(protectedName) &&
                            !doc.Bookmarks.Exists(split), "wrong short marker or protected marker removed");
                        AssertEqual(Word.WdColor.wdColorRed, doc.Range(1, 2).Shading.BackgroundPatternColor, "short middle fill lost");
                        AssertEqual(protectedFill, doc.Range(8, 9).Shading.BackgroundPatternColor, "protected marker lost");
                        AssertEqual(Word.WdColor.wdColorAutomatic, doc.Range(5, 6).Shading.BackgroundPatternColor, "split fill survived");
                        AssertEqual(Word.WdColorIndex.wdYellow, doc.Range(5, 6).HighlightColorIndex, "split highlight lost");
                        AssertEqual(-1, doc.Range(5, 6).Font.Bold, "split bold lost");
                        AssertEqual(1, await ShadingManager.ClearModuleShadingAsync(doc, "protected", CancellationToken.None),
                            "explicit protected cleanup failed");
                    });
                }
            }
            finally
            {
                try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
            }
        }

        private sealed class MarkerObserver : IProgress<CleanupProgress>
        {
            private readonly int owner = Thread.CurrentThread.ManagedThreadId;
            internal CleanupProgress Last;
            internal bool SawBookmarks, SawComments, SawOrphans;
            internal CancellationTokenSource StopAfterDeletion;
            internal int Notifications;

            public void Report(CleanupProgress value)
            {
                AssertEqual(owner, Thread.CurrentThread.ManagedThreadId, "progress moved off Word STA");
                AssertTrue(value.Processed >= 0 && value.Processed <= value.Total, "invalid stage progress");
                if (Last != null)
                {
                    AssertTrue(value.RemovedBookmarks >= Last.RemovedBookmarks && value.RemovedComments >= Last.RemovedComments,
                        "removal totals regressed");
                    if (Last.Stage == value.Stage) AssertTrue(value.Processed >= Last.Processed, "stage regressed");
                }
                Last = value;
                Notifications++;
                SawBookmarks |= value.Stage == "清理书签";
                SawComments |= value.Stage == "检查批注";
                SawOrphans |= value.Stage == "检查旧底纹";
                if (value.RemovedBookmarks > 0) StopAfterDeletion?.Cancel();
            }
        }

        private static void CheckMarkerProgress()
        {
            var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
            Word.Document doc = null;
            try
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    doc = app.Documents.Add();
                    int count = Environment.GetEnvironmentVariable("MANUCHECK_DENSE_BOOKMARK_TEST") == "1" ? 300 : 40;
                    string body = new string('x', 6000);
                    doc.Content.Text = body;
                    var marks = doc.Bookmarks;
                    for (int i = 0; i < count; i++)
                    {
                        var range = doc.Range(10 * i, 10 * i + 1);
                        marks.Add(CorrectionTracker.CreateBookmarkName(Guid.NewGuid().ToString("N"), "sub"), range);
                        ShadingManager.ApplyActiveShading(range, "sub", true);
                    }
                    doc.Range(0, 1).HighlightColorIndex = Word.WdColorIndex.wdYellow;
                    doc.Range(1, 2).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                    marks.Add("mg_sub_userkeep", doc.Range(1, 2));
                    doc.Comments.Add(doc.Range(4, 5), "Author note");
                    var partial = new MarkerObserver();
                    var resumed = new MarkerObserver();
                    var clock = Stopwatch.StartNew();
                    RunDispatcherOperation(async () =>
                    {
                        using (var cancel = new CancellationTokenSource())
                        {
                            partial.StopAfterDeletion = cancel;
                            try
                            {
                                await ShadingManager.ClearPluginTracesAsync(doc, "sub", cancel.Token, false, partial);
                                throw new InvalidOperationException("progress cancellation ignored");
                            }
                            catch (OperationCanceledException) { }
                        }
                        int removed = count + 1 - marks.Count;
                        AssertTrue(removed > 0 && removed < count && partial.Last.Stage == "清理书签", "cancellation stage");
                        AssertEqual(removed, partial.Last.RemovedBookmarks, "partial removal count");
                        int finished = await ShadingManager.ClearPluginTracesAsync(doc, "all", CancellationToken.None, true, resumed);
                        AssertEqual(count - removed, finished, "resumed removal count");
                        AssertEqual(finished, resumed.Last.RemovedBookmarks, "final event count");
                        AssertTrue(resumed.SawBookmarks && resumed.SawComments && resumed.SawOrphans &&
                            resumed.Last.Stage == "完成" && resumed.Last.RemovedComments == 0, "missing or inaccurate stage");
                    });
                    Console.WriteLine("      Word progress " + count + " markers: " + clock.ElapsedMilliseconds +
                        " ms, " + (partial.Notifications + resumed.Notifications) + " notifications, first stop after " +
                        partial.Last.RemovedBookmarks);
                    AssertTrue(marks.Count == 1 && marks.Exists("mg_sub_userkeep"), "manual bookmark lost");
                    AssertEqual(1, doc.Comments.Count, "manual comment lost");
                    AssertEqual(Word.WdColor.wdColorRed, doc.Range(1, 2).Shading.BackgroundPatternColor, "manual shade lost");
                    AssertEqual(Word.WdColorIndex.wdYellow, doc.Range(0, 1).HighlightColorIndex, "manual highlight lost");
                    AssertEqual(body + "\r", doc.Content.Text, "cleanup changed manuscript text");
                }
            }
            finally
            {
                try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
            }
        }

        private static void CheckDenseOrphanFills()
        {
            var app = new Word.Application { Visible = false, DisplayAlerts = Word.WdAlertLevel.wdAlertsNone };
            Word.Document doc = null;
            try
            {
                using (SettingsManager.UseReadSnapshot(new PluginSettings()))
                {
                    int count = Environment.GetEnvironmentVariable("MANUCHECK_DENSE_SHADING_TEST") == "1" ? 300 : 12;
                    doc = app.Documents.Add();
                    string text = new string('x', 6000);
                    doc.Content.Text = text;
                    for (int i = 0; i < count; i++)
                    {
                        var range = doc.Range(i * 10, i * 10 + 1);
                        if ((i & 1) == 0) ShadingManager.ApplyActiveShading(range, "sub", true);
                        else ShadingManager.ApplyFadedShading(range, "sub", true);
                    }
                    doc.Range(0, 1).HighlightColorIndex = Word.WdColorIndex.wdYellow;
                    doc.Range(1, 2).Shading.BackgroundPatternColor = Word.WdColor.wdColorRed;
                    var other = doc.Range(2, 3);
                    ShadingManager.ApplyActiveShading(other, "consistency", true);
                    var otherColor = other.Shading.BackgroundPatternColor;
                    doc.Bookmarks.Add("mg_sub_author", doc.Range(1, 2));
                    doc.Range(4000, 4005).Select();
                    int start = app.Selection.Start, end = app.Selection.End;

                    RunDispatcherOperation(() => ShadingManager.ClearPluginTracesAsync(doc, "sub", CancellationToken.None));
                    AssertTrue(doc.Range(0, 1).Shading.BackgroundPatternColor != Word.WdColor.wdColorAutomatic,
                        "ordinary cleanup removed untracked color without opting in");
                    var elapsed = Stopwatch.StartNew();
                    RunDispatcherOperation(() => ShadingManager.ClearPluginTracesAsync(doc, "sub",
                        CancellationToken.None, recoverOrphanShading: true));
                    elapsed.Stop();
                    Console.WriteLine("      Word orphan fills " + count + ": " + elapsed.ElapsedMilliseconds + " ms");
                    for (int i = 0; i < count; i++)
                        AssertEqual(Word.WdColor.wdColorAutomatic, doc.Range(i * 10, i * 10 + 1).Shading.BackgroundPatternColor,
                            "stale tracked-palette shade at " + i);
                    AssertEqual(Word.WdColorIndex.wdYellow, doc.Range(0, 1).HighlightColorIndex, "manual highlight removed");
                    AssertEqual(Word.WdColor.wdColorRed, doc.Range(1, 2).Shading.BackgroundPatternColor, "author fill removed");
                    AssertEqual(otherColor, other.Shading.BackgroundPatternColor, "another module's color removed");
                    AssertTrue(doc.Bookmarks.Exists("mg_sub_author") && doc.Bookmarks.Count == 1, "author bookmark lost");
                    AssertTrue(start == app.Selection.Start && end == app.Selection.End, "cleanup moved Word selection");
                    AssertEqual(text + "\r", doc.Content.Text, "cleanup changed manuscript text");
                }
            }
            finally
            {
                try { doc?.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                finally { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
            }
        }
    }
}
