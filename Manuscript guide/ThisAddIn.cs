using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Threading;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide
{
    public partial class ThisAddIn
    {
        private readonly Dictionary<int, WindowPanes> windows = new Dictionary<int, WindowPanes>();

        private WindowPanes active;

        private Dispatcher dispatcher;

        private DispatcherTimer backupTimer;

        private readonly Dictionary<Word.Document, DispatcherTimer> savePolls =
            new Dictionary<Word.Document, DispatcherTimer>();

        private CancellationTokenSource pendingBackup;

        private bool stopped, refreshPending;

        private void ThisAddIn_Startup(object sender, EventArgs e)
        {
            AppDomain.CurrentDomain.SetData("REGEX_DEFAULT_MATCH_TIMEOUT", TimeSpan.FromSeconds(2));
            dispatcher = Dispatcher.CurrentDispatcher;
            EventBus.ScanTriggered += Scan;
            EventBus.FullScanRequested += FullScan;
            EventBus.FullFixRequested += FullFix;
            EventBus.ReviewRequested += Review;
            EventBus.OpenSettingsRequested += Settings;
            EventBus.ClearHighlightsRequested += Clear;
            Application.WindowActivate += WindowActivated;
            Application.WindowDeactivate += WindowDeactivated;
            Application.DocumentBeforeClose += DocumentClosing;
            Application.DocumentBeforeSave += DocumentSaving;
            Application.DocumentChange += ScheduleRefresh;
            backupTimer = new DispatcherTimer(DispatcherPriority.ApplicationIdle, dispatcher)
            {
                Interval = TimeSpan.FromSeconds(15)
            };
            backupTimer.Tick += CheckTimedBackup;
            backupTimer.Start();
            ScheduleRefresh();
        }

        // One idle timer for Word, including sessions with the startup pane disabled.
        // Never instantiate a pane or interrupt an existing scan to run a backup.
        private async void CheckTimedBackup(object sender, EventArgs e)
        {
            var session = active;
            if (stopped || session == null || pendingBackup != null) return;
            try
            {
                if (!session.IsCurrent() || windows.Values.Any(w => w.Controller?.BusyForBackup == true)) return;
                session.Controller?.CheckTimelineSource(session.Document.FullName);
                var plan = TimedBackupPlan.ForDocument(session.Document);
                var now = DateTime.UtcNow;
                if (plan?.Adaptive == true && !plan.Running)
                    plan.Observe(now, session.Document.Content.End, session.Document.Saved);
                session.Controller?.RefreshTimedBackup(plan);
                if (plan == null || !plan.Enabled || now < plan.DueUtc || Application.BackgroundSavingStatus != 0) return;
                using (var cancellation = new CancellationTokenSource())
                {
                    pendingBackup = cancellation;
                    try
                    {
                        bool created = await plan.RunIfDueAsync(new DocumentBackupService.WordSource(session.Document), now, cancellation.Token);
                        if (created)
                            foreach (var view in windows.Values.Where(w => ReferenceEquals(w.Document, session.Document)))
                                view.Controller?.NotifyTimelineBackup();
                        if (!cancellation.IsCancellationRequested && session.IsCurrent())
                            session.Controller?.RefreshTimedBackup(TimedBackupPlan.ForDocument(session.Document));
                    }
                    finally { pendingBackup = null; }
                }
            }
            catch (OperationCanceledException) { }
            catch (Exception error) { Debug.WriteLine(error); }
        }

        // Dispatch once, even if several modules and several Word windows are open.
        private TaskPaneWPFControl Current()
        {
            if (stopped || Application.Windows.Count == 0) return null;
            return Activate(Application.ActiveWindow).GetController();
        }

        private bool RestorePaneWidths()
        {
            bool saved = PaneWidthPreferences.RestoreDefaults();
            foreach (var session in windows.Values.ToArray()) session.RestoreWidths();
            return saved;
        }

        private void Review(ReviewCommand command) => Current()?.OnReviewRequested(command);

        private void Scan(string module) => Current()?.OnScanTriggered(module);

        private void FullScan() => Current()?.OnFullScanRequested();

        private void FullFix() => Current()?.OnFullFixRequested();

        private void Settings() => Current()?.OnOpenSettingsRequested();

        private void Clear(string module) => Current()?.OnClearHighlightsRequested(module);

        private WindowPanes Activate(Word.Window frame)
        {
            int id = frame.Hwnd;
            // Word may reuse the last frame for another document before the queued cleanup.
            var document = frame.Document;
            if (active?.Handle == id && ReferenceEquals(active.Document, document)) return active;
            Deactivate();
            if (windows.TryGetValue(id, out var session) && !ReferenceEquals(session.Document, document))
            {
                windows.Remove(id);
                session.Retire(false);
                session = null;
            }
            bool created = session == null;
            if (created) windows.Add(id, session = new WindowPanes(this, frame, id, document));
            active = session;
            session.ResetWidths();
            if (created && SettingsManager.Current.OpenPaneOnStartup)
                session.GetController().ShowHome();
            else if (session.Controller == null)
                EventBus.PublishReviewState(new ReviewState());
            else
                session.Controller.RefreshWindow();
            return session;
        }

        private void Deactivate()
        {
            var previous = active;
            active = null;
            pendingBackup?.Cancel();
            previous?.ResetWidths();
            previous?.Controller?.DeactivateWindow();
        }

        private void WindowActivated(Word.Document doc, Word.Window window)
        {
            if (stopped) return;
            try { Activate(window); }
            catch (Exception ex) { Debug.WriteLine(ex); }
            ScheduleRefresh();
        }

        private void WindowDeactivated(Word.Document doc, Word.Window window)
        {
            if (stopped) return;
            try { if (active?.Handle == window.Hwnd) Deactivate(); }
            catch (COMException) { Deactivate(); }
            ScheduleRefresh();
        }

        private void StopSavePoll(Word.Document doc)
        {
            if (!savePolls.TryGetValue(doc, out var timer)) return;
            timer.Stop();
            savePolls.Remove(doc);
        }

        private void DocumentSaving(Word.Document doc, ref bool saveAsUi, ref bool cancel)
        {
            if (stopped || cancel) return;
            StopSavePoll(doc);
            if (saveAsUi) return;
            try
            {
                if (string.IsNullOrEmpty(doc.Path) || !doc.Name.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)) return;
                var identity = BackupIdentity.Resolve(doc.FullName, DocumentBackupService.RecoveryDirectory);
                if (!identity.Registered)
                {
                    TimedBackupPlan.ForgetInactive(doc);
                    return;
                }
                // A moved manuscript may be saved before its pane has ever opened.
                identity.Remember();
                int attempts = 0;
                var poll = new DispatcherTimer(DispatcherPriority.Background, dispatcher) { Interval = TimeSpan.FromMilliseconds(350) };
                savePolls.Add(doc, poll);
                poll.Tick += (s, args) =>
                {
                    poll.Stop();
                    if (stopped || !savePolls.TryGetValue(doc, out var timer) || timer != poll) return;
                    try
                    {
                        if (Application.BackgroundSavingStatus != 0 || !doc.Saved)
                        {
                            if (++attempts < 20 && !stopped && savePolls.TryGetValue(doc, out timer) && timer == poll)
                                poll.Start();
                            return;
                        }
                        if (identity.AfterWordSave(doc.FullName)) TimedBackupPlan.RefreshAfterSave(doc);
                    }
                    catch (Exception ex) { Debug.WriteLine(ex); }
                    finally
                    {
                        if (!poll.IsEnabled && savePolls.TryGetValue(doc, out timer) && timer == poll)
                            savePolls.Remove(doc);
                    }
                };
                poll.Start();
            }
            catch (Exception ex) { Debug.WriteLine(ex); }
        }

        private void DocumentClosing(Word.Document doc, ref bool cancel)
        {
            if (stopped || cancel) return;
            if (ReferenceEquals(active?.Document, doc)) pendingBackup?.Cancel();
            foreach (var session in windows.Values.ToArray())
                if (ReferenceEquals(session.Document, doc))
                    HostCleanup.Run(() => session.Controller?.HandleDocumentClosing(doc));
            ScheduleRefresh();
        }

        // BeforeClose may be cancelled. Remove only frames absent from a complete,
        // subsequent enumeration. This also covers closing a second view of a file.
        private void ScheduleRefresh()
        {
            if (stopped || refreshPending) return;
            refreshPending = true;
            dispatcher.BeginInvoke(DispatcherPriority.Background, new Action(() =>
            {
                refreshPending = false;
                if (stopped) return;
                try
                {
                    var live = new HashSet<int>();
                    var frames = Application.Windows;
                    int count = frames.Count;
                    for (int i = 1; i <= count; i++) live.Add(frames[i].Hwnd);
                    if (count != frames.Count) { ScheduleRefresh(); return; }
                    // BeforeClose can be cancelled and a document may have more than
                    // one window. Retire its save poll only after a complete enumeration.
                    if (savePolls.Count > 0)
                    {
                        var open = Application.Documents;
                        int total = open.Count;
                        var remaining = new HashSet<Word.Document>();
                        for (int i = 1; i <= total; i++) remaining.Add(open[i]);
                        if (total != open.Count) { ScheduleRefresh(); return; }
                        foreach (var pending in savePolls.Keys.ToArray())
                            if (!remaining.Contains(pending)) StopSavePoll(pending);
                    }
                    if (count > 0) Activate(Application.ActiveWindow);
                    else
                    {
                        Deactivate();
                        EventBus.PublishReviewState(new ReviewState());
                    }
                    foreach (int id in windows.Keys.Where(key => !live.Contains(key)).ToArray())
                    {
                        var session = windows[id];
                        windows.Remove(id);
                        session.Retire(false);
                    }
                }
                catch (Exception ex) { Debug.WriteLine(ex); }
            }));
        }

        private void ThisAddIn_Shutdown(object sender, EventArgs e)
        {
            if (stopped) return;
            stopped = true;
            backupTimer?.Stop();
            if (backupTimer != null) backupTimer.Tick -= CheckTimedBackup;
            foreach (var poll in savePolls.Values) poll.Stop();
            savePolls.Clear();
            pendingBackup?.Cancel();
            active = null;
            HostCleanup.Run(
                () => EventBus.ScanTriggered -= Scan,
                () => EventBus.FullScanRequested -= FullScan,
                () => EventBus.FullFixRequested -= FullFix,
                () => EventBus.ReviewRequested -= Review,
                () => EventBus.OpenSettingsRequested -= Settings,
                () => EventBus.ClearHighlightsRequested -= Clear,
                () => Application.WindowActivate -= WindowActivated,
                () => Application.WindowDeactivate -= WindowDeactivated,
                () => Application.DocumentBeforeClose -= DocumentClosing,
                () => Application.DocumentBeforeSave -= DocumentSaving,
                () => Application.DocumentChange -= ScheduleRefresh);
            foreach (var session in windows.Values) HostCleanup.Run(() => session.Retire(true));
            windows.Clear();
            HostCleanup.Run(DocumentStateManager.InvalidateAll, ProtectedRangeService.InvalidateCache,
                Services.CorrectionTracker.Instance.ClearAll);
        }

        private void InternalStartup()
        {
            Startup += ThisAddIn_Startup;
            Shutdown += ThisAddIn_Shutdown;
        }
    }
}
