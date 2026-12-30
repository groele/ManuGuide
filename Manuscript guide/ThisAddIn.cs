using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Threading;
using Manuscript_guide.Services;
using Manuscript_guide.UI;
using Microsoft.Office.Tools;
using Word = Microsoft.Office.Interop.Word;

namespace Manuscript_guide
{
    public partial class ThisAddIn
    {
        private readonly Dictionary<int, WindowPanes> windows = new Dictionary<int, WindowPanes>();
        private WindowPanes active;
        private Dispatcher dispatcher;
        private DispatcherTimer backupTimer;
        private CancellationTokenSource pendingBackup;
        private bool stopped, refreshPending;

        // The native frame, not the file path, distinguishes two views of the same document.
        private sealed class WindowPanes
        {
            private readonly ThisAddIn owner;
            private readonly Word.Window frame;
            internal readonly Word.Document Document;
            private readonly Dictionary<string, CustomTaskPane> panes = new Dictionary<string, CustomTaskPane>();
            internal readonly int Handle;
            internal TaskPaneWPFControl Controller { get; private set; }

            internal WindowPanes(ThisAddIn addIn, Word.Window window)
            {
                owner = addIn;
                frame = window;
                Handle = frame.Hwnd;
                Document = frame.Document;
            }

            internal bool IsCurrent() => !owner.stopped && owner.active == this &&
                TaskPaneWPFControl.IsActiveFrame(owner.Application, Handle, Document);

            internal TaskPaneWPFControl GetController()
            {
                if (Controller == null)
                    Controller = new TaskPaneWPFControl(owner.Application, null, Show, IsCurrent);
                return Controller;
            }

            private void Show(string module, string title, System.Windows.FrameworkElement content)
            {
                if (!IsCurrent()) return;
                if (!panes.TryGetValue(module, out var pane))
                {
                    var host = new TaskPaneHost(content);
                    try
                    {
                        pane = owner.CustomTaskPanes.Add(host, "ManuCheck · " + title, frame);
                        panes.Add(module, pane);
                    }
                    catch
                    {
                        host.Dispose();
                        throw;
                    }
                    // Set defaults once. Word keeps each pane's docking and size when hidden.
                    try { pane.Width = 376; }
                    catch (COMException ex) { Debug.WriteLine(ex); }
                }
                pane.Visible = true;
            }

            internal void Retire(bool shutdown)
            {
                Controller?.Shutdown();
                // VSTO disposes the collection itself during add-in shutdown.
                if (!shutdown)
                    foreach (var pane in panes.Values)
                        HostCleanup.Run(() => owner.CustomTaskPanes.Remove(pane));
                panes.Clear();
            }
        }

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
                session.Controller?.RefreshTimedBackup(plan);
                var now = DateTime.UtcNow;
                if (plan == null || plan.Minutes == 0 || now < plan.DueUtc || Application.BackgroundSavingStatus != 0) return;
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
            if (created) windows.Add(id, session = new WindowPanes(this, frame));
            active = session;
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
