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
        private readonly Dictionary<Word.Document, DispatcherTimer> savePolls =
            new Dictionary<Word.Document, DispatcherTimer>();
        private CancellationTokenSource pendingBackup;
        private bool stopped, refreshPending;

        // The native frame, not the file path, distinguishes two views of the same document.
        private sealed class WindowPanes
        {
            private readonly ThisAddIn owner;
            private readonly Word.Window frame;
            internal readonly Word.Document Document;
            private readonly Dictionary<string, HostedPane> panes = new Dictionary<string, HostedPane>();
            private readonly WindowPaneSelection selection;
            private DispatcherTimer layoutTimer;
            private int constrainedClientWidth;
            internal readonly int Handle;
            internal TaskPaneWPFControl Controller { get; private set; }

            private sealed class HostedPane : IWindowPane
            {
                internal readonly CustomTaskPane Pane;
                internal readonly TaskPaneHost Host;
                internal readonly PaneWidthPreferences Width;
                internal EventHandler VisibilityChanged;
                public bool Visible { get => Pane.Visible; set => Pane.Visible = value; }
                internal bool Pending;

                internal HostedPane(CustomTaskPane pane, TaskPaneHost host, string module)
                {
                    Pane = pane;
                    Host = host;
                    Width = new PaneWidthPreferences(module);
                }

                internal bool SideDocked()
                {
                    var side = Pane.DockPosition;
                    return side == Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionLeft ||
                        side == Microsoft.Office.Core.MsoCTPDockPosition.msoCTPDockPositionRight;
                }
            }

            internal WindowPanes(ThisAddIn addIn, Word.Window window, int handle, Word.Document document)
            {
                owner = addIn;
                frame = window;
                Handle = handle;
                Document = document;
                selection = new WindowPaneSelection(panes.Values);
            }

            internal bool IsCurrent() => !owner.stopped && owner.active == this &&
                TaskPaneWPFControl.IsActiveFrame(owner.Application, Handle, Document);

            internal TaskPaneWPFControl GetController()
            {
                if (Controller == null)
                    Controller = new TaskPaneWPFControl(owner.Application, null, Show, IsCurrent, owner.RestorePaneWidths);
                return Controller;
            }

            private void Show(string module, string title, System.Windows.FrameworkElement content)
            {
                if (!IsCurrent()) return;
                if (!panes.TryGetValue(module, out var view))
                {
                    var viewport = new PaneViewport(content);
                    TaskPaneHost host = null;
                    try
                    {
                        host = new TaskPaneHost(viewport);
                        var pane = owner.CustomTaskPanes.Add(host, "ManuCheck · " + title, frame);
                        panes.Add(module, view = new HostedPane(pane, host, module));
                    }
                    catch
                    {
                        viewport.Release();
                        host?.Dispose();
                        throw;
                    }
                    // Size the native pane before it appears, then verify the
                    // mounted WPF viewport once Word finishes docking it.
                    view.VisibilityChanged = (sender, args) => NativeVisibilityChanged(view);
                    try
                    {
                        view.Pane.VisibleChanged += view.VisibilityChanged;
                        TrackWidth(view);
                    }
                    catch (Exception ex) when (ex is COMException || ex is InvalidOperationException ||
                        ex is System.Security.SecurityException) { Debug.WriteLine(ex); }
                }
                if (IsCurrent()) selection.Show(view);
            }

            private void NativeVisibilityChanged(HostedPane view)
            {
                if (owner.stopped || view.Host.IsDisposed) return;
                try { selection.VisibilityChanged(view); }
                catch (Exception ex) when (ex is COMException || ex is InvalidOperationException)
                { Debug.WriteLine(ex); }
            }

            private void TrackWidth(HostedPane view)
            {
                if (layoutTimer == null)
                {
                    layoutTimer = new DispatcherTimer(DispatcherPriority.Background, owner.dispatcher)
                        { Interval = TimeSpan.FromMilliseconds(400) };
                    layoutTimer.Tick += SampleWidths;
                }
                view.Host.SizeChanged += HostResized;
                view.Host.VisibleChanged += LayoutChanged;
                view.Host.DpiChangedAfterParent += LayoutChanged;
                view.Pane.DockPositionChanged += LayoutChanged;
                int dpi = OfficeDisplay.Dpi(new IntPtr(Handle), view.Host.DeviceDpi);
                if (view.SideDocked() && view.Width.InitialWidth(PaneWidthPreferences.FrameDips(frame.Width), dpi) is int initial)
                    view.Pane.Width = initial;
                ResetWidths();
            }

            private void HostResized(object sender, EventArgs args) => QueueWidths(sender);
            private void LayoutChanged(object sender, EventArgs args) => ResetWidths();
            internal void ResetWidths() => QueueWidths(null);

            internal void RestoreWidths()
            {
                foreach (var view in panes.Values) view.Width.RestoreSessionDefault();
                ResetWidths();
            }

            // Debounce host events across all modules. Only sample Word after
            // the resize settles, and start a fresh baseline after docking.
            private void QueueWidths(object resizedHost)
            {
                if (layoutTimer == null) return;
                constrainedClientWidth = 0;
                bool activeFrame = !owner.stopped && owner.active == this;
                bool pending = false;
                foreach (var view in panes.Values)
                {
                    if (resizedHost == null) view.Width.Reset();
                    if (resizedHost == null || ReferenceEquals(resizedHost, view.Host))
                        view.Pending = activeFrame && !view.Host.IsDisposed && view.Host.Visible;
                    pending |= view.Pending;
                }
                layoutTimer.Stop();
                if (activeFrame && pending) layoutTimer.Start();
            }

            private void SampleWidths(object sender, EventArgs args)
            {
                var hwnd = new IntPtr(Handle);
                // Growing a narrow frame horizontally may leave the host size
                // unchanged. Watch only that case, without polling Word COM.
                if (constrainedClientWidth > 0)
                {
                    if (OfficeDisplay.ClientWidth(hwnd) != constrainedClientWidth) ResetWidths();
                    return;
                }
                layoutTimer.Stop();
                try
                {
                    if (!IsCurrent()) return;
                    int frameDips = PaneWidthPreferences.FrameDips(frame.Width);
                    string display = System.Windows.Forms.Screen.FromHandle(hwnd).DeviceName;
                    foreach (var view in panes.Values.ToArray())
                    {
                        if (!view.Pending) continue;
                        view.Pending = false;
                        var host = view.Host;
                        if (host.IsDisposed || !host.Visible || !view.Pane.Visible || !view.SideDocked())
                        {
                            view.Width.Reset();
                            continue;
                        }
                        int width = view.Pane.Width;
                        int units = PaneWidthPreferences.WidthUnits(
                            OfficeDisplay.Dpi(hwnd, host.DeviceDpi), width, host.ContentWidth);
                        // Do not fight a manual drag. Re-apply only on a new
                        // frame layout, never in response to the splitter alone.
                        if (view.Width.NeedsLayout(frameDips, units, display) &&
                            view.Width.InitialWidth(frameDips, units) is int target && Math.Abs(width - target) > 1)
                        {
                            view.Pane.Width = target;
                            width = view.Pane.Width;
                        }
                        view.Width.Observe(frameDips, width, units, display);
                        if (view.Width.Constrained(frameDips) && !view.Pending && owner.active == this)
                        {
                            constrainedClientWidth = OfficeDisplay.ClientWidth(hwnd);
                            if (constrainedClientWidth > 0) layoutTimer.Start();
                        }
                    }
                }
                catch (Exception ex) when (ex is COMException || ex is InvalidOperationException ||
                    ex is System.Security.SecurityException || ex is System.ComponentModel.Win32Exception)
                {
                    foreach (var view in panes.Values) view.Width.Reset();
                    Debug.WriteLine(ex);
                }
            }

            internal void Retire(bool shutdown)
            {
                if (layoutTimer != null)
                {
                    layoutTimer.Stop();
                    layoutTimer.Tick -= SampleWidths;
                    layoutTimer = null;
                }
                foreach (var view in panes.Values)
                    HostCleanup.Run(
                        () => view.Pane.VisibleChanged -= view.VisibilityChanged,
                        () => view.Host.SizeChanged -= HostResized,
                        () => view.Host.VisibleChanged -= LayoutChanged,
                        () => view.Host.DpiChangedAfterParent -= LayoutChanged,
                        () => view.Pane.DockPositionChanged -= LayoutChanged);
                Controller?.Shutdown();
                // VSTO disposes the collection itself during add-in shutdown.
                if (!shutdown)
                    foreach (var view in panes.Values)
                        HostCleanup.Run(() => owner.CustomTaskPanes.Remove(view.Pane));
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
