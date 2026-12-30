using System;

namespace Manuscript_guide.Services
{
    internal enum ReviewCommand
    {
        Panel, Formatting, Rescan, Export, Cancel, Previous, Next, AutoOnly, FixVisible, Backup, Backups, RestoreIgnored, ExportSettings, RevealPane,
        OpenReview, OpenManuscript, OpenLanguage, OpenScience, OpenSearch, OpenRepairs, OpenTools,
        OpenStatistics, OpenFigures, RefreshStatistics, RefreshFigures,
        SelectionStats, ChapterStats, LengthGoal, CaptionIndex, CrossLinks, Literature
    }

    internal sealed class ReviewState
    {
        public bool Busy { get; set; }
        public bool CanExport { get; set; }
        public bool CanFix { get; set; }
        public bool CanNavigate { get; set; }
        public bool CanRescan { get; set; }
        public bool HasResults { get; set; }
        public bool CanRestoreIgnored { get; set; }
        public bool AutoOnly { get; set; }
    }

    public static class EventBus
    {
        internal static event Action<ReviewCommand> ReviewRequested;
        internal static event Action<ReviewState> ReviewStateChanged;
        internal static ReviewState CurrentReviewState { get; private set; } = new ReviewState();
        public static event Action<string> ScanTriggered;
        public static event Action FullScanRequested;
        public static event Action FullFixRequested;
        public static event Action SettingsChanged;
        public static event Action<string> ClearHighlightsRequested;
        public static event Action OpenSettingsRequested;

        internal static void TriggerReview(ReviewCommand command) => Dispatch(ReviewRequested, command);
        internal static void PublishReviewState(ReviewState state)
        {
            CurrentReviewState = state;
            Dispatch(ReviewStateChanged, state);
        }

        public static void TriggerScan(string moduleType) => Dispatch(ScanTriggered, moduleType);
        public static void TriggerFullScan() => Dispatch(FullScanRequested);
        public static void TriggerFullFix() => Dispatch(FullFixRequested);
        public static void TriggerSettingsChanged() => Dispatch(SettingsChanged);
        public static void TriggerClearHighlights(string moduleType) => Dispatch(ClearHighlightsRequested, moduleType);
        public static void TriggerOpenSettings() => Dispatch(OpenSettingsRequested);

        // Office may detach a window during dispatch. A stale receiver must not
        // prevent other panes from invalidating an old review or releasing state.
        private static void Dispatch(Action listeners)
        {
            if (listeners == null) return;
            foreach (Action invoke in listeners.GetInvocationList())
            {
                try { invoke(); }
                catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex); }
            }
        }

        private static void Dispatch<T>(Action<T> listeners, T value)
        {
            if (listeners == null) return;
            foreach (Action<T> invoke in listeners.GetInvocationList())
            {
                try { invoke(value); }
                catch (Exception ex) { System.Diagnostics.Debug.WriteLine(ex); }
            }
        }
    }
}
