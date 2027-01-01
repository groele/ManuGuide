using System;

namespace Manuscript_guide.Services
{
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
