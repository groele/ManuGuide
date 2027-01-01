using System.Collections.Generic;
using System.Diagnostics;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    // Opt-in, STA-owned probe for the Word regression fixture. Only fixed phase IDs,
    // counts and timings are retained. Awaited stages include scheduler wait time.
    internal sealed class WordScanTimings
    {
        internal enum Stage
        {
            None, Dispatcher, Setup, Cache, ContentBounds, ContentText, SavedState, Fields, Protection,
            TextIndex, Scanners, FontPlan, Probe, Range, Font, FontValue, PairedValue, FindSetup, FindExecute,
            FindBounds, FindReset, Other, Workers, Revalidate, Publish, Count
        }

        private readonly int[] count = new int[(int)Stage.Count];
        private readonly long[] max = new long[(int)Stage.Count], at = new long[(int)Stage.Count];
        private readonly long origin = Stopwatch.GetTimestamp();
        private long started;
        private Stage current;

        internal void Mark(Stage next)
        {
            long now = Stopwatch.GetTimestamp();
            int i = (int)current;
            if (current != Stage.None)
            {
                count[i]++;
                if (now - started > max[i]) { max[i] = now - started; at[i] = started - origin; }
            }
            started = now;
            current = next;
        }

        internal int Calls(Stage stage) => count[(int)stage];

        internal string Summary()
        {
            long Ms(long ticks) => ticks * 1000 / Stopwatch.Frequency;
            var parts = new List<string>();
            for (int i = 1; i < count.Length; i++)
                if (count[i] != 0) parts.Add($"{(Stage)i}={count[i]}/{Ms(max[i])}@{Ms(at[i])}");
            return string.Join(" ", parts);
        }
    }
}
