using System;
using System.Collections.Generic;
using Microsoft.Office.Interop.Word;

namespace Manuscript_guide.Services
{
    public partial class CorrectionTracker
    {
        private static bool IsEditableToken(string text)
        {
            if (string.IsNullOrEmpty(text) || text.Length > 512) return false;
            foreach (char c in text)
                if (char.IsSurrogate(c) || (char.IsControl(c) && c != '\t')) return false;
            return true;
        }

        // Split only when Word reports mixed attributes. Never write wdUndefined
        // back as a font flag. Bound the work for pathological alternating text.
        private static List<NativeRun> CaptureRuns(Document doc, int origin, Range range, int length)
        {
            var runs = new List<NativeRun>();
            Capture(0, length, range);
            return runs;

            void Capture(int offset, int count, Range part)
            {
                if (runs.Count >= 32) throw new InvalidOperationException("目标格式过于复杂。");
                Font font = part.Font;
                var run = new NativeRun
                {
                    Start = offset, Length = count,
                    Sub = font.Subscript, Super = font.Superscript, Italic = font.Italic
                };
                if (run.Sub == (int)WdConstants.wdUndefined || run.Super == (int)WdConstants.wdUndefined ||
                    run.Italic == (int)WdConstants.wdUndefined)
                {
                    if (count < 2) throw new InvalidOperationException("无法确认字符格式。");
                    int left = count / 2, mid = origin + offset + left;
                    Capture(offset, left, doc.Range(origin + offset, mid));
                    Capture(offset + left, count - left, doc.Range(mid, origin + offset + count));
                    return;
                }
                runs.Add(run);
            }
        }

        private static bool MatchesRuns(Document doc, int origin, List<NativeRun> runs)
        {
            if (runs == null) return true;
            foreach (NativeRun run in runs)
            {
                int start = origin + run.Start;
                Font font = doc.Range(start, start + run.Length).Font;
                if (font.Subscript != run.Sub || font.Superscript != run.Super || font.Italic != run.Italic)
                    return false;
            }
            return true;
        }

        private static void RestoreRuns(Document doc, int origin, List<NativeRun> runs)
        {
            if (runs == null) return;
            foreach (NativeRun run in runs)
            {
                int start = origin + run.Start;
                Font font = doc.Range(start, start + run.Length).Font;
                if (run.Sub != 0) font.Subscript = 1;
                else if (run.Super != 0) font.Superscript = 1;
                else
                {
                    font.Subscript = 0;
                    font.Superscript = 0;
                }
                font.Italic = run.Italic;
            }
        }

        // Word can flatten a mixed run when assigning Range.Text. Short scientific
        // names are cheaper to edit character by character than to inspect via COM.
        // For longer spans split only where the original appearance is mixed.
        internal static List<Tuple<int, int>> PlanEqualLengthChanges(
            string from, string to, Func<int, int, bool> mixed)
        {
            if (from.Length != to.Length) throw new ArgumentException("替换前后的字符数不同。");
            var parts = new List<Tuple<int, int>>();
            void Add(int first, int length)
            {
                if (parts.Count >= 32) throw new InvalidOperationException("目标改动过于分散。");
                if (length > 1 && (length <= 4 || mixed(first, length)))
                {
                    int left = length / 2;
                    Add(first, left);
                    Add(first + left, length - left);
                    return;
                }
                parts.Add(Tuple.Create(first, length));
            }
            for (int i = 0; i < from.Length;)
            {
                if (from[i] == to[i]) { i++; continue; }
                int first = i++;
                while (i < from.Length && from[i] != to[i]) i++;
                Add(first, i - first);
            }
            return parts;
        }

        private static bool MixedAppearance(Range range)
        {
            const int mixed = (int)WdConstants.wdUndefined;
            Font font = range.Font;
            return font.Italic == mixed || font.Bold == mixed || font.Subscript == mixed ||
                font.Superscript == mixed || (int)font.Underline == mixed || font.Size == mixed ||
                (int)font.Color == mixed || (int)range.HighlightColorIndex == mixed ||
                string.IsNullOrEmpty(font.Name);
        }

        // Plan every changed span before the first write. A failed probe or an
        // exhausted edit budget must leave the manuscript untouched.
        private static void ReplaceDifference(Document doc, int start, string from, string to,
            bool protectMixed = true)
        {
            if (from == to) return;
            if (from.Length == to.Length)
            {
                var parts = PlanEqualLengthChanges(from, to, (offset, length) =>
                    MixedAppearance(doc.Range(start + offset, start + offset + length)));
                int written = 0;
                try
                {
                    foreach (var part in parts)
                    {
                        int pos = start + part.Item1;
                        doc.Range(pos, pos + part.Item2).Text = to.Substring(part.Item1, part.Item2);
                        written++;
                    }
                }
                catch
                {
                    while (written > 0)
                    {
                        var part = parts[--written];
                        int pos = start + part.Item1;
                        var r = doc.Range(pos, pos + part.Item2);
                        if (r.Text == to.Substring(part.Item1, part.Item2))
                            r.Text = from.Substring(part.Item1, part.Item2);
                    }
                    throw;
                }
                return;
            }
            int prefix = 0, tail = 0, limit = Math.Min(from.Length, to.Length);
            while (prefix < limit && from[prefix] == to[prefix]) prefix++;
            while (prefix + tail < limit && from[from.Length - tail - 1] == to[to.Length - tail - 1]) tail++;
            var changed = doc.Range(start + prefix, start + from.Length - tail);
            // A length-changing text suggestion has no unambiguous mapping
            // between dissimilar character runs. Never guess which style to keep.
            if (protectMixed && from.Length - prefix - tail > 1 && MixedAppearance(changed))
                throw new InvalidOperationException("拟替换文字包含不同的字符格式，请手工确认。");
            changed.Text = to.Substring(prefix, to.Length - prefix - tail);
        }

        private static void TryRestore(Document doc, int start, string name, string attempted, string prior,
            List<NativeRun> priorRuns, WdColor priorFill)
        {
            try
            {
                // Roll back only a validated span. A deleted or collapsed bookmark
                // must never authorize overwriting the following text.
                if (doc.Range(start, start + attempted.Length).Text == attempted)
                    ReplaceDifference(doc, start, attempted, prior, false);
                Range restored = doc.Range(start, start + prior.Length);
                if (restored.Text != prior) return;
                doc.Bookmarks.Add(name, restored);
                RestoreRuns(doc, start, priorRuns);
                if ((int)priorFill != (int)WdConstants.wdUndefined)
                    restored.Shading.BackgroundPatternColor = priorFill;
            }
            catch (Exception error)
            {
                System.Diagnostics.Debug.WriteLine("Correction rollback: " + error.Message);
            }
        }
    }
}
