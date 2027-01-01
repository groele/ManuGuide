using System;
using System.Collections.Generic;

namespace Manuscript_guide.Models
{
    public sealed class FormattingIndex
    {
        public static readonly FormattingIndex Empty = new FormattingIndex();

        private readonly List<(int Start, int End)> _ranges = new List<(int, int)>();
        private (int Start, int End)[] _sortedRanges = Array.Empty<(int, int)>();

        public IReadOnlyList<(int Start, int End)> Ranges => _sortedRanges;

        public void AddRange(int start, int end)
        {
            if (end > start)
            {
                _ranges.Add((start, end));
            }
        }

        public void SortAndMerge()
        {
            _ranges.Sort((a, b) => a.Start.CompareTo(b.Start));
            int used = 0;
            for (int i = 0; i < _ranges.Count; i++)
            {
                var next = _ranges[i];
                if (used > 0 && _ranges[used - 1].End >= next.Start)
                {
                    var last = _ranges[used - 1];
                    _ranges[used - 1] = (last.Start, Math.Max(last.End, next.End));
                }
                else _ranges[used++] = next;
            }
            _ranges.RemoveRange(used, _ranges.Count - used);
            _sortedRanges = _ranges.ToArray();
        }

        public bool IsSpanFullyCovered(int start, int end)
        {
            if (_sortedRanges.Length == 0) return false;

            int low = 0;
            int high = _sortedRanges.Length - 1;
            while (low <= high)
            {
                int mid = low + (high - low) / 2;
                var r = _sortedRanges[mid];
                if (r.Start <= start && r.End >= end)
                {
                    return true;
                }
                if (r.Start > start)
                {
                    high = mid - 1;
                }
                else
                {
                    low = mid + 1;
                }
            }
            return false;
        }

        public bool HasAnyFormatting(int start, int end)
        {
            if (_sortedRanges.Length == 0) return false;

            int low = 0;
            int high = _sortedRanges.Length - 1;
            int normalizedEnd = Math.Max(start + 1, end);

            while (low <= high)
            {
                int mid = low + (high - low) / 2;
                var r = _sortedRanges[mid];
                if (r.End > start && r.Start < normalizedEnd)
                {
                    return true;
                }
                if (r.Start >= normalizedEnd)
                {
                    high = mid - 1;
                }
                else
                {
                    low = mid + 1;
                }
            }
            return false;
        }
    }
}
