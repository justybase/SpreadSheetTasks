using System;
using System.Collections.Generic;

namespace SpreadSheetTasks
{
    /// <summary>
    /// A group of rows or columns, from <see cref="First"/> to <see cref="Last"/>
    /// inclusive (zero-based), shown with Excel's +/- outline buttons. Columns may
    /// also be given as letters, such as <c>new Group("D", "F")</c>. A collapsed
    /// group hides its rows/columns and marks the summary item just after
    /// <see cref="Last"/> as collapsed. Groups may nest up to seven levels deep.
    /// </summary>
    public sealed class Group
    {
        /// <summary>Zero-based first row/column index of the group.</summary>
        public int First { get; }

        /// <summary>Zero-based last row/column index of the group (inclusive).</summary>
        public int Last { get; }

        /// <summary>Whether the group starts collapsed (hidden).</summary>
        public bool Collapsed { get; }

        internal bool UsesColumnLetters { get; }

        /// <summary>Creates a row or column group from zero-based indexes.</summary>
        public Group(int first, int last, bool collapsed = false)
        {
            First = first;
            Last = last;
            Collapsed = collapsed;
        }

        /// <summary>Creates a column group from column letters such as <c>"D"</c> and <c>"F"</c>.</summary>
        public Group(string firstColumn, string lastColumn, bool collapsed = false)
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(firstColumn);
            ArgumentException.ThrowIfNullOrWhiteSpace(lastColumn);
            First = ResolvedSheetOptions.ColumnLettersToIndex(firstColumn);
            Last = ResolvedSheetOptions.ColumnLettersToIndex(lastColumn);
            UsesColumnLetters = true;
            Collapsed = collapsed;
        }
    }

    /// <summary>
    /// Resolved outline state for rows or columns. Segments are stored as start
    /// indexes with their outline level and inherited hidden flag.
    /// </summary>
    internal sealed class OutlineIndex
    {
        internal const int MaxAllowedLevel = 7;
        private readonly List<int> _starts;
        private readonly List<int> _levels;
        private readonly List<bool> _hidden;
        private readonly List<int> _summaries;
        private readonly int _limit;

        public int MaxLevel { get; }

        internal OutlineIndex(List<int> starts, List<int> levels, List<bool> hidden, List<int> summaries, int limit)
        {
            _starts = starts;
            _levels = levels;
            _hidden = hidden;
            _summaries = summaries;
            _limit = limit;
            int max = 0;
            foreach (int level in levels)
            {
                if (level > max) max = level;
            }
            MaxLevel = max;
        }

        /// <summary>Outline level and hidden flag (by a collapsed enclosing group) at a zero-based index.</summary>
        public (int Level, bool Hidden) StateAt(int index)
        {
            if (_starts.Count == 0 || index < _starts[0])
            {
                return (0, false);
            }
            int lo = 0;
            int hi = _starts.Count - 1;
            while (lo < hi)
            {
                int mid = (lo + hi + 1) >> 1;
                if (_starts[mid] <= index) lo = mid;
                else hi = mid - 1;
            }
            return (_levels[lo], _hidden[lo]);
        }

        /// <summary>True when the index is the summary row/column just after a collapsed group.</summary>
        public bool CollapsedAt(int index)
        {
            int i = _summaries.BinarySearch(index);
            return i >= 0;
        }

        /// <summary>Every index with an outline level above zero or a collapsed flag, in order.</summary>
        public IEnumerable<int> Indices()
        {
            foreach (int i in IndicesFrom(0))
            {
                yield return i;
            }
        }

        /// <summary>Indexes with a level or collapsed flag from <paramref name="start"/> onward, in order.</summary>
        public IEnumerable<int> IndicesFrom(int start)
        {
            using IEnumerator<int> grouped = GroupedFrom(start).GetEnumerator();
            bool hasGrouped = grouped.MoveNext();
            int summaryIndex = LowerBound(_summaries, start);
            int previous = -1;
            while (hasGrouped || summaryIndex < _summaries.Count)
            {
                int next;
                if (!hasGrouped)
                {
                    next = _summaries[summaryIndex++];
                }
                else if (summaryIndex >= _summaries.Count || grouped.Current < _summaries[summaryIndex])
                {
                    next = grouped.Current;
                    hasGrouped = grouped.MoveNext();
                }
                else if (_summaries[summaryIndex] < grouped.Current)
                {
                    next = _summaries[summaryIndex++];
                }
                else
                {
                    next = grouped.Current;
                    hasGrouped = grouped.MoveNext();
                    summaryIndex++;
                }

                if (next != previous)
                {
                    yield return next;
                    previous = next;
                }
            }
        }

        private IEnumerable<int> GroupedFrom(int start)
        {
            for (int k = 0; k < _levels.Count; k++)
            {
                if (_levels[k] <= 0) continue;
                int begin = Math.Max(_starts[k], start);
                int end = _starts[k + 1];
                for (int i = begin; i < end && i < _limit; i++)
                {
                    yield return i;
                }
            }
        }

        /// <summary>Every index hidden by a collapsed enclosing group.</summary>
        public HashSet<int> HiddenIndices()
        {
            var result = new HashSet<int>();
            for (int k = 0; k < _hidden.Count; k++)
            {
                if (!_hidden[k]) continue;
                int end = _starts[k + 1];
                int limit = Math.Min(end, _limit);
                for (int i = _starts[k]; i < limit; i++)
                {
                    result.Add(i);
                }
            }
            return result;
        }

        private static int LowerBound(List<int> list, int value)
        {
            int lo = 0;
            int hi = list.Count;
            while (lo < hi)
            {
                int mid = (lo + hi) >> 1;
                if (list[mid] < value) lo = mid + 1;
                else hi = mid;
            }
            return lo;
        }
    }

    internal static class OutlineBuilder
    {
        private const int MaxRows = 1_048_576;
        private const int MaxColumns = 16_384;

        public static OutlineIndex? Build(IReadOnlyList<Group>? groups, bool isColumn)
        {
            if (groups is null || groups.Count == 0)
            {
                return null;
            }

            string kind = isColumn ? "column" : "row";
            int limit = isColumn ? MaxColumns : MaxRows;
            var spans = new List<(int First, int Last, bool Collapsed)>(groups.Count);
            foreach (Group group in groups)
            {
                ArgumentNullException.ThrowIfNull(group, nameof(groups));
                if (!isColumn && group.UsesColumnLetters)
                {
                    throw new ArgumentException("row group bounds must be 0-based ints, not column letters.", nameof(groups));
                }
                if (group.First < 0 || group.First >= limit)
                {
                    throw new ArgumentOutOfRangeException(nameof(groups), group.First, $"{kind} group bound out of range.");
                }
                if (group.Last < 0 || group.Last >= limit)
                {
                    throw new ArgumentOutOfRangeException(nameof(groups), group.Last, $"{kind} group bound out of range.");
                }
                if (group.First > group.Last)
                {
                    throw new ArgumentException($"{kind} group ends before it starts: {group.First} to {group.Last}.", nameof(groups));
                }
                spans.Add((group.First, group.Last, group.Collapsed));
            }

            spans.Sort(static (a, b) => a.First != b.First ? a.First.CompareTo(b.First) : b.Last.CompareTo(a.Last));
            for (int i = 1; i < spans.Count; i++)
            {
                if (spans[i].First == spans[i - 1].First && spans[i].Last == spans[i - 1].Last)
                {
                    throw new ArgumentException($"duplicate {kind} group {spans[i].First} to {spans[i].Last}.", nameof(groups));
                }
            }

            var positions = new SortedSet<int>();
            foreach (var span in spans)
            {
                positions.Add(span.First);
                positions.Add(span.Last + 1);
            }

            var starts = new List<int>();
            var levels = new List<int>();
            var hidden = new List<bool>();
            var stack = new List<(int First, int Last, bool Collapsed)>();
            int cursor = 0;
            foreach (int position in positions)
            {
                while (stack.Count > 0 && stack[^1].Last < position)
                {
                    stack.RemoveAt(stack.Count - 1);
                }
                while (cursor < spans.Count && spans[cursor].First == position)
                {
                    var span = spans[cursor++];
                    if (stack.Count > 0 && span.Last > stack[^1].Last)
                    {
                        throw new ArgumentException(
                            $"{kind} groups overlap without nesting: {stack[^1].First} to {stack[^1].Last} and {span.First} to {span.Last}.",
                            nameof(groups));
                    }
                    stack.Add(span);
                    if (stack.Count > OutlineIndex.MaxAllowedLevel)
                    {
                        throw new ArgumentException($"{kind} groups nest deeper than {OutlineIndex.MaxAllowedLevel} levels.", nameof(groups));
                    }
                }

                int level = stack.Count;
                bool isHidden = false;
                foreach (var open in stack)
                {
                    if (open.Collapsed)
                    {
                        isHidden = true;
                        break;
                    }
                }
                if (levels.Count == 0 || levels[^1] != level || hidden[^1] != isHidden)
                {
                    starts.Add(position);
                    levels.Add(level);
                    hidden.Add(isHidden);
                }
            }

            var summaries = new List<int>();
            foreach (var span in spans)
            {
                if (span.Collapsed && span.Last + 1 < limit)
                {
                    summaries.Add(span.Last + 1);
                }
            }
            summaries.Sort();
            // Deduplicate summary indexes (nested collapsed groups can share one summary).
            int write = 0;
            for (int i = 0; i < summaries.Count; i++)
            {
                if (i == 0 || summaries[i] != summaries[i - 1])
                {
                    summaries[write++] = summaries[i];
                }
            }
            summaries.RemoveRange(write, summaries.Count - write);

            return new OutlineIndex(starts, levels, hidden, summaries, limit);
        }
    }
}
