using System.Collections.Immutable;
using QuickExcel.Domain;

namespace QuickExcel.Core;

/// <summary>Sweep rectangle boundaries, visiting uniform tiles without expanding their area.</summary>
internal sealed class FormatPartition
{
    private readonly SortedDictionary<int, List<(int Left, int End, int Delta)>> _events = new();

    private List<(int Left, int End, int Delta)> At(int row)
    {
        if (!_events.TryGetValue(row, out var events)) _events.Add(row, events = []);
        return events;
    }

    internal void Add(CellRectangle range, bool edges = false)
    {
        void AddSpan(int top, int left, int bottom, int right)
        {
            At(Math.Max(0, top)).Add((Math.Max(0, left), Math.Min(WorkbookLimits.MaxColumns, right + 1), 1));
            At(Math.Min(WorkbookLimits.MaxRows, bottom + 1)).Add((Math.Max(0, left), Math.Min(WorkbookLimits.MaxColumns, right + 1), -1));
        }
        AddSpan(range.Top, range.Left, range.Bottom, range.Right);
        if (!edges) return;
        // Neighbor membership can change one position before or after any boundary.
        AddSpan(range.Top - 1, range.Left, range.Bottom - 1, range.Right);
        AddSpan(range.Top + 1, range.Left, range.Bottom + 1, range.Right);
        AddSpan(range.Top, range.Left - 1, range.Bottom, range.Right - 1);
        AddSpan(range.Top, range.Left + 1, range.Bottom, range.Right + 1);
    }

    internal void SplitRows(IEnumerable<int> boundaries)
    {
        foreach (var row in boundaries) At(row);
    }

    internal void Visit(Action<CellRectangle> visit, IEnumerable<int>? columnBoundaries = null)
    {
        var cuts = new SortedDictionary<int, (int Uses, int Coverage)>();
        void Cut(int column, int uses, int coverage)
        {
            var previous = cuts.GetValueOrDefault(column);
            if (previous.Uses + uses == 0) cuts.Remove(column);
            else cuts[column] = (previous.Uses + uses, previous.Coverage + coverage);
        }
        if (columnBoundaries is not null)
            foreach (var column in columnBoundaries) Cut(column, 1, 0);
        var top = 0;
        var active = 0;
        long work = 0;
        foreach (var (end, events) in _events)
        {
            if (active > 0)
            {
                work += cuts.Count;
                if (work > 8_000_000) throw TooComplex();
                int left = 0, coverage = 0;
                foreach (var (column, cut) in cuts)
                {
                    if (coverage > 0) visit(new(top, left, end - 1, column - 1));
                    coverage += cut.Coverage;
                    left = column;
                }
            }
            foreach (var (left, right, delta) in events)
            {
                Cut(left, delta, delta);
                Cut(right, delta, -delta);
                active += delta;
            }
            top = end;
        }
    }

    internal static InvalidOperationException TooComplex() =>
        new(MessageText.Get("格式区域过于零散，请简化选区或已有格式。整批操作未应用。"));

    /// <summary>Join adjacent horizontal spans, then extend matching spans vertically.</summary>
    internal sealed class Builder
    {
        private readonly List<RangeStyle> _rectangles = [];
        private readonly Dictionary<(int Left, int Right, int Id), int> _last = new();
        private RangeStyle? _pending;

        internal void Add(CellRectangle tile, int id)
        {
            if (_pending is { } prior && prior.StyleId == id && prior.Range.Top == tile.Top &&
                prior.Range.Bottom == tile.Bottom && prior.Range.Right + 1 == tile.Left)
            {
                _pending = prior with { Range = prior.Range with { Right = tile.Right } };
                return;
            }
            Flush();
            _pending = new(tile, id);
        }

        private void Flush()
        {
            if (_pending is not { } span) return;
            var key = (span.Range.Left, span.Range.Right, span.StyleId);
            if (_last.TryGetValue(key, out var index) && _rectangles[index].Range.Bottom + 1 == span.Range.Top)
                _rectangles[index] = span with { Range = span.Range with { Top = _rectangles[index].Range.Top } };
            else
            {
                if (_rectangles.Count == WorkbookLimits.MaxRangeStyles) throw TooComplex();
                _last[key] = _rectangles.Count;
                _rectangles.Add(span);
            }
            _pending = null;
        }

        internal ImmutableArray<RangeStyle> Finish()
        {
            Flush();
            return [.. _rectangles];
        }
    }
}
