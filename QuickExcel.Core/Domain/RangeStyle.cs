using System.Collections.Immutable;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using QuickExcel.Core;

namespace QuickExcel.Domain;

/// <summary>A resolved style inherited by cells without direct formatting. Ranges may not overlap.</summary>
public readonly record struct RangeStyle(CellRectangle Range, int StyleId);

// Partition columns by their midpoint. Rectangles crossing a given midpoint
// have disjoint row spans, so a point query needs only one binary search per
// level. Each rectangle is stored once, regardless of its width or height.
internal sealed class RangeStyleIndex
{
    private static readonly ConditionalWeakTable<RangeStyle[], RangeStyleIndex> Cache = new();
    private readonly Dictionary<int, RangeStyle[]> _bands;
    private readonly RangeStyle? _single;
    internal int MaximumId { get; }
    internal int UsedRowCount { get; }
    internal int UsedColumnCount { get; }
    internal long Bytes { get; }

    internal static RangeStyleIndex For(ImmutableArray<RangeStyle> ranges)
    {
        if (ranges.IsDefault || ranges.Length > WorkbookLimits.MaxRangeStyles)
            throw new ArgumentException(MessageText.Get("区域格式数量超限。"), nameof(ranges));
        return Cache.GetValue(ImmutableCollectionsMarshal.AsArray(ranges)!, static array => new(array));
    }

    private RangeStyleIndex(RangeStyle[] ranges)
    {
        var bands = new Dictionary<int, List<RangeStyle>>();
        var nextFree = new int[WorkbookLimits.MaxColumns];
        foreach (var style in ranges.OrderBy(s => s.Range.Top))
        {
            var r = style.Range;
            WorkbookLimits.ValidatePosition(r.Top, r.Left);
            WorkbookLimits.ValidatePosition(r.Bottom, r.Right);
            if (r.Top > r.Bottom || r.Left > r.Right || style.StyleId < 0)
                throw new ArgumentException(MessageText.Get("区域格式无效。"), nameof(ranges));
            var occupied = nextFree.AsSpan(r.Left, r.Columns);
            if (occupied.ContainsAnyInRange(r.Top + 1, WorkbookLimits.MaxRows))
                throw new ArgumentException(MessageText.Get("区域格式不能重叠。"), nameof(ranges));
            occupied.Fill(r.Bottom + 1);
            MaximumId = Math.Max(MaximumId, style.StyleId);
            int left = 0, right = WorkbookLimits.MaxColumns - 1;
            while (true)
            {
                var mid = (left + right) / 2;
                if (mid < r.Left) left = mid + 1;
                else if (mid > r.Right) right = mid - 1;
                else
                {
                    if (!bands.TryGetValue(mid, out var band)) bands.Add(mid, band = []);
                    band.Add(style);
                    break;
                }
            }
        }
        _bands = bands.ToDictionary(p => p.Key, p => p.Value.ToArray());
        if (ranges.Length == 1) _single = ranges[0];
        Bytes = 256L + 96L * bands.Count + 40L * ranges.Length;
        // Like whole-axis defaults, formats spanning an entire dimension
        // (possibly split into border and interior bands) do not extend it.
        UsedRowCount = Extent(ranges, true);
        UsedColumnCount = Extent(ranges, false);
    }

    private static int Extent(RangeStyle[] ranges, bool rows)
    {
        int Start(CellRectangle r) => rows ? r.Top : r.Left;
        int End(CellRectangle r) => rows ? r.Bottom : r.Right;
        int First(CellRectangle r) => rows ? r.Left : r.Top;
        int Last(CellRectangle r) => rows ? r.Right : r.Bottom;
        if (ranges.Length == 0) return 0;
        var limit = rows ? WorkbookLimits.MaxRows : WorkbookLimits.MaxColumns;
        var end = ranges.Max(s => End(s.Range)) + 1;
        if (end != limit || ranges.All(s => Start(s.Range) != 0)) return end;
        if (ranges.All(s => Start(s.Range) == 0 && End(s.Range) == limit - 1)) return 0;

        // Perpendicular strips touching both ends are axis defaults. A
        // finite rectangle alongside such a strip still extends the sheet.
        // At either end these intervals are disjoint, so each flag is set
        // at most once per row/column, independent of the formatted area.
        var finite = new int[ranges.Max(s => Last(s.Range)) + 2];
        foreach (var (r, _) in ranges)
        {
            var flags = (Start(r) == 0 ? 1 : 0) | (End(r) == limit - 1 ? 2 : 0);
            if (flags == 0) continue;
            for (int i = First(r); i <= Last(r); i++) finite[i + 1] |= flags;
        }
        for (int i = 1; i < finite.Length; i++)
            finite[i] = finite[i - 1] + (finite[i] == 3 ? 0 : 1);
        var used = 0;
        foreach (var (r, _) in ranges)
            if (finite[Last(r) + 1] > finite[First(r)]) used = Math.Max(used, End(r) + 1);
        return used;
    }

    internal int? Find(int row, int column)
    {
        if (_single is { } single) return single.Range.Contains(row, column) ? single.StyleId : null;
        if (_bands.Count == 0) return null;
        int left = 0, right = WorkbookLimits.MaxColumns - 1;
        while (left <= right)
        {
            var mid = (left + right) / 2;
            if (_bands.TryGetValue(mid, out var band))
            {
                int low = 0, high = band.Length - 1;
                while (low <= high)
                {
                    var i = (low + high) / 2;
                    var item = band[i];
                    if (item.Range.Top > row) high = i - 1;
                    else if (item.Range.Bottom < row) low = i + 1;
                    else
                    {
                        if (column >= item.Range.Left && column <= item.Range.Right) return item.StyleId;
                        break;
                    }
                }
            }
            if (column < mid) right = mid - 1;
            else if (column > mid) left = mid + 1;
            else break;
        }
        return null;
    }
}
