using System.Collections.Immutable;
using QuickExcel.Domain;

namespace QuickExcel.Core;

internal static class ShiftRangeStyles
{
    internal static ImmutableArray<RangeStyle> Map(WorkbookSnapshot book, WorksheetSnapshot sheet,
        ShiftAxisCommand shift, Func<int, int, (int Start, int End)?> interval)
    {
        var styles = sheet.Data.RangeStyles;
        if (styles.IsEmpty) return styles;
        bool rows = shift.Axis == SheetAxis.Row;
        int last = (rows ? WorkbookLimits.MaxRows : WorkbookLimits.MaxColumns) - 1;
        int Start(CellRectangle r) => rows ? r.Top : r.Left;
        int End(CellRectangle r) => rows ? r.Bottom : r.Right;
        int Across(CellRectangle r) => rows ? r.Left : r.Top;
        int Width(CellRectangle r) => rows ? r.Columns : r.Rows;

        // A default may now consist of several tiles after an individual edit.
        // Since they don't overlap, their summed lengths prove complete coverage.
        var size = styles.Max(s => Across(s.Range) + Width(s.Range));
        var covered = new int[size + 1];
        var firstEdge = new int[size + 1];
        var lastEdge = new int[size + 1];
        foreach (var (r, id) in styles)
        {
            int a = Across(r), b = a + Width(r), length = End(r) - Start(r) + 1;
            covered[a] += length;
            covered[b] -= length;
            var style = book.Styles[id];
            if (End(r) == 0 && (rows ? style.TopBorder : style.LeftBorder) != 0)
                firstEdge.AsSpan(a + 1, b - a).Fill(1);
            if (Start(r) == last && (rows ? style.BottomBorder : style.RightBorder) != 0)
                lastEdge.AsSpan(a + 1, b - a).Fill(1);
        }
        int total = 0, full = 0;
        for (int i = 0; i < size; i++)
        {
            total += covered[i];
            covered[i] = full;
            var complete = total == last + 1;
            if (complete) full++;
            // An outside-only border can have an unformatted interior.
            bool borders = complete || firstEdge[i + 1] != 0 && lastEdge[i + 1] != 0;
            firstEdge[i + 1] = firstEdge[i] + (borders ? firstEdge[i + 1] : 0);
            lastEdge[i + 1] = lastEdge[i] + (borders ? lastEdge[i + 1] : 0);
        }
        covered[size] = full;

        var result = ImmutableArray.CreateBuilder<RangeStyle>(styles.Length);
        foreach (var style in styles)
        {
            var r = style.Range;
            int a = Across(r), width = Width(r), start = Start(r), end = End(r);
            bool EntireStrip(int[] prefix) => prefix[a + width] - prefix[a] == width;
            var complete = EntireStrip(covered);
            int first = EntireStrip(firstEdge) ? 1 : 0;
            int terminal = EntireStrip(lastEdge) ? last - 1 : last;
            if (end < first || start > terminal || start == 0 && end == last)
            {
                result.Add(style);
                continue;
            }
            var mapped = interval(start, end);
            if (mapped is null)
            {
                if (!complete || end != terminal) continue;
                // Deleting the remaining tail opens blank rows/columns at
                // the bottom/right. They retain the same axis default.
                mapped = (shift.Index, terminal);
            }
            var (lo, hi) = mapped.Value;
            if (!shift.Delete && end == shift.Index - 1) hi += shift.Count;
            if (complete)
            {
                if (start == first) lo = first;
                if (end == terminal) hi = terminal;
            }
            lo = Math.Max(first, lo);
            if (hi < lo && shift.Delete) continue;
            if (hi > terminal || hi < lo)
                throw new ArgumentException(MessageText.Get("结构编辑会使区域格式越界，操作未应用。"));
            result.Add(style with { Range = rows ? r with { Top = lo, Bottom = hi } : r with { Left = lo, Right = hi } });
        }
        return result.SequenceEqual(styles) ? styles : result.ToImmutable();
    }
}
