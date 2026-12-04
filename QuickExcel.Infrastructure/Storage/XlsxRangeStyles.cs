using System.Collections.Immutable;
using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Storage;

/// <summary>Project sparse inherited formats to Excel row, column and direct XFs only for export.</summary>
internal static class XlsxRangeStyles
{
    // Rectangles are disjoint. Between consecutive boundaries every cell inherits
    // the same XF. Count by width/height and expand only the remaining exceptions.
    private sealed record Plan(WorksheetSnapshot Sheet, ImmutableDictionary<int, ColumnMetadata> Columns,
        ImmutableDictionary<int, RowMetadata> Rows, List<(CellPosition Position, int Style)> Blanks)
    {
        internal WorksheetSnapshot Apply(CancellationToken cancellation)
        {
            var cells = Sheet.Cells.ToBuilder();
            var blanks = new Dictionary<int, CellSnapshot>();
            foreach (var (position, style) in Blanks)
            {
                cancellation.ThrowIfCancellationRequested();
                if (!blanks.TryGetValue(style, out var blank))
                    blanks.Add(style, blank = new(CellContent.FromLiteral(CellValue.Blank, style)));
                cells.Add(position, blank);
            }
            return new(Sheet.Id, Sheet.Name, cells.ToImmutable(), Rows, Columns, Sheet.MergedCells,
                Sheet.Images, Sheet.ShowGridLines, Sheet.DefaultRowHeight, Sheet.TabColor, Sheet.View,
                Sheet.Visibility, Sheet.Printing, Sheet.Annotations, Sheet.Data with { RangeStyles = [] });
        }
    }

    internal static WorkbookSnapshot Project(WorkbookSnapshot snapshot, CancellationToken cancellation)
    {
        if (!RangeStylePackage.Present(snapshot)) return snapshot;
        var remaining = WorkbookLimits.MaxCells - snapshot.Sheets.Sum(s => s.Cells.Count);
        var budget = new FileReadBudget(cancellation);
        var plans = new Dictionary<SheetId, Plan>();
        foreach (var sheet in snapshot.Sheets.Where(s => !s.Data.RangeStyles.IsEmpty))
            plans.Add(sheet.Id, Prepare(sheet, ref remaining, budget));
        return snapshot.WithSheets(snapshot.Sheets.Select(s =>
            plans.TryGetValue(s.Id, out var plan) ? plan.Apply(cancellation) : s));
    }

    // Across each full-height column, use the most frequent XF. This also
    // recognizes defaults split by borders at the two ends or by overrides.
    private static ImmutableDictionary<int, ColumnMetadata> Columns(WorksheetSnapshot sheet, CancellationToken cancellation)
    {
        var columns = sheet.Columns.ToBuilder();
        var events = sheet.Data.RangeStyles.SelectMany(v => new[] {
            (Column: v.Range.Left, v.StyleId, v.Range, Sign: 1),
            (Column: v.Range.Right + 1, v.StyleId, v.Range, Sign: -1)
        }).ToLookup(e => e.Column);
        var heights = new Dictionary<int, int>();
        var total = 0; var first = 0; var last = 0;
        for (var c = 0; c < WorkbookLimits.MaxColumns; c++)
        {
            cancellation.ThrowIfCancellationRequested();
            foreach (var e in events[c])
            {
                var delta = e.Range.Rows * e.Sign;
                var height = heights.GetValueOrDefault(e.StyleId) + delta;
                if (height == 0) heights.Remove(e.StyleId);
                else heights[e.StyleId] = height;
                total += delta;
                if (e.Range.Top == 0) first += e.Sign;
                if (e.Range.Bottom == WorkbookLimits.MaxRows - 1) last += e.Sign;
            }
            // A full column may have holes after clearing formats or skipping
            // filtered rows. Retain the old XF in those gaps during the row sweep.
            if ((first == 0 || last == 0) && total < WorkbookLimits.MaxRows - 1) continue;
            var original = sheet.Columns.GetValueOrDefault(c);
            var style = original?.StyleId ?? 0;
            var matches = heights.GetValueOrDefault(style) + WorkbookLimits.MaxRows - total;
            foreach (var pair in heights)
                if (pair.Value > matches) { style = pair.Key; matches = pair.Value; }
            if (style == (original?.StyleId ?? 0)) continue;
            original ??= new(c == 0 && sheet.Data.DefaultColumnWidth is null ? WorkbookLimits.DefaultColumnWidth(0) : null);
            var updated = original with { StyleId = style };
            if (c == 0 && sheet.Data.DefaultColumnWidth is null && updated == new ColumnMetadata(WorkbookLimits.DefaultColumnWidth(0)))
                columns.Remove(c);
            else columns[c] = updated;
        }
        return columns.ToImmutable();
    }

    private static Plan Prepare(WorksheetSnapshot sheet, ref int remaining, FileReadBudget budget)
    {
        var cancellation = budget.CancellationToken;
        var columns = Columns(sheet, cancellation);
        var rows = sheet.Rows.ToBuilder();
        var blanks = new List<(CellPosition, int)>();
        var ranges = sheet.Data.RangeStyles;
        var starts = ranges.ToLookup(v => v.Range.Top);
        var ends = ranges.ToLookup(v => v.Range.Bottom + 1);
        var rowCuts = starts.Select(g => g.Key).Concat(ends.Select(g => g.Key))
            .Concat(sheet.Rows.Where(p => p.Value.ApplyStyle).SelectMany(p => new[] { p.Key, p.Key + 1 }))
            .Append(0).Append(WorkbookLimits.MaxRows).Distinct().Order().ToArray();
        var axis = Enumerable.Range(0, WorkbookLimits.MaxColumns).Select(c => columns.GetValueOrDefault(c)?.StyleId ?? 0).ToArray();
        var prior = Enumerable.Range(0, axis.Length).Select(c => sheet.Columns.GetValueOrDefault(c)?.StyleId ?? 0).ToArray();
        var cuts = ranges.SelectMany(v => new[] { v.Range.Left, v.Range.Right + 1 })
            .Concat(Enumerable.Range(1, axis.Length - 1).Where(c => axis[c] != axis[c - 1] || prior[c] != prior[c - 1]))
            .Append(0).Append(axis.Length).Distinct().Order().ToArray();
        var active = new int[axis.Length];
        Array.Fill(active, -1);
        var counts = new Dictionary<int, int>();
        long exceptions = 0;
        var maxExceptions = remaining + sheet.Cells.Count;
        static InvalidOperationException TooLarge() => new(MessageText.Get("区域格式展开后超过 XLSX 单元格容量，请保存为 XLSQ。"));
        for (var i = 0; i + 1 < rowCuts.Length; i++)
        {
            cancellation.ThrowIfCancellationRequested();
            var top = rowCuts[i]; var end = rowCuts[i + 1];
            foreach (var item in ends[top]) active.AsSpan(item.Range.Left, item.Range.Columns).Fill(-1);
            foreach (var item in starts[top]) active.AsSpan(item.Range.Left, item.Range.Columns).Fill(item.StyleId);

            var oldRow = sheet.Rows.GetValueOrDefault(top);
            var rowStyle = oldRow?.ApplyStyle == true ? oldRow.StyleId : -1;
            int Desired(int c) => active[c] >= 0 ? active[c] : rowStyle >= 0 ? rowStyle : prior[c];
            counts.Clear();
            var columnMatches = 0; var covered = 0;
            for (var j = 0; j + 1 < cuts.Length; j++)
            {
                var c = cuts[j]; var width = cuts[j + 1] - c;
                if (active[c] >= 0) covered += width;
                var style = Desired(c);
                if (style == axis[c]) columnMatches += width;
                counts[style] = counts.GetValueOrDefault(style) + width;
            }
            if (covered == 0 && (columnMatches == axis.Length || rowStyle >= 0)) continue;
            var projected = rowStyle;
            if (covered == 0 || covered >= axis.Length - 1 || active[0] >= 0 && active[^1] >= 0 || rowStyle >= 0)
            {
                var matches = rowStyle >= 0 ? counts.GetValueOrDefault(rowStyle) : columnMatches;
                if (columnMatches > matches) { projected = -1; matches = columnMatches; }
                foreach (var pair in counts)
                    if (pair.Value > matches) { projected = pair.Key; matches = pair.Value; }
            }
            if (projected != rowStyle)
            {
                budget.Parse(256L * (end - top));
                for (var r = top; r < end; r++)
                {
                    cancellation.ThrowIfCancellationRequested();
                    var original = sheet.Rows.GetValueOrDefault(r) ?? new RowMetadata();
                    rows[r] = original with { StyleId = Math.Max(0, projected), ApplyStyle = projected >= 0 };
                }
            }
            for (var j = 0; j + 1 < cuts.Length; j++)
            {
                var left = cuts[j]; var right = cuts[j + 1];
                var desired = Desired(left);
                if (desired == (projected >= 0 ? projected : axis[left])) continue;
                exceptions += (long)(end - top) * (right - left);
                if (exceptions > maxExceptions) throw TooLarge();
                for (var r = top; r < end; r++)
                {
                    cancellation.ThrowIfCancellationRequested();
                    for (var c = left; c < right; c++)
                    {
                        var p = new CellPosition(r, c);
                        if (sheet.Cells.ContainsKey(p)) continue; // direct XFs, including explicit 0, win
                        if (--remaining < 0) throw TooLarge();
                        blanks.Add((p, desired));
                    }
                }
            }
        }
        return new(sheet, columns, rows.ToImmutable(), blanks);
    }
}
