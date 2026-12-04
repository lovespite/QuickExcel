using QuickExcel.Domain;

namespace QuickExcel.Presentation;

/// <summary>Plans sparse formatting separately from operations that must enumerate cells.</summary>
public static class SelectionPlanning
{
    public static bool IsWholeColumn(CellRectangle range) => range.Top == 0 && range.Bottom == WorkbookLimits.MaxRows - 1;
    public static bool IsWholeRow(CellRectangle range) => range.Left == 0 && range.Right == WorkbookLimits.MaxColumns - 1;

    public static CellRectangle[] FormatRanges(IEnumerable<CellRectangle> ranges, IEnumerable<int> filteredRows)
    {
        var hidden = filteredRows.Order().ToArray();
        if (hidden.Length == 0) return ranges.ToArray();
        var result = new List<CellRectangle>();
        void Add(CellRectangle span)
        {
            if (result.Count == WorkbookLimits.MaxRangeStyles) throw new ArgumentException(UiText.Get("区域格式数量超限。"));
            result.Add(span);
        }
        foreach (var range in ranges)
        {
            var top = range.Top;
            var index = Array.BinarySearch(hidden, top);
            for (var i = index < 0 ? ~index : index; i < hidden.Length && hidden[i] <= range.Bottom; i++)
            {
                if (top < hidden[i]) Add(range with { Top = top, Bottom = hidden[i] - 1 });
                top = hidden[i] + 1;
            }
            if (top <= range.Bottom) Add(range with { Top = top });
        }
        return result.ToArray();
    }

    public static CellRectangle BoundToUsedCells(WorksheetSnapshot sheet, CellRectangle range)
    {
        var columns = IsWholeColumn(range); var rows = IsWholeRow(range);
        if (!columns && !rows) return range;
        var bottom = 0; var right = 0;
        foreach (var position in sheet.Cells.Keys.Concat(sheet.Annotations.Links.Keys).Concat(sheet.Annotations.Notes.Keys))
        {
            if (!range.Contains(position.Row, position.Column)) continue;
            bottom = Math.Max(bottom, position.Row); right = Math.Max(right, position.Column);
        }
        return range with { Bottom = columns ? bottom : range.Bottom, Right = rows ? right : range.Right };
    }
}
