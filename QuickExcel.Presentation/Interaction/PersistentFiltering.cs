using System.Collections.Immutable;
using System.Globalization;
using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Presentation;

public static class PersistentFiltering
{
    /// <summary>
    /// A single cell uses its current region. A selected header row keeps its columns and
    /// extends down through connected records; explicit multi-row ranges keep their bounds.
    /// </summary>
    public static CellRectangle ResolveRange(WorksheetSnapshot sheet, CellRectangle selection, CellPosition active)
    {
        if (SelectionPlanning.IsWholeColumn(selection) || SelectionPlanning.IsWholeRow(selection))
            return SortPlanning.WholeAxisRegion(sheet, selection, active);
        if (selection.Count == 1) return SortPlanning.CurrentRegion(sheet, selection.Top, selection.Left);
        if (selection.Rows != 1) return selection;

        // Any populated cell in the selected columns keeps a record connected, including
        // formulas with blank results. Formatting and neighboring blocks do not extend it.
        var rows = sheet.Cells.Where(p => p.Key.Row > selection.Top && p.Key.Column >= selection.Left && p.Key.Column <= selection.Right &&
                (p.Value.Content.Kind == CellContentKind.Formula || p.Value.Value.Kind != CellValueKind.Blank))
            .Select(p => p.Key.Row).ToHashSet();
        var bottom = selection.Bottom;
        while (bottom < WorkbookLimits.MaxRows - 1 && rows.Contains(bottom + 1)) bottom++;
        return selection with { Bottom = bottom };
    }

    public static AutoFilterColumn Convert(ColumnFilter filter, ExcelDateSystem system)
    {
        if (filter.Stored is { } stored) return stored;
        filter.Validate();
        if (filter.Values is { } values) return new(values.Where(v => v.Kind != CellValueKind.Blank && !(v.Kind == CellValueKind.Text && v.TextValue.Length == 0))
            .Select(v => v.Kind == CellValueKind.Text ? v.TextValue : WorksheetFilterEngine.ValueLabel(v, new(), system)).Order(StringComparer.OrdinalIgnoreCase),
            values.Any(v => v.Kind == CellValueKind.Blank || v.Kind == CellValueKind.Text && v.TextValue.Length == 0));
        AutoFilterCondition Condition(FilterTerm term)
        {
            if (term.Operator >= FilterOperator.ExcelEquals) return new((AutoFilterComparison)(term.Operator - FilterOperator.ExcelEquals), term.Operand);
            var text = term.Operator == FilterOperator.TextEquals ? term.Operand.Replace("*", "~*").Replace("?", "~?") : WorksheetFilterEngine.EscapeWildcard(term.Operand);
            if (term.Operator <= FilterOperator.TextEndsWith)
                return new(AutoFilterComparison.Equal, term.Operator switch { FilterOperator.TextContains => "*" + text + "*", FilterOperator.TextStartsWith => text + "*", FilterOperator.TextEndsWith => "*" + text, _ => text });
            if (term.Operator is FilterOperator.DateOnOrAfter or FilterOperator.DateOnOrBefore)
            {
                var date = DateTime.ParseExact(term.Operand, "yyyy-MM-dd", CultureInfo.InvariantCulture);
                var serial = ExcelSerialDate.FromDateTime(date, system).Serial;
                return new(term.Operator == FilterOperator.DateOnOrAfter ? AutoFilterComparison.GreaterThanOrEqual : AutoFilterComparison.LessThan,
                    (term.Operator == FilterOperator.DateOnOrAfter ? serial : serial + 1).ToString("R", CultureInfo.InvariantCulture));
            }
            return new(term.Operator switch { FilterOperator.NumberEquals => AutoFilterComparison.Equal, FilterOperator.Greater => AutoFilterComparison.GreaterThan,
                FilterOperator.GreaterOrEqual => AutoFilterComparison.GreaterThanOrEqual, FilterOperator.Less => AutoFilterComparison.LessThan, _ => AutoFilterComparison.LessThanOrEqual }, term.Operand);
        }
        return new(first: filter.First is null ? null : Condition(filter.First), second: filter.Second is null ? null : Condition(filter.Second), useAnd: filter.Second is not null && !filter.UseOr);
    }

    public static ColumnFilter Restore(AutoFilterColumn column) => new(First: column.First is null ? null : new((FilterOperator)((int)FilterOperator.ExcelEquals + (int)column.First.Comparison), column.First.Operand),
        Second: column.Second is null ? null : new((FilterOperator)((int)FilterOperator.ExcelEquals + (int)column.Second.Comparison), column.Second.Operand), UseOr: !column.UseAnd, Stored: column);

    public static IReadOnlyList<FilterCandidate> Candidates(WorkbookSnapshot snapshot, WorksheetSnapshot sheet, int column, int? tableId = null)
    {
        var table = tableId is { } id ? sheet.Data.Tables.Single(t => t.Id == id) : null;
        var filter = (table is null ? sheet.Data.Filter : table.Filter) ?? throw new InvalidOperationException(UiText.Get("筛选区域已失效。"));
        var remaining = filter.Columns.ContainsKey(column) ? new WorksheetAutoFilter(filter.Range, filter.Columns.Remove(column)) : filter;
        var other = sheet.WithData(table is null ? sheet.Data with { Filter = remaining } : sheet.Data with { Tables = sheet.Data.Tables.Replace(table, table.WithFilter(remaining)) });
        var hidden = WorksheetFilterEngine.Evaluate(other, snapshot.Styles, snapshot.DateSystem, snapshot.Revision);
        var selected = filter.Columns.GetValueOrDefault(column);
        var selectedHidden = selected?.Top is null ? null : WorksheetFilterEngine.Evaluate(sheet, snapshot.Styles, snapshot.DateSystem, snapshot.Revision);
        var match = selected is null || selected.Top is not null ? null : WorksheetFilterEngine.Compile(selected);
        var values = new Dictionary<(CellValue Key, AutoFilterDateGroup? Date, bool CalendarNumber), FilterCandidate>();
        var missingLabels = selected?.Values?.ToHashSet(StringComparer.OrdinalIgnoreCase);
        long characters = 0;
        void Add(CellValue key, string label, bool on, int count, AutoFilterDateGroup? date = null, bool calendarNumber = false)
        {
            var identity = (key, date, calendarNumber);
            if (values.TryGetValue(identity, out var old)) { values[identity] = old with { Count = old.Count + count, Selected = old.Selected || on }; return; }
            characters += label.Length;
            if (characters > DataFilterEngine.MaxCandidateCharacters) throw new InvalidOperationException(UiText.Get("筛选候选文本过大，请缩小区域。"));
            values.Add(identity, new(key, label, count, on, date, calendarNumber));
        }
        for (var row = filter.Range.Top + 1; row <= filter.Range.Bottom; row++)
        {
            var cell = sheet.GetCell(row, column);
            if (cell?.Content.Kind == CellContentKind.Formula && (cell.Calculation?.Value is null || cell.Calculation.InputRevision != snapshot.Revision || cell.Calculation.State is not (CalculationState.Fresh or CalculationState.Error)))
                throw new InvalidOperationException(UiText.Get("候选列含待重算公式，请先重算。"));
            var excluded = hidden.Contains(row);
            if (excluded && selected?.Values is null) continue;
            var value = cell?.Value ?? CellValue.Blank; var style = TablePresentation.NumberStyle(sheet, snapshot.Styles, row, column);
            var calendar = WorksheetFilterEngine.CalendarDay(value, style, snapshot.DateSystem);
            // Retain selected calendar days hidden by another column, just like stored labels.
            if (excluded && (calendar is null || match?.Invoke(value, style, snapshot.DateSystem) != true)) continue;
            var blank = value.Kind == CellValueKind.Blank || value.Kind == CellValueKind.Text && value.TextValue.Length == 0;
            var label = blank ? UiText.Get("(空白)") : WorksheetFilterEngine.ValueLabel(value, style, snapshot.DateSystem);
            var date = calendar is { } d ? new AutoFilterDateGroup(d.Year, d.Month, d.Day) :
                value.Kind == CellValueKind.Text ? InferDate(value.TextValue) : null;
            if (!blank) missingLabels?.Remove(label);
            Add(blank ? CellValue.Blank : CellValue.FromText(label), label, selectedHidden is null ? match?.Invoke(value, style, snapshot.DateSystem) ?? true : !selectedHidden.Contains(row),
                excluded ? 0 : 1, date, calendar is not null);
        }
        if (missingLabels is not null) foreach (var label in missingLabels) Add(CellValue.FromText(label), label, true, 0, InferDate(label));
        if (selected?.IncludeBlank == true) Add(CellValue.Blank, UiText.Get("(空白)"), true, 0);
        return values.Values.OrderBy(c => c.Date is null).ThenBy(c => c.Date?.Year).ThenBy(c => c.Date?.Month).ThenBy(c => c.Date?.Day)
            .ThenBy(c => c.Key.Kind == CellValueKind.Blank).ThenBy(c => c.Label, StringComparer.OrdinalIgnoreCase).ToArray();
    }

    public static AutoFilterDateGroup? InferDate(string label) => CalendarFilter.ParseText(label) is { } date
        ? new(date.Year, date.Month, date.Day) : null;
}
