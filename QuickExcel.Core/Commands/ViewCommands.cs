using QuickExcel.Domain;

namespace QuickExcel.Core;

public sealed class SetSheetViewCommand(SheetId sheetId, WorksheetView view) : DocumentCommand
{
    internal override CommandDraft Prepare(WorkbookSnapshot snapshot)
    {
        var old = snapshot.GetSheet(sheetId);
        if (old.View == view) return new(snapshot, [], false);
        return new(snapshot.WithSheets(snapshot.Sheets.Select(s => s.Id == sheetId ? s.WithView(view) : s)), [], true, CalculationUnchanged: true);
    }
}

public sealed class SetActiveSheetCommand(SheetId sheetId) : DocumentCommand
{
    internal override CommandDraft Prepare(WorkbookSnapshot snapshot)
    {
        var sheet = snapshot.GetSheet(sheetId);
        if (sheet.Visibility != SheetVisibility.Visible) throw new InvalidOperationException(MessageText.Get("不能激活隐藏工作表。"));
        if (snapshot.ActiveSheetId == sheetId) return new(snapshot, [], false);
        return new(snapshot.WithActiveSheet(sheetId), [], false, CalculationUnchanged: true);
    }
}

internal sealed class SelectRangeCommand(SheetId sheetId, CellRectangle range) : DocumentCommand
{
    internal override CommandDraft Prepare(WorkbookSnapshot snapshot)
    {
        var sheet = snapshot.GetSheet(sheetId);
        if (sheet.Visibility != SheetVisibility.Visible) throw new InvalidOperationException(MessageText.Get("不能激活隐藏工作表。"));
        var cell = new CellPosition(range.Top, range.Left);
        new SheetSelection(cell, range).Validate();
        var area = range;
        if (!sheet.MergedCells.IsEmpty)
        {
            var merges = sheet.MergedCells.Select(CellRectangle.Parse).ToArray();
            CellRectangle previous;
            do
            {
                previous = area;
                foreach (var merge in merges)
                {
                    if (!ValidationSafety.Overlaps(merge, area)) continue;
                    if (merge.Contains(range.Top, range.Left)) cell = new(merge.Top, merge.Left);
                    area = new(Math.Min(area.Top, merge.Top), Math.Min(area.Left, merge.Left),
                        Math.Max(area.Bottom, merge.Bottom), Math.Max(area.Right, merge.Right));
                }
            } while (previous != area);
        }
        if (!ProtectionSafety.CanSelect(snapshot, sheet, cell.Row, cell.Column))
            throw new InvalidOperationException(MessageText.Get("工作表已保护，此操作未被允许；工作簿未修改。"));
        var view = sheet.View.WithActiveCell(cell, area);
        if (view != sheet.View)
            snapshot = snapshot.WithSheets(snapshot.Sheets.Select(s => s.Id == sheetId ? s.WithView(view) : s));
        if (snapshot.ActiveSheetId != sheetId) snapshot = snapshot.WithActiveSheet(sheetId);
        return new(snapshot, [], false, CalculationUnchanged: true);
    }
}

public sealed class SetSheetVisibilityCommand(SheetId sheetId, SheetVisibility visibility) : DocumentCommand
{
    internal override CommandDraft Prepare(WorkbookSnapshot snapshot)
    {
        var old = snapshot.GetSheet(sheetId);
        if (old.Visibility == visibility) return new(snapshot, [], false);
        return new(snapshot.WithSheets(snapshot.Sheets.Select(s => s.Id == sheetId ? s.WithVisibility(visibility) : s)), [], true, CalculationUnchanged: true);
    }
}

public sealed class SetSheetGridLinesCommand(SheetId sheetId, bool showGridLines) : DocumentCommand
{
    internal override CommandDraft Prepare(WorkbookSnapshot snapshot)
    {
        var old = snapshot.GetSheet(sheetId);
        if (old.ShowGridLines == showGridLines) return new(snapshot, [], false);
        return new(snapshot.WithSheets(snapshot.Sheets.Select(s => s.Id == sheetId ? s.WithShowGridLines(showGridLines) : s)), [], false, CalculationUnchanged: true);
    }
}
