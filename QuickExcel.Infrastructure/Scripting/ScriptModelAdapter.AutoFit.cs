using System.Collections.Immutable;
using QuickExcel.Calculation;
using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Runtime;

internal sealed partial class ScriptModelAdapter
{
    private static double ColumnWidth(double pixels) => Math.Max(.01, (pixels - 5) / 7);

    private void AutoFit(SheetId id, CellRectangle range, SheetAxis axis)
    {
        if (autoFit is null) throw Unsupported("当前宿主未配置自动调整行列尺寸所需的字体度量。");
        Model.PrepareSparseValueRead(cancellation);
        var snapshot = Model.ValueView;
        var sheet = snapshot.GetSheet(id);
        var filtered = WorksheetFilterEngine.Evaluate(snapshot, id, cancellationToken: cancellation);
        bool Visible(CellPosition p) => sheet.Rows.GetValueOrDefault(p.Row)?.Hidden != true && !filtered.Contains(p.Row)
            && sheet.Columns.GetValueOrDefault(p.Column)?.Hidden != true;
        void Read(CellReadData cell) { Spend(1, false); EnsureReadable(cell.SpecialCell); }
        using var measurer = autoFit(axis);
        var sizes = WorksheetAutoFit.Measure(snapshot, sheet, range, axis, measurer, Visible,
            ConditionalPresentation.GetStyle, ConditionalPresentation.GetVisual, Read, cancellation);
        var row = axis == SheetAxis.Row;
        if (row)
        {
            // An empty row reverts to the sheet's default height. Preserve hidden rows and their stored heights.
            foreach (var (index, metadata) in sheet.Rows)
                if (index >= range.Top && index <= range.Bottom && metadata.Height.HasValue && !metadata.Hidden && !filtered.Contains(index))
                    sizes.TryAdd(index, sheet.DefaultRowHeight ?? 31);
        }
        var changes = ImmutableDictionary.CreateBuilder<int, double>();
        foreach (var (i, measured) in sizes)
        {
            cancellation.ThrowIfCancellationRequested();
            // Excel stores at most 409 points per row and 255 character units per column.
            var pixels = Math.Min(measured, row ? 409d / .75 : 255 * 7 + 5);
            if (pixels == (row ? DrawingGeometry.RowSize(sheet, i) : DrawingGeometry.ColumnSize(sheet, i))) continue;
            changes.Add(i, row ? pixels : ColumnWidth(pixels));
        }
        // A full-axis selection charges only materialized cells read and dimensions actually changed.
        var cost = Math.Max(1, changes.Count);
        Spend(cost, true);
        Model.ExecuteObjectCommand(id, cost, new SetAxisMetadataCommand(id, axis, row ? range.Top : range.Left, row ? range.Rows : range.Columns)
            { Sizes = changes.ToImmutable() });
    }
}
