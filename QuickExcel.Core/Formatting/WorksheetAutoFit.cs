using System.Collections.Immutable;
using QuickExcel.Domain;

namespace QuickExcel.Core;

/// <summary>One auto-fit operation shares a text-layout cache for a single axis and display scale.</summary>
public interface IAutoFitMeasurer : IDisposable
{
    double Measure(string text, StyleDefinition style, RichCellText? richText, double columnPixels, int iconPixels);
}

public static class WorksheetAutoFit
{
    /// <summary>Return the fitted pixel sizes of axes with visible, unmerged content inside the range.</summary>
    public static Dictionary<int, double> Measure(WorkbookSnapshot snapshot, WorksheetSnapshot sheet, CellRectangle range,
        SheetAxis axis, IAutoFitMeasurer measurer, Func<CellPosition, bool> visible,
        Func<WorkbookSnapshot, WorksheetSnapshot, int, int, StyleDefinition>? resolveStyle,
        Func<WorkbookSnapshot, WorksheetSnapshot, int, int, ConditionalCellVisual?>? resolveVisual,
        Action<CellReadData>? onRead = null, CancellationToken cancellation = default)
    {
        bool row = axis == SheetAxis.Row;
        var sizes = new Dictionary<int, double>();
        var merges = sheet.MergedCells.Select(CellRectangle.Parse).Where(m => ValidationSafety.Overlaps(m, range))
            .Select(m => new RangeStyle(m, 0)).ToImmutableArray();
        var merged = merges.IsEmpty ? null : RangeStyleIndex.For(merges);
        foreach (var (position, cell) in Candidates())
        {
            cancellation.ThrowIfCancellationRequested();
            if (!range.Contains(position.Row, position.Column) || !visible(position) || merged?.Find(position.Row, position.Column) is not null) continue;
            onRead?.Invoke(cell);
            var style = resolveStyle?.Invoke(snapshot, sheet, position.Row, position.Column) ?? snapshot.Styles[cell.StyleId];
            var visual = resolveVisual?.Invoke(snapshot, sheet, position.Row, position.Column);
            var text = visual?.HideValue == true ? "" : CellDisplayFormatter.Format(cell.Value, style, snapshot.DateSystem);
            var icon = visual?.Icon is null ? 0 : 21;
            if (text.Length == 0 && icon == 0) continue;
            var size = measurer.Measure(text, style, cell.RichText, row ? DrawingGeometry.ColumnSize(sheet, position.Column) : 0, icon);
            var index = row ? position.Row : position.Column;
            sizes[index] = Math.Max(sizes.GetValueOrDefault(index), size);
        }
        return sizes;

        IEnumerable<KeyValuePair<CellPosition, CellReadData>> Candidates()
        {
            if (range.Count >= sheet.Cells.Count)
            {
                foreach (var pair in sheet.Cells.EnumerateViews()) yield return pair;
            }
            else
            {
                for (var r = range.Top; r <= range.Bottom; r++)
                {
                    cancellation.ThrowIfCancellationRequested();
                    for (var c = range.Left; c <= range.Right; c++)
                    {
                        var cell = sheet.Cells.GetView(new(r, c));
                        if (cell.Present) yield return new(new(r, c), cell);
                    }
                }
            }
        }
    }
}
