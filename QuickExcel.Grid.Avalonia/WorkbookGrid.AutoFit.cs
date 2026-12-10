using Avalonia.Controls;
using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.Rendering.Skia;

namespace QuickExcel.Grid.Avalonia;

public sealed partial class WorkbookGrid
{
    /// <summary>Measure displayed, unmerged content on the entire visible axis, including offscreen cells.</summary>
    public double MeasureAutoFit(SheetAxis axis, int index)
    {
        var row = axis == SheetAxis.Row;
        var range = row ? new CellRectangle(index, 0, index, WorkbookLimits.MaxColumns - 1)
            : new CellRectangle(0, index, WorkbookLimits.MaxRows - 1, index);
        var scale = (TopLevel.GetTopLevel(this)?.RenderScaling ?? 1) * _zoom;
        using var measurer = new SkiaAutoFit(Renderer, axis, scale);
        var sizes = WorksheetAutoFit.Measure(_snapshot!, Sheet, range, axis, measurer,
            p => _rows.Cell(p.Row) is not null && _columns.Cell(p.Column) is not null, ResolveStyle, ResolveConditionalVisual);
        return sizes.TryGetValue(index, out var pixels) ? pixels :
            Math.Clamp(row ? Sheet.DefaultRowHeight ?? 31 : DrawingGeometry.ColumnSize(Sheet, index), row ? 1 : 12, 10000);
    }
}
