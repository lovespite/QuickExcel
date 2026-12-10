using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Rendering.Skia;

/// <summary>Fits cells with the same shaped glyphs, wrapping and rotation used to draw them.</summary>
public sealed class SkiaAutoFit(SkiaRenderer renderer, SheetAxis axis, double scale) : IAutoFitMeasurer
{
    private readonly Dictionary<(string Text, StyleDefinition Style, RichCellText? Rich, double Width, int Icon), double> _cache = [];
    private bool _ownsRenderer;

    public static SkiaAutoFit Create(SheetAxis axis) => new(new SkiaRenderer(), axis, 1) { _ownsRenderer = true };

    public double Measure(string text, StyleDefinition style, RichCellText? richText, double columnPixels, int iconPixels)
    {
        var key = (text, style, richText, columnPixels, iconPixels);
        if (_cache.TryGetValue(key, out var size)) return size;
        bool row = axis == SheetAxis.Row;
        var width = row ? Math.Max(1, Math.Round(columnPixels * scale) / scale - 4 - iconPixels) : double.PositiveInfinity;
        using var layout = renderer.Layout(new(text, style with { FontName = style.FontName ?? "Microsoft YaHei UI" }, width, richText, 14));
        size = row ? Math.Max(layout.Metrics.RotatedHeight + 3, iconPixels == 0 ? 0 : 20)
            : layout.Metrics.RotatedWidth + layout.Indent + 6 + iconPixels;
        size = Math.Clamp(Math.Ceiling(size * scale) / scale, row ? 1 : 12, 10000);
        if (_cache.Count < 4096) _cache[key] = size;
        return size;
    }

    public void Dispose() { if (_ownsRenderer) renderer.Dispose(); }
}
