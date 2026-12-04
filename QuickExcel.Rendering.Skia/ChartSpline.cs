using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Rendering.Skia;

internal static class ChartSpline
{
    // Uniform Catmull-Rom expressed as cubic Bezier control offsets.
    internal static double Offset(double previous, double next) => (next - previous) / 6;

    internal static (double Min, double Max) Extent(double previous, double from, double to, double next)
    {
        var min = Math.Min(from, to);
        var max = Math.Max(from, to);
        var scale = Math.Max(Math.Max(Math.Abs(previous), Math.Abs(next)), Math.Max(Math.Abs(from), Math.Abs(to)));
        if (scale == 0) return (min, max);
        var start = from / scale;
        var delta = to / scale - start;
        var m = 3 * Offset(previous / scale, to / scale);
        var n = 3 * Offset(start, next / scale);
        // y(t) = start + m*t + b*t^2 + a*t^3. Include interior stationary points.
        var a = m + n - 2 * delta;
        var b = 3 * delta - 2 * m - n;
        void Include(double t)
        {
            if (!(t > 0 && t < 1)) return;
            var value = (start + t * (m + t * (b + t * a))) * scale;
            min = Math.Min(min, value);
            max = Math.Max(max, value);
        }
        if (a == 0)
        {
            if (b != 0) Include(-m / (2 * b));
        }
        else
        {
            var discriminant = b * b - 3 * a * m;
            if (discriminant > 0)
            {
                var q = -b - Math.CopySign(Math.Sqrt(discriminant), b);
                Include(q / (3 * a));
                Include(m / q);
            }
        }
        return (min, max);
    }

    internal static (double Min, double Max, int Ticks) Axis(WorksheetChart chart, IReadOnlyList<ChartSeriesData> series,
        double min, double max, int ticks, bool xAxis = false)
    {
        var autoMin = (xAxis ? chart.XMinimum : chart.Minimum) is null;
        var autoMax = (xAxis ? chart.XMaximum : chart.Maximum) is null;
        if ((!autoMin && !autoMax) || chart.Kind is not (WorksheetChartKind.Line or WorksheetChartKind.SmoothLine or WorksheetChartKind.Scatter))
            return (min, max, ticks);
        var curved = false;
        foreach (var data in series)
        {
            var options = chart.Series[data.SeriesIndex];
            if (!options.ConnectPoints || options.LineWidth <= 0 || !(options.Smooth || chart.Kind == WorksheetChartKind.SmoothLine)) continue;
            double? Point(int i)
            {
                if ((uint)i >= data.Values.Length || data.Values[i] is null ||
                    chart.Kind == WorksheetChartKind.Scatter && data.XValues[i] is null) return null;
                return xAxis ? data.XValues[i] : data.Values[i];
            }
            for (var i = 1; i < data.Values.Length; i++)
            {
                if (Point(i - 1) is not { } from || Point(i) is not { } to) continue;
                curved = true;
                // Match the renderer's repeated endpoints on either side of a gap.
                var extent = Extent(Point(i - 2) ?? from, from, to, Point(i + 1) ?? to);
                if (autoMin) min = Math.Min(min, extent.Min);
                if (autoMax) max = Math.Max(max, extent.Max);
            }
        }
        if (!double.IsFinite(min) || !double.IsFinite(max))
            throw new InvalidOperationException("坐标轴超出数值范围，请设置上下限。");
        if (!curved || xAxis) return (min, max, ticks);

        // Round the automatic value axis outward using 1, 2, 5 times powers of ten.
        var target = (max - min) / ticks;
        var power = Math.Pow(10, Math.Floor(Math.Log10(target)));
        var step = power * ((target / power) switch { <= 1 => 1, <= 2 => 2, <= 5 => 5, _ => 10 });
        if (!(step > 0) || !double.IsFinite(step)) return (min, max, ticks);
        var origin = !autoMin ? min : !autoMax ? max : 0;
        var first = Math.Floor((min - origin) / step);
        var last = Math.Ceiling((max - origin) / step);
        var low = autoMin ? Math.Min(min, origin + first * step) : min;
        var high = autoMax ? Math.Max(max, origin + last * step) : max;
        return double.IsFinite(high - low) && last > first
            ? (low, high, (int)(last - first)) : (min, max, ticks);
    }
}
