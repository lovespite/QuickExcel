using System.Globalization;
using QuickExcel.Domain;

namespace QuickExcel.Core;

/// <summary>A single bound is exclusive. A pair includes both calendar days.</summary>
public sealed record CalendarFilter(DateOnly? From = null, DateOnly? To = null, ConditionalDatePeriod? Period = null)
{
    public void Validate()
    {
        if (Period is { } p ? !Enum.IsDefined(p) || From.HasValue || To.HasValue :
            From is null && To is null || From?.Year < 1900 || To?.Year < 1900 || From > To)
            throw new ArgumentException(MessageText.Get("请输入有效日期，开始日期不能晚于结束日期。"));
    }

    private static double Serial(DateOnly day, ExcelDateSystem system) =>
        ExcelSerialDate.FromDateTime(day.ToDateTime(TimeOnly.MinValue), system).Serial;

    private (double? Start, double? End) Bounds(ExcelDateSystem system, DateTime today)
    {
        if (Period is { } p)
        {
            var (start, end) = ConditionalDates.Bounds(p, today);
            return (ExcelSerialDate.FromDateTime(start, system).Serial, ExcelSerialDate.FromDateTime(end, system).Serial);
        }
        return (From is { } from ? Serial(from, system) + (To is null ? 1 : 0) : null,
            To is { } to ? Serial(to, system) + (From is null ? 0 : 1) : null);
    }

    public AutoFilterColumn SerialConditions(ExcelDateSystem system, DateTime today, bool showButton)
    {
        var (start, end) = Bounds(system, today);
        AutoFilterCondition? lower = start is { } a ? new(AutoFilterComparison.GreaterThanOrEqual, a.ToString(CultureInfo.InvariantCulture)) : null;
        AutoFilterCondition? upper = end is { } b ? new(AutoFilterComparison.LessThan, b.ToString(CultureInfo.InvariantCulture)) : null;
        return new(first: lower ?? upper, second: lower is null ? null : upper, useAnd: lower is not null && upper is not null, showButton: showButton);
    }

    internal Func<CellValue, StyleDefinition, ExcelDateSystem, bool> Compile(DateTime today)
    {
        var windows = Bounds(ExcelDateSystem.Windows1900, today);
        var mac = Bounds(ExcelDateSystem.Mac1904, today);
        return (value, style, system) =>
        {
            double serial;
            if (WorksheetFilterEngine.CalendarDay(value, style, system) is not null) serial = value.NumberValue;
            else if (value.Kind == CellValueKind.Text && ParseText(value.TextValue) is { } day) serial = Serial(day, system);
            else return false;
            var (start, end) = system == ExcelDateSystem.Windows1900 ? windows : mac;
            return (start is null || serial >= start) && (end is null || serial < end);
        };
    }

    private static readonly string[] CalendarFormats = ["yyyy-M-d", "yyyy/M/d", "yyyy.M.d", "yyyy年M月d日"];
    private static readonly string[] ClockFormats = ["H:mm", "H:mm:ss", "H:mm:ss.FFFFFFF"];

    // Require a complete year-first date. Never guess the order of day/month or interpret IDs as serials.
    public static DateOnly? ParseText(string label)
    {
        var text = label.AsSpan().Trim();
        if (text.Length < 8 || text[4] is not ('-' or '/' or '.' or '年')) return null;
        var split = text.IndexOfAny('T', ' ');
        if (split >= 0)
        {
            if (!TimeOnly.TryParseExact(text[(split + 1)..].Trim(), ClockFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out _) &&
                !DateTimeOffset.TryParseExact(text, "yyyy-MM-dd'T'HH:mm:ss.FFFFFFFK", CultureInfo.InvariantCulture, DateTimeStyles.None, out _)) return null;
            text = text[..split];
        }
        return DateOnly.TryParseExact(text, CalendarFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var date) && date.Year >= 1900
            ? date : null;
    }
}
