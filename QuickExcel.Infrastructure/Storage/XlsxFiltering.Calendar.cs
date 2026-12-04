using System.Collections.Immutable;
using System.Globalization;
using System.Xml.Linq;
using QuickExcel.Core;
using QuickExcel.Domain;
using static QuickExcel.Storage.PackageIO;
using static QuickExcel.Storage.TypedStyles;
using static QuickExcel.Storage.XlsxPackage;

namespace QuickExcel.Storage;

internal static partial class XlsxFiltering
{
    private const string CalendarExtension = "urn:quickexcel:calendar-filters:v1";
    private static readonly XNamespace CalendarNs = CalendarExtension;
    private static string Iso(DateOnly date) => date.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);

    // Standard Excel customFilters carry serial bounds. The extension retains relative periods
    // and calendar-only matching, and dates the saved hidden rows for validation on a later day.
    public static WorksheetSnapshot ExportCalendar(WorksheetSnapshot sheet, ExcelDateSystem system, DateTime today, out XElement? extension)
    {
        extension = null;
        if (!sheet.Data.AllFilters.Any(f => f.Columns.Values.Any(c => c.Calendar is not null))) return sheet;
        var rules = new XElement(CalendarNs + "rules", new XAttribute("day", Iso(DateOnly.FromDateTime(today))));
        var result = MapFilters(sheet, (table, filter, index, column) =>
        {
            if (column.Calendar is not { } c) return column;
            rules.Add(new XElement(CalendarNs + "rule", new XAttribute("table", table), new XAttribute("range", filter.Range),
                new XAttribute("column", index), c.Period is { } period ? new XAttribute("period", ConditionalDates.XmlName(period)) : null,
                c.From is { } from ? new XAttribute("from", Iso(from)) : null, c.To is { } to ? new XAttribute("to", Iso(to)) : null));
            return c.SerialConditions(system, today, column.ShowButton);
        });
        extension = new XElement(Main + "ext", new XAttribute("uri", CalendarExtension), rules);
        return result;
    }

    private static WorksheetSnapshot MapFilters(WorksheetSnapshot sheet, Func<int, WorksheetAutoFilter, int, AutoFilterColumn, AutoFilterColumn> map)
    {
        WorksheetAutoFilter? Convert(int table, WorksheetAutoFilter? filter) => filter is null || filter.SavedFilteredRows is not null ? filter :
            new(filter.Range, filter.Columns.Select(p => KeyValuePair.Create(p.Key, map(table, filter, p.Key, p.Value))));
        return sheet.WithData(sheet.Data with { Filter = Convert(0, sheet.Data.Filter),
            Tables = sheet.Data.Tables.Select(t => t.WithFilter(Convert(t.Id, t.Filter))).ToImmutableArray() });
    }

    private static WorksheetSnapshot RestoreCalendar(XlsxPackage package, string path, XElement xml, WorksheetSnapshot sheet,
        ExcelDateSystem system, out DateTime? savedDay)
    {
        savedDay = null;
        var extensions = xml.Elements(Main + "extLst").Elements(Main + "ext").Where(e => (string?)e.Attribute("uri") == CalendarExtension).ToArray();
        if (extensions.Length == 0) return sheet;
        static InvalidDataException Invalid() => new("日期筛选扩展无效。");
        static DateOnly ReadDate(string value) => DateOnly.TryParseExact(value, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None, out var d)
            && d.Year >= 1900 ? d : throw Invalid();
        static void Require(XElement e, XName name, params string[] attributes)
        {
            if (e.Name != name || e.Attributes().Any(a => !a.IsNamespaceDeclaration && !attributes.Contains(a.Name.ToString())) ||
                e.Nodes().OfType<XText>().Any(t => !string.IsNullOrWhiteSpace(t.Value))) throw Invalid();
        }
        if (extensions.Length != 1 || extensions[0].Elements().Count() != 1) throw Invalid();
        Require(extensions[0], Main + "ext", "uri");
        var rules = extensions[0].Elements().Single();
        Require(rules, CalendarNs + "rules", "day");
        var day = ReadDate(Attr(rules, "day")).ToDateTime(TimeOnly.MinValue);
        if (day.Year >= 9999 || !rules.HasElements) throw Invalid();
        var pending = new Dictionary<(int Table, int Column), (string Range, CalendarFilter Rule)>();
        var periods = Enum.GetValues<ConditionalDatePeriod>().ToDictionary(ConditionalDates.XmlName);
        foreach (var item in rules.Elements())
        {
            Require(item, CalendarNs + "rule", "table", "range", "column", "period", "from", "to");
            var calendar = new CalendarFilter(item.Attribute("from") is { } a ? ReadDate(a.Value) : null,
                item.Attribute("to") is { } b ? ReadDate(b.Value) : null,
                item.Attribute("period") is { } p ? periods.TryGetValue(p.Value, out var period) ? period : throw Invalid() : null);
            calendar.Validate();
            if (item.HasElements || !pending.TryAdd((Int(Attr(item, "table"), int.MaxValue), Int(Attr(item, "column"), WorkbookLimits.MaxColumns - 1)),
                (Attr(item, "range"), calendar))) throw Invalid();
        }
        var result = MapFilters(sheet, (table, filter, index, column) =>
        {
            if (!pending.TryGetValue((table, index), out var rule) || rule.Range != filter.Range.ToString() ||
                !column.ContentEquals(rule.Rule.SerialConditions(system, day, column.ShowButton))) return column;
            pending.Remove((table, index));
            return new(showButton: column.ShowButton, calendar: rule.Rule);
        });
        if (pending.Count != 0)
        {
            package.Loss("日期筛选扩展与来源条件不一致，保留原包。", "worksheet/autoFilter-calendar", path);
            return sheet;
        }
        savedDay = day;
        return result;
    }
}
