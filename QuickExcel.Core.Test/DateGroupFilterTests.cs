using System.IO.Compression;
using System.Text.Json;
using System.Xml.Linq;
using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.Presentation;
using QuickExcel.Storage;
using static QuickExcel.Core.Test.M3CalculationTests;

namespace QuickExcel.Core.Test;

public sealed class DateGroupFilterTests
{
    [Theory]
    [InlineData(ExcelDateSystem.Windows1900)]
    [InlineData(ExcelDateSystem.Mac1904)]
    public void CalendarBoundsCompareWholeDaysAndExcludeNonDates(ExcelDateSystem system)
    {
        var date = new DateOnly(2026, 11, 5);
        var serial = ExcelSerialDate.FromDateTime(date.ToDateTime(TimeOnly.MinValue), system).Serial;
        var style = new StyleDefinition { NumberFormatCode = "yyyy-mm-dd hh:mm" };
        var before = WorksheetFilterEngine.Compile(new(calendar: new(To: date)));
        var after = WorksheetFilterEngine.Compile(new(calendar: new(From: date)));
        var between = WorksheetFilterEngine.Compile(new(calendar: new(date, date)));
        Assert.True(before(CellValue.FromNumber(serial - 0.01), style, system));
        Assert.False(before(CellValue.FromNumber(serial), style, system));
        Assert.False(after(CellValue.FromNumber(serial + 0.99), style, system));
        Assert.True(after(CellValue.FromNumber(serial + 1), style, system));
        Assert.True(between(CellValue.FromNumber(serial + 0.99), style, system));
        Assert.True(between(CellValue.FromText("2026/11/5 23:59"), new(), system));
        Assert.False(between(CellValue.FromNumber(serial), new(), system));
        Assert.False(before(CellValue.Blank, style, system));
        Assert.False(before(CellValue.FromText("11/04/2026"), style, system));
        Assert.Throws<ArgumentException>(() => new AutoFilterColumn(calendar: new(date.AddDays(1), date)));
        Assert.Throws<ArgumentException>(() => new AutoFilterColumn(values: ["x"], calendar: new(To: date)));
    }

    [Theory]
    [InlineData(ConditionalDatePeriod.Today, "2027-01-01", "2027-01-01")]
    [InlineData(ConditionalDatePeriod.ThisWeek, "2026-12-27", "2027-01-02")]
    [InlineData(ConditionalDatePeriod.ThisMonth, "2027-01-01", "2027-01-31")]
    [InlineData(ConditionalDatePeriod.Last7Days, "2026-12-26", "2027-01-01")]
    public void RelativePeriodsUseLocalCalendarBoundaries(ConditionalDatePeriod period, string start, string end)
    {
        var match = WorksheetFilterEngine.Compile(new(calendar: new(Period: period)), today: new DateTime(2027, 1, 1));
        bool Matches(string text) => match(CellValue.FromText(text), new(), ExcelDateSystem.Windows1900);
        Assert.True(Matches(start)); Assert.True(Matches(end + " 23:59"));
        Assert.False(Matches(DateOnly.Parse(start).AddDays(-1).ToString("yyyy-MM-dd")));
        Assert.False(Matches(DateOnly.Parse(end).AddDays(1).ToString("yyyy-MM-dd")));
    }

    [Theory]
    [InlineData(ExcelDateSystem.Windows1900, false, "xlsx")]
    [InlineData(ExcelDateSystem.Mac1904, true, "xlsx")]
    [InlineData(ExcelDateSystem.Windows1900, true, "xlsq")]
    public void CalendarFiltersPersistAndValidateSavedRowsAgainstTheSavedDay(ExcelDateSystem system, bool table, string ext)
    {
        var book = Fixture(system, "day", table);
        var sheet = book.Sheets[0];
        var date = new DateOnly(2026, 11, 5);
        var rule = new AutoFilterColumn(calendar: new(date, date));
        var filter = new WorksheetAutoFilter(sheet.Data.AllFilters.Single().Range, [new(0, rule)]);
        sheet = sheet.WithData(table ? sheet.Data with { Tables = [sheet.Data.Tables[0].WithFilter(filter)] } : sheet.Data with { Filter = filter });
        var storage = new TypedWorkbookStorage();
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + "." + ext);
        try
        {
            storage.Save(path, book.WithSheets([sheet]));
            var reopened = storage.Open(path);
            Assert.True(rule.ContentEquals(reopened.Sheets[0].Data.AllFilters.Single().Columns[0]));
            Assert.True(WorksheetFilterEngine.Evaluate(reopened, reopened.ActiveSheetId).SetEquals([2,3,4,5,7,8,9]));
            if (ext != "xlsx") return;
            // Simulate "Today" saved on November 5 with identical serial bounds and hidden rows.
            using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
            {
                var entry = zip.GetEntry("xl/worksheets/sheet1.xml")!;
                XDocument xml; using (var input = entry.Open()) xml = XDocument.Load(input);
                var rules = xml.Descendants(XName.Get("rules", "urn:quickexcel:calendar-filters:v1")).Single();
                rules.SetAttributeValue("day", "2026-11-05");
                var item = rules.Elements().Single();
                item.SetAttributeValue("from", null); item.SetAttributeValue("to", null); item.SetAttributeValue("period", "today");
                entry.Delete(); using var output = zip.CreateEntry("xl/worksheets/sheet1.xml").Open(); xml.Save(output);
            }
            reopened = storage.Open(path);
            var restored = reopened.Sheets[0];
            Assert.Equal(ConditionalDatePeriod.Today, restored.Data.AllFilters.Single().Columns[0].Calendar!.Period);
            Assert.DoesNotContain(restored.Rows.Values, r => r.Hidden);
            Assert.DoesNotContain(reopened.FileState!.CompatibilityDiagnostics, d => d.Feature.Contains("autoFilter"));
            var later = WorksheetFilterEngine.Evaluate(restored, reopened.Styles, system, reopened.Revision, today: new DateTime(2026, 11, 30));
            Assert.Contains(1, later); Assert.DoesNotContain(2, later);
        }
        finally { File.Delete(path); }
    }

    [Theory]
    [InlineData("2026-02-03")]
    [InlineData(" 2026/2/3 9:05:30 ")]
    [InlineData("2026.2.3")]
    [InlineData("2026年2月3日")]
    [InlineData("2026-02-03T10:20:30.123")]
    [InlineData("2026-02-03T00:20:30+08:00")]
    [InlineData("2026-02-03T23:59:59Z")]
    public void ChecklistInfersCompleteYearFirstText(string text) =>
        Assert.Equal(new AutoFilterDateGroup(2026, 2, 3), PersistentFiltering.InferDate(text));

    [Theory]
    [InlineData("2026-02-29")]
    [InlineData("2026/2/3 24:10")]
    [InlineData("02/03/2026")]
    [InlineData("20260203")]
    [InlineData("46331")]
    [InlineData("2026-02")]
    [InlineData("12:30:00")]
    public void ChecklistDoesNotGuessAmbiguousOrInvalidDates(string text) =>
        Assert.Null(PersistentFiltering.InferDate(text));

    [Theory]
    [InlineData(ExcelDateSystem.Windows1900, false)]
    [InlineData(ExcelDateSystem.Mac1904, true)]
    public void ChecklistRestoresPartialDaysAndSearchOnlyChangesMatchingDates(ExcelDateSystem system, bool table)
    {
        var book = Fixture(system, "month", table);
        var sheet = book.Sheets[0];
        var original = sheet.Data.AllFilters.Single().Columns[0];
        var candidates = PersistentFiltering.Candidates(book, sheet, 0, table ? 1 : null);
        var list = new FilterChecklist(candidates, original);
        list.Search("2026-11-05");
        var day = list.Rows.Last();
        Assert.Null(day.Selected); // Imported calendar groups exclude text with the identical label.
        Assert.Equal(2, day.Count);
        Assert.Same(original, list.Apply().Stored);
        list.Root.Selected = true;
        list.Search("2026-11-30");
        list.Root.Selected = false;
        list.Search("");
        Assert.Null(list.Root.Selected);
        var result = list.Apply().Stored!;
        Assert.Equal(new AutoFilterDateGroup(2026, 11, 5), Assert.Single(result.DateGroups));
        Assert.Equal("2026-11-05", Assert.Single(result.Values!.Value));
        Assert.False(result.IncludeBlank);
    }

    [Fact]
    public void CollapsedMonthIncludesAllTimesButSearchingForOneTimeKeepsExactLabels()
    {
        var date = new AutoFilterDateGroup(2026, 2, 3);
        FilterCandidate Candidate(string label) => new(CellValue.FromText(label), label, 1, false, date, true);
        var list = new FilterChecklist([Candidate("2026-02-03 09:00"), Candidate("2026-02-03 18:00")], null);
        list.Search("");
        var month = list.Rows[1];
        month.Selected = true;
        Assert.Equal(new AutoFilterDateGroup(2026, 2), Assert.Single(list.Apply().Stored!.DateGroups));
        month.Toggle();
        Assert.Equal(2, list.Rows.Last().Count);
        list.Search("09:00");
        list.Root.Selected = false;
        list.Search("");
        Assert.True(list.Rows[1].Expanded);
        Assert.Null(list.Rows.Last().Selected);
        var rule = list.Apply().Stored!;
        Assert.Empty(rule.DateGroups);
        Assert.Equal("2026-02-03 18:00", Assert.Single(rule.Values!.Value));
    }

    [Fact]
    public void CalendarTreeSeparatesDaysEvenWithTheSameDisplayLabel()
    {
        var source = Fixture(ExcelDateSystem.Windows1900, "year");
        var sheet = source.Sheets[0];
        var book = new WorkbookSnapshot(Guid.NewGuid(), 0, source.DateSystem, [sheet],
            styles: [new(), new() { NumberFormatCode = "mmm" }]);
        var list = new FilterChecklist(PersistentFiltering.Candidates(book, sheet, 0), null);
        list.Search("");
        list.Root.Selected = false;
        list.Search("2026-11-30");
        list.Root.Selected = true;
        var rule = list.Apply().Stored!;
        Assert.Equal(new AutoFilterDateGroup(2026, 11, 30), Assert.Single(rule.DateGroups));
        Assert.Empty(rule.Values!.Value);
        Assert.Null(WorksheetFilterEngine.CalendarDay(CellValue.FromNumber(60), new() { NumberFormatCode = "hh:mm" }, book.DateSystem));
        Assert.Equal((1900, 2, 29), WorksheetFilterEngine.CalendarDay(CellValue.FromNumber(60.5), book.Styles[1], book.DateSystem));
    }

    private static WorkbookSnapshot Fixture(ExcelDateSystem system, string kind, bool table = false)
    {
        var dates = new[] { new DateTime(2026, 11, 5, 12, 30, 0), new(2026, 11, 30), new(2026, 12, 1), new(2025, 11, 5), new(2026, 11, 5, 12, 30, 0) };
        var source = Sheet("Dates", (0, 0, T("Date")), (6, 0, T("2026-11-05")), (8, 0, new(CellContent.FromLiteral(CellValue.FromBoolean(true)))),
            (9, 0, new(CellContent.FromLiteral(CellValue.FromError(CellErrorCode.DivisionByZero)))));
        var cells = source.Cells.ToBuilder();
        for (var i = 0; i < dates.Length; i++) cells[new(i + 1, 0)] = new(CellContent.FromLiteral(CellValue.FromNumber(ExcelSerialDate.FromDateTime(dates[i], system).Serial), i < 4 ? 1 : 0));
        AutoFilterDateGroup[] groups = kind switch { "year" => [new(2026)], "month" => [new(2026, 11)], "day" => [new(2026, 11, 5)], _ => [new(2026, 12, 1), new(2025)] };
        var filter = new WorksheetAutoFilter(new(0, 0, 9, 0), [new(0, new(dateGroups: groups))]);
        var data = table ? new WorksheetData { Tables = [new(1, "DateTable", filter.Range, [new(1, "Date")], filter: filter)] } : new(filter);
        return new(Guid.NewGuid(), 0, system, [source.WithCells(cells.ToImmutable()).WithData(data)], styles: [new(), new() { NumberFormatCode = "yyyy-mm-dd" }]);
    }

    [Fact]
    public void IndependentExcelYearMonthDayGroupsMatchBothDateSystemsAndPersist()
    {
        using var fixture = JsonDocument.Parse(File.ReadAllText(Path.Combine(AppContext.BaseDirectory, "Fixtures", "excel-date-filters.json")));
        var directory = Path.Combine(AppContext.BaseDirectory, "artifacts", "date-filter-oracle"); Directory.CreateDirectory(directory);
        var imported = Path.Combine(directory, Guid.NewGuid().ToString("N")); Directory.CreateDirectory(imported);
        foreach (var sample in fixture.RootElement.GetProperty("cases").EnumerateArray())
        {
            var name = sample.GetProperty("name").GetString()!;
            var expected = sample.GetProperty("visibleRows").EnumerateArray().Select(v => v.GetInt32()).ToArray();
            var system = sample.GetProperty("system").GetInt32() == 1900 ? ExcelDateSystem.Windows1900 : ExcelDateSystem.Mac1904;
            void Check(WorkbookSnapshot value)
            {
                var hidden = WorksheetFilterEngine.Evaluate(value, value.ActiveSheetId, allowSourceCaches: true);
                Assert.Equal(expected, Enumerable.Range(2, 9).Where(row => !hidden.Contains(row - 1)));
                Assert.NotEmpty(value.Sheets[0].Data.AllFilters.Single().Columns[0].DateGroups);
                if (value.FileState is { } state) Assert.DoesNotContain(state.CompatibilityDiagnostics, d => d.Feature.Contains("autoFilter"));
            }
            var storage = new TypedWorkbookStorage();
            foreach (var table in new[] { false, true })
            {
                var book = Fixture(system, sample.GetProperty("kind").GetString()!, table); Check(book);
                foreach (var ext in new[] { "xlsx", "xlsq" })
                { var file = Path.Combine(directory, name + (table ? "-table" : "") + "." + ext); storage.Save(file, book); Check(storage.Open(file)); }
            }
            var source = Path.Combine(imported, name + ".xlsx");
            using (var zip = ZipFile.Open(source, ZipArchiveMode.Create))
                foreach (var part in sample.GetProperty("parts").EnumerateObject())
                { using var writer = new StreamWriter(zip.CreateEntry(part.Name).Open()); writer.Write(part.Value.GetString()); }
            Check(storage.Open(source));
        }
    }

    [Fact]
    public void MixedLabelsBlanksLeapDayAndSubDayValuesHaveExplicitSemantics()
    {
        var rule = new AutoFilterColumn(values: ["keep"], includeBlank: true, dateGroups: [new(1900, 2, 29), new(2026, 11)]);
        var match = WorksheetFilterEngine.Compile(rule); var style = new StyleDefinition { NumberFormatCode = "yyyy-mm-dd" };
        Assert.True(match(CellValue.FromNumber(60.999999), style, ExcelDateSystem.Windows1900));
        Assert.False(match(CellValue.FromNumber(60), style, ExcelDateSystem.Mac1904));
        Assert.False(match(CellValue.FromNumber(60), new(), ExcelDateSystem.Windows1900));
        Assert.False(match(CellValue.FromNumber(-1), style, ExcelDateSystem.Windows1900));
        Assert.False(match(CellValue.FromText("1900-02-29"), style, ExcelDateSystem.Windows1900));
        Assert.True(match(CellValue.FromText("keep"), style, ExcelDateSystem.Windows1900));
        Assert.True(match(CellValue.Blank, style, ExcelDateSystem.Windows1900));
        Assert.True(rule.ContentEquals(rule.WithButton(true))); Assert.True(rule.DateGroups.SequenceEqual(rule.WithButton(false).DateGroups));
        Assert.Throws<ArgumentException>(() => AutoFilterDateGroup.Parse("2026-02-29"));
        Assert.Throws<ArgumentException>(() => AutoFilterDateGroup.Parse("26-11"));
        Assert.Throws<ArgumentException>(() => new AutoFilterColumn(dateGroups: [new(2026)], top: new(5)));
        Assert.Throws<ArgumentException>(() => new AutoFilterColumn(dateGroups: Enumerable.Range(0, 10_001).Select(i => new AutoFilterDateGroup(2000 + i / 372, 1 + i / 31 % 12, 1 + i % 28))));
    }

    [Fact]
    public void ReapplyUndoAndStaleResultsAreAtomicAndManualHidingIsIndependent()
    {
        var book = Fixture(ExcelDateSystem.Windows1900, "month"); var sheet = book.Sheets[0];
        using var session = new DocumentSession(book);
        session.Execute(new SetAutoFilterCommand(sheet.Id, new(sheet.Data.Filter!.Range, [new(0, new(dateGroups: [new(2025)]))])));
        Assert.DoesNotContain(4, WorksheetFilterEngine.Evaluate(session.Snapshot, sheet.Id));
        Assert.True(session.Undo()); Assert.Contains(4, WorksheetFilterEngine.Evaluate(session.Snapshot, sheet.Id));
        Assert.True(session.Redo());
        var stale = book.WithSheets([sheet.WithCells(sheet.Cells.SetItem(new(1, 0), F("=1")))]);
        Assert.Throws<InvalidOperationException>(() => WorksheetFilterEngine.Evaluate(stale, sheet.Id));
        Assert.Throws<OperationCanceledException>(() => WorksheetFilterEngine.Evaluate(book, sheet.Id, cancellationToken: new(true)));
        var manual = new WorksheetSnapshot(sheet.Id, sheet.Name, sheet.Cells, rows: [new(1, new(Hidden: true))], data: sheet.Data);
        Assert.DoesNotContain(1, WorksheetFilterEngine.Evaluate(book.WithSheets([manual]), sheet.Id));
        Assert.True(manual.Rows[1].Hidden);
    }

    [Fact]
    public void UnsupportedDateGranularityRetainsOriginalPackage()
    {
        var directory = Path.Combine(AppContext.BaseDirectory, "artifacts", "date-filter-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(directory);
        var path = Path.Combine(directory, "hour.xlsx"); var storage = new TypedWorkbookStorage(); storage.Save(path, Fixture(ExcelDateSystem.Windows1900, "day"));
        using (var zip = ZipFile.Open(path, ZipArchiveMode.Update))
        {
            var entry = zip.GetEntry("xl/worksheets/sheet1.xml")!; XDocument xml; using (var stream = entry.Open()) xml = XDocument.Load(stream);
            XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
            var group = xml.Descendants(ns + "dateGroupItem").Single(); group.SetAttributeValue("dateTimeGrouping", "hour"); group.SetAttributeValue("hour", 12);
            entry.Delete(); using var output = zip.CreateEntry("xl/worksheets/sheet1.xml").Open(); xml.Save(output);
        }
        var original = File.ReadAllBytes(path); var unsupported = storage.Open(path);
        Assert.Null(unsupported.Sheets[0].Data.Filter); Assert.Contains(unsupported.FileState!.CompatibilityDiagnostics, d => d.Feature.Contains("autoFilter"));
        var copy = Path.Combine(directory, "preserved.xlsx"); storage.Save(copy, unsupported); Assert.Equal(original, File.ReadAllBytes(copy));
    }
}
