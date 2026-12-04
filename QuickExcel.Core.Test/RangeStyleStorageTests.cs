using System.Collections.Immutable;
using System.Text;
using System.Text.Json.Nodes;
using System.Xml.Linq;
using QuickExcel.Domain;
using QuickExcel.Storage;

namespace QuickExcel.Core.Test;

public sealed class RangeStyleStorageTests
{
    private const int LastRow = WorkbookLimits.MaxRows - 1, LastColumn = WorkbookLimits.MaxColumns - 1;

    private static WorkbookSnapshot Book(params RangeStyle[] ranges)
    {
        var sheet = new WorksheetSnapshot(SheetId.New(), "Formats",
            cells: [new(new(2, 1), new(CellContent.FromLiteral(CellValue.FromNumber(7))))],
            rows: [new(8, new(Height: 35, StyleId: 2))],
            columns: [new(3, new(Width: 20, StyleId: 2))],
            data: new() { RangeStyles = ranges.ToImmutableArray() });
        return new(Guid.NewGuid(), 0, ExcelDateSystem.Windows1900, [sheet],
            styles: [new(), new() { Bold = true }, new() { Italic = true }]);
    }

    private static byte[] Write(WorkbookSnapshot book, string extension) =>
        TypedWorkbookStorage.WriteSelectedWorkbook(book, "copy." + extension, CancellationToken.None, extension);

    private static WorkbookSnapshot Open(byte[] bytes, string extension) =>
        TypedWorkbookStorage.ReadSelectedWorkbook(new MemoryStream(bytes), "copy." + extension, new(CancellationToken.None));

    [Fact]
    public void XlsqBindsSparseVectorsToStableSheetsAndProjectsFragmentedAxesOnExcelExport()
    {
        var source = Book(
            new(new(0, 0, 0, LastColumn), 2),
            new(new(1, 0, LastRow - 1, 0), 2),
            new(new(1, 1, LastRow - 1, LastColumn), 1),
            new(new(LastRow, 0, LastRow, LastColumn), 2));
        var packed = Open(Write(source, "xlsq"), "xlsq");
        var sheet = packed.Sheets[0];
        Assert.Equal(source.Sheets[0].Id, sheet.Id);
        Assert.True(source.Sheets[0].Data.RangeStyles.SequenceEqual(sheet.Data.RangeStyles));
        Assert.Single(sheet.Cells); Assert.Single(sheet.Rows); Assert.Single(sheet.Columns);
        // The unchanged XLSQ's workbook.xlsx omits the vectors. It cannot be copied verbatim.
        var excel = Open(Write(packed, "xlsx"), "xlsx").Sheets[0];
        Assert.Empty(excel.Data.RangeStyles); Assert.Single(excel.Cells);
        Assert.Equal(2, excel.GetStyleId(123, 0)); Assert.Equal(1, excel.GetStyleId(123, 1));
        Assert.Equal(2, excel.GetStyleId(0, 123)); Assert.Equal(2, excel.GetStyleId(LastRow, LastColumn));
        Assert.Equal(0, excel.GetStyleId(2, 1)); Assert.Equal(7, excel.GetCell(2, 1)!.Value.NumberValue);
        Assert.Equal(20d, excel.Columns[3].Width); Assert.Equal(35d, excel.Rows[8].Height);
        Assert.Equal(1, excel.GetStyleId(8, 3)); Assert.Equal(2, excel.GetStyleId(8, 0));
    }

    [Fact]
    public void XlsqOmitsMatchingDirectXfsAndRestoresThemBeforeAxisFallback()
    {
        var source = Book(new RangeStyle(new(0, 0, LastRow, LastColumn), 1));
        var sheet = source.Sheets[0];
        source = source.WithSheets([sheet.WithCells(sheet.Cells
            .Add(new(8, 3), new(CellContent.FromLiteral(CellValue.FromNumber(42), 1)))
            .Add(new(9, 3), new(CellContent.FromLiteral(CellValue.Blank, 1))))]);
        var package = Write(source, "xlsq");
        var parts = PackageIO.Unzip(package, new(CancellationToken.None), 64, xlsq: true);
        var xml = PackageIO.Unzip(parts["workbook.xlsx"], new(CancellationToken.None), 64)["xl/worksheets/sheet1.xml"];
        var cells = XDocument.Load(new MemoryStream(xml)).Descendants(PackageIO.Main + "c").ToDictionary(c => (string)c.Attribute("r")!);
        Assert.Equal("0", (string?)cells["B3"].Attribute("s"));
        Assert.Null(cells["D9"].Attribute("s")); Assert.Null(cells["D10"].Attribute("s"));
        var opened = Open(package, "xlsq").Sheets[0];
        Assert.Equal(0, opened.GetCell(2, 1)!.Content.StyleId);
        Assert.Equal(1, opened.GetCell(8, 3)!.Content.StyleId);
        Assert.Equal(1, opened.GetCell(9, 3)!.Content.StyleId);
    }

    [Fact]
    public void IsolatedClearsInsideWholeColumnsAndRowsExportAsSparseExceptions()
    {
        var book = Book(new(new(0, 6, 49, 6), 1), new(new(51, 6, LastRow, 6), 1),
            new(new(50, 0, 50, 5), 2), new(new(50, 7, 50, LastColumn), 2));
        var excel = Open(Write(book, "xlsx"), "xlsx").Sheets[0];
        Assert.Equal(1, excel.Columns[6].StyleId); Assert.Equal(2, excel.Rows[50].StyleId);
        Assert.Equal(0, excel.GetStyleId(50, 6)); Assert.Equal(1, excel.GetStyleId(49, 6));
        Assert.Equal(2, excel.GetStyleId(50, 5));
        Assert.Equal(3, excel.Cells.Count); // B3 and the two intersections with styled rows.
    }

    [Fact]
    public void FiniteRangeExportsOnlyBlanksThatOverrideTheAxesAndLeavesTheSourceSparse()
    {
        var source = Book(new RangeStyle(new(2, 1, 9, 3), 0));
        var excel = Open(Write(source, "xlsx"), "xlsx").Sheets[0];
        Assert.Equal(11, excel.Cells.Count); Assert.Single(source.Sheets[0].Cells);
        Assert.Equal(0, excel.GetStyleId(8, 2)); Assert.Equal(0, excel.GetStyleId(4, 3));
        Assert.Equal(2, excel.GetStyleId(8, 0)); Assert.Equal(2, excel.GetStyleId(10, 3));
    }

    [Fact]
    public void HugeFiniteRectangleStaysSparseInXlsqAndRefusesUnboundedExcelExpansion()
    {
        var packed = Open(Write(Book(new RangeStyle(new(50, 10, LastRow - 1, LastColumn - 1), 1)), "xlsq"), "xlsq");
        Assert.Single(packed.Sheets[0].Cells);
        Assert.Equal(1, packed.Sheets[0].GetStyleId(50, 10));
        Assert.Contains("XLSQ", Assert.Throws<InvalidOperationException>(() => Write(packed, "xlsx")).Message);
    }

    [Theory]
    [InlineData("hash")]
    [InlineData("feature")]
    [InlineData("sheet")]
    [InlineData("style")]
    [InlineData("overlap")]
    [InlineData("truncated")]
    public void RejectsUnboundCorruptAndInvalidVectorParts(string fault)
    {
        var source = Book(new(new(1, 1, 2, 2), 1), new(new(3, 1, 4, 2), 2));
        var parts = PackageIO.Unzip(Write(source, "xlsq"), new(CancellationToken.None), 64, xlsq: true);
        var manifest = JsonNode.Parse(parts["manifest.json"])!;
        var data = parts[RangeStylePackage.Part];
        switch (fault)
        {
            case "hash": data[^1] ^= 1; break;
            case "feature":
                var features = manifest["requiredFeatures"]!.AsArray();
                features.Remove(features.Single(f => f!.GetValue<string>() == RangeStylePackage.Feature));
                break;
            case "sheet": data[0] ^= 1; break;
            case "style": data[^1] = 255; break;
            case "overlap": data[34] = 1; break;
            case "truncated": data = data[..^1]; break;
        }
        if (fault != "hash") manifest["rangeStyles"]!["sha256"] = Convert.ToHexStringLower(System.Security.Cryptography.SHA256.HashData(data));
        parts[RangeStylePackage.Part] = data;
        parts["manifest.json"] = Encoding.UTF8.GetBytes(manifest.ToJsonString());
        Assert.Throws<InvalidDataException>(() => Open(PackageIO.Zip(parts), "xlsq"));
    }
}
