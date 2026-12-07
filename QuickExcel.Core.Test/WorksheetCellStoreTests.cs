using QuickExcel.Domain;

namespace QuickExcel.Core.Test;

public sealed class WorksheetCellStoreTests
{
    [Fact]
    public void RowReadsKeepMissingStyledBlankAndSpecialCellsDistinct()
    {
        var rich = new CellSnapshot(CellContent.FromRichText(new RichCellText([new TextRun("red", new(Bold: true))]), 3));
        var formula = new CellSnapshot(CellContent.FromFormula("=1+1"), new(CellValue.FromNumber(2), CalculationState.Fresh, 0, 0, 0));
        var cells = WorksheetCellStore.Empty.ToBuilder();
        cells[new(3, 7)] = new(CellContent.FromLiteral(CellValue.Blank, 2));
        cells[new(3, 8)] = rich;
        cells[new(3, 24)] = formula;
        var sheet = new WorksheetSnapshot(SheetId.New(), "Grid", cells.ToImmutable(),
            columns: [new(6, new ColumnMetadata(StyleId: 1))]);

        var row = new CellReadData[20];
        Array.Fill(row, sheet.ReadCell(3, 8));
        sheet.ReadRow(3, 6, row);
        for (int i = 0; i < row.Length; i++)
            Assert.Equal(sheet.GetCell(3, i + 6), row[i].ToSnapshot());
        Assert.False(row[0].Present);
        Assert.Equal(1, sheet.GetStyleId(3, 6));
        Assert.True(row[1].Present);
        Assert.Equal(2, row[1].StyleId);
        Assert.Null(row[1].SpecialCell);
        Assert.Same(rich, row[2].SpecialCell);
        Assert.Same(formula, row[18].SpecialCell);
        Assert.Equal(CellValue.FromNumber(2), row[18].Value);
        sheet.ReadRow(0, WorkbookLimits.MaxColumns, Span<CellReadData>.Empty);
        Assert.Throws<ArgumentOutOfRangeException>(() => sheet.ReadRow(0, WorkbookLimits.MaxColumns - 1, row));
        Assert.Same(rich, row[2].SpecialCell);
    }

    [Fact]
    public void EditingAndReusingABuilderNeverMutatesPublishedPages()
    {
        var cells = WorksheetCellStore.Empty.ToBuilder();
        for (int i = 255; i >= 0; i--)
            cells.Add(new(i / 8, i % 8), new(CellContent.FromLiteral(CellValue.FromNumber(i), i % 5)));
        var all = cells.ToImmutable();
        var expected = all.ToDictionary();
        foreach (int i in new[] { 0, 31, 32, 63, 64, 127, 128, 255 })
            cells.Remove(new(i / 8, i % 8));
        var holes = cells.ToImmutable();

        cells[new(0, 0)] = new(CellContent.FromLiteral(CellValue.FromText("restored"), 1));
        cells[new(31, 7)] = new(CellContent.FromLiteral(CellValue.FromBoolean(true)));
        cells[new(32, 8)] = new(CellContent.FromLiteral(CellValue.FromError(CellErrorCode.Value)));
        var latest = cells.ToImmutable();
        Assert.Equal(expected.Count, all.Count);
        foreach (var (p, value) in expected) Assert.Equal(value, all[p]);
        Assert.Equal(248, holes.Count);
        Assert.False(holes.ContainsKey(new(0, 0)));
        Assert.False(holes.ContainsKey(new(31, 7)));
        Assert.False(holes.ContainsKey(new(32, 8)));
        Assert.Equal(251, latest.Count);
        Assert.Equal("restored", latest[new(0, 0)].Value.TextValue);
        Assert.True(latest[new(31, 7)].Value.BooleanValue);
        Assert.Equal(CellErrorCode.Value, latest[new(32, 8)].Value.ErrorCode);
        Assert.Null(latest.GetView(new(0, 0)).SpecialCell);
        Assert.Same(latest, cells.ToImmutable());
    }
}
