using QuickExcel.Calculation;
using QuickExcel.Domain;
using QuickExcel.Presentation;
using static QuickExcel.Core.Test.M3CalculationTests;

namespace QuickExcel.Core.Test;

public sealed class LargeSelectionFormattingTests
{
    private static readonly CellRectangle WholeSheet = new(0, 0, WorkbookLimits.MaxRows - 1, WorkbookLimits.MaxColumns - 1);

    private static IEnumerable<CellAddress> Area(SheetId sheet, int rows) =>
        from row in Enumerable.Range(0, rows)
        from col in Enumerable.Range(0, 100)
        select new CellAddress(sheet, row, col);

    [Fact]
    public void FormattingRetainsWholeSheetWholeAxisAndExplicitSelectionBounds()
    {
        CellRectangle[] ranges = [WholeSheet, new(0, 3, WholeSheet.Bottom, 3), new(8, 0, 8, WholeSheet.Right), new(4, 2, 300, 102)];
        foreach (var range in ranges)
            Assert.Equal(range, Assert.Single(SelectionPlanning.FormatRanges([range], [])));
    }

    [Fact]
    public void FilteredRowsSplitRangesWithoutIncludingGapsOrDroppingVisibleBlanks()
    {
        CellRectangle[] ranges = [new(2, 3, 12, 4), new(5, 8, 6, 10), new(11, 8, 13, 10)];
        CellRectangle[] expected = [new(3, 3, 4, 4), new(7, 3, 11, 4), new(11, 8, 11, 10), new(13, 8, 13, 10)];
        Assert.Equal(expected, SelectionPlanning.FormatRanges(ranges, [12, 5, 0, 15, 6, 2]));
    }

    [Fact]
    public void WholeSheetBorderPreviewDetectsASingleDistantOverride()
    {
        var sheet = Sheet("S");
        using var session = new DocumentSession(Book(sheet));
        session.Execute(new FormatRangesCommand(sheet.Id, [WholeSheet], borders: CellBorders.Preset(BorderPreset.All)));
        session.Execute(new SetCellStyleCommand([new(sheet.Id, 98_765, 321)], new(RightBorder: 5)));
        var preview = SelectionBorderSummary.Read(session.Snapshot, sheet.Id, [WholeSheet]);
        Assert.All(preview.Take(5), stroke => Assert.Equal(new BorderStroke(1), stroke));
        Assert.Null(preview[5]);
        Assert.Equal(new BorderStroke(0), preview[6]);
        Assert.Equal(new BorderStroke(0), preview[7]);
    }

    [Fact]
    public void DefaultPrintAreaRetainsFiniteFormattedBlanksBesideAnEntireColumn()
    {
        var sheet = Sheet("S");
        using var session = new DocumentSession(Book(sheet));
        session.Execute(new FormatRangesCommand(sheet.Id, [new(0, 0, WholeSheet.Bottom, 0)], new(Bold: true)));
        session.Execute(new FormatRangesCommand(sheet.Id, [new(9, 3, 14, 4)], new(FillColor: "FF00FF00")));
        var formatted = session.Snapshot.Sheets[0];
        Assert.Empty(formatted.Cells);
        var page = Assert.Single(PrintingLayout.Create(formatted).Pages);
        Assert.Equal(14, page.Rows[^1]);
        Assert.Equal(4, page.Columns[^1]);
        Assert.Equal("FF00FF00", TablePresentation.GetStyle(session.Snapshot, formatted, 14, 4).FillColor);
    }

    [Fact]
    public void LargeFormatsAndInterveningInputRetainIndependentUndoRedoAndCurrentFormulaResults()
    {
        var sheet = Sheet("S", (0, 0, N(1)), (0, 1, F("=A1*2")));
        using var session = new DocumentSession(Book(sheet));
        var calculator = new WorkbookCalculator(new NoScripts());
        void Calculate() => Assert.True(session.TryCommitCalculation(calculator.Calculate(session.BeginCalculation())));
        StyleDefinition Style(int row, int col) => session.Snapshot.Styles[session.Snapshot.Sheets[0].GetStyleId(row, col)];
        void VerifyResult(double expected)
        {
            var formula = session.Snapshot.Sheets[0].GetCell(0, 1)!;
            Assert.Equal("=A1*2", formula.Content.FormulaText);
            Assert.Equal(CellValue.FromNumber(expected), formula.Value);
            Assert.Equal(CalculationState.Fresh, formula.Calculation!.State);
        }

        Calculate();
        session.Execute(new SetCellStyleCommand(Area(sheet.Id, 1000), new(Bold: true)));
        VerifyResult(2);
        var bold = session.Snapshot.Sheets[0].GetStyleId(0, 0);
        session.Execute(new SetCellsCommand([new(new(sheet.Id, 0, 0), N(3).Content.WithStyle(bold))]));
        session.Execute(new SetCellBordersCommand(Area(sheet.Id, 201), CellBorders.Preset(BorderPreset.All)));
        Calculate();
        VerifyResult(6);
        Assert.Equal(0, session.DiscardedHistoryCount);
        Assert.InRange(session.HistoryBytes, 1, session.HistoryBudgetBytes);

        Assert.True(session.Undo());
        VerifyResult(6);
        Assert.Equal(0, Style(200, 99).BottomBorder);
        Assert.True(Style(200, 99).Bold);
        Assert.True(session.Undo());
        Calculate();
        VerifyResult(2);
        Assert.True(session.Undo());
        VerifyResult(2);
        Assert.False(Style(0, 1).Bold);
        Assert.Equal(2, session.Snapshot.Sheets[0].Cells.Count);
        Assert.False(session.CanUndo);

        Assert.True(session.Redo());
        VerifyResult(2);
        Assert.Equal(100_000, session.Snapshot.Sheets[0].Cells.Count);
        Assert.True(Style(999, 99).Bold);
        Assert.True(session.Redo());
        Calculate();
        Assert.True(session.Redo());
        VerifyResult(6);
        Assert.True(Style(200, 99).Bold);
        Assert.Equal(1, Style(200, 99).BottomBorder);
        Assert.Equal(0, Style(201, 99).BottomBorder);
        Assert.False(session.CanRedo);
    }

    [Fact]
    public void CombinedFormatRestoresRichTextAndDoesNotTruncateTheLastRow()
    {
        var rich = new RichCellText([new("A", new TextRunFont(Color: "FFFF0000")), new("B")]);
        var sheet = Sheet("S", (200, 99, new CellSnapshot(CellContent.FromRichText(rich, 0))));
        using var session = new DocumentSession(Book(sheet));
        session.Execute(new SetCellFormatCommand(Area(sheet.Id, 201), new(Bold: true), CellBorders.Preset(BorderPreset.All)));
        var content = session.Snapshot.Sheets[0].GetCell(200, 99)!.Content;
        Assert.Equal(1, session.Snapshot.Styles[content.StyleId].BottomBorder);
        Assert.All(content.RichText!.Runs, run => Assert.True(run.Font!.Bold));
        Assert.True(session.Undo());
        Assert.Equal(rich, Assert.Single(session.Snapshot.Sheets[0].Cells).Value.Content.RichText);
        Assert.True(session.Redo());
        Assert.Equal(content, session.Snapshot.Sheets[0].GetCell(200, 99)!.Content);
    }

    [Fact]
    public void FormatExceedingHistoryBudgetLeavesWorkbookAndRedoIntact()
    {
        var sheet = Sheet("S");
        using var session = new DocumentSession(Book(sheet), historyBudgetBytes: 4096);
        session.Execute(new SetCellsCommand([new(new(sheet.Id, 0, 0), N(7).Content)]));
        Assert.True(session.Undo());
        var before = session.Snapshot;
        var bytes = session.HistoryBytes;
        Assert.Throws<InvalidOperationException>(() =>
            session.Execute(new SetCellStyleCommand(Area(sheet.Id, 201), new(Bold: true))));
        Assert.Same(before, session.Snapshot);
        Assert.Equal(bytes, session.HistoryBytes);
        Assert.True(session.Redo());
        Assert.Equal(CellValue.FromNumber(7), session.Snapshot.Sheets[0].GetCell(0, 0)!.Value);
    }
}
