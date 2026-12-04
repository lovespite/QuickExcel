using QuickExcel.Domain;

namespace QuickExcel.Core.Test;

public sealed class RangeStyleModelTests
{
    private static WorksheetSnapshot Sheet(params RangeStyle[] styles) =>
        new(SheetId.New(), "S", data: new() { RangeStyles = [.. styles] });

    private static WorkbookSnapshot Book(WorksheetSnapshot s) => new(Guid.NewGuid(), 0,
        ExcelDateSystem.Windows1900, [s], styles: [new(), new() { Bold = true }, new() { Locked = false }]);

    [Fact]
    public void DisjointRectanglesResolveIndependentlyOfOrderAndShareNoBoundary()
    {
        var styles = (from row in Enumerable.Range(0, 32)
                      from col in Enumerable.Range(0, 50)
                      select new RangeStyle(new(row * 4, col * 40, row * 4 + 2, col * 40 + 38),
                          (row + col) % 3)).Reverse().ToArray();
        var sheet = Sheet(styles);
        foreach (var (r, id) in styles)
        {
            Assert.Equal(id, sheet.GetRangeStyleId(r.Top, r.Left));
            Assert.Equal(id, sheet.GetRangeStyleId(r.Bottom, r.Right));
            Assert.Null(sheet.GetRangeStyleId(r.Bottom + 1, r.Right));
            Assert.Null(sheet.GetRangeStyleId(r.Bottom, r.Right + 1));
        }
        Assert.Empty(sheet.Cells);
        Assert.Equal(127, sheet.UsedRowCount);
        Assert.Equal(1999, sheet.UsedColumnCount);
    }

    [Fact]
    public void RejectsInvalidBoundsOverlapsStyleReferencesAndTooManyRanges()
    {
        Assert.Throws<ArgumentException>(() => Sheet(new(new(1, 1, 3, 3), 0), new(new(3, 3, 4, 4), 1)));
        Assert.Throws<ArgumentException>(() => Sheet(new RangeStyle(new(3, 1, 1, 4), 0)));
        Assert.Throws<ArgumentException>(() => Sheet(new RangeStyle(new(0, 0, 0, 0), -1)));
        Assert.Throws<ArgumentException>(() => Book(Sheet(new RangeStyle(new(0, 0, 1, 1), 3))));
        Assert.Throws<ArgumentException>(() => Sheet(new RangeStyle[WorkbookLimits.MaxRangeStyles + 1]));
    }

    [Fact]
    public void DirectGeneralOverridesRangeThenRowThenColumnAndInputClipboardAndProtectionUseEffectiveStyle()
    {
        var s = new WorksheetSnapshot(SheetId.New(), "S",
            cells: new Dictionary<CellPosition, CellSnapshot> { [new(1, 1)] = new(CellContent.FromLiteral(CellValue.Blank)) },
            rows: new Dictionary<int, RowMetadata> { [1] = new(StyleId: 1) },
            columns: new Dictionary<int, ColumnMetadata> { [1] = new(StyleId: 2) },
            data: new() { RangeStyles = [new(new(1, 1, 1, 2), 2)], Protection = new() });
        var book = Book(s);
        Assert.Equal(0, s.GetStyleId(1, 1));
        Assert.Equal(2, s.GetStyleId(1, 2));
        Assert.Equal(1, s.GetStyleId(1, 3));
        Assert.Equal(2, s.GetStyleId(2, 1));
        Assert.False(ProtectionSafety.CanEdit(book, s, 1, 1));
        Assert.True(ProtectionSafety.CanEdit(book, s, 1, 2));
        Assert.Equal(2, CellInput.ParseForCell("hello", book, s, 1, 2).StyleId);
        var copy = WorkbookClipboard.Capture(book, s.Id, new(1, 1, 1, 2));
        Assert.Equal(new[] { 0, 2 }, copy.Cells.Select(c => c.Content.StyleId));
    }

    [Fact]
    public void ProtectedBlankFormatsRespectFormattingPermissionAndCannotChangeLocks()
    {
        var area = new CellRectangle(0, 0, 999, 99);
        var original = Sheet(new RangeStyle(area, 2));
        var sheet = original.WithData(original.Data with { Protection = new() });
        using var restricted = new DocumentSession(Book(sheet));
        Assert.Throws<InvalidOperationException>(() => restricted.Execute(new FormatRangesCommand(sheet.Id, [area], new(Bold: true))));
        Assert.False(restricted.CanUndo);

        sheet = original.WithData(original.Data with { Protection = new() { FormatCells = false } });
        using var allowed = new DocumentSession(Book(sheet));
        allowed.Execute(new FormatRangesCommand(sheet.Id, [area], new(Bold: true)));
        var formatted = allowed.Snapshot.GetSheet(sheet.Id);
        Assert.True(allowed.Snapshot.Styles[formatted.GetStyleId(999, 99)].Bold);
        Assert.True(ProtectionSafety.CanEdit(allowed.Snapshot, formatted, 999, 99));
        Assert.Throws<InvalidOperationException>(() => allowed.Execute(new FormatRangesCommand(sheet.Id, [area], clear: true)));
        Assert.Same(formatted, allowed.Snapshot.GetSheet(sheet.Id));
    }

    [Fact]
    public void AxisAndPartialCellDeletionTransformRangesWithoutMaterializingCells()
    {
        var sheet = Sheet(new RangeStyle(new(3, 1, 20, 5), 1));
        using var session = new DocumentSession(Book(sheet));
        WorksheetSnapshot Current() => session.Snapshot.GetSheet(sheet.Id);
        session.Execute(new ShiftAxisCommand(sheet.Id, SheetAxis.Row, 8, 10));
        Assert.Equal(new CellRectangle(3, 1, 30, 5), Assert.Single(Current().Data.RangeStyles).Range);
        session.Execute(new ShiftAxisCommand(sheet.Id, SheetAxis.Column, 1, 2, delete: true));
        Assert.Equal(new CellRectangle(3, 1, 30, 3), Assert.Single(Current().Data.RangeStyles).Range);
        session.Execute(new DeleteCellsCommand(sheet.Id, new(2, 2, 4, 2), CellDeleteShift.Up));
        Assert.Equal(1, Current().GetStyleId(27, 2));
        Assert.Equal(0, Current().GetStyleId(28, 2));
        Assert.Equal(1, Current().GetStyleId(30, 3));
        Assert.Empty(Current().Cells);
        Assert.True(session.Undo());
        Assert.True(session.Undo());
        Assert.True(session.Undo());
        Assert.Equal(sheet.Data.RangeStyles, Current().Data.RangeStyles);
    }

    [Fact]
    public void OverlappingCutMovesInheritedBlanksWithoutMaterializingTheRectangle()
    {
        var sheet = Sheet(new RangeStyle(new(3, 1, 30_000, 3), 1));
        using var session = new DocumentSession(Book(sheet));
        session.Execute(new MoveCellsCommand(sheet.Id, new(4, 2), new(30_000, 3), sheet.Id, new(4, 3)));
        var current = session.Snapshot.GetSheet(sheet.Id);
        Assert.Equal(1, current.GetStyleId(3, 2));
        Assert.Equal(0, current.GetStyleId(4, 2));
        Assert.Equal(1, current.GetStyleId(30_000, 4));
        Assert.Empty(current.Cells);
        Assert.True(session.Undo());
        Assert.Equal(1, session.Snapshot.GetSheet(sheet.Id).GetStyleId(4, 2));
    }

    [Fact]
    public void UndoReprojectsNewSpillChildrenAgainstRestoredStyleTable()
    {
        var sheet = M3CalculationTests.Sheet("S", (0, 0, M3CalculationTests.F("=SEQUENCE(2)")));
        using var session = new DocumentSession(Book(sheet));
        session.Execute(new FormatRangesCommand(sheet.Id, [new(0, 0, 999, 99)], new(Italic: true)));
        var calculator = new QuickExcel.Calculation.WorkbookCalculator(new M3CalculationTests.NoScripts());
        Assert.True(session.TryCommitCalculation(calculator.Calculate(session.BeginCalculation())));
        Assert.True(session.Undo());
        var child = session.Snapshot.GetSheet(sheet.Id).GetCell(1, 0)!;
        Assert.Equal(CellValue.FromNumber(2), child.Value);
        Assert.Equal(0, child.Content.StyleId);
        Assert.Equal(CalculationState.Fresh, child.Calculation!.State);
        Assert.True(session.Redo());
        child = session.Snapshot.GetSheet(sheet.Id).GetCell(1, 0)!;
        Assert.True(session.Snapshot.Styles[child.Content.StyleId].Italic);
        Assert.Equal(CellValue.FromNumber(2), child.Value);
    }

    [Fact]
    public void WholeAxisFormatsDoNotMaskAdjacentFiniteFormats()
    {
        var sheet = Sheet(new(new(0, 0, WorkbookLimits.MaxRows - 1, 0), 1), new(new(9, 3, 14, 4), 1));
        Assert.Equal(15, sheet.UsedRowCount);
        Assert.Equal(5, sheet.UsedColumnCount);
    }

    [Fact]
    public void FullColumnFillWithFiniteOverrideSurvivesInsertDeleteAndUndo()
    {
        var sheet = Sheet();
        using var session = new DocumentSession(Book(sheet));
        const int bottom = WorkbookLimits.MaxRows - 1;
        session.Execute(new FormatRangesCommand(sheet.Id, [new(0, 0, bottom, 0)], new(FillColor: "FFFF0000")));
        session.Execute(new FormatRangesCommand(sheet.Id, [new(0, 0, 0, 0)], new(Bold: true)));
        StyleDefinition Style(int row) => session.Snapshot.Styles[session.Snapshot.GetSheet(sheet.Id).GetStyleId(row, 0)];
        session.Execute(new ShiftAxisCommand(sheet.Id, SheetAxis.Row, 1, 2));
        Assert.True(Style(2).Bold);
        Assert.False(Style(3).Bold);
        Assert.Equal("FFFF0000", Style(bottom).FillColor);
        session.Execute(new ShiftAxisCommand(sheet.Id, SheetAxis.Row, 0, 3, delete: true));
        Assert.False(Style(0).Bold);
        Assert.Equal("FFFF0000", Style(bottom).FillColor);
        Assert.True(session.Undo());
        Assert.True(Style(2).Bold);
        Assert.Empty(session.Snapshot.GetSheet(sheet.Id).Cells);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WholeSheetOutsideEdgesStayOnWorksheetBoundsAcrossAxisShifts(bool fill)
    {
        var sheet = Sheet();
        using var session = new DocumentSession(Book(sheet));
        const int right = WorkbookLimits.MaxColumns - 1;
        const int bottom = WorkbookLimits.MaxRows - 1;
        session.Execute(new FormatRangesCommand(sheet.Id, [new(0, 0, bottom, right)],
            fill ? new(Bold: true) : null, CellBorders.Preset(BorderPreset.Outside)));
        session.Execute(new ShiftAxisCommand(sheet.Id, SheetAxis.Column, 1, 10));
        session.Execute(new ShiftAxisCommand(sheet.Id, SheetAxis.Row, 8, 5, delete: true));
        StyleDefinition Style(int r, int c) => session.Snapshot.Styles[session.Snapshot.GetSheet(sheet.Id).GetStyleId(r, c)];
        Assert.Equal(1, Style(bottom, right).RightBorder);
        Assert.Equal(1, Style(bottom, right).BottomBorder);
        Assert.Equal(1, Style(0, 10).TopBorder);
        Assert.Equal(0, Style(0, 10).LeftBorder);
        Assert.Equal(fill, Style(8, 10).Bold);
        Assert.Empty(session.Snapshot.GetSheet(sheet.Id).Cells);
    }

    [Fact]
    public void UnconnectedFiniteFormatAtCapacityCannotBeShiftedOutOfBounds()
    {
        const int last = WorkbookLimits.MaxRows - 1;
        var sheet = Sheet(new(new(0, 0, 5, 0), 1), new(new(last - 10, 0, last, 0), 2));
        using var session = new DocumentSession(Book(sheet));
        Assert.Throws<ArgumentException>(() => session.Execute(new ShiftAxisCommand(sheet.Id, SheetAxis.Row, 1, 1)));
        Assert.False(session.CanUndo);
        Assert.Same(sheet, session.Snapshot.GetSheet(sheet.Id));
    }

    [Fact]
    public void WholeSheetDefaultsDoNotInflateScrollExtentOrBlockInsertion()
    {
        var sheet = Sheet(new RangeStyle(new(0, 0, WorkbookLimits.MaxRows - 1, WorkbookLimits.MaxColumns - 1), 1));
        using var session = new DocumentSession(Book(sheet));
        session.Execute(new ShiftAxisCommand(sheet.Id, SheetAxis.Column, 0, 1));
        var current = session.Snapshot.GetSheet(sheet.Id);
        Assert.Equal(0, current.UsedRowCount);
        Assert.Equal(0, current.UsedColumnCount);
        Assert.Equal(1, current.GetStyleId(0, 0));
        Assert.Equal(1, current.GetStyleId(WorkbookLimits.MaxRows - 1, WorkbookLimits.MaxColumns - 1));
    }
}
