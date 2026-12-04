using QuickExcel.Domain;
using static QuickExcel.Core.Test.M3CalculationTests;

namespace QuickExcel.Core.Test;

public sealed class FormatRangesTests
{
    private static readonly CellRectangle All = new(0, 0, WorkbookLimits.MaxRows - 1, WorkbookLimits.MaxColumns - 1);
    private static StyleDefinition Style(DocumentSession session, int row, int col) =>
        session.Snapshot.Styles[session.Snapshot.Sheets[0].GetStyleId(row, col)];

    [Fact]
    public void EntireSheetAllBordersIsOneStyleEvenWithExistingDataAndFutureInputs()
    {
        var sheet = Sheet("S", (1, 2, N(4)));
        using var session = new DocumentSession(Book(sheet));
        session.Execute(new FormatRangesCommand(sheet.Id, [All], new(FillColor: "FF123456", NumberFormatId: 0,
            NumberFormatCode: "0.0000"), CellBorders.Preset(BorderPreset.All)));
        var s = session.Snapshot.Sheets[0];
        Assert.Equal(All, Assert.Single(s.Data.RangeStyles).Range);
        Assert.Single(s.Cells);
        Assert.Equal(Style(session, 1, 2), Style(session, All.Bottom, All.Right));
        Assert.Equal("0.0000", Style(session, 1, 2).NumberFormatCode);
        Assert.Equal("FF123456", Style(session, 30000, 0).FillColor);
        var input = CellInput.ParseForCell("2.25", session.Snapshot, s, 30000, 0);
        Assert.Equal(s.GetStyleId(1, 2), input.StyleId);
        session.Execute(new SetCellsCommand([new(new(sheet.Id, 30000, 0), input)]));
        Assert.True(session.Undo());
        Assert.True(session.Undo());
        Assert.Empty(session.Snapshot.Sheets[0].Data.RangeStyles);
        Assert.True(session.Redo());
        Assert.True(session.Redo());
        Assert.Equal(1, Style(session, 30000, 0).BottomBorder);
    }

    [Fact]
    public void OverlappingAxesAndFiniteClearKeepOtherStyleComponentsAndCompactAgain()
    {
        var sheet = Sheet("S");
        using var session = new DocumentSession(Book(sheet));
        var column = All with { Right = 0 };
        session.Execute(new FormatRangesCommand(sheet.Id, [column], new(Italic: true)));
        session.Execute(new FormatRangesCommand(sheet.Id, [All with { Bottom = 0 }], new(Bold: true)));
        Assert.True(Style(session, 0, 0).Bold && Style(session, 0, 0).Italic);
        Assert.False(Style(session, 0, 1).Italic || Style(session, 1, 0).Bold);
        session.Execute(new FormatRangesCommand(sheet.Id, [new(0, 0, 5, 5)], clear: true));
        Assert.Equal(0, session.Snapshot.Sheets[0].GetStyleId(0, 0));
        Assert.True(Style(session, 0, 6).Bold && Style(session, 6, 0).Italic);
        session.Execute(new FormatRangesCommand(sheet.Id, [All], replace: new() { Horizontal = 2 }));
        Assert.Single(session.Snapshot.Sheets[0].Data.RangeStyles);
        Assert.Empty(session.Snapshot.Sheets[0].Cells);
        Assert.False(session.Execute(new FormatRangesCommand(sheet.Id, [All], new(Horizontal: 2))).Changed);
    }

    [Fact]
    public void OverlappingRectanglesMatchCellBorderSemanticsIncludingOpposingEdges()
    {
        var sheet = Sheet("S", (1, 1, N(1)), (5, 7, N(2)));
        using var vector = new DocumentSession(Book(sheet));
        using var direct = new DocumentSession(Book(sheet));
        var random = new Random(517);
        foreach (var preset in Enum.GetValues<BorderPreset>())
        {
            CellRectangle[] areas = Enumerable.Range(0, 6).Select(_ =>
            {
                int top = random.Next(7), left = random.Next(7);
                return new CellRectangle(top, left, top + random.Next(4), left + random.Next(4));
            }).ToArray();
            var addresses = from r in Enumerable.Range(0, 10) from c in Enumerable.Range(0, 10)
                            where areas.Any(a => a.Contains(r, c)) select new CellAddress(sheet.Id, r, c);
            var patch = CellBorders.Preset(preset, 3, "FF123abc");
            direct.Execute(new SetCellBordersCommand(addresses, patch));
            vector.Execute(new FormatRangesCommand(sheet.Id, areas, borders: patch));
            for (var r = 0; r <= 10; r++)
                for (var c = 0; c <= 10; c++)
                    Assert.Equal(Style(direct, r, c), Style(vector, r, c));
        }
        Assert.Equal(2, vector.Snapshot.Sheets[0].Cells.Count);
    }

    [Fact]
    public void MergedBordersUseActualEdgesAndRejectPartialCoverageWithoutHistory()
    {
        var sheet = new WorksheetSnapshot(SheetId.New(), "S", mergedCells: ["B2:D4"]);
        using var session = new DocumentSession(Book(sheet));
        var patch = CellBorders.Preset(BorderPreset.All) with { Diagonal = new(1), DiagonalUp = true };
        Assert.Throws<InvalidOperationException>(() => session.Execute(new FormatRangesCommand(sheet.Id, [new(0, 0, 2, 3)], borders: patch)));
        Assert.False(session.CanUndo);
        session.Execute(new FormatRangesCommand(sheet.Id, [All], borders: patch));
        Assert.True(Style(session, 1, 1).DiagonalUp);
        Assert.False(Style(session, 1, 2).DiagonalUp);
        Assert.Equal(1, Style(session, 1, 2).TopBorder);
        Assert.Equal(0, Style(session, 2, 2).RightBorder);
        Assert.Equal(1, Style(session, 3, 3).RightBorder);
        Assert.Empty(session.Snapshot.Sheets[0].Cells);
    }
}
