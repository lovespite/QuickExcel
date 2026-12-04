using QuickExcel.Calculation;
using QuickExcel.Domain;
using static QuickExcel.Core.Test.M3CalculationTests;

namespace QuickExcel.Core.Test;

public sealed class WorkbookDependencyIndexTests
{
    [Fact]
    public void OverlappingAnchorAndSpillReferencesProduceOneEdgeInEachDirection()
    {
        var input = Sheet("Input", (0, 0, F("=SEQUENCE(2,2)")));
        var report = Sheet("Report", (0, 0, F("=Input!A1+Input!B2+SUM(Input!A1:B2)+SUM(Input!B1:B2)")),
            (0, 1, F("=Input!B1+Input!B2")));
        var book = Book(report, input);
        var anchor = new CellAddress(input.Id, 0, 0);
        var array = new FormulaArray(2, 2, Enumerable.Range(1, 4).Select(i => CellValue.FromNumber(i)));
        var index = new WorkbookDependencyIndex(book, () => { }, new Dictionary<CellAddress, FormulaSpill>
        {
            [anchor] = new(anchor, array)
        });
        Assert.Equal(new[] { 0, 1 }, index.Dependents(2).ToArray());
        Assert.Equal(new[] { 2 }, index.Dependencies(0).ToArray());
        Assert.Equal(new[] { 2 }, index.Dependencies(1).ToArray());
        Assert.Equal(new[] { 2, 0, 1 }, index.EvaluationOrder(() => { }));
        var result = new WorkbookCalculator(new NoScripts()).Calculate(Request(book));
        Assert.Equal(CellValue.FromNumber(21), C(result, report).Value);
        Assert.Equal(CellValue.FromNumber(6), C(result, report, 0, 1).Value);
    }

    [Fact]
    public void MixedCyclesAndOverlappingRangesMatchFreshPlanAfterEdits()
    {
        var input = Sheet("Input", (0, 0, N(2)), (0, 1, F("=1/A1")), (1, 1, F("=B1+1")), (0, 2, F("=Report!C1")));
        var report = Sheet("Report", (0, 0, F("=SUM(Input!B1:B2)+Input!B1")), (0, 1, F("=B1")),
            (0, 2, F("=Input!C1")), (0, 3, F("=A1+B1+C1")), (0, 4, F("=7")));
        var book = Book(report, input);
        var index = new WorkbookDependencyIndex(book);
        Assert.True(index.CycleMembers.SetEquals([new(report.Id, 0, 1), new(report.Id, 0, 2), new(input.Id, 0, 2)]));
        Assert.Contains(new CellAddress(report.Id, 0, 3), index.NonPortableCells);
        using var session = new DocumentSession(book);
        var calculator = new WorkbookCalculator(new NoScripts());
        Assert.True(session.TryCommitCalculation(calculator.Calculate(session.BeginCalculation())));
        foreach (var value in new[] { 0, 4 })
        {
            session.Execute(new SetCellsCommand([new(new(input.Id, 0, 0), N(value).Content)]));
            var request = session.BeginCalculation();
            var incremental = calculator.Calculate(request);
            var full = new WorkbookCalculator(new NoScripts()).Calculate(request with { ForceFull = true });
            Assert.Equal(1, incremental.Statistics!.ReusedCount);
            Assert.Equal(value == 0 ? CellValue.FromError(CellErrorCode.DivisionByZero) : CellValue.FromNumber(1.75),
                C(incremental, report).Value);
            Assert.Equal(CellValue.FromError(CellErrorCode.Cycle), C(incremental, report, 0, 3).Value);
            Assert.Equal(full.Cells.Count, incremental.Cells.Count);
            foreach (var (address, cell) in full.Cells)
            {
                Assert.Equal(cell.State, incremental.Cells[address].State);
                Assert.Equal(cell.Value, incremental.Cells[address].Value);
                Assert.Equal(cell.Diagnostics, incremental.Cells[address].Diagnostics);
            }
            Assert.True(session.TryCommitCalculation(incremental));
        }
    }

    [Fact]
    public void DenseRangesStillEnforceTheEdgeBudget()
    {
        var input = Sheet("Input", Enumerable.Range(0, 2001).Select(row => (row, 0, F("=1"))).ToArray());
        var output = Sheet("Output", Enumerable.Range(0, 1000).Select(row => (row, 0, F("=SUM(Input!A1:A2001)"))).ToArray());
        var error = Assert.Throws<InvalidOperationException>(() => new WorkbookDependencyIndex(Book(input, output)));
        Assert.Contains("2,000,000", error.Message);
    }
}
