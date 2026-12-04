using QuickExcel.Calculation;
using QuickExcel.Domain;
using static QuickExcel.Core.Test.M3CalculationTests;

namespace QuickExcel.Core.Test;

public sealed class ScalarFormulaHistoryTests
{
    [Fact]
    public async Task BackgroundRoundCannotPublishOverANewerEdit()
    {
        var sheet = Sheet("Data", (0, 0, N(1)), (0, 1, F("=A1*2")));
        var calculator = new PausedCalculator();
        using var document = new WorkbookDocument(Book(sheet), new(new QuickExcel.Storage.TypedWorkbookStorage(), calculator));
        var pending = document.CalculateInBackgroundAsync();
        try { document.SetCell(0, 0, 0, "2"); }
        finally { calculator.Resume.SetResult(); }
        Assert.False(await pending);
        Assert.True(await document.CalculateInBackgroundAsync());
        Assert.Equal(CellValue.FromNumber(4), document.Snapshot.Sheets[0].GetCell(0, 1)!.Value);
    }

    private sealed class PausedCalculator : IWorkbookCalculator
    {
        public TaskCompletionSource Resume { get; } = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly WorkbookCalculator _calculator = new(new NoScripts());
        public CalculationResult Calculate(CalculationRequest request, CancellationToken cancellationToken)
        {
            Resume.Task.GetAwaiter().GetResult();
            return _calculator.Calculate(request, cancellationToken);
        }
    }

    [Fact]
    public void MultipleEditsBetweenRoundsDoNotLoseEarlierChanges()
    {
        var sheet = Sheet("S", (0, 0, N(1)), (0, 1, N(2)), (0, 2, F("=A1")), (0, 3, F("=B1+C1")));
        using var session = new DocumentSession(Book(sheet));
        var calculator = new WorkbookCalculator(new NoScripts());
        Calculate(session, calculator);
        session.Execute(Input(session, N(3).Content));
        session.Execute(Input(session, N(4).Content, 1));
        Calculate(session, calculator);
        Assert.Equal(CellValue.FromNumber(7), session.Snapshot.Sheets[0].GetCell(0, 3)!.Value);
    }

    private static DocumentSession Session()
    {
        var input = Sheet("Data", (0, 0, N(1)));
        var formulas = Sheet("Results", Enumerable.Range(1, 1024).Select(row => (row, 0, F("=42", 42)))
            .Prepend((0, 0, F("=Data!A1*2+Data!B1", 2))).ToArray());
        return new(Book(input, formulas), historyBudgetBytes: 512 * 1024);
    }

    private static SetCellsCommand Input(DocumentSession session, CellContent content, int column = 0) =>
        new([new(new(session.Snapshot.Sheets[0].Id, 0, column), content)]);

    private static void Calculate(DocumentSession session, WorkbookCalculator calculator) =>
        Assert.True(session.TryCommitCalculation(calculator.Calculate(session.BeginCalculation())));

    private static void VerifyResults(DocumentSession session, double expected, CalculationState state)
    {
        var cells = session.Snapshot.Sheets[1].Cells;
        Assert.Equal(1025, cells.Count);
        foreach (var (position, cell) in cells)
        {
            Assert.Equal(CellValue.FromNumber(position.Row == 0 ? expected : 42), cell.Value);
            Assert.Equal(state, cell.Calculation!.State);
        }
        Assert.Equal(0, session.DiscardedHistoryCount);
        Assert.InRange(session.HistoryBytes, 1, session.HistoryBudgetBytes);
    }

    [Fact]
    public void ManySmallEditsAndRecalculationsRetainEveryUndoRedoAndAllowBranching()
    {
        using var session = Session();
        var calculator = new WorkbookCalculator(new NoScripts());
        var steps = new List<(CellContent? Content, int Value)> { (N(1).Content, 1) };
        for (var i = 2; i <= 5; i++)
        {
            steps.Add((N(i).Content, i));
            steps.Add((F($"={i}*10").Content, i * 10));
            steps.Add((null, 0));
        }

        void Verify(int index, CalculationState state)
        {
            var (content, value) = steps[index];
            var input = session.Snapshot.Sheets[0].GetCell(0, 0);
            Assert.Equal(content, input?.Content);
            if (content?.Kind == CellContentKind.Formula)
            {
                Assert.Equal(CellValue.FromNumber(value), input!.Value);
                Assert.Equal(state, input.Calculation!.State);
            }
            VerifyResults(session, value * 2, state);
        }

        for (var i = 1; i < steps.Count; i++)
        {
            session.Execute(Input(session, steps[i].Content ?? CellContent.FromLiteral(CellValue.Blank)));
            Calculate(session, calculator);
            Verify(i, CalculationState.Fresh);
        }
        for (var i = steps.Count - 2; i >= 0; i--)
        {
            Assert.True(session.Undo());
            Verify(i, CalculationState.Stale);
        }
        Assert.False(session.CanUndo);
        for (var i = 1; i < steps.Count; i++)
        {
            Assert.True(session.Redo());
            Verify(i, CalculationState.Stale);
        }
        Assert.False(session.CanRedo);

        Assert.True(session.Undo());
        Calculate(session, calculator);
        session.Execute(Input(session, N(99).Content));
        Calculate(session, calculator);
        Assert.False(session.CanRedo);
        VerifyResults(session, 198, CalculationState.Fresh);
        Assert.True(session.Undo());
        Verify(steps.Count - 2, CalculationState.Stale);
        Assert.True(session.Undo());
        Verify(steps.Count - 3, CalculationState.Stale);
    }

    [Fact]
    public void TrimmingAndBranchingKeepTheOldestRetainedFormulaResultsAndTheirCost()
    {
        var sheet = Sheet("S", Enumerable.Range(1, 64).Select(i => (i, 0, F($"={100 + i}", 100 + i)))
            .Concat([(0, 0, N(1)), (0, 1, F("=A1*2", 2)), (0, 2, F("=A1*0", 0))]).ToArray());
        using var session = new DocumentSession(Book(sheet), historyBudgetBytes: 32 * 1024);
        var calculator = new WorkbookCalculator(new NoScripts());
        var stamps = new Dictionary<int, (long, long, long)>();
        static (long, long, long) Stamp(CellCalculation c) => (c.InputRevision, c.CalculationGeneration, c.ScriptGeneration);
        static int Value(int step) => step % 2 == 0 ? step + 1 : -(step + 1);
        void Verify(int input, CalculationState state)
        {
            var current = session.Snapshot.Sheets[0];
            Assert.Equal(CellValue.FromNumber(input), current.GetCell(0, 0)!.Value);
            Assert.Equal(CellValue.FromNumber(input * 2), current.GetCell(0, 1)!.Value);
            Assert.Equal(input < 0, double.IsNegative(current.GetCell(0, 2)!.Value.NumberValue));
            for (var row = 1; row <= 64; row++)
                Assert.Equal(CellValue.FromNumber(100 + row), current.GetCell(row, 0)!.Value);
            if (state == CalculationState.Fresh)
                stamps[input] = Stamp(current.GetCell(0, 1)!.Calculation!);
            Assert.All(current.Cells.Values.Where(c => c.Content.Kind == CellContentKind.Formula), cell =>
            {
                Assert.Equal(state, cell.Calculation!.State);
                Assert.Equal(stamps[input], Stamp(cell.Calculation));
            });
            // Even after discarding entries, the 64 distinct caches need one full baseline.
            Assert.InRange(session.HistoryBytes, 64 * 256, session.HistoryBudgetBytes);
        }
        for (var i = 1; i <= 20; i++)
        {
            session.Execute(Input(session, N(Value(i)).Content));
            Calculate(session, calculator);
            Verify(Value(i), CalculationState.Fresh);
        }
        var oldest = session.DiscardedHistoryCount;
        Assert.InRange(oldest, 1, 18);
        for (var i = 19; i >= oldest; i--)
        {
            Assert.True(session.Undo());
            Verify(Value(i), CalculationState.Stale);
        }
        Assert.False(session.CanUndo);
        Assert.True(session.Redo());
        Verify(Value(oldest + 1), CalculationState.Stale);
        Assert.True(session.Undo());

        session.Execute(Input(session, N(-99).Content));
        Calculate(session, calculator);
        Verify(-99, CalculationState.Fresh);
        Assert.False(session.CanRedo);
        Assert.True(session.Undo());
        Verify(Value(oldest), CalculationState.Stale);
        Assert.False(session.CanUndo);
        Assert.True(session.Redo());
        Verify(-99, CalculationState.Stale);
    }

    [Fact]
    public void AutomaticTableResultsMergeWithInitiatingEditAndRetainEarlierHistory()
    {
        using var session = Session();
        var calculator = new WorkbookCalculator(new NoScripts());
        session.Execute(Input(session, N(2).Content));
        Calculate(session, calculator);
        session.Execute(Input(session, N(3).Content));
        Calculate(session, calculator);
        session.ApplyAutomaticDataTableResults(Input(session, N(7).Content, column: 1), session.Revision);
        Calculate(session, calculator);
        VerifyResults(session, 13, CalculationState.Fresh);
        Assert.True(session.Undo());
        Assert.Null(session.Snapshot.Sheets[0].GetCell(0, 1));
        VerifyResults(session, 4, CalculationState.Stale);
        Assert.True(session.Undo());
        VerifyResults(session, 2, CalculationState.Stale);
        Assert.False(session.CanUndo);
        Assert.True(session.Redo());
        VerifyResults(session, 4, CalculationState.Stale);
        Assert.True(session.Redo());
        Assert.Equal(CellValue.FromNumber(7), session.Snapshot.Sheets[0].GetCell(0, 1)!.Value);
        VerifyResults(session, 13, CalculationState.Stale);
    }
}
