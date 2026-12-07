using QuickExcel.Domain;

namespace QuickExcel.Prototypes.PackedCells;

internal static class RowVerification
{
    public static object Run(WorksheetSnapshot sheet, Workload work)
    {
        var counting = new CountingReader(new DictionarySheet(sheet.Cells));
        long scalarChecksum = work.Scroll(counting, false);
        Require(work.ScrollRow(counting, false) == scalarChecksum, "Scalar and row traversal differ.");
        Require(counting.ScalarReads == (long)work.FrameCount * work.ReadsPerFrame &&
            counting.RowReadCalls * 12 == counting.ScalarReads, "Viewport read counts differ.");
        long formattedChecksum = work.Scroll(new DictionarySheet(sheet.Cells), true);
        var sparse = SparseFixture();
        var results = new List<object>();
        foreach (int? slots in new int?[] { null, 0, 32, 64 })
        {
            IRowReadableSheet Load(WorksheetSnapshot source) => slots.HasValue
                ? PackedSheet.From(source, slots.Value) : new DictionarySheet(source.Cells);
            var store = Load(sheet);
            var oracle = new Oracle(sheet);
            var width = Math.Min(sheet.UsedColumnCount + 8, WorkbookLimits.MaxColumns);
            var height = Math.Min(sheet.UsedRowCount + 1, WorkbookLimits.MaxRows);
            oracle.Rectangle(store, height, width);
            VerifyHistory(store, oracle, work.Local, height, width);
            VerifyHistory(store, oracle, work.Dispersed, height, width);
            Require(work.ScrollRow(store, false) == scalarChecksum &&
                work.ScrollRow(store, true) == formattedChecksum, "Viewport checksum mismatch.");
            VerifySparse(Load(sparse), sparse);
            results.Add(new { backend = slots.HasValue ? $"packed-{slots}" : "dictionary",
                positionsPerFullScan = height * width, comparison = "passed" });
        }
        return new
        {
            comparison = "passed", work.FrameCount, work.ReadsPerFrame,
            localSteps = work.Local.Length, dispersedSteps = work.Dispersed.Length,
            counting.ScalarReads, counting.RowReadCalls, counting.BlockSegments,
            blockSegmentsDefinition = "8-column segments intersected by actual row calls, counted from coordinates",
            scalarChecksum, formattedChecksum, backends = results
        };
    }

    private static void VerifyHistory(IRowReadableSheet initial, Oracle oracle, CellPosition[] trace, int height, int width)
    {
        var roots = new ProbeRoots(initial);
        var previous = new double?[trace.Length];
        for (int i = 0; i < trace.Length; i++)
        {
            var p = trace[i];
            double number = Program.NumberFor(i);
            var before = (IRowReadableSheet)roots.Current;
            roots.Edit(p, number);
            oracle.Segment(before, p.Row, 0, width);
            previous[i] = oracle.SetNumber(p, number);
            oracle.Segment((IRowReadableSheet)roots.Current, p.Row, 0, width);
        }
        oracle.Rectangle((IRowReadableSheet)roots.Current, height, width);
        // The mutable expectations follow the edit trace independently of the stored versions.
        // Checking each entire edited row also checks its unchanged neighbors and missing suffix.
        for (int i = trace.Length - 1; i >= 0; i--)
        {
            var p = trace[i];
            var latest = (IRowReadableSheet)roots.Current;
            roots.Undo();
            oracle.Segment(latest, p.Row, 0, width);
            oracle.SetNumber(p, previous[i]);
            oracle.Segment((IRowReadableSheet)roots.Current, p.Row, 0, width);
        }
        Require(ReferenceEquals(roots.Current, initial) && roots.History.Count == 0, "Undo did not restore the initial root.");
        oracle.Rectangle(initial, height, width);
    }

    private static WorksheetSnapshot SparseFixture()
    {
        // Leave gaps whose initial occupied ranks are 31, 32, 63 and 64. These exercise both
        // payload-page boundaries even though physical offsets and occupied ranks differ.
        int[] holes = [31, 33, 65, 67, 127, 128, 191, 192, 255];
        var cells = new Dictionary<CellPosition, CellSnapshot>();
        for (int offset = 0; offset < 256; offset++)
            if (Array.IndexOf(holes, offset) < 0)
                cells[new(offset / 8, offset % 8)] = new(CellContent.FromLiteral(CellValue.FromNumber(offset), 1 + offset % 5));
        var text = CellContent.FromLiteral(CellValue.FromText("多色"), 3);
        var rich = CellContent.FromRichText(new RichCellText([new TextRun("多", new(Bold: true)), new TextRun("色")]), 3);
        var phonetic = new WorksheetPhoneticProperties("<font><name val='Arial'/></font>", "noConversion", "left");
        cells[new(0, 0)] = new(CellContent.FromLiteral(CellValue.Blank, 7));
        cells[new(0, 1)] = new(rich);
        cells[new(0, 2)] = new(text with { PhoneticProperties = phonetic });
        cells[new(0, 3)] = new(rich with { PhoneticProperties = phonetic });
        cells[new(0, 4)] = new(text);
        cells[new(0, 5)] = new(CellContent.FromRichText(new RichCellText([new TextRun("多色", new(Italic: true))]), 3));
        cells[new(0, 6)] = new(CellContent.FromLiteral(CellValue.FromBoolean(false), 2));
        cells[new(0, 7)] = new(CellContent.FromLiteral(CellValue.FromError(CellErrorCode.DivisionByZero), 2));
        cells[new(0, 16)] = new(text); // An entirely absent block separates two populated blocks in this row.
        cells[new(WorkbookLimits.MaxRows - 1, WorkbookLimits.MaxColumns - 1)] = new(rich);
        return new WorksheetSnapshot(SheetId.New(), "Sparse", cells);
    }

    private static void VerifySparse(IRowReadableSheet original, WorksheetSnapshot source)
    {
        var oracle = new Oracle(source);
        oracle.Rectangle(original, 33, 26);
        oracle.Segment(original, 0, 5, 17);
        // Each mutation starts at the same root, keeping the intended occupied rank fixed.
        int[] edits = [30, 31, 32, 33, 64, 65, 66, 67, 127, 128, 191, 192, 255];
        var positions = edits.Select(offset => new CellPosition(offset / 8, offset % 8))
            .Concat([new CellPosition(0, 10), new CellPosition(32, 8), new CellPosition(0, 0), new CellPosition(0, 4)]);
        foreach (var p in positions)
        {
            var updated = (IRowReadableSheet)original.WithNumber(p.Row, p.Column, 45689);
            oracle.SetNumber(p, 45689);
            oracle.Rectangle(updated, 33, 26);
            oracle.SetNumber(p, null);
            oracle.Rectangle(original, 33, 26);
        }
        foreach (int col in new[] { 1, 2, 3, 5 })
        {
            ExpectFailure<InvalidOperationException>(() => original.WithNumber(0, col, 1), "Formatted text overwrite");
            oracle.Segment(original, 0, 0, 17);
        }
        VerifyGrowingBlock(original, oracle);
        int lastRow = WorkbookLimits.MaxRows - 1, end = WorkbookLimits.MaxColumns;
        oracle.Segment(original, lastRow, end - 3, 3);
        oracle.Segment(original, 0, 0, 0);
        oracle.Segment(original, lastRow, end, 0);
        foreach (var (row, start, length) in new[]
        {
            (-1, 0, 0), (WorkbookLimits.MaxRows, 0, 0), (0, -1, 0), (0, end + 1, 0),
            (0, end, 1), (lastRow, end - 1, 2), (0, int.MaxValue, 2)
        })
        {
            var buffer = new CellData[length];
            ExpectFailure<ArgumentOutOfRangeException>(() => original.ReadRow(row, start, buffer), "Out-of-range row segment");
        }
    }

    private static void VerifyGrowingBlock(IRowReadableSheet original, Oracle oracle)
    {
        // This block starts empty. In ascending order, entries 33 and 65 append a new
        // payload page. In descending order, those same insertions shift every old slot.
        foreach (bool prepend in new[] { false, true })
        {
            var roots = new ProbeRoots(original);
            var positions = new CellPosition[65];
            void CheckBlock(IRowReadableSheet version)
            {
                for (int row = 32; row < 64; row++) oracle.Segment(version, row, 7, 10);
            }
            CheckBlock(original);
            for (int i = 0; i < positions.Length; i++)
            {
                int offset = prepend ? positions.Length - 1 - i : i;
                var p = positions[i] = new CellPosition(32 + offset / 8, 8 + offset % 8);
                double number = 10000 + offset;
                roots.Edit(p, number);
                oracle.SetNumber(p, number);
                CheckBlock((IRowReadableSheet)roots.Current);
            }
            // Revisit every retained version after all later insertions have completed.
            for (int i = positions.Length - 1; i >= 0; i--)
            {
                roots.Undo();
                oracle.SetNumber(positions[i], null);
                CheckBlock((IRowReadableSheet)roots.Current);
            }
            Require(ReferenceEquals(roots.Current, original), "Growing the block changed its initial root.");
        }
    }

    private sealed class Oracle(WorksheetSnapshot source)
    {
        private readonly Dictionary<CellPosition, double> _overrides = [];
        private CellData[] _scratch = [];
        private static readonly CellData Sentinel = new(true, CellValue.FromError(CellErrorCode.Script), int.MaxValue);

        public double? SetNumber(CellPosition position, double? number)
        {
            double? previous = _overrides.TryGetValue(position, out var current) ? current : null;
            if (number.HasValue) _overrides[position] = number.Value;
            else _overrides.Remove(position);
            return previous;
        }

        public void Rectangle(IRowReadableSheet store, int height, int width)
        {
            for (int row = 0; row < height; row++) Segment(store, row, 0, width);
        }

        public void Segment(IRowReadableSheet store, int row, int start, int length)
        {
            if (_scratch.Length < length + 2) _scratch = new CellData[length + 2];
            var guarded = _scratch.AsSpan(0, length + 2);
            guarded.Fill(Sentinel); // Missing cells must overwrite prior contents too.
            var result = guarded.Slice(1, length);
            store.ReadRow(row, start, result);
            Require(guarded[0] == Sentinel && guarded[^1] == Sentinel, "ReadRow wrote outside its destination.");
            for (int i = 0; i < length; i++)
            {
                int column = start + i;
                var cell = source.GetCell(row, column);
                CellData expected = cell is null ? default : new(true, cell.Value, cell.Content.StyleId,
                    cell.Content.RichText, cell.Content.PhoneticProperties);
                if (_overrides.TryGetValue(new(row, column), out var number))
                    expected = new(true, CellValue.FromNumber(number), expected.StyleId);
                if (result[i] != expected)
                    throw new InvalidDataException($"ReadRow({row}, {start}, {length}) differs at column {column}.");
            }
        }
    }

    private sealed class CountingReader(IRowReadableSheet inner) : IRowReadableSheet
    {
        public long ScalarReads { get; private set; }
        public long RowReadCalls { get; private set; }
        public long BlockSegments { get; private set; }
        public CellData Read(int row, int column)
        {
            ScalarReads++;
            return inner.Read(row, column);
        }
        public void ReadRow(int row, int firstColumn, Span<CellData> destination)
        {
            RowReadCalls++;
            if (!destination.IsEmpty)
                BlockSegments += (firstColumn + destination.Length - 1) / 8 - firstColumn / 8 + 1;
            inner.ReadRow(row, firstColumn, destination);
        }
        public IPrototypeSheet WithNumber(int row, int column, double value) => inner.WithNumber(row, column, value);
    }

    private static void ExpectFailure<T>(Action action, string description) where T : Exception
    {
        try { action(); }
        catch (T) { return; }
        throw new InvalidDataException($"{description} should have thrown {typeof(T).Name}.");
    }

    private static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidDataException(message);
    }
}
