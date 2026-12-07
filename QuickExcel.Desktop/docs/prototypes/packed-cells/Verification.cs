using System.Collections.Immutable;
using QuickExcel.Domain;

namespace QuickExcel.Prototypes.PackedCells;

internal static class Verification
{
    public static object Run(WorksheetSnapshot sheet, Workload work)
    {
        IPrototypeSheet baseline = new DictionarySheet(sheet.Cells);
        IPrototypeSheet packed = PackedSheet.From(sheet);
        int rowCount = sheet.Cells.Keys.Max(p => p.Row) + 1;
        int columnCount = sheet.Cells.Keys.Max(p => p.Column) + 1;

        // Scan every position in the bounding box plus one missing row and column.
        // The expected value comes directly from the production sheet, independently of both adapters.
        int CompareAll(IPrototypeSheet store, Dictionary<CellPosition, double> changes)
        {
            int checkedPositions = 0;
            for (int row = 0; row <= rowCount; row++)
            for (int column = 0; column <= columnCount; column++)
            {
                var cell = sheet.GetCell(row, column);
                var expected = cell is null ? default : new CellData(true, cell.Value, cell.Content.StyleId,
                    cell.Content.RichText, cell.Content.PhoneticProperties);
                if (changes.TryGetValue(new(row, column), out var number))
                    expected = expected with { Value = CellValue.FromNumber(number) };
                Require(expected == store.Read(row, column), $"Cell mismatch at ({row}, {column}).");
                checkedPositions++;
            }
            return checkedPositions;
        }

        var positionsComparedPerScan = CompareAll(baseline, []);
        CompareAll(packed, []);
        foreach (var store in new[] { baseline, packed })
        foreach (var trace in new[] { work.Local, work.Dispersed })
        {
            var roots = new ProbeRoots(store);
            var previous = new CellData[trace.Length];
            var expected = new Dictionary<CellPosition, double>();
            for (int i = 0; i < trace.Length; i++)
            {
                var p = trace[i];
                previous[i] = roots.Current.Read(p.Row, p.Column);
                Require(previous[i].Value.Kind == CellValueKind.Number, "The edit trace must select existing numbers.");
                roots.Edit(p, Program.NumberFor(i));
                expected[p] = Program.NumberFor(i);
                Require(roots.Current.Read(p.Row, p.Column) == (previous[i] with { Value = CellValue.FromNumber(expected[p]) }),
                    "Edited value or style mismatch.");
            }
            CompareAll(store, []);
            CompareAll(roots.Current, expected);
            for (int i = trace.Length - 1; i >= 0; i--)
            {
                roots.Undo();
                Require(roots.Current.Read(trace[i].Row, trace[i].Column) == previous[i], "Undo value mismatch.");
            }
            Require(ReferenceEquals(roots.Current, store) && roots.History.Count == 0, "Initial version was not restored.");
            CompareAll(roots.Current, []);
        }
        var rich = sheet.Cells.First(p => p.Value.Content.RichText is not null).Key;
        foreach (var store in new[] { baseline, packed })
        {
            bool rejected = false;
            try { store.WithNumber(rich.Row, rich.Column, 0); }
            catch (InvalidOperationException) { rejected = true; }
            Require(rejected, "Rich text was silently overwritten.");
        }
        Require(work.Scroll(baseline, false) == work.Scroll(packed, false), "Viewport read checksum mismatch.");
        Require(work.Scroll(baseline, true) == work.Scroll(packed, true), "Display formatting checksum mismatch.");
        VerifySparseBlocks();
        var cells = sheet.Cells.Values;
        return new
        {
            sheet = sheet.Name, rowCount, columnCount, positionsComparedPerScan, stored = cells.Count(),
            valueKinds = cells.GroupBy(c => c.Value.Kind.ToString()).ToDictionary(g => g.Key, g => g.Count()),
            styles = cells.GroupBy(c => c.Content.StyleId).ToDictionary(g => g.Key, g => g.Count()),
            richTextCells = cells.Count(c => c.Content.RichText is not null),
            phoneticCells = cells.Count(c => c.Content.PhoneticProperties is not null),
            formulaCells = cells.Count(c => c.Content.Kind == CellContentKind.Formula),
            blocks = sheet.Cells.Keys.GroupBy(p => (p.Row / 32, p.Column / 8)).Count(),
            hiddenRows = sheet.Rows.Values.Count(r => r.Hidden), work.FrameCount, work.ReadsPerFrame,
            localSteps = work.Local.Length, localPositions = work.Local.Distinct().Count(),
            dispersedSteps = work.Dispersed.Length, dispersedPositions = work.Dispersed.Distinct().Count(),
            dispersedBlocks = work.Dispersed.Select(p => (p.Row / 32, p.Column / 8)).Distinct().Count(),
            comparison = "passed"
        };
    }

    // The dense workbook alone does not cover gaps within a block, empty blocks or boolean/error payloads.
    private static void VerifySparseBlocks()
    {
        var cells = ImmutableDictionary<CellPosition, CellSnapshot>.Empty
            .Add(new(0, 0), new(CellContent.FromLiteral(CellValue.Blank, 7)))
            .Add(new(7, 7), new(CellContent.FromLiteral(CellValue.FromBoolean(true))))
            .Add(new(8, 0), new(CellContent.FromLiteral(CellValue.FromError(CellErrorCode.DivisionByZero))))
            .Add(new(31, 7), new(CellContent.FromLiteral(CellValue.FromText("edge"))));
        var source = new WorksheetSnapshot(SheetId.New(), "sparse", cells);
        IPrototypeSheet baseline = new DictionarySheet(cells);
        IPrototypeSheet packed = PackedSheet.From(source);
        void Compare()
        {
            for (int row = 0; row <= 32; row++)
            for (int col = 0; col <= 8; col++)
                Require(baseline.Read(row, col) == packed.Read(row, col), "Sparse block rank or metadata mismatch.");
        }
        Compare();
        foreach (var p in new CellPosition[] { new(0, 2), new(32, 8), new(7, 7), new(0, 0) })
        {
            var before = packed;
            var old = before.Read(p.Row, p.Column);
            baseline = baseline.WithNumber(p.Row, p.Column, 123);
            packed = packed.WithNumber(p.Row, p.Column, 123);
            Require(before.Read(p.Row, p.Column) == old, "Editing mutated an old block.");
            Compare();
        }
    }

    private static void Require(bool condition, string message)
    {
        if (!condition) throw new InvalidDataException(message);
    }
}
