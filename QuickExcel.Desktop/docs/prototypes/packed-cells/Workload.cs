using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Globalization;
using System.Linq;
using System.Runtime.CompilerServices;
using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Prototypes.PackedCells;

internal sealed class Workload
{
    private const int EditCount = 256;
    private const int BlockRows = 32;
    private const int BlockColumns = 8;
    private const int DataRowsPerFrame = 31;
    private const int ColumnsPerFrame = 12;
    private const int VerticalStep = 16;
    // A:L, I:T, M:X and E:P. The third pass includes four absent columns.
    private static readonly int[] FirstColumns = [0, 8, 12, 4];

    private readonly int[] _visibleRows;
    private readonly int _framesPerPass;
    private readonly ImmutableArray<StyleDefinition> _styles;
    private readonly ExcelDateSystem _dateSystem;

    private Workload(int[] visibleRows, CellPosition[] dispersed, CellPosition[] local,
        ImmutableArray<StyleDefinition> styles, ExcelDateSystem dateSystem)
    {
        _visibleRows = visibleRows;
        _framesPerPass = (visibleRows.Length - DataRowsPerFrame + VerticalStep - 1) / VerticalStep + 1;
        Dispersed = dispersed;
        Local = local;
        _styles = styles;
        _dateSystem = dateSystem;
    }

    public CellPosition[] Dispersed { get; }
    public CellPosition[] Local { get; }
    public int FrameCount => FirstColumns.Length * _framesPerPass;
    public int ReadsPerFrame => (DataRowsPerFrame + 1) * ColumnsPerFrame;

    public static Workload From(WorkbookSnapshot book, WorksheetSnapshot sheet)
    {
        var filtered = WorksheetFilterEngine.Evaluate(book, sheet.Id, WorksheetFilterEngine.CanUseSourceCaches(book));
        var visible = Enumerable.Range(1, sheet.UsedRowCount - 1)
            .Where(row => sheet.Rows.GetValueOrDefault(row)?.Hidden != true && !filtered.Contains(row))
            .ToArray();
        // Hold style and column constant in both edit patterns. These are existing numeric
        // literals in column A; switching an address never exercises insert or delete.
        var numericRows = visible.Where(row => sheet.GetCell(row, 0) is
            { Content.Kind: CellContentKind.Literal, Value.Kind: CellValueKind.Number }).ToArray();
        if (numericRows.Length < EditCount)
            throw new InvalidOperationException("The edit workload needs 256 visible numeric cells in column A.");
        var dispersed = Enumerable.Range(0, EditCount)
            .Select(i => new CellPosition(numericRows[(int)((long)i * (numericRows.Length - 1) / (EditCount - 1))], 0))
            .ToArray();

        var fullBlock = numericRows.GroupBy(row => row / BlockRows)
            .Where(group => group.Count() == BlockRows)
            .OrderBy(group => Math.Abs(group.Key * BlockRows - sheet.UsedRowCount / 2))
            .FirstOrDefault(group => group.All(row => Enumerable.Range(0, BlockColumns)
                .All(col => sheet.GetCell(row, col) is not null)))
            ?? throw new InvalidOperationException("The local workload needs a full 32 by 8 block with 32 visible numeric cells in column A.");
        var local = Enumerable.Range(0, EditCount)
            .Select(i => new CellPosition(fullBlock.Key * BlockRows + i % BlockRows, 0)).ToArray();
        return new Workload(visible, dispersed, local, book.Styles, book.DateSystem);
    }

    public long Scroll(IPrototypeSheet sheet, bool format) => ScrollCore(sheet, null, format);

    public long ScrollRow(IRowReadableSheet sheet, bool format) => ScrollCore(sheet, sheet, format);

    [InlineArray(ColumnsPerFrame)]
    private struct RowBuffer
    {
        private CellData _first;
    }

    private long ScrollCore(IPrototypeSheet sheet, IRowReadableSheet? rowReader, bool format)
    {
        long checksum = 17;
        RowBuffer buffer = default;
        Span<CellData> rowCells = buffer;
        var lastTop = _visibleRows.Length - DataRowsPerFrame;
        for (int pass = 0; pass < FirstColumns.Length; pass++)
        {
            int firstColumn = FirstColumns[pass];
            for (int frame = 0; frame < _framesPerPass; frame++)
            {
                int offset = Math.Min(frame * VerticalStep, lastTop);
                int top = pass % 2 == 0 ? offset : lastTop - offset;
                for (int viewportRow = 0; viewportRow <= DataRowsPerFrame; viewportRow++)
                {
                    int row = viewportRow == 0 ? 0 : _visibleRows[top + viewportRow - 1];
                    if (rowReader is null)
                    {
                        for (int column = firstColumn; column < firstColumn + ColumnsPerFrame; column++)
                            checksum = Consume(checksum, sheet.Read(row, column), format);
                    }
                    else
                    {
                        rowReader.ReadRow(row, firstColumn, rowCells);
                        foreach (ref readonly var cell in rowCells)
                            checksum = Consume(checksum, cell, format);
                    }
                }
            }
        }
        return checksum;
    }

    private long Consume(long checksum, in CellData cell, bool format)
    {
        var value = cell.Value;
        long payload = value.Kind switch
        {
            CellValueKind.Number => BitConverter.DoubleToInt64Bits(value.NumberValue),
            CellValueKind.Text => TextSample(value.TextValue),
            CellValueKind.Boolean => value.BooleanValue ? 1 : 0,
            CellValueKind.Error => (long)value.ErrorCode,
            _ => 0
        };
        checksum = Mix(checksum, cell.Present ? 1 : 0);
        checksum = Mix(checksum, cell.StyleId);
        checksum = Mix(checksum, (int)value.Kind);
        checksum = Mix(checksum, payload);
        checksum = Mix(checksum, cell.RichText?.Runs.Length ?? 0);
        checksum = Mix(checksum, cell.PhoneticProperties is null ? 0 : 1);
        if (format)
        {
            // No screen/picture or cell-value cache. Only the production formatter's
            // parsed-style cache is shared between visits. Missing cells here use General.
            var display = CellDisplayFormatter.FormatDisplay(value, _styles[cell.StyleId],
                _dateSystem, CultureInfo.InvariantCulture);
            checksum = Mix(checksum, TextSample(display.Text));
        }
        return checksum;
    }

    private static long Mix(long prior, long value) => unchecked(prior * 1000003L + value);

    // Bound the cost of consuming text so scanning long strings does not hide lookup costs.
    // The separate cell-by-cell equivalence check is responsible for full text and rich runs.
    private static long TextSample(string text) => text.Length == 0 ? 0 :
        ((long)text.Length << 32) | ((long)text[0] << 16) | text[^1];
}
