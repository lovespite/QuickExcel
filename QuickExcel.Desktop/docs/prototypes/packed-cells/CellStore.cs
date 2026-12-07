using System.Collections.Immutable;
using QuickExcel.Domain;

namespace QuickExcel.Prototypes.PackedCells;

internal readonly record struct CellData(bool Present, CellValue Value, int StyleId,
    RichCellText? RichText = null, WorksheetPhoneticProperties? PhoneticProperties = null);

internal interface IPrototypeSheet
{
    CellData Read(int row, int column);
    IPrototypeSheet WithNumber(int row, int column, double value);
}

internal interface IRowReadableSheet : IPrototypeSheet
{
    void ReadRow(int row, int firstColumn, Span<CellData> destination);
}

internal static class RowRanges
{
    public static void Validate(int row, int firstColumn, int length)
    {
        if ((uint)row >= WorkbookLimits.MaxRows) throw new ArgumentOutOfRangeException(nameof(row));
        if ((uint)firstColumn > WorkbookLimits.MaxColumns || length > WorkbookLimits.MaxColumns - firstColumn)
            throw new ArgumentOutOfRangeException(nameof(firstColumn));
    }
}

// The production cell map as imported, with the lookup and single-item builder operations
// from WorksheetSnapshot.GetCell and SetCellsCommand. Both adapters expose only cell storage.
internal sealed class DictionarySheet(ImmutableDictionary<CellPosition, CellSnapshot> cells) : IRowReadableSheet
{
    // Production now imports into blocks. Reconstruct the original dictionary representation
    // for comparisons, outside the timing and heap-capture phases.
    public DictionarySheet(WorksheetCellStore store) : this(store.ToImmutableDictionary()) { }

    public CellData Read(int row, int column)
    {
        WorkbookLimits.ValidatePosition(row, column);
        return ReadAt(row, column);
    }

    public void ReadRow(int row, int firstColumn, Span<CellData> destination)
    {
        RowRanges.Validate(row, firstColumn, destination.Length);
        for (int i = 0; i < destination.Length; i++)
            destination[i] = ReadAt(row, firstColumn + i);
    }

    private CellData ReadAt(int row, int column)
    {
        var cell = cells.GetValueOrDefault(new CellPosition(row, column));
        return cell is null ? default : new CellData(true, cell.Value, cell.Content.StyleId,
            cell.Content.RichText, cell.Content.PhoneticProperties);
    }

    public IPrototypeSheet WithNumber(int row, int column, double value)
    {
        WorkbookLimits.ValidatePosition(row, column);
        var position = new CellPosition(row, column);
        var before = cells.GetValueOrDefault(position);
        if (before?.Content.RichText is not null || before?.Content.PhoneticProperties is not null)
            throw new InvalidOperationException("Editing rich or phonetic text requires explicit flattening.");
        var content = CellContent.FromLiteral(CellValue.FromNumber(value), before?.Content.StyleId ?? 0);
        if (before?.Content == content) return this;
        var builder = cells.ToBuilder();
        builder[position] = new CellSnapshot(content);
        return new DictionarySheet(builder.ToImmutable());
    }
}

// The external heap reader starts at these two instance fields and counts shared objects once.
internal sealed class ProbeRoots(IPrototypeSheet current)
{
    public static ProbeRoots? Inspectable;
    public IPrototypeSheet Current = current;
    public readonly List<IPrototypeSheet> History = [];

    public void Edit(CellPosition position, double value)
    {
        var next = Current.WithNumber(position.Row, position.Column, value);
        History.Add(Current);
        Current = next;
    }

    public void Undo()
    {
        int last = History.Count - 1;
        Current = History[last];
        History.RemoveAt(last);
    }
}
