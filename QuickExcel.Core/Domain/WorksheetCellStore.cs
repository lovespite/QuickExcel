using System.Collections;
using System.Collections.Immutable;
using System.Diagnostics.CodeAnalysis;
using System.Numerics;

namespace QuickExcel.Domain;

/// <summary>A stored cell or a missing position, read without materializing literal wrappers.</summary>
public readonly struct CellReadData
{
    private readonly CellValue _value;
    private readonly int _style;
    public bool Present { get; }
    public CellSnapshot? SpecialCell { get; }
    public CellValue Value => SpecialCell is { } cell ? cell.Value : _value;
    public int StyleId => SpecialCell?.Content.StyleId ?? _style;
    public CellContentKind ContentKind => SpecialCell?.Content.Kind ?? CellContentKind.Literal;
    public string? FormulaText => ContentKind == CellContentKind.Formula ? SpecialCell!.Content.FormulaText : null;
    public bool DynamicArray => SpecialCell?.Content.DynamicArray ?? false;
    public CellCalculation? Calculation => SpecialCell?.Calculation;
    public CellAddress? SpillOwner => SpecialCell?.SpillOwner;
    public RichCellText? RichText => SpecialCell?.Content.RichText;
    public WorksheetPhoneticProperties? PhoneticProperties => SpecialCell?.Content.PhoneticProperties;

    internal CellReadData(CellValue value, int style) { _value = value; _style = style; Present = true; }
    internal CellReadData(CellSnapshot special) { SpecialCell = special; Present = true; }
    internal static CellReadData From(CellSnapshot cell)
    {
        ArgumentNullException.ThrowIfNull(cell);
        var c = cell.Content;
        return c.Kind == CellContentKind.Literal && c.RichText is null && c.PhoneticProperties is null &&
            cell.Calculation is null && cell.SpillOwner is null && c.StyleId <= ushort.MaxValue
            ? new(c.LiteralValue, c.StyleId) : new(cell);
    }

    internal bool SameAs(CellReadData other) => Present == other.Present && (SpecialCell is not null || other.SpecialCell is not null
        ? SpecialCell == other.SpecialCell : _style == other._style && _value == other._value);

    /// <summary>Compare stored input only, excluding derived calculation results and spill ownership.</summary>
    public bool ContentEquals(CellReadData other)
    {
        if (Present != other.Present) return false;
        if (SpecialCell is { } a && other.SpecialCell is { } b) return a.Content == b.Content;
        if (StyleId != other.StyleId) return false;
        var special = SpecialCell ?? other.SpecialCell;
        if (special is null) return _value == other._value;
        var input = special.Content;
        return input.Kind == CellContentKind.Literal && input.RichText is null && input.PhoneticProperties is null &&
            !input.DynamicArray && input.LiteralValue == (SpecialCell is null ? _value : other._value);
    }

    public CellSnapshot? ToSnapshot() => SpecialCell ?? (Present ? new CellSnapshot(CellContent.FromLiteral(_value, _style)) : null);
}

/// <summary>Immutable, sparse cell storage. Each nonempty 32-by-8 block contains up to eight independently shared pages.</summary>
public sealed partial class WorksheetCellStore : IReadOnlyDictionary<CellPosition, CellSnapshot>
{
    private const int Columns = 8, BlockRows = 32, PageSlots = 32, PagesPerBlock = 8;
    private const int BlocksAcross = (WorkbookLimits.MaxColumns + Columns - 1) / Columns;
    private readonly ImmutableDictionary<int, Block> _blocks;
    public static WorksheetCellStore Empty { get; } = new(ImmutableDictionary<int, Block>.Empty, 0);
    private WorksheetCellStore(ImmutableDictionary<int, Block> blocks, int count) { _blocks = blocks; Count = count; }
    public int Count { get; }
    public bool IsEmpty => Count == 0;
    private static bool Valid(CellPosition p) => (uint)p.Row < WorkbookLimits.MaxRows && (uint)p.Column < WorkbookLimits.MaxColumns;
    private static int BlockKey(CellPosition p) => p.Row / BlockRows * BlocksAcross + p.Column / Columns;
    private static int PageIndex(int row) => (row % BlockRows) / (PageSlots / Columns);
    private static int Slot(CellPosition p) => p.Row % (PageSlots / Columns) * Columns + p.Column % Columns;

    private sealed class Block(Page?[] pages)
    {
        public readonly Page?[] Pages = pages;
    }

    public static WorksheetCellStore From(IEnumerable<KeyValuePair<CellPosition, CellSnapshot>>? cells)
    {
        if (cells is null) return Empty;
        if (cells is WorksheetCellStore store) return store;
        if (cells is Builder existing) return existing.ToImmutable();
        var builder = Empty.ToBuilder();
        foreach (var (position, cell) in cells) builder.Add(position, cell);
        return builder.ToImmutable();
    }

    public Builder ToBuilder() => new(this);
    public WorksheetCellStore Add(CellPosition key, CellSnapshot value)
    {
        var builder = ToBuilder(); builder.Add(key, value); return builder.ToImmutable();
    }
    public WorksheetCellStore SetItem(CellPosition key, CellSnapshot value)
    {
        var builder = ToBuilder(); builder[key] = value; return builder.ToImmutable();
    }
    public WorksheetCellStore SetItems(IEnumerable<KeyValuePair<CellPosition, CellSnapshot>> items)
    {
        var builder = ToBuilder();
        foreach (var pair in items) builder[pair.Key] = pair.Value;
        return builder.ToImmutable();
    }
    public WorksheetCellStore Remove(CellPosition key)
    {
        var builder = ToBuilder(); builder.Remove(key); return builder.ToImmutable();
    }

    private Page? Find(CellPosition key) => Valid(key) && _blocks.TryGetValue(BlockKey(key), out var block)
        ? block.Pages[PageIndex(key.Row)] : null;
    public CellReadData GetView(CellPosition key) => Find(key)?.Read(Slot(key)) ?? default;
    internal bool TryGetStyleId(CellPosition key, out int styleId)
    {
        var page = Find(key);
        if (page is not null) return page.TryStyle(Slot(key), out styleId);
        styleId = 0; return false;
    }
    public void ReadRow(int row, int firstColumn, Span<CellReadData> destination)
    {
        if ((uint)row >= WorkbookLimits.MaxRows) throw new ArgumentOutOfRangeException(nameof(row));
        if ((uint)firstColumn > WorkbookLimits.MaxColumns || destination.Length > WorkbookLimits.MaxColumns - firstColumn)
            throw new ArgumentOutOfRangeException(nameof(firstColumn));
        while (!destination.IsEmpty)
        {
            var position = new CellPosition(row, firstColumn);
            int length = Math.Min(Columns - firstColumn % Columns, destination.Length);
            var segment = destination[..length];
            if (_blocks.TryGetValue(BlockKey(position), out var block) && block.Pages[PageIndex(row)] is { } page)
                page.ReadRow(Slot(position), segment);
            else segment.Clear();
            firstColumn += length; destination = destination[length..];
        }
    }

    public CellSnapshot this[CellPosition key] => GetView(key).ToSnapshot() ?? throw new KeyNotFoundException();
    public bool ContainsKey(CellPosition key) => Find(key) is { } page && page.Contains(Slot(key));
    public bool TryGetValue(CellPosition key, [NotNullWhen(true)] out CellSnapshot? value)
    { value = GetView(key).ToSnapshot(); return value is not null; }
    public IEnumerable<CellPosition> Keys => EnumeratePositions();
    public IEnumerable<CellSnapshot> Values => EnumerateViews().Select(p => p.Value.ToSnapshot()!);

    private IEnumerable<(int Top, int Left, Page Page)> EnumeratePages()
    {
        foreach (var (key, block) in _blocks)
        {
            int top = key / BlocksAcross * BlockRows, left = key % BlocksAcross * Columns;
            for (int i = 0; i < PagesPerBlock; i++)
                if (block.Pages[i] is { } page) yield return (top + i * (PageSlots / Columns), left, page);
        }
    }

    private IEnumerable<CellPosition> EnumeratePositions()
    {
        foreach (var (top, left, page) in EnumeratePages())
            for (uint bits = page.Mask; bits != 0; bits &= bits - 1)
            {
                int slot = BitOperations.TrailingZeroCount(bits);
                yield return new(top + slot / Columns, left + slot % Columns);
            }
    }
    public IEnumerable<KeyValuePair<CellPosition, CellReadData>> EnumerateViews()
    {
        foreach (var (top, left, page) in EnumeratePages())
            for (uint bits = page.Mask; bits != 0; bits &= bits - 1)
            {
                int slot = BitOperations.TrailingZeroCount(bits);
                yield return new(new(top + slot / Columns, left + slot % Columns), page.Read(slot));
            }
    }
    public IEnumerable<KeyValuePair<CellPosition, CellSnapshot>> EnumerateSpecialCells()
    {
        foreach (var (top, left, page) in EnumeratePages())
        {
            int index = 0;
            for (uint bits = page.Special; bits != 0; bits &= bits - 1)
            {
                int slot = BitOperations.TrailingZeroCount(bits);
                yield return new(new(top + slot / Columns, left + slot % Columns), page.SpecialCells[index++]);
            }
        }
    }
    public IEnumerator<KeyValuePair<CellPosition, CellSnapshot>> GetEnumerator()
    {
        foreach (var (p, v) in EnumerateViews()) yield return new(p, v.ToSnapshot()!);
    }
    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    internal void GetBounds(out int maxStyleId, out bool hasFormulas, out bool hasSpills, out int usedRowCount, out int usedColumnCount)
    {
        maxStyleId = usedRowCount = usedColumnCount = 0;
        hasFormulas = hasSpills = false;
        foreach (var (top, left, page) in EnumeratePages())
        {
            maxStyleId = Math.Max(maxStyleId, page.MaxStyle);
            hasFormulas |= page.HasFormulas; hasSpills |= page.HasSpills;
            var bits = page.Mask;
            usedRowCount = Math.Max(usedRowCount, top + BitOperations.Log2(bits) / Columns + 1);
            uint columns = (byte)(bits | (bits >> 8) | (bits >> 16) | (bits >> 24));
            usedColumnCount = Math.Max(usedColumnCount, left + BitOperations.Log2(columns) + 1);
        }
    }
}
