using System;
using System.Collections.Generic;
using System.Collections.Immutable;
using System.Linq;
using System.Numerics;
using QuickExcel.Domain;

namespace QuickExcel.Prototypes.PackedCells;

internal abstract class PackedSheet : IRowReadableSheet
{
    private const int BlockRows = 32;
    private const int BlockColumns = 8;

    private static int BlockKey(int row, int column) =>
        (row / BlockRows) * (WorkbookLimits.MaxColumns / BlockColumns) + column / BlockColumns;

    private static int Offset(int row, int column) => row % BlockRows * BlockColumns + column % BlockColumns;

    private readonly record struct TextEntry(string Text, RichCellText? RichText, WorksheetPhoneticProperties? PhoneticProperties);

    public abstract CellData Read(int row, int column);
    public abstract void ReadRow(int row, int firstColumn, Span<CellData> destination);
    public abstract IPrototypeSheet WithNumber(int row, int column, double value);

    public static PackedSheet From(WorksheetSnapshot sheet) => From(sheet, 0);

    public static PackedSheet From(WorksheetSnapshot sheet, int pageSlots)
    {
        ArgumentNullException.ThrowIfNull(sheet);
        return pageSlots switch
        {
            0 => Build<FlatPayload>(sheet, 0),
            32 or 64 => Build<PagedPayload>(sheet, pageSlots),
            _ => throw new ArgumentOutOfRangeException(nameof(pageSlots))
        };
    }

    private static PackedSheet Build<T>(WorksheetSnapshot sheet, int pageSlots) where T : struct, IPayload<T>
    {
        // Intern during construction only. The published snapshot keeps just the compact table.
        var textIds = new Dictionary<TextEntry, int>();
        var texts = new List<TextEntry>();
        int Intern(CellContent content)
        {
            var entry = new TextEntry(content.LiteralValue.TextValue, content.RichText, content.PhoneticProperties);
            if (textIds.TryGetValue(entry, out var index)) return index;
            index = texts.Count;
            textIds.Add(entry, index);
            texts.Add(entry);
            return index;
        }

        var blocks = ImmutableDictionary.CreateBuilder<int, Block<T>>();
        foreach (var group in sheet.Cells.GroupBy(p => BlockKey(p.Key.Row, p.Key.Column)))
        {
            var mask = new ulong[BlockRows * BlockColumns / 64];
            foreach (var position in group.Select(p => p.Key))
            {
                var offset = Offset(position.Row, position.Column);
                mask[offset / 64] |= 1UL << (offset % 64);
            }
            var count = group.Count();
            var kinds = new byte[count];
            var styles = new ushort[count];
            var payload = new long[count];
            foreach (var (position, cell) in group)
            {
                var content = cell.Content;
                if (content.Kind != CellContentKind.Literal || cell.SpillOwner.HasValue || cell.Calculation is not null)
                    throw new NotSupportedException("This prototype requires literal cells without cached calculations or spills.");
                var value = content.LiteralValue;
                if (value.Kind != CellValueKind.Text && (content.RichText is not null || content.PhoneticProperties is not null))
                    throw new NotSupportedException("Text metadata on a non-text cell cannot be packed.");
                var index = Block<T>.Rank(mask, Offset(position.Row, position.Column));
                kinds[index] = (byte)value.Kind;
                styles[index] = checked((ushort)content.StyleId);
                payload[index] = value.Kind switch
                {
                    CellValueKind.Blank => 0,
                    CellValueKind.Number => BitConverter.DoubleToInt64Bits(value.NumberValue),
                    CellValueKind.Text => Intern(content),
                    CellValueKind.Boolean => value.BooleanValue ? 1 : 0,
                    CellValueKind.Error => (int)value.ErrorCode,
                    _ => throw new ArgumentOutOfRangeException(nameof(value))
                };
            }
            blocks.Add(group.Key, new Block<T>(mask, kinds, styles, T.Create(payload, pageSlots)));
        }
        return new Store<T>(blocks.ToImmutable(), texts.ToArray(), pageSlots);
    }

    private sealed class Store<T>(ImmutableDictionary<int, Block<T>> blocks, TextEntry[] texts, int pageSlots)
        : PackedSheet where T : struct, IPayload<T>
    {
        public override CellData Read(int row, int column)
        {
            WorkbookLimits.ValidatePosition(row, column);
            return blocks.TryGetValue(BlockKey(row, column), out var block)
                ? block.Read(Offset(row, column), texts)
                : default;
        }

        public override void ReadRow(int row, int firstColumn, Span<CellData> destination)
        {
            RowRanges.Validate(row, firstColumn, destination.Length);
            while (!destination.IsEmpty)
            {
                int length = Math.Min(destination.Length, BlockColumns - firstColumn % BlockColumns);
                var segment = destination[..length];
                if (blocks.TryGetValue(BlockKey(row, firstColumn), out var block))
                    block.ReadRow(Offset(row, firstColumn), segment, texts);
                else segment.Clear();
                destination = destination[length..];
                firstColumn += length;
            }
        }

        public override IPrototypeSheet WithNumber(int row, int column, double value)
        {
            WorkbookLimits.ValidatePosition(row, column);
            int key = BlockKey(row, column), offset = Offset(row, column);
            var number = CellValue.FromNumber(value);
            var kind = (byte)number.Kind;
            var bits = number.Kind == CellValueKind.Number ? BitConverter.DoubleToInt64Bits(value) : (int)number.ErrorCode;
            if (!blocks.TryGetValue(key, out var block))
            {
                var mask = new ulong[BlockRows * BlockColumns / 64];
                mask[offset / 64] = 1UL << (offset % 64);
                var single = new Block<T>(mask, [kind], [0], T.Create([bits], pageSlots));
                return new Store<T>(blocks.Add(key, single), texts, pageSlots);
            }
            var updated = block.WithNumber(offset, kind, bits, texts);
            return ReferenceEquals(block, updated) ? this : new Store<T>(blocks.SetItem(key, updated), texts, pageSlots);
        }
    }

    // Numeric payloads retain the IEEE 754 bits. Text payloads index the shared table.
    // All arrays are private and frozen after construction. Numeric edits only copy payload.
    private sealed class Block<T>(ulong[] mask, byte[] kinds, ushort[] styles, T payload) where T : struct, IPayload<T>
    {
        internal static int Rank(ulong[] bits, int offset)
        {
            int word = offset / 64;
            int rank = BitOperations.PopCount(bits[word] & ((1UL << (offset % 64)) - 1));
            for (int i = 0; i < word; i++) rank += BitOperations.PopCount(bits[i]);
            return rank;
        }

        private bool Contains(int offset) => (mask[offset / 64] & (1UL << (offset % 64))) != 0;

        internal CellData Read(int offset, TextEntry[] texts)
        {
            if (!Contains(offset)) return default;
            return Decode(Rank(mask, offset), texts);
        }

        internal void ReadRow(int offset, Span<CellData> destination, TextEntry[] texts)
        {
            if (kinds.Length == BlockRows * BlockColumns)
            {
                for (int i = 0; i < destination.Length; i++)
                    destination[i] = Decode(offset + i, texts);
                return;
            }
            // One segment covers at most eight columns and cannot cross a 64-bit mask word.
            var occupied = mask[offset / 64] >> (offset % 64);
            int slot = Rank(mask, offset);
            for (int i = 0; i < destination.Length; i++)
            {
                destination[i] = (occupied & 1) == 0 ? default : Decode(slot++, texts);
                occupied >>= 1;
            }
        }

        private CellData Decode(int index, TextEntry[] texts)
        {
            var bits = payload.Read(index);
            if (kinds[index] == (byte)CellValueKind.Text)
            {
                var entry = texts[(int)bits];
                return new CellData(true, CellValue.FromText(entry.Text), styles[index], entry.RichText, entry.PhoneticProperties);
            }
            var value = (CellValueKind)kinds[index] switch
            {
                CellValueKind.Blank => CellValue.Blank,
                CellValueKind.Number => CellValue.FromNumber(BitConverter.Int64BitsToDouble(bits)),
                CellValueKind.Boolean => CellValue.FromBoolean(bits != 0),
                CellValueKind.Error => CellValue.FromError((CellErrorCode)bits),
                _ => throw new InvalidOperationException("Invalid packed cell type.")
            };
            return new CellData(true, value, styles[index]);
        }

        internal Block<T> WithNumber(int offset, byte kind, long bits, TextEntry[] texts)
        {
            var index = Rank(mask, offset);
            if (!Contains(offset))
            {
                var updatedMask = (ulong[])mask.Clone();
                updatedMask[offset / 64] |= 1UL << (offset % 64);
                return new Block<T>(updatedMask, InsertAt(kinds, index, kind), InsertAt(styles, index, (ushort)0), payload.Insert(index, bits));
            }
            long previous = payload.Read(index);
            if (kinds[index] == kind && previous == bits) return this;
            var updatedKinds = kinds;
            if (kinds[index] != kind)
            {
                if (kinds[index] == (byte)CellValueKind.Text)
                {
                    var original = texts[(int)previous];
                    if (original.RichText is not null || original.PhoneticProperties is not null)
                        throw new InvalidOperationException("Replacing formatted text requires an explicit rich-text edit.");
                }
                updatedKinds = (byte[])kinds.Clone();
                updatedKinds[index] = kind;
            }
            return new Block<T>(mask, updatedKinds, styles, payload.Replace(index, bits));
        }
    }

    private static T[] InsertAt<T>(T[] source, int index, T value)
    {
        var result = new T[source.Length + 1];
        Array.Copy(source, 0, result, 0, index);
        result[index] = value;
        Array.Copy(source, index, result, index + 1, source.Length - index);
        return result;
    }

    // These value types live inside each block. The flat layout retains one long[] field.
    private interface IPayload<T> where T : struct, IPayload<T>
    {
        static abstract T Create(long[] values, int pageSlots);
        long Read(int slot);
        T Replace(int slot, long value);
        T Insert(int slot, long value);
    }

    private readonly struct FlatPayload(long[] values) : IPayload<FlatPayload>
    {
        public static FlatPayload Create(long[] values, int pageSlots) => new(values);
        public long Read(int slot) => values[slot];
        public FlatPayload Replace(int slot, long value)
        {
            var updated = (long[])values.Clone();
            updated[slot] = value;
            return new(updated);
        }
        public FlatPayload Insert(int slot, long value) => new(InsertAt(values, slot, value));
    }

    private readonly struct PagedPayload(long[][] pages, int shift) : IPayload<PagedPayload>
    {
        public static PagedPayload Create(long[] values, int pageSlots)
        {
            int shift = BitOperations.Log2((uint)pageSlots);
            var pages = new long[(values.Length + pageSlots - 1) >> shift][];
            for (int i = 0; i < pages.Length; i++)
            {
                int start = i << shift;
                pages[i] = values.AsSpan(start, Math.Min(pageSlots, values.Length - start)).ToArray();
            }
            return new(pages, shift);
        }

        public long Read(int slot) => pages[slot >> shift][slot & ((1 << shift) - 1)];

        public PagedPayload Replace(int slot, long value)
        {
            int page = slot >> shift;
            var updated = (long[][])pages.Clone();
            var data = (long[])pages[page].Clone();
            data[slot & ((1 << shift) - 1)] = value;
            updated[page] = data;
            return new(updated, shift);
        }

        public PagedPayload Insert(int slot, long value)
        {
            int size = 1 << shift;
            int count = ((pages.Length - 1) << shift) + pages[^1].Length + 1;
            var updated = new long[(count + size - 1) >> shift][];
            int firstPage = slot >> shift;
            Array.Copy(pages, updated, firstPage);
            // All earlier pages are unchanged. Later occupied slots shift one place.
            for (int page = firstPage; page < updated.Length; page++)
            {
                int start = page << shift;
                var data = new long[Math.Min(size, count - start)];
                for (int i = 0; i < data.Length; i++)
                {
                    int position = start + i;
                    data[i] = position == slot ? value : Read(position < slot ? position : position - 1);
                }
                updated[page] = data;
            }
            return new(updated, shift);
        }
    }
}
