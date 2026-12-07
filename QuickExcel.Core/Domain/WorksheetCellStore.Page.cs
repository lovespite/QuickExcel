using System.Numerics;

namespace QuickExcel.Domain;

public sealed partial class WorksheetCellStore
{
    // Each mask indexes a separate, tightly packed array. Blank and boolean values
    // need no payload. Rich inputs and calculation caches keep their exact identity.
    private sealed class Page
    {
        public uint Mask, Special;
        private uint _text, _number, _error, _boolean, _true;
        public CellSnapshot[] SpecialCells = [];
        private string[] _strings = [];
        private long[] _numbers = [];
        private ushort _uniformStyle;
        private ushort[]? _styles;
        public int MaxStyle;
        public bool HasFormulas, HasSpills;

        private static int Index(uint occupied, uint bit) => BitOperations.PopCount(occupied & (bit - 1));
        public bool Contains(int slot) => (Mask & (1u << slot)) != 0;
        public bool TryStyle(int slot, out int style)
        {
            uint bit = 1u << slot;
            if ((Mask & bit) == 0) { style = 0; return false; }
            style = (Special & bit) != 0 ? SpecialCells[Index(Special, bit)].Content.StyleId :
                _styles is null ? _uniformStyle : _styles[Index(Mask, bit)];
            return true;
        }
        public CellReadData Read(int slot)
        {
            uint bit = 1u << slot;
            if ((Mask & bit) == 0) return default;
            if ((Special & bit) != 0) return new(SpecialCells[Index(Special, bit)]);
            int style = _styles is null ? _uniformStyle : _styles[Index(Mask, bit)];
            if ((_text & bit) != 0) return new(CellValue.FromText(_strings[Index(_text, bit)]), style);
            if (((_number | _error) & bit) != 0)
            {
                long value = _numbers[Index(_number | _error, bit)];
                return new((_error & bit) == 0 ? CellValue.FromNumber(BitConverter.Int64BitsToDouble(value))
                    : CellValue.FromError((CellErrorCode)value), style);
            }
            return new((_boolean & bit) != 0 ? CellValue.FromBoolean((_true & bit) != 0) : CellValue.Blank, style);
        }

        public void ReadRow(int start, Span<CellReadData> destination)
        {
            uint first = 1u << start;
            int stringIndex = Index(_text, first), numberIndex = Index(_number | _error, first);
            int specialIndex = Index(Special, first), styleIndex = Index(Mask, first);
            var bit = first;
            for (int i = 0; i < destination.Length; i++, bit <<= 1)
            {
                if ((Mask & bit) == 0) { destination[i] = default; continue; }
                int style = _styles is null ? _uniformStyle : _styles[styleIndex];
                styleIndex++;
                if ((Special & bit) != 0) destination[i] = new(SpecialCells[specialIndex++]);
                else
                {
                    CellValue value;
                    if ((_text & bit) != 0) value = CellValue.FromText(_strings[stringIndex++]);
                    else if ((_number & bit) != 0) value = CellValue.FromNumber(BitConverter.Int64BitsToDouble(_numbers[numberIndex++]));
                    else if ((_error & bit) != 0) value = CellValue.FromError((CellErrorCode)_numbers[numberIndex++]);
                    else value = (_boolean & bit) != 0 ? CellValue.FromBoolean((_true & bit) != 0) : CellValue.Blank;
                    destination[i] = new(value, style);
                }
            }
        }

        // First determine array sizes, then fill once. Sparse new pages never allocate
        // an array of 32 cell objects. No editing buffer is retained in the resulting page.
        public static Page Build(uint occupied, PageEdit edit)
        {
            var page = new Page { Mask = occupied };
            int nextStyle = 0;
            for (uint bits = occupied; bits != 0; bits &= bits - 1)
            {
                int slot = BitOperations.TrailingZeroCount(bits);
                var cell = edit.Read(slot);
                uint bit = 1u << slot;
                int style = cell.StyleId;
                page.MaxStyle = Math.Max(page.MaxStyle, style);
                // Special cells carry their original style, including out-of-workbook-range IDs.
                ushort packedStyle = (ushort)(cell.SpecialCell is null ? style : 0);
                if (nextStyle == 0) page._uniformStyle = packedStyle;
                else if (page._styles is null && packedStyle != page._uniformStyle)
                {
                    page._styles = new ushort[BitOperations.PopCount(occupied)];
                    page._styles.AsSpan(0, nextStyle).Fill(page._uniformStyle);
                }
                if (page._styles is not null) page._styles[nextStyle] = packedStyle;
                nextStyle++;
                if (cell.SpecialCell is not null)
                {
                    page.Special |= bit;
                    page.HasFormulas |= cell.ContentKind == CellContentKind.Formula;
                    page.HasSpills |= cell.SpillOwner.HasValue;
                    continue;
                }
                switch (cell.Value.Kind)
                {
                    case CellValueKind.Number: page._number |= bit; break;
                    case CellValueKind.Text: page._text |= bit; break;
                    case CellValueKind.Boolean:
                        page._boolean |= bit;
                        if (cell.Value.BooleanValue) page._true |= bit;
                        break;
                    case CellValueKind.Error: page._error |= bit; break;
                }
            }
            if (page._text != 0) page._strings = new string[BitOperations.PopCount(page._text)];
            if (page.Special != 0) page.SpecialCells = new CellSnapshot[BitOperations.PopCount(page.Special)];
            if ((page._number | page._error) != 0) page._numbers = new long[BitOperations.PopCount(page._number | page._error)];
            int textIndex = 0, numberIndex = 0, specialIndex = 0;
            for (uint bits = page._text | page.Special | page._number | page._error; bits != 0; bits &= bits - 1)
            {
                int slot = BitOperations.TrailingZeroCount(bits);
                var cell = edit.Read(slot);
                if (cell.SpecialCell is { } special) page.SpecialCells[specialIndex++] = special;
                else if (cell.Value.Kind == CellValueKind.Text) page._strings[textIndex++] = cell.Value.TextValue;
                else page._numbers[numberIndex++] = cell.Value.Kind == CellValueKind.Number
                    ? BitConverter.DoubleToInt64Bits(cell.Value.NumberValue) : (int)cell.Value.ErrorCode;
            }
            return page;
        }

        // Most edits either replace a scalar in place or install a new generation of
        // formula caches. Preserve the masks, style data and other payload arrays.
        public Page? TryPatch(PageEdit edit)
        {
            for (uint bits = edit.Modified; bits != 0; bits &= bits - 1)
            {
                int slot = BitOperations.TrailingZeroCount(bits);
                var before = Read(slot);
                var after = edit.Read(slot);
                if (!before.Present || !after.Present || before.StyleId != after.StyleId) return null;
                if (before.SpecialCell is not null || after.SpecialCell is not null)
                {
                    if (before.SpecialCell is null || after.SpecialCell is null || before.ContentKind != after.ContentKind ||
                        before.SpillOwner.HasValue != after.SpillOwner.HasValue) return null;
                }
                else if (before.Value.Kind != after.Value.Kind) return null;
            }
            var result = (Page)MemberwiseClone();
            if ((edit.Modified & _text) != 0) result._strings = (string[])_strings.Clone();
            if ((edit.Modified & Special) != 0) result.SpecialCells = (CellSnapshot[])SpecialCells.Clone();
            if ((edit.Modified & (_number | _error)) != 0) result._numbers = (long[])_numbers.Clone();
            for (uint bits = edit.Modified; bits != 0; bits &= bits - 1)
            {
                int slot = BitOperations.TrailingZeroCount(bits);
                var cell = edit.Read(slot);
                uint bit = 1u << slot;
                if ((bit & Special) != 0) result.SpecialCells[Index(Special, bit)] = cell.SpecialCell!;
                else if ((bit & _text) != 0) result._strings[Index(_text, bit)] = cell.Value.TextValue;
                else if ((bit & (_number | _error)) != 0) result._numbers[Index(_number | _error, bit)] =
                    cell.Value.Kind == CellValueKind.Number ? BitConverter.DoubleToInt64Bits(cell.Value.NumberValue) : (int)cell.Value.ErrorCode;
                else if ((bit & _boolean) != 0)
                    result._true = cell.Value.BooleanValue ? result._true | bit : result._true & ~bit;
            }
            return result;
        }
    }
}
