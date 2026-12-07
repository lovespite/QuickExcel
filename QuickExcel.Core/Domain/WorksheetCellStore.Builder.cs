using System.Collections;
using System.Diagnostics.CodeAnalysis;

namespace QuickExcel.Domain;

public sealed partial class WorksheetCellStore
{
    // Keep the first pending value inline: a single-cell command never allocates a
    // 32-element array of views. Bulk edits reuse the same edit buffer for each page.
    private sealed class PageEdit(Page? original)
    {
        public uint Mask = original?.Mask ?? 0;
        public uint Modified;
        private int _firstSlot;
        private CellReadData _firstValue;
        private CellReadData[]? _values;

        public CellReadData Read(int slot)
        {
            if ((Modified & (1u << slot)) == 0) return original?.Read(slot) ?? default;
            return _values is null ? _firstValue : _values[slot];
        }
        public void Set(int slot, CellReadData value)
        {
            uint bit = 1u << slot;
            if (_values is not null) _values[slot] = value;
            else if (Modified == 0 || _firstSlot == slot)
            { _firstSlot = slot; _firstValue = value; }
            else
            {
                _values = new CellReadData[PageSlots];
                _values[_firstSlot] = _firstValue;
                _values[slot] = value;
            }
            Modified |= bit;
            Mask = value.Present ? Mask | bit : Mask & ~bit;
        }
        public Page? Freeze()
        {
            if (Mask == 0) return null;
            if (original is not null && Mask == original.Mask && original.TryPatch(this) is { } patched) return patched;
            return Page.Build(Mask, this);
        }
    }

    public sealed class Builder : IReadOnlyDictionary<CellPosition, CellSnapshot>
    {
        private WorksheetCellStore _source;
        private Dictionary<int, PageEdit?[]>? _edits;
        private bool _single;
        private CellPosition _singleKey;
        private CellReadData _singleValue;
        // Intern new text only for this editing batch. An immutable sheet references
        // strings from currently occupied slots, so replaced text can be collected.
        private Dictionary<string, string>? _texts;
        internal Builder(WorksheetCellStore source) { _source = source; Count = source.Count; }
        public int Count { get; private set; }
        public CellSnapshot this[CellPosition key]
        {
            get => GetView(key).ToSnapshot() ?? throw new KeyNotFoundException();
            set => Put(key, CellReadData.From(value), WriteMode.Replace);
        }
        public CellReadData GetView(CellPosition key)
        {
            if (!Valid(key)) return default;
            if (_single && key == _singleKey) return _singleValue;
            if (_edits is not null && _edits.TryGetValue(BlockKey(key), out var pages) && pages[PageIndex(key.Row)] is { } edit)
                return edit.Read(Slot(key));
            return _source.GetView(key);
        }
        public bool ContainsKey(CellPosition key) => GetView(key).Present;
        public bool TryGetValue(CellPosition key, [NotNullWhen(true)] out CellSnapshot? value)
        { value = GetView(key).ToSnapshot(); return value is not null; }
        public void Add(CellPosition key, CellSnapshot value) => Put(key, CellReadData.From(value), WriteMode.Add);
        public bool TryAdd(CellPosition key, CellSnapshot value) => Put(key, CellReadData.From(value), WriteMode.TryAdd);
        public bool TryAddLiteral(CellPosition key, CellValue value, int styleId)
        {
            ArgumentOutOfRangeException.ThrowIfNegative(styleId);
            if (value.Kind == CellValueKind.Text) WorkbookLimits.ValidateText(value.TextValue);
            var cell = styleId <= ushort.MaxValue ? new CellReadData(value, styleId) :
                new CellReadData(new CellSnapshot(CellContent.FromLiteral(value, styleId)));
            return Put(key, cell, WriteMode.TryAdd);
        }
        public bool Remove(CellPosition key)
        {
            if (!GetView(key).Present) return false;
            SetPending(key, default); Count--;
            return true;
        }
        public void Clear()
        {
            _edits = null; _texts = null; _single = false; _singleValue = default; _source = Empty; Count = 0;
        }

        private enum WriteMode { Add, TryAdd, Replace }
        private bool Put(CellPosition key, CellReadData value, WriteMode mode)
        {
            WorkbookLimits.ValidatePosition(key.Row, key.Column);
            var before = GetView(key);
            if (before.Present)
            {
                if (mode == WriteMode.TryAdd || before.SameAs(value)) return false;
                if (mode == WriteMode.Add) throw new ArgumentException("The position already contains a different cell.", nameof(key));
            }
            if (value.SpecialCell is null && value.Value.Kind == CellValueKind.Text && (_edits is not null || _single && _singleKey != key))
            {
                var text = value.Value.TextValue;
                var pool = TextPool();
                if (pool.TryGetValue(text, out var shared)) value = new(CellValue.FromText(shared), value.StyleId);
                else pool.Add(text, text);
            }
            SetPending(key, value);
            if (!before.Present) Count++;
            return true;
        }
        private Dictionary<string, string> TextPool()
        {
            if (_texts is not null) return _texts;
            _texts = new(StringComparer.Ordinal);
            if (_single && _singleValue.SpecialCell is null && _singleValue.Value.Kind == CellValueKind.Text)
            {
                var first = _singleValue.Value.TextValue;
                _texts.Add(first, first);
            }
            return _texts;
        }
        private void SetPending(CellPosition key, CellReadData value)
        {
            if (_edits is null)
            {
                if (!_single || key == _singleKey)
                { _single = true; _singleKey = key; _singleValue = value; return; }
                if (_singleValue.SpecialCell is null && _singleValue.Value.Kind == CellValueKind.Text) TextPool();
                Edit(_singleKey).Set(Slot(_singleKey), _singleValue);
                _single = false;
                _singleValue = default;
            }
            Edit(key).Set(Slot(key), value);
        }
        private PageEdit Edit(CellPosition key)
        {
            int blockKey = BlockKey(key), index = PageIndex(key.Row);
            _edits ??= [];
            if (!_edits.TryGetValue(blockKey, out var pages))
                _edits.Add(blockKey, pages = new PageEdit?[PagesPerBlock]);
            return pages[index] ??= new PageEdit(_source.Find(key));
        }

        public WorksheetCellStore ToImmutable()
        {
            if (_single)
            {
                // A committed keystroke needs no mutable block directory or page-edit array.
                // Publish exactly one page and replace the path in the immutable block map.
                if (!_source.GetView(_singleKey).SameAs(_singleValue))
                {
                    int key = BlockKey(_singleKey), index = PageIndex(_singleKey.Row);
                    _source._blocks.TryGetValue(key, out var block);
                    var pages = block is null ? new Page?[PagesPerBlock] : (Page?[])block.Pages.Clone();
                    var edit = new PageEdit(pages[index]);
                    edit.Set(Slot(_singleKey), _singleValue);
                    pages[index] = edit.Freeze();
                    var updated = pages[index] is null && Array.TrueForAll(pages, static page => page is null)
                        ? _source._blocks.Remove(key) : _source._blocks.SetItem(key, new Block(pages));
                    _source = Count == 0 ? Empty : new WorksheetCellStore(updated, Count);
                }
                _single = false;
                _singleValue = default;
                _texts = null;
                return _source;
            }
            if (_edits is null) return _source;
            var blocks = _source._blocks.ToBuilder();
            foreach (var (key, edits) in _edits)
            {
                blocks.TryGetValue(key, out var before);
                var pages = before is null ? new Page?[PagesPerBlock] : (Page?[])before.Pages.Clone();
                for (int i = 0; i < edits.Length; i++)
                    if (edits[i] is { } edit) pages[i] = edit.Freeze();
                if (Array.TrueForAll(pages, static p => p is null)) blocks.Remove(key);
                else blocks[key] = new Block(pages);
            }
            _source = Count == 0 ? Empty : new WorksheetCellStore(blocks.ToImmutable(), Count);
            _edits = null; _texts = null;
            return _source;
        }

        public IEnumerable<CellPosition> Keys => ToImmutable().Keys;
        public IEnumerable<CellSnapshot> Values => ToImmutable().Values;
        public IEnumerator<KeyValuePair<CellPosition, CellSnapshot>> GetEnumerator() => ToImmutable().GetEnumerator();
        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
    }
}
