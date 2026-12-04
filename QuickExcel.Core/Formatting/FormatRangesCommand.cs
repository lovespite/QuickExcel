using System.Collections.Immutable;
using QuickExcel.Domain;

namespace QuickExcel.Core;

/// <summary>Apply one format edit to the union of rectangles. Empty cells remain implicit.</summary>
public sealed class FormatRangesCommand : DocumentCommand
{
    private readonly SheetId _sheetId;
    private readonly ImmutableArray<CellRectangle> _ranges;
    private readonly CellStylePatch? _style;
    private readonly CellBorderPatch? _borders;
    private readonly int? _precision;
    private readonly bool _clear;
    private readonly StyleDefinition? _replace;

    public FormatRangesCommand(SheetId sheetId, IEnumerable<CellRectangle> ranges, CellStylePatch? style = null,
        CellBorderPatch? borders = null, int? precision = null, bool clear = false, StyleDefinition? replace = null)
    {
        _sheetId = sheetId;
        _ranges = ranges.Take(WorkbookLimits.MaxRangeStyles + 1).ToImmutableArray();
        if (_ranges.Length > WorkbookLimits.MaxRangeStyles) throw FormatPartition.TooComplex();
        foreach (var r in _ranges)
        {
            WorkbookLimits.ValidatePosition(r.Top, r.Left);
            WorkbookLimits.ValidatePosition(r.Bottom, r.Right);
            if (r.Bottom < r.Top || r.Right < r.Left) throw new ArgumentException(nameof(ranges));
        }
        if (precision is not (null or -1 or 1)) throw new ArgumentOutOfRangeException(nameof(precision));
        if (borders is not null) CellBorders.Validate(borders);
        _style = style;
        _borders = borders;
        _precision = precision;
        _clear = clear;
        _replace = replace;
    }

    private ImmutableArray<RangeStyle> Selection()
    {
        if (_ranges.Length == 1) return [new(_ranges[0], 0)];
        var union = new FormatPartition();
        foreach (var range in _ranges) union.Add(range);
        var result = new FormatPartition.Builder();
        union.Visit(tile => result.Add(tile, 0));
        return result.Finish();
    }

    private void ValidateTargets(WorksheetSnapshot sheet)
    {
        if (sheet.Data.Protection?.Sheet == true && (_style?.Locked is not null || _style?.FormulaHidden is not null))
            throw new InvalidOperationException(MessageText.Get("请先取消工作表保护再设置锁定属性。"));
        if (!_clear && _replace is null) return;
        foreach (var range in _ranges)
        {
            if (sheet.Data.ConditionalFormats.Any(rule => rule.Ranges.Any(r => ValidationSafety.Overlaps(range, r))))
                throw new NotSupportedException(_clear
                    ? MessageText.Get("清除格式涉及条件格式；请先在条件格式管理器中调整完整规则，操作未应用。")
                    : MessageText.Get("完整/格式粘贴涉及条件格式，尚不能复制或拆分其作用范围；可明确选择只贴值或公式，规则可在条件格式管理器中编辑。"));
            if (_clear) WorkbookClipboard.RequirePlainGeometry(sheet, range);
            else
            {
                WorkbookClipboard.RequireCompleteMerges(sheet, range);
                WorkbookClipboard.RequireNoDrawings(sheet, range);
            }
            WorkbookClipboard.RequireVisibleDimensions(sheet, range);
        }
    }

    // Borders on the union depend on the four neighbors, including those just
    // outside the selection that may carry a conflicting stroke on a shared edge.
    private readonly record struct Effect(bool Selected, BorderStroke? Left = null, BorderStroke? Right = null,
        BorderStroke? Top = null, BorderStroke? Bottom = null, bool Diagonal = false);
    private static readonly BorderStroke Erase = new(0);

    private Effect At(RangeStyleIndex selection, int row, int col, CellRectangle? merge)
    {
        bool Contains(int r, int c) => r >= 0 && r < WorkbookLimits.MaxRows && c >= 0 && c < WorkbookLimits.MaxColumns &&
            selection.Find(r, c).HasValue;
        var selected = Contains(row, col);
        if (_borders is not { } b) return new(selected);
        BorderStroke? Stroke(int r, int c, BorderStroke? outer, BorderStroke? inner, BorderStroke? opposite)
        {
            if (selected && merge?.Contains(r, c) == true) return null;
            if (selected) return Contains(r, c) ? inner : outer;
            return opposite is not null && Contains(r, c) ? Erase : null;
        }
        return new(selected,
            Stroke(row, col - 1, b.Left, b.InsideVertical, b.Right),
            Stroke(row, col + 1, b.Right, b.InsideVertical, b.Left),
            Stroke(row - 1, col, b.Top, b.InsideHorizontal, b.Bottom),
            Stroke(row + 1, col, b.Bottom, b.InsideHorizontal, b.Top),
            selected && (merge is null || row == merge.Value.Top && col == merge.Value.Left) &&
                (b.Diagonal is not null || b.DiagonalUp.HasValue || b.DiagonalDown.HasValue));
    }

    private StyleDefinition Apply(StyleDefinition original, Effect effect, CellValue value)
    {
        var s = original;
        if (effect.Selected)
        {
            s = _replace ?? _style?.Apply(s) ?? s;
            if (_precision is { } delta && !CellDisplayFormatter.TryAdjustDecimalPlaces(s, value, delta, out s))
                throw new InvalidOperationException(MessageText.Get("选区含日期、时间、文本、分数或未支持的自定义格式，请先选择数值格式；本次未修改任何单元格。"));
        }
        if (_borders is not { } b) return s;
        return s with
        {
            LeftBorder = effect.Left?.Style ?? s.LeftBorder, LeftBorderColor = effect.Left is null ? s.LeftBorderColor : effect.Left.Color,
            RightBorder = effect.Right?.Style ?? s.RightBorder, RightBorderColor = effect.Right is null ? s.RightBorderColor : effect.Right.Color,
            TopBorder = effect.Top?.Style ?? s.TopBorder, TopBorderColor = effect.Top is null ? s.TopBorderColor : effect.Top.Color,
            BottomBorder = effect.Bottom?.Style ?? s.BottomBorder, BottomBorderColor = effect.Bottom is null ? s.BottomBorderColor : effect.Bottom.Color,
            DiagonalBorder = effect.Diagonal ? b.Diagonal?.Style ?? s.DiagonalBorder : s.DiagonalBorder,
            DiagonalBorderColor = effect.Diagonal && b.Diagonal is not null ? b.Diagonal.Color : s.DiagonalBorderColor,
            DiagonalUp = effect.Diagonal ? b.DiagonalUp ?? s.DiagonalUp : s.DiagonalUp,
            DiagonalDown = effect.Diagonal ? b.DiagonalDown ?? s.DiagonalDown : s.DiagonalDown
        };
    }

    // Consecutive row/column records with the same format form a single band.
    private static IEnumerable<int> Boundaries(IEnumerable<(int Position, int Style)> metadata)
    {
        int last = -2, previous = -1;
        foreach (var (position, style) in metadata.OrderBy(m => m.Position))
        {
            if (position != last + 1 || style != previous)
            {
                if (last >= 0 && position != last + 1) yield return last + 1;
                yield return position;
            }
            last = position;
            previous = style;
        }
        if (last >= 0) yield return last + 1;
    }

    internal override CommandDraft Prepare(WorkbookSnapshot snapshot)
    {
        var sheet = snapshot.GetSheet(_sheetId);
        if (_ranges.IsEmpty) return new(snapshot, [], false);
        ValidateTargets(sheet);
        var selection = Selection();
        var selected = RangeStyleIndex.For(selection);
        var ranges = new FormatPartition.Builder();
        var partition = new FormatPartition();
        foreach (var r in selection) partition.Add(r.Range, _borders is not null);
        foreach (var r in sheet.Data.RangeStyles) partition.Add(r.Range);
        var merges = _borders is null ? ImmutableArray<RangeStyle>.Empty :
            sheet.MergedCells.Select((m, i) => new RangeStyle(CellRectangle.Parse(m), i)).ToImmutableArray();
        var merged = RangeStyleIndex.For(merges);
        var coverage = new long[merges.Length];
        foreach (var m in merges) partition.Add(m.Range, edges: true);
        partition.SplitRows(Boundaries(sheet.Rows.Where(p => p.Value.ApplyStyle).Select(p => (p.Key, p.Value.StyleId))));
        var columns = Boundaries(sheet.Columns.Where(p => p.Value.StyleId != 0).Select(p => (p.Key, p.Value.StyleId)));

        var styles = snapshot.Styles.ToList();
        var ids = new Dictionary<StyleDefinition, int>();
        for (int i = 0; i < styles.Count; i++) ids.TryAdd(styles[i], i);
        var variants = new Dictionary<(int, Effect), int>();
        int Map(int old, Effect effect, CellValue value)
        {
            if (effect == default) return old;
            bool cache = _precision is null || value.Kind == CellValueKind.Blank;
            if (cache && variants.TryGetValue((old, effect), out var mapped)) return mapped;
            var next = _clear && effect.Selected ? styles[0] : Apply(styles[old], effect, value);
            if (sheet.Data.Protection?.Sheet == true && (styles[old].Locked != next.Locked || styles[old].FormulaHidden != next.FormulaHidden))
                throw new InvalidOperationException(MessageText.Get("请先取消工作表保护再设置锁定属性。"));
            if (_clear && effect.Selected) return 0;
            int id = old;
            if (styles[old] != next && !ids.TryGetValue(next, out id))
            {
                if (styles.Count >= WorkbookLimits.MaxStyles)
                    throw new InvalidOperationException(MessageText.Format($"样式数量超过 {WorkbookLimits.MaxStyles}，操作未应用。"));
                id = styles.Count;
                ids.Add(next, id);
                styles.Add(next);
            }
            if (cache) variants[(old, effect)] = id;
            return id;
        }
        Effect EffectAt(int r, int c, out int? merge)
        {
            merge = merged.Find(r, c);
            return At(selected, r, c, merge is { } index ? merges[index].Range : null);
        }
        bool inheritedChange = false;
        partition.Visit(tile =>
        {
            int row = tile.Top, col = tile.Left;
            var effect = EffectAt(row, col, out var merge);
            if (effect.Selected && merge is { } i) coverage[i] += tile.Count;
            int axis = sheet.Rows.TryGetValue(row, out var metadata) && metadata.ApplyStyle
                ? metadata.StyleId : sheet.Columns.GetValueOrDefault(col)?.StyleId ?? 0;
            var prior = sheet.GetRangeStyleId(row, col);
            var old = prior ?? axis;
            int id = Map(old, effect, CellValue.Blank);
            inheritedChange |= id != old;
            if (id != axis || prior.HasValue && effect == default) ranges.Add(tile, id);
        }, columns);
        for (int i = 0; i < coverage.Length; i++)
            if (coverage[i] != 0 && coverage[i] != merges[i].Range.Count)
                throw new InvalidOperationException(MessageText.Get("请选中完整合并区域后设置边框。"));

        // Only stored overrides need reconciliation. No placeholder cells are created,
        // and each distinct combination of input style and edge pattern is mapped once.
        var cells = sheet.Cells.ToBuilder();
        var changes = ImmutableArray.CreateBuilder<CellChange>();
        var runs = new Dictionary<(RichCellText, int), RichCellText>();
        foreach (var (p, cell) in ExistingCells(sheet, selection))
        {
            var effect = EffectAt(p.Row, p.Column, out _);
            if (effect == default) continue;
            if (effect.Selected && _replace is not null && cell.Content.RichText is not null)
                throw new NotSupportedException(MessageText.Get("富文本分段格式不能通过只贴格式准确映射；请先明确转换为普通文本，整批操作未应用。"));
            int old = cell.Content.StyleId;
            int id = Map(old, effect, cell.Value);
            var content = effect.Selected && _style is not null
                ? _style.FormatContent(cell.Content, id, styles[old], runs) : cell.Content.WithStyle(id);
            if (content == cell.Content) continue;
            var updated = new CellSnapshot(content, cell.Calculation, cell.SpillOwner);
            cells[p] = updated;
            changes.Add(new(new(_sheetId, p.Row, p.Column), cell, updated));
        }
        if (!inheritedChange && changes.Count == 0) return new(snapshot, [], false);
        var data = inheritedChange ? sheet.Data with { RangeStyles = ranges.Finish() } : sheet.Data;
        var result = new WorksheetSnapshot(sheet.Id, sheet.Name, cells.ToImmutable(), sheet.Rows, sheet.Columns, sheet.MergedCells,
            sheet.Images, sheet.ShowGridLines, sheet.DefaultRowHeight, sheet.TabColor, sheet.View, sheet.Visibility, sheet.Printing, sheet.Annotations, data);
        var updatedBook = new WorkbookSnapshot(snapshot.DocumentId, snapshot.Revision, snapshot.DateSystem,
            snapshot.Sheets.Select(s => s.Id == _sheetId ? result : s), snapshot.ScriptSource, styles, snapshot.ScriptModules,
            snapshot.FileState, snapshot.DefinedNames, snapshot.ActiveSheetId, snapshot.Window, snapshot.TextCompatibilityVersion,
            snapshot.PackageFiles, snapshot.LocalStorage);
        return new(updatedBook, changes.ToImmutable(), false, CalculationUnchanged: true);
    }

    private IEnumerable<KeyValuePair<CellPosition, CellSnapshot>> ExistingCells(WorksheetSnapshot sheet, ImmutableArray<RangeStyle> selection)
    {
        var margin = _borders is null ? 0 : 1;
        var box = new CellRectangle(Math.Max(0, selection.Min(s => s.Range.Top) - margin),
            Math.Max(0, selection.Min(s => s.Range.Left) - margin),
            Math.Min(WorkbookLimits.MaxRows - 1, selection.Max(s => s.Range.Bottom) + margin),
            Math.Min(WorkbookLimits.MaxColumns - 1, selection.Max(s => s.Range.Right) + margin));
        if (box.Count < Math.Min(4096, sheet.Cells.Count))
        {
            for (int r = box.Top; r <= box.Bottom; r++)
                for (int c = box.Left; c <= box.Right; c++)
                    if (sheet.GetCell(r, c) is { } cell) yield return new(new(r, c), cell);
        }
        else
            foreach (var pair in sheet.Cells)
                if (box.Contains(pair.Key.Row, pair.Key.Column)) yield return pair;
    }
}
