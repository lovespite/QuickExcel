using System.Collections.Immutable;
using QuickExcel.Domain;

namespace QuickExcel.Core;

public sealed partial class DocumentSession
{
    // Large formatting edits usually change only an ID. Retain neither cell map:
    // undo and redo apply the recorded styles to the current inputs and caches.
    // Missing cells are distinct from explicit blanks overriding inherited styles.
    private readonly record struct StyleChange(int Sheet, CellPosition Position, short Before, short After);

    private static HistoryEntry CaptureFormatting(WorkbookSnapshot before, WorkbookSnapshot after,
        ImmutableArray<CellChange> changes, bool calculationUnchanged)
    {
        static HistoryFrame Metadata(WorkbookSnapshot snapshot) => HistoryFrame.Capture(
            snapshot.WithSheets(snapshot.Sheets.Select(s => s.WithCells(ImmutableDictionary<CellPosition, CellSnapshot>.Empty))), null);

        var indices = before.Sheets.Select((s, i) => (s.Id, Index: i)).ToDictionary(p => p.Id, p => p.Index);
        var styles = ImmutableArray.CreateBuilder<StyleChange>(changes.Length);
        var inputs = ImmutableArray.CreateBuilder<(CellContent? Before, CellContent? After)>();
        var rich = new HashSet<RichCellText>(ReferenceEqualityComparer.Instance);
        var blank = CellContent.FromLiteral(CellValue.Blank);
        long bytes = 16L * changes.Length + 1024L * before.Sheets.Length;
        long Cost(CellContent? content)
        {
            if (content is null) return 0;
            var payload = content.RichText is { } text
                ? (rich.Add(text) ? RichTextEditing.EstimatedBytes(text) : 0)
                : content.Kind == CellContentKind.Formula ? 2L * content.FormulaText.Length
                : content.LiteralValue.Kind == CellValueKind.Text ? 2L * content.LiteralValue.TextValue.Length : 0;
            return 256L + payload + 2L * (content.PhoneticProperties?.FontXml.Length ?? 0);
        }

        foreach (var change in changes)
        {
            var a = change.Address;
            var old = change.Before?.Content;
            var next = change.After?.Content;
            var oldStyle = checked((short)(old?.StyleId ?? -1));
            var newStyle = checked((short)(next?.StyleId ?? -1));
            if ((old ?? blank).WithStyle(next?.StyleId ?? 0) != (next ?? blank))
            {
                // Whole-cell font edits can also replace rich runs. Automatic data
                // table results may have been folded into the initiating edit.
                inputs.Add((old, next));
                bytes += 16L + Cost(old) + Cost(next);
                oldStyle = newStyle = FormattingHistory.HasInput;
            }
            styles.Add(new(indices[a.SheetId], new(a.Row, a.Column), oldStyle, newStyle));
        }
        return new(Metadata(before), Metadata(after), [], false, calculationUnchanged)
        {
            Formatting = new(styles.MoveToImmutable(), inputs.ToImmutable(), bytes)
        };
    }

    private sealed record FormattingHistory(ImmutableArray<StyleChange> Styles,
        ImmutableArray<(CellContent? Before, CellContent? After)> Inputs, long Bytes)
    {
        public const short HasInput = -2;

        public IEnumerable<CellAddress> Addresses(WorkbookSnapshot snapshot) => Styles.Select(s =>
            new CellAddress(snapshot.Sheets[s.Sheet].Id, s.Position.Row, s.Position.Column));

        public WorkbookSnapshot Restore(WorkbookSnapshot metadata, WorkbookSnapshot current, bool redo)
        {
            var cells = metadata.Sheets.Select(s => current.GetSheet(s.Id).Cells.ToBuilder()).ToArray();
            // A calculation can create spill children after the format command.
            // They cache the style inherited when they were created, including
            // IDs that may disappear when restoring an earlier style table.
            for (var i = 0; i < cells.Length; i++)
            {
                var target = metadata.Sheets[i];
                var source = current.GetSheet(target.Id);
                if (!source.HasSpills || source.Data.RangeStyles == target.Data.RangeStyles) continue;
                foreach (var (position, cell) in source.Cells)
                {
                    if (cell.SpillOwner is null || cell.Content.StyleId != source.GetInheritedStyleId(position.Row, position.Column)) continue;
                    var id = target.GetInheritedStyleId(position.Row, position.Column);
                    if (cell.Content.StyleId != id)
                        cells[i][position] = new(cell.Content.WithStyle(id), cell.Calculation, cell.SpillOwner);
                }
            }
            var inputIndex = 0;
            foreach (var change in Styles)
            {
                var map = cells[change.Sheet];
                var p = change.Position;
                int id = redo ? change.After : change.Before;
                if (id == HasInput)
                {
                    var pair = Inputs[inputIndex++];
                    var content = redo ? pair.After : pair.Before;
                    if (content is null) map.Remove(p);
                    else map[p] = new(content);
                    continue;
                }
                map.TryGetValue(p, out var live);
                if (id < 0)
                {
                    // A subsequent calculation may now spill into a formerly
                    // empty position. Remove its direct style, keep the result.
                    if (live?.SpillOwner is null) { map.Remove(p); continue; }
                    id = metadata.Sheets[change.Sheet].GetInheritedStyleId(p.Row, p.Column);
                }
                map[p] = live is null ? new(CellContent.FromLiteral(CellValue.Blank, id)) :
                    new(live.Content.WithStyle(id), live.Calculation, live.SpillOwner);
            }
            return metadata.WithSheets(metadata.Sheets.Select((s, i) => s.WithCells(cells[i].ToImmutable())));
        }
    }
}
