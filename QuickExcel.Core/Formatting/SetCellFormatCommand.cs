using QuickExcel.Domain;
using System.Collections.Immutable;

namespace QuickExcel.Core;

internal interface ICellFormattingCommand
{
    int TargetCount { get; }

    static CellAddress[] Capture(IEnumerable<CellAddress> addresses)
    {
        var targets = addresses.Take(WorkbookLimits.MaxCells + 1).ToArray();
        if (targets.Length > WorkbookLimits.MaxCells)
            throw new ArgumentException(MessageText.Get("编辑数量超过工作簿容量。"), nameof(addresses));
        return targets;
    }
}

/// <summary>Commit all tabs of the format dialog as one history entry.</summary>
public sealed class SetCellFormatCommand(IEnumerable<CellAddress> addresses, CellStylePatch style, CellBorderPatch? borders) : DocumentCommand, ICellFormattingCommand
{
    int ICellFormattingCommand.TargetCount => _addresses.Length;
    private readonly CellAddress[] _addresses = ICellFormattingCommand.Capture(addresses);
    internal override CommandDraft Prepare(WorkbookSnapshot snapshot)
    {
        if (style == new CellStylePatch() && borders is not null)
            return new SetCellBordersCommand(_addresses, borders).Prepare(snapshot);
        var first = new SetCellStyleCommand(_addresses, style).Prepare(snapshot);
        if (borders is null) return first;
        var second = new SetCellBordersCommand(_addresses, borders).Prepare(first.Snapshot);
        var changes = first.Changes.Concat(second.Changes).GroupBy(c => c.Address)
            .Select(g => new CellChange(g.Key, g.First().Before, g.Last().After)).ToImmutableArray();
        return second with { Changes = changes, CalculationUnchanged = true };
    }
}
