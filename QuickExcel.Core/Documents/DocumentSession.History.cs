using System.Collections.Immutable;
using QuickExcel.Domain;

namespace QuickExcel.Core;

public sealed partial class DocumentSession
{
    // A successful scalar round usually gives the whole sheet one version.
    // Store it separately so unchanged results can share cells and dictionary
    // branches even when the next round advances every formula's generation.
    private readonly record struct CacheVersion(CalculationState State, long Revision, long Generation, long Script)
    {
        public static CacheVersion Of(CellCalculation c) => new(c.State, c.InputRevision, c.CalculationGeneration, c.ScriptGeneration);
        public CellCalculation Apply(CellCalculation c, CalculationState state) =>
            Of(c) == (this with { State = state }) ? c : new(c.Value, state, Revision, Generation, Script);
    }

    // Each frame is independently restorable. AddedBytes accounts for new
    // formula storage relative to the preceding frame, FullBytes for eviction
    // of that predecessor. No frame retains its predecessor or a live session.
    private sealed record HistoryFrame(WorkbookSnapshot Stored, ImmutableDictionary<SheetId, CacheVersion> Versions,
        long FullBytes, long AddedBytes, WeakReference<WorkbookSnapshot> Source)
    {
        private static bool Scalar(CellSnapshot cell) => cell.Content.Kind == CellContentKind.Formula &&
            cell.Calculation is { State: CalculationState.Fresh or CalculationState.Stale, Value: not null,
                Array: null, BlockedSpill: null, Diagnostics.Count: 0 };

        public CacheVersion? Version(SheetId sheet, CellSnapshot cell) =>
            Versions.TryGetValue(sheet, out var version) && Scalar(cell) ? version : null;

        // Paste replacement needs the original state, including freshness.
        // Ordinary replay folds version restoration into Invalidate instead.
        public WorkbookSnapshot Restore()
        {
            if (Versions.IsEmpty) return Stored;
            var scalars = new ScalarCalculations();
            return Stored.WithSheets(Stored.Sheets.Select(sheet =>
            {
                if (!Versions.TryGetValue(sheet.Id, out var version)) return sheet;
                var cells = sheet.Cells.ToBuilder();
                foreach (var (p, cell) in sheet.Cells.EnumerateSpecialCells())
                    if (Scalar(cell) && CacheVersion.Of(cell.Calculation!) != version)
                        cells[p] = new(cell.Content, scalars.Share(version.Apply(cell.Calculation!, version.State)));
                return sheet.WithCells(cells.ToImmutable());
            }));
        }

        private static CacheVersion? CommonVersion(WorksheetSnapshot sheet, out bool hasScalars)
        {
            hasScalars = false;
            CacheVersion? common = null;
            foreach (var (_, cell) in sheet.Cells.EnumerateSpecialCells())
            {
                if (!Scalar(cell)) continue;
                hasScalars = true;
                var version = CacheVersion.Of(cell.Calculation!);
                if (common.HasValue && version != common.Value) return null;
                common = version;
            }
            return common;
        }

        private static bool SameResult(CellSnapshot a, CellSnapshot b) =>
            ReferenceEquals(a.Content, b.Content) && Scalar(a) && Scalar(b) && a.Value == b.Value &&
            (a.Value.Kind != CellValueKind.Number ||
                BitConverter.DoubleToInt64Bits(a.Value.NumberValue) == BitConverter.DoubleToInt64Bits(b.Value.NumberValue));

        public static HistoryFrame Capture(WorkbookSnapshot live, HistoryFrame? previous)
        {
            if (previous is not null && previous.Source.TryGetTarget(out var original) && ReferenceEquals(original, live)
                && ReferenceEquals(previous.Stored.FileState, live.FileState))
                return previous with { AddedBytes = 0 };

            var sheets = live.Sheets.ToArray();
            var versions = ImmutableDictionary.CreateBuilder<SheetId, CacheVersion>();
            var full = new CacheCost();
            var added = new CacheCost();
            var changed = false;
            for (var i = 0; i < sheets.Length; i++)
            {
                var sheet = sheets[i];
                if (!sheet.HasFormulas && !sheet.HasSpills) continue;
                var basis = previous?.Stored.Sheets.FirstOrDefault(s => s.Id == sheet.Id);
                if (basis is null || ReferenceEquals(sheet.Cells, basis.Cells))
                {
                    foreach (var (_, cell) in sheet.Cells.EnumerateSpecialCells())
                    {
                        full.Count(cell);
                        if (basis is null) added.Count(cell);
                    }
                    continue;
                }

                var version = CommonVersion(sheet, out var hasScalars);
                if (!hasScalars)
                {
                    // No scalar results to compact. Keep the command's own map,
                    // especially for large literal-only imports and structural edits.
                    foreach (var (p, cell) in sheet.Cells.EnumerateSpecialCells())
                        if (full.Count(cell) && !ReferenceEquals(cell, basis.Cells.GetValueOrDefault(p)))
                            added.Count(cell);
                    continue;
                }
                var builder = basis.Cells.ToBuilder();
                var inserted = 0;
                var shared = false;
                var needsVersion = false;
                var changedFormulas = 0;
                using var old = basis.Cells.EnumerateViews().GetEnumerator();
                foreach (var (p, view) in sheet.Cells.EnumerateViews())
                {
                    var priorView = old.MoveNext() && old.Current.Key == p ? old.Current.Value : basis.Cells.GetView(p);
                    if (!priorView.Present) inserted++;
                    if (view.SpecialCell is not { } current)
                    {
                        if (!priorView.Present || priorView.SpecialCell is not null || view.StyleId != priorView.StyleId ||
                            view.Value != priorView.Value || (view.Value.Kind == CellValueKind.Number &&
                            BitConverter.DoubleToInt64Bits(view.Value.NumberValue) != BitConverter.DoubleToInt64Bits(priorView.Value.NumberValue)))
                            builder[p] = view.ToSnapshot()!;
                        continue;
                    }
                    var prior = priorView.SpecialCell;
                    if (ReferenceEquals(prior, current))
                    {
                        full.Count(current);
                        continue;
                    }
                    if (prior is not null && SameResult(prior, current) &&
                        (version.HasValue || CacheVersion.Of(prior.Calculation!) == CacheVersion.Of(current.Calculation!)))
                    {
                        shared = true;
                        needsVersion |= CacheVersion.Of(prior.Calculation!) != CacheVersion.Of(current.Calculation!);
                        full.Count(prior);
                        continue;
                    }
                    builder[p] = current;
                    full.Count(current);
                    if (added.Count(current)) changedFormulas++;
                }
                if (!shared) continue;
                if (basis.Cells.Count + inserted != sheet.Cells.Count)
                    foreach (var p in basis.Cells.Keys)
                        if (!sheet.Cells.ContainsKey(p)) builder.Remove(p);
                if (needsVersion) versions.Add(sheet.Id, version!.Value);
                // A sparse change also copies paths in the immutable tree.
                if (changedFormulas > 0)
                    added.Bytes += 64L * changedFormulas * (int)Math.Ceiling(Math.Log2((double)sheet.Cells.Count / changedFormulas));
                sheets[i] = sheet.WithScalarCaches(builder.ToImmutable());
                changed = true;
            }
            var metadata = versions.Count * 128L;
            return new(changed ? live.WithSheets(sheets) : live, versions.ToImmutable(),
                full.Bytes + metadata, added.Bytes + metadata, new(live));
        }

        private sealed class CacheCost
        {
            private readonly HashSet<CellCalculation> _seen = new(ReferenceEqualityComparer.Instance);
            public long Bytes;

            public bool Count(CellSnapshot cell)
            {
                if (cell.Content.Kind != CellContentKind.Formula && cell.SpillOwner is null) return false;
                Bytes += 112;
                if (cell.Calculation is not { } cache || _seen.Contains(cache)) return true;
                // Bound bookkeeping. Untracked caches are charged on every use.
                if (_seen.Count < 4096) _seen.Add(cache);
                Bytes += 144L
                    + (cache.Value is { Kind: CellValueKind.Text } value ? value.TextValue.Length * 2L : 0)
                    + (cache.Array is { } array ? array.Values.Length * 32L + array.Values.Where(v => v.Kind == CellValueKind.Text).Sum(v => v.TextValue.Length * 2L) : 0)
                    + cache.Diagnostics.Sum(message => 32L + message.Length * 2L);
                return true;
            }
        }
    }
}
