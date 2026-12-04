using QuickExcel.Domain;
using QuickExcel.Formulas;

namespace QuickExcel.Calculation;

/// <summary>Sparse point lookups and row intervals. Single-column intervals only compete with ranges in that column.</summary>
public sealed class WorkbookDependencyIndex
{
    internal sealed class Node(CellSnapshot cell, int order)
    {
        public CellSnapshot Cell { get; } = cell;
        public int Order { get; } = order;
        public FormulaNode Expression { get; set; } = new ValueNode(CellValue.FromError(CellErrorCode.Value));
        public string? ParseError { get; set; }
        public bool Script { get; set; }
        public bool Volatile { get; set; }
        public bool VisibilityBlocked { get; set; }
        public string? PortableFormula { get; set; }
        public HashSet<CellAddress> Dependencies { get; } = [];
        public HashSet<CellAddress> Dependents { get; } = [];
    }

    internal Dictionary<CellAddress, Node> Nodes { get; } = [];
    internal bool CanReusePlan { get; private set; } = true;
    private const int MultipleColumns = -1;
    private readonly Dictionary<CellAddress, List<CellAddress>> _points = [];
    private readonly Dictionary<(SheetId Sheet, int Column), Interval> _ranges = [];
    public IReadOnlySet<CellAddress> CycleMembers { get; }
    public IReadOnlySet<CellAddress> NonPortableCells { get; }

    public WorkbookDependencyIndex(WorkbookSnapshot snapshot, CancellationToken cancellationToken = default)
        : this(snapshot, () => cancellationToken.ThrowIfCancellationRequested()) { }

    internal WorkbookDependencyIndex(WorkbookSnapshot snapshot, Action check, bool includePortability = true)
        : this(snapshot, check, null, includePortability) { }

    internal WorkbookDependencyIndex(WorkbookSnapshot snapshot, Action check, IReadOnlyDictionary<CellAddress, QuickExcel.Core.FormulaSpill>? spills,
        bool includePortability = true)
    {
        var sheets = snapshot.Sheets.ToDictionary(s => s.Name, StringComparer.OrdinalIgnoreCase);
        var references = new Dictionary<(SheetId Sheet, int Column), List<Entry>>();
        var depthCheck = new Stack<(FormulaNode Node, int Depth)>();
        var order = 0; var referenceCount = 0;
        foreach (var sheet in snapshot.Sheets)
        foreach (var (position, cell) in sheet.Cells.Where(p =>
            { check(); return p.Value.Content.Kind == CellContentKind.Formula; }).OrderBy(p => p.Key.Row).ThenBy(p => p.Key.Column))
        {
            check();
            var address = new CellAddress(sheet.Id, position.Row, position.Column);
            var node = new Node(cell, order++); Nodes.Add(address, node);
            try
            {
                node.Expression = FormulaBinding.Bind(FormulaSyntax.Parse(cell.Content.FormulaText), snapshot, sheet.Id, position, cell.Content.DynamicArray);
                var subtotal = false; var projectReferences = false;
                depthCheck.Clear();
                depthCheck.Push((node.Expression, 0));
                while (depthCheck.TryPop(out var item))
                {
                    check();
                    if (item.Depth > 128) throw new FormatException("名称展开后公式嵌套超过 128 层。");
                    switch (item.Node)
                    {
                        case UnaryNode u: depthCheck.Push((u.Operand, item.Depth + 1)); break;
                        case BinaryNode b: depthCheck.Push((b.Left, item.Depth + 1)); depthCheck.Push((b.Right, item.Depth + 1)); break;
                        case FunctionNode f:
                            node.Script |= !StandardFunctions.Signatures.ContainsKey(f.Name);
                            // TEXT validates a referenced format against its literal value at bind time.
                            if (f.Name == "TEXT" && f.Arguments.Count == 2 && f.Arguments[1] is ReferenceNode)
                                CanReusePlan = false;
                            subtotal |= f.Name == "SUBTOTAL";
                            projectReferences |= ConditionalRanges.IsFunction(f.Name) || ReferenceFunctions.IsPosition(f.Name) || ReferenceFunctions.IsDimension(f.Name);
                            foreach (var a in f.Arguments) depthCheck.Push((a, item.Depth + 1));
                            break;
                        case LetNode let:
                            depthCheck.Push((let.Body, item.Depth + 1));
                            foreach (var b in let.Bindings) depthCheck.Push((b.Value, item.Depth + 1));
                            break;
                    }
                }
                // Most expressions use their bound references unchanged. Avoid cloning their
                // entire syntax tree and searching it again for filter dependencies.
                node.VisibilityBlocked = subtotal && SubtotalFunctions.HasUnmodeledFilters(snapshot);
                var parts = FormulaSyntax.Walk(projectReferences ? ConditionalRanges.ForDependencies(node.Expression) : node.Expression);
                if (subtotal) parts = parts.Concat(SubtotalFunctions.FilterDependencies(node.Expression, snapshot));
                foreach (var part in parts)
                {
                    check();
                    if (part is FunctionNode function)
                    {
                        node.Volatile |= function.Name is "TODAY" or "NOW" or "SUBTOTAL";
                    }
                    if (part is not ReferenceNode reference) continue;
                    node.Volatile |= reference.SourceExpression is FunctionNode { Name: "OFFSET" or "INDIRECT" };
                    var target = sheets[reference.Sheet!].Id;
                    if (++referenceCount > 2_000_000) throw new InvalidOperationException("公式引用索引超过 2,000,000 项。");
                    if (reference.Row == reference.EndRow && reference.Column == reference.EndColumn)
                    {
                        var point = new CellAddress(target, reference.Row, reference.Column);
                        if (!_points.TryGetValue(point, out var uses)) _points[point] = uses = new(1);
                        if (uses.Count == 0 || uses[^1] != address) uses.Add(address);
                        continue;
                    }
                    var key = (target, reference.Column == reference.EndColumn ? reference.Column : MultipleColumns);
                    if (!references.TryGetValue(key, out var entries)) references[key] = entries = [];
                    entries.Add(new(reference, address));
                }
                if (includePortability && FormulaSyntax.TryPrintPortable(node.Expression, out var portable)) node.PortableFormula = portable;
            }
            catch (Exception e) when (e is FormatException or OverflowException)
            { node.ParseError = e.Message; node.Expression = new ValueNode(CellValue.FromError(CellErrorCode.Value)); }
            if (node.Script || node.Volatile || node.VisibilityBlocked || node.ParseError is not null)
                CanReusePlan = false;
        }
        foreach (var (key, entries) in references) { check(); _ranges[key] = Interval.Build(entries)!; }
        var edges = 0;
        foreach (var (address, node) in Nodes)
        {
            check();
            foreach (var dependent in DirectDependents(address, check))
            {
                if (!node.Dependents.Add(dependent)) continue;
                Nodes[dependent].Dependencies.Add(address);
                if (++edges > 2_000_000) throw new InvalidOperationException("公式依赖超过 2,000,000 条，未发布本轮结果。");
            }
        }
        if (spills is not null)
        foreach (var spill in spills.Values)
        {
            if (!Nodes.TryGetValue(spill.Anchor, out var producer)) continue;
            for (var row = 0; row < spill.Array.Rows; row++)
            for (var column = 0; column < spill.Array.Columns; column++)
            {
                check();
                if (row == 0 && column == 0) continue;
                foreach (var dependent in DirectDependents(new(spill.Anchor.SheetId, spill.Anchor.Row + row, spill.Anchor.Column + column), check))
                {
                    if (!producer.Dependents.Add(dependent)) continue;
                    Nodes[dependent].Dependencies.Add(spill.Anchor);
                    if (++edges > 2_000_000) throw new InvalidOperationException("数组公式依赖超过 2,000,000 条。");
                }
            }
        }
        CycleMembers = FindCycles(check);
        NonPortableCells = !includePortability ? new HashSet<CellAddress>() : Closure(Nodes.Where(p => p.Value.Script || p.Value.VisibilityBlocked || p.Value.ParseError is not null || p.Value.PortableFormula is null || !p.Value.Cell.Content.DynamicArray && p.Value.Expression is ReferenceNode { IsRange: true }
            || FormulaSyntax.Walk(p.Value.Expression).OfType<FunctionNode>().Any(f => !StandardFunctions.AcceptsArguments(f.Name, f.Arguments.Count))
            || FormulaSyntax.Walk(p.Value.Expression).OfType<ValueNode>().Any(n => n.Value.Kind == CellValueKind.Error && n.Value.ErrorCode is CellErrorCode.Cycle or CellErrorCode.Script))
            .Select(p => p.Key).Concat(CycleMembers), check);
    }

    public IReadOnlySet<CellAddress> AffectedBy(IEnumerable<CellAddress> edits) => AffectedBy(edits, () => { });
    internal HashSet<CellAddress> AffectedBy(IEnumerable<CellAddress> edits, Action check)
    {
        var seeds = new HashSet<CellAddress>();
        foreach (var edit in edits)
        {
            check();
            if (Nodes.ContainsKey(edit)) seeds.Add(edit);
            seeds.UnionWith(DirectDependents(edit, check));
        }
        return Closure(seeds, check);
    }

    internal HashSet<CellAddress> Closure(IEnumerable<CellAddress> seeds, Action check)
    {
        var found = seeds.ToHashSet(); var queue = new Queue<CellAddress>(found);
        while (queue.TryDequeue(out var address))
        {
            check();
            if (!Nodes.TryGetValue(address, out var node)) continue;
            foreach (var dependent in node.Dependents) if (found.Add(dependent)) queue.Enqueue(dependent);
        }
        return found;
    }

    internal IEnumerable<CellAddress> DirectDependents(CellAddress address, Action check)
    {
        if (_points.TryGetValue(address, out var uses))
            foreach (var dependent in uses) { check(); yield return dependent; }
        if (_ranges.TryGetValue((address.SheetId, address.Column), out var column))
            foreach (var dependent in column.Query(address.Row, address.Column, check)) yield return dependent;
        if (_ranges.TryGetValue((address.SheetId, MultipleColumns), out var rectangle))
            foreach (var dependent in rectangle.Query(address.Row, address.Column, check)) yield return dependent;
    }

    // Iterative Kosaraju avoids overflowing the managed stack on long workbook chains.
    private HashSet<CellAddress> FindCycles(Action check)
    {
        var visited = new HashSet<CellAddress>(); var finish = new List<CellAddress>();
        foreach (var (start, node) in Nodes)
        {
            check();
            if (node.Dependencies.Count == 0 && node.Dependents.Count == 0) continue;
            if (!visited.Add(start)) continue;
            var stack = new Stack<(CellAddress Address, IEnumerator<CellAddress> Edges)>();
            stack.Push((start, Nodes[start].Dependencies.GetEnumerator()));
            while (stack.TryPeek(out var frame))
            {
                check();
                if (frame.Edges.MoveNext())
                {
                    var next = frame.Edges.Current;
                    if (visited.Add(next)) stack.Push((next, Nodes[next].Dependencies.GetEnumerator()));
                }
                else { frame.Edges.Dispose(); stack.Pop(); finish.Add(frame.Address); }
            }
        }
        visited.Clear(); var cycles = new HashSet<CellAddress>();
        for (var i = finish.Count - 1; i >= 0; i--)
        {
            var start = finish[i]; if (!visited.Add(start)) continue;
            var component = new List<CellAddress>(); var stack = new Stack<CellAddress>(); stack.Push(start);
            while (stack.TryPop(out var current))
            {
                check(); component.Add(current);
                foreach (var next in Nodes[current].Dependents) if (visited.Add(next)) stack.Push(next);
            }
            if (component.Count > 1 || Nodes[start].Dependencies.Contains(start)) cycles.UnionWith(component);
        }
        return cycles;
    }

    private sealed record Entry(ReferenceNode Range, CellAddress Dependent);
    private sealed class Interval(int center, Entry[] crossing, Interval? left, Interval? right)
    {
        public static Interval? Build(List<Entry> entries)
        {
            if (entries.Count == 0) return null;
            var center = entries.Select(e => e.Range.Row).Order().ElementAt(entries.Count / 2);
            return new(center, entries.Where(e => e.Range.Row <= center && e.Range.EndRow >= center).ToArray(),
                Build(entries.Where(e => e.Range.EndRow < center).ToList()),
                Build(entries.Where(e => e.Range.Row > center).ToList()));
        }
        public IEnumerable<CellAddress> Query(int row, int column, Action check)
        {
            foreach (var entry in crossing) { check(); if (entry.Range.Contains(row, column)) yield return entry.Dependent; }
            var next = row < center ? left : row > center ? right : null;
            if (next is not null) foreach (var address in next.Query(row, column, check)) yield return address;
        }
    }
}
