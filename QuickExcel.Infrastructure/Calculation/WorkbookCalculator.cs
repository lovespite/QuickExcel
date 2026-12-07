using System.Diagnostics;
using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.Formulas;

namespace QuickExcel.Calculation;

/// <summary>Workbook-scoped typed calculation with conservative script rounds and immutable result reuse.</summary>
public sealed class WorkbookCalculator(IScriptRuntimeFactory runtimeFactory) : IWorkbookCalculator, IWorkbookValidation
{
    public IReadOnlyList<ValidationFailure> Check(WorkbookSnapshot snapshot, IReadOnlyList<CellAddress> addresses) => new WorkbookValidation().Check(snapshot, addresses);
    public IReadOnlyList<CellValue> ListValues(WorkbookSnapshot snapshot, SheetId sheet, CellPosition position, WorksheetValidation rule) =>
        new WorkbookValidation().ListValues(snapshot, sheet, position, rule);
    public static readonly TimeSpan TimeLimit = TimeSpan.FromSeconds(5);
    private readonly IScriptRuntimeFactory _factory = runtimeFactory ?? throw new ArgumentNullException(nameof(runtimeFactory));
    private readonly object _gate = new();
    private Cache? _cache;
    private CancellationTokenRegistration _cacheRegistration;
    private sealed record Cache(CalculationRequest Request, CalculationResult Result, WorkbookDependencyIndex? Plan,
        List<int>? EvaluationOrder);

    public CalculationResult Calculate(CalculationRequest request, CancellationToken cancellationToken = default)
    {
        using var lifetime = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, request.CancellationToken);
        cancellationToken = lifetime.Token;
        if (request.ScriptsEnabled && !request.Snapshot.ScriptModules.CanExecute)
            throw new NotSupportedException(MessageText.Get(ScriptModuleSet.MigrationMessage));
        // Compilation has its own bounded isolated role. The execution round's
        // existing five-second clock starts after accepted artifacts exist.
        if (request.ScriptsEnabled && (request.Snapshot.ScriptModules.HasTypeScript || request.Snapshot.ScriptModules.Signature is not null))
            QuickExcel.Runtime.ScriptCompilation.PrepareAsync(request.Snapshot.ScriptModules, request.Stamp, cancellationToken).GetAwaiter().GetResult();
        var timer = Stopwatch.StartNew();
        void Check()
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (timer.Elapsed > TimeLimit) throw new TimeoutException("重算达到 5 秒限制，本轮结果未提交。");
        }
        Check();
        if (request.Snapshot.FileState?.FormulaReadOnly == true)
        {
            var stamp = request.Stamp;
            var retained = new Dictionary<CellAddress, CellCalculation>();
            foreach (var sheet in request.Snapshot.Sheets)
                foreach (var (position, cell) in sheet.Cells.EnumerateSpecialCells())
                {
                    Check();
                    if (cell.Content.Kind != CellContentKind.Formula) continue;
                    retained.Add(new(sheet.Id, position.Row, position.Column), new(cell.Calculation?.Value, CalculationState.Blocked,
                        stamp.InputRevision, stamp.CalculationGeneration, stamp.ScriptGeneration, ["只读公式及其受影响依赖范围未知；保留来源缓存，未重算。"]));
                }
            return new(stamp, retained, [MessageText.Get(WorkbookFileState.FormulaReadOnlyMessage)]);
        }
        if (request.ScriptsEnabled && !request.Snapshot.ScriptModules.CanExecute)
            throw new NotSupportedException(MessageText.Get(ScriptModuleSet.MigrationMessage));
        Cache? prior; lock (_gate) prior = _cache;
        var sameContext = !request.ScriptsEnabled
            && prior is not null && !prior.Request.ScriptsEnabled
            && prior.Request.Stamp.SessionId == request.Stamp.SessionId
            && prior.Request.Stamp.ScriptGeneration == request.Stamp.ScriptGeneration
            && prior.Request.Snapshot.DocumentId == request.Snapshot.DocumentId
            && prior.Request.Snapshot.DateSystem == request.Snapshot.DateSystem
            && prior.Request.Snapshot.TextCompatibilityVersion == request.Snapshot.TextCompatibilityVersion
            && prior.Request.Snapshot.ScriptSource == request.Snapshot.ScriptSource
            && prior.Request.Snapshot.DefinedNames.SequenceEqual(request.Snapshot.DefinedNames)
            && prior.Request.Snapshot.Sheets.Select(s => (s.Id, s.Name, s.Data)).SequenceEqual(request.Snapshot.Sheets.Select(s => (s.Id, s.Name, s.Data)));
        // A forced round still evaluates every formula. It can reuse the bound graph
        // when only literal inputs or calculation stamps changed.
        var plan = sameContext ? prior!.Plan : null;
        var edits = new List<CellAddress>();
        if (sameContext && (!request.ForceFull || plan is not null))
            foreach (var (address, formulaChanged) in Changed(prior!.Request.Snapshot, request.Snapshot, Check))
            {
                if (formulaChanged) plan = null;
                if (!request.ForceFull) edits.Add(address);
                else if (plan is null) break;
            }
        var index = plan ?? new WorkbookDependencyIndex(request.Snapshot, Check, includePortability: false);
        if (plan is null && index.Nodes.Values.Any(n => n.Cell.Content.DynamicArray || DynamicArrayFunctions.UsesArrays(n.Expression)))
            return ArrayCalculationRound.Calculate(request with { CancellationToken = cancellationToken }, _factory, Check, timer);
        var reusable = sameContext && !request.ForceFull && (plan is not null || !index.Nodes.Values.Any(n => n.Script));
        var affected = reusable ? index.AffectedBy(edits, Check) : null;
        if (reusable && plan is null) affected!.UnionWith(index.Closure(index.Nodes.Where(p => p.Value.Volatile).Select(p => p.Key), Check));
        var cells = new Dictionary<CellAddress, CellCalculation>(index.Nodes.Count);
        var diagnostics = new List<string>();
        var evaluated = 0; var reused = 0;
        void Store(CellAddress address, CellValue? value, CalculationState state, IEnumerable<string>? messages = null)
        {
            var stamp = request.Stamp;
            var notes = messages is null || messages.TryGetNonEnumeratedCount(out var count) && count == 0
                ? [] : messages.Take(20).Select(m => m.Length > 2000 ? m[..2000] : m).ToArray();
            cells[address] = new(value, state, stamp.InputRevision, stamp.CalculationGeneration, stamp.ScriptGeneration, notes);
            if (notes.Length == 0 || diagnostics.Count >= 100) return;
            var sheet = request.Snapshot.GetSheet(address.SheetId);
            foreach (var note in notes)
            {
                if (diagnostics.Count == 100) break;
                diagnostics.Add($"{sheet.Name}!{FormulaSyntax.ColumnName(address.Column)}{address.Row + 1}：{note}");
            }
        }
        using var runtime = request.ScriptsEnabled && !request.Snapshot.ScriptModules.EntriesFor("formula-functions").IsEmpty ? _factory.Create(new ScriptRuntimeRequest(request.Snapshot.ScriptModules,
            request.Stamp, TimeLimit - timer.Elapsed, cancellationToken)
        { RuntimeLifetime = request.RuntimeLifetime }) : null;
        Check();
        var functions = new Dictionary<string, ScriptFunctionDescriptor>(StringComparer.OrdinalIgnoreCase);
        if (runtime is not null)
        {
            foreach (var descriptor in runtime.FunctionDescriptors)
            {
                if (StandardFunctions.Signatures.ContainsKey(ExcelFormulaNames.CanonicalName(descriptor.Name)) || !functions.TryAdd(descriptor.Name, descriptor))
                    throw new InvalidOperationException($"脚本函数 {descriptor.Name} 与内置函数或其他注册冲突。");
                descriptor.Validate();
            }
        }
        var evaluator = new TypedEvaluator(request.Snapshot, cells, runtime, functions, Check);
        var unavailable = index.Nodes.Where(p => p.Value.VisibilityBlocked || p.Value.Script && FormulaSyntax.Walk(p.Value.Expression).OfType<FunctionNode>().Any(f =>
            !StandardFunctions.Signatures.ContainsKey(f.Name) && (!functions.ContainsKey(f.Name) || f.Name.StartsWith("_xlfn.", StringComparison.OrdinalIgnoreCase) || f.Name.StartsWith("_xlws.", StringComparison.OrdinalIgnoreCase))))
            .Select(p => p.Key);
        var blockedByUnavailable = plan is not null ? new HashSet<CellAddress>() : index.Closure(unavailable, Check);
        // A reusable bound graph has the same edges and priority order, including
        // on F9. Replay its schedule without recounting or releasing every edge.
        var order = plan is not null ? prior!.EvaluationOrder : null;
        var recordOrder = order is null && index.CanReusePlan && !request.ScriptsEnabled && !request.IsProvisional
            ? new List<int>(index.Nodes.Count) : null;
        foreach (var address in index.CycleMembers)
            if (blockedByUnavailable.Contains(address)) Store(address, index.Nodes[address].Cell.Calculation?.Value, CalculationState.Blocked, ["包含不可用函数，不能据部分依赖图确认计算语义；保留旧缓存。"]);
            else Store(address, CellValue.FromError(CellErrorCode.Cycle), CalculationState.Error, ["循环引用：此单元格属于循环强连通分量。"]);
        IScriptInvocationBatch? batch = null;
        var queued = new List<(CellAddress Address, TypedEvaluator.PreparedScriptCall Call)>();
        var queuedIds = new HashSet<int>();
        void StoreEvaluated(CellAddress address, Func<CellValue> evaluate)
        {
            var notes = new List<string>();
            CellValue value;
            try
            {
                value = evaluate();
                if (value is { Kind: CellValueKind.Text } text && text.TextValue.Length > WorkbookLimits.MaxCellTextLength)
                    throw new FormatException("计算结果超过单元格文本长度限制。");
            }
            catch (Exception e) when (e is FormulaValueException or FormatException or OverflowException or ArgumentException)
            {
                value = CellValue.FromError(e is FormulaValueException formula ? formula.Code : CellErrorCode.Value);
                notes.Add(e.Message);
            }
            if (index.Nodes[address].ParseError is { } parseError) notes.Add(parseError);
            if (value.Kind == CellValueKind.Error && notes.Count == 0) notes.Add($"计算结果：{CellInput.DisplayText(value)}");
            Store(address, value, value.Kind == CellValueKind.Error ? CalculationState.Error : CalculationState.Fresh, notes);
        }
        void Flush()
        {
            if (batch is null || batch.Count == 0) return;
            Check();
            var replies = batch.Invoke();
            Check();
            if (replies.Count != queued.Count) throw new ScriptRuntimeFailureException("Protocol", "脚本批次结果数量不匹配，本轮未提交。");
            for (var i = 0; i < queued.Count; i++)
            {
                Check();
                var (address, call) = queued[i];
                StoreEvaluated(address, () => evaluator.CompleteScript(call, replies[i]));
            }
            batch = null; queued.Clear(); queuedIds.Clear();
        }
        foreach (int id in order ?? index.EvaluationOrder(Check))
        {
            Check();
            var address = index.Address(id);
            recordOrder?.Add(id);
            var node = index.Nodes[address];
            var canBatch = runtime is IScriptBatchRuntime && evaluator.CanBatch(node.Expression);
            // Release graph edges in exactly the original priority order, but flush before a
            // consumer reads a pending result or any non-batchable expression executes.
            if (!canBatch) Flush();
            else if (queuedIds.Count > 0)
                foreach (int dependency in index.Dependencies(id))
                    if (queuedIds.Contains(dependency)) { Flush(); break; }
            if (reusable && !affected!.Contains(address) && prior!.Result.Cells.TryGetValue(address, out var cached)
                && cached.State is CalculationState.Fresh or CalculationState.Error)
            {
                Store(address, cached.Value, cached.State, cached.Diagnostics); reused++;
            }
            else
            {
                evaluated++;
                var notes = new List<string>();
                var blocked = blockedByUnavailable.Contains(address) || !request.ScriptsEnabled && node.Script;
                var upstreamCycle = false;
                foreach (int dependency in index.Dependencies(id))
                {
                    var d = cells[index.Address(dependency)];
                    blocked |= d.State == CalculationState.Blocked;
                    upstreamCycle |= d.State == CalculationState.Error && d.Value is { Kind: CellValueKind.Error, ErrorCode: CellErrorCode.Cycle };
                }
                CellValue? value;
                if (!blocked && upstreamCycle)
                {
                    value = CellValue.FromError(CellErrorCode.Cycle);
                    notes.Add("依赖循环引用：此单元格不属于循环分量，其上游包含循环。");
                    blocked = false;
                }
                else if (blocked)
                {
                    value = node.Cell.Calculation?.Value;
                    notes.Add("函数不可用、脚本未启用或上游结果受阻。");
                }
                else
                {
                    evaluator.CurrentSheet = address.SheetId;
                    object? prepared = null;
                    try
                    {
                        if (canBatch) prepared = evaluator.PrepareScript(node.Expression);
                    }
                    catch (Exception e) when (e is FormulaValueException or FormatException or OverflowException or ArgumentException)
                    {
                        Flush();
                        StoreEvaluated(address, () => throw e);
                        continue;
                    }
                    if (prepared is TypedEvaluator.PreparedScriptCall call)
                    {
                        batch ??= ((IScriptBatchRuntime)runtime!).CreateBatch();
                        if (!batch.TryAdd(call.Descriptor.Name, call.Arguments))
                        {
                            Flush();
                            batch = ((IScriptBatchRuntime)runtime!).CreateBatch();
                            if (!batch.TryAdd(call.Descriptor.Name, call.Arguments))
                                throw new ScriptRuntimeFailureException("InputLimit", "单次脚本调用超过批次限额。");
                        }
                        queued.Add((address, call)); queuedIds.Add(id);
                    }
                    else
                    {
                        Flush();
                        StoreEvaluated(address, () => prepared is CellValue error ? error : evaluator.CellResult(node.Expression));
                    }
                    continue;
                }
                Flush();
                Store(address, value, blocked ? CalculationState.Blocked : value?.Kind == CellValueKind.Error ? CalculationState.Error : CalculationState.Fresh, notes);
            }
        }
        Flush();
        Check();
        if (cells.Count != index.Nodes.Count) throw new InvalidOperationException("计算计划未完成，拒绝发布部分结果。");
        if (runtime is not null) diagnostics.AddRange(runtime.GetLogs().Take(Math.Max(0, 100 - diagnostics.Count)).Select(l => "JavaScript：" + l));
        Check();
        var result = new CalculationResult(request.Stamp, cells, diagnostics)
        { Statistics = new(index.Nodes.Count, evaluated + index.CycleMembers.Count, reused, !reusable, timer.Elapsed) };
        if (!request.IsProvisional)
            Remember(new(request, result, !request.ScriptsEnabled && index.CanReusePlan ? index : null, order ?? recordOrder), cancellationToken);
        return result;
    }

    private void Remember(Cache next, CancellationToken cancellationToken)
    {
        var stamp = next.Request.Stamp;
        // The round token is cancelled on commit. The runtime lifetime spans successful
        // rounds and ends when the document closes or its execution context is reset.
        var lifetime = next.Request.RuntimeLifetime;
        lock (_gate)
        {
            cancellationToken.ThrowIfCancellationRequested();
            lifetime.ThrowIfCancellationRequested();
            if (_cache?.Request.Stamp is { } previous && previous.SessionId == stamp.SessionId
                && previous.CalculationGeneration > stamp.CalculationGeneration) return;

            _cache = next;
            if (_cacheRegistration.Token == lifetime) return;
            // A previous lifetime's callback may already be waiting for this lock.
            _cacheRegistration.Unregister();
            // A long-lived session should not keep a short-lived calculator alive.
            _cacheRegistration = lifetime.UnsafeRegister(static (state, ended) =>
            {
                if (((WeakReference<WorkbookCalculator>)state!).TryGetTarget(out var calculator))
                    calculator.ReleaseCache(ended);
            }, new WeakReference<WorkbookCalculator>(this));
        }
    }

    private void ReleaseCache(CancellationToken lifetime)
    {
        lock (_gate)
        {
            if (_cache?.Request.RuntimeLifetime != lifetime) return;
            _cache = null;
            _cacheRegistration = default;
        }
    }

    private static IEnumerable<(CellAddress Address, bool FormulaChanged)> Changed(WorkbookSnapshot before, WorkbookSnapshot after, Action check)
    {
        foreach (var sheet in after.Sheets)
        {
            var old = before.GetSheet(sheet.Id);
            if (ReferenceEquals(sheet.Cells, old.Cells)) continue;
            if (sheet.TryGetSingleInputChange(old, out var edit))
            {
                if (edit is { } p)
                {
                    var prior = old.Cells.GetView(p);
                    var next = sheet.Cells.GetView(p);
                    if (!prior.ContentEquals(next))
                        yield return (new(sheet.Id, p.Row, p.Column),
                            prior.ContentKind == CellContentKind.Formula || next.ContentKind == CellContentKind.Formula);
                }
                continue;
            }
            // Commits replace calculation stamps but keep positions. Walk both maps
            // together, checking the keys before using the corresponding old value.
            using var previous = old.Cells.EnumerateViews().GetEnumerator();
            var added = 0;
            foreach (var (position, cell) in sheet.Cells.EnumerateViews())
            {
                check();
                var prior = previous.MoveNext() && previous.Current.Key == position
                    ? previous.Current.Value : old.Cells.GetView(position);
                if (!prior.Present) added++;
                if (!prior.ContentEquals(cell))
                    yield return (new(sheet.Id, position.Row, position.Column),
                        prior.ContentKind == CellContentKind.Formula || cell.ContentKind == CellContentKind.Formula);
            }
            if (old.Cells.Count + added == sheet.Cells.Count) continue;
            foreach (var (position, cell) in old.Cells.EnumerateViews())
            {
                check();
                if (!sheet.Cells.ContainsKey(position))
                    yield return (new(sheet.Id, position.Row, position.Column), cell.ContentKind == CellContentKind.Formula);
            }
        }
    }
}
