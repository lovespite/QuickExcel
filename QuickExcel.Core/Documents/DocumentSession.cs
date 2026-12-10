using System.Collections.Immutable;
using QuickExcel.Domain;

namespace QuickExcel.Core;

/// <summary>
/// Owns a document's immutable state. Short commands and result commits share one serialized write gate;
/// calculation and storage run outside that gate against captured snapshots.
/// </summary>
public sealed partial class DocumentSession : IDisposable
{
    private readonly object _gate = new();
    private WorkbookSnapshot _snapshot;
    private readonly LinkedList<HistoryEntry> _undo = new();
    private readonly Stack<HistoryEntry> _redo = new();
    private long _historyBytes;
    private long _savedRevision;
    private long _calculationGeneration;
    private long _scriptGeneration;
    private CancellationTokenSource? _activeCalculation;
    private CancellationTokenSource _runtimeLifetime = new();
    private Guid _activeActionId;
    private bool _scriptsEnabled;
    private bool _closed;
    private ImmutableArray<string> _diagnostics = [];
    private readonly Queue<DocumentChange> _notifications = new();
    private bool _publishing;

    private readonly IWorkbookValidation? _validation;
    private readonly IWorkbookCalculator? _calculator;
    private readonly IWorkbookVirtualFiles? _virtualFiles;
    public DocumentSession(WorkbookSnapshot snapshot, long historyBudgetBytes = 32 * 1024 * 1024, IWorkbookValidation? validation = null, IWorkbookVirtualFiles? virtualFiles = null, IWorkbookCalculator? calculator = null, bool readOnly = false)
    {
        ArgumentNullException.ThrowIfNull(snapshot);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(historyBudgetBytes);
        _snapshot = snapshot;
        IsReadOnly = readOnly;
        _savedRevision = !readOnly && snapshot.FileState?.RequiresMigration == true ? -1 : snapshot.Revision;
        HistoryBudgetBytes = historyBudgetBytes;
        _validation = validation;
        _calculator = calculator;
        _virtualFiles = virtualFiles;
    }

    public Guid SessionId { get; } = Guid.NewGuid();
    public ScriptNetworkSession Network { get; } = new();
    public ScriptFilePicker? UserFilePicker { get; set; }
    public const string ReadOnlyMessage = "工作簿以只读模式打开。请另存为可编辑副本后再修改。";
    public bool IsReadOnly { get; }
    public void RequireWritable()
    {
        if (IsReadOnly) throw new InvalidOperationException(MessageText.Get(ReadOnlyMessage));
    }
    public long HistoryBudgetBytes { get; }
    public int DiscardedHistoryCount { get; private set; }
    public event EventHandler<DocumentChange>? Changed;
    public WorkbookSnapshot Snapshot { get { lock (_gate) { ThrowIfClosed(); return _snapshot; } } }
    public long Revision { get { lock (_gate) return _snapshot.Revision; } }
    public long SavedRevision { get { lock (_gate) return _savedRevision; } }
    public bool IsDirty { get { lock (_gate) return _savedRevision != _snapshot.Revision; } }
    public bool CanUndo { get { lock (_gate) return !_closed && _undo.Count != 0; } }
    public bool CanRedo { get { lock (_gate) return !_closed && _redo.Count != 0; } }
    public long HistoryBytes { get { lock (_gate) return _historyBytes; } }
    public bool ScriptsEnabled { get { lock (_gate) return _scriptsEnabled; } }
    /// <summary>Recovered copies require an explicit save even before their first edit.</summary>
    public void MarkRecoveredUnsaved()
    {
        lock (_gate) { ThrowIfClosed(); RequireWritable(); _savedRevision = -1; }
    }
    public bool IsClosed { get { lock (_gate) return _closed; } }
    public ImmutableArray<string> Diagnostics { get { lock (_gate) return _diagnostics; } }

    public CommandResult Execute(DocumentCommand command, long? expectedRevision = null, bool acceptValidationWarnings = false) =>
        ExecuteCore(command, expectedRevision, acceptValidationWarnings: acceptValidationWarnings);

    /// <summary>Records a cell paste, or atomically replaces the latest unsaved paste using its original destination.</summary>
    public CommandResult ExecuteCellPaste(DocumentCommand command, long expectedRevision, bool replacePrevious = false, bool acceptValidationWarnings = false)
    {
        if (command is not (PasteCellsCommand or PasteExternalCellsCommand or SetCellsCommand))
            throw new ArgumentException("A cell paste command is required.", nameof(command));
        return ExecuteCore(command, expectedRevision, acceptValidationWarnings: acceptValidationWarnings,
            cellPaste: true, replacePreviousPaste: replacePrevious);
    }

    // Calculated trial values are literal cells in the saved workbook. Validate them
    // through the ordinary edit path, but let one undo restore the initiating edit.
    public CommandResult ApplyAutomaticDataTableResults(SetCellsCommand results, long expectedRevision) =>
        ExecuteCore(results, expectedRevision, includeWithPreviousEdit: true);

    /// <summary>Navigation is captured by the next save without input revisions, undo entries or recalculation.
    /// Freeze/zoom/visibility changes must use commands instead.</summary>
    public void UpdateNavigation(SheetId sheetId, CellPosition cell, CellPosition? viewport = null, CellRectangle? selection = null)
    {
        lock (_gate)
        {
            ThrowIfClosed(); WorkbookLimits.ValidatePosition(cell.Row, cell.Column);
            var sheet = _snapshot.GetSheet(sheetId);
            if (sheet.Visibility != SheetVisibility.Visible) throw new InvalidOperationException(MessageText.Get("不能激活隐藏工作表。"));
            var view = sheet.View;
            if (view.ActiveCell != cell || (selection.HasValue && view.Selection?.Range != selection))
                view = view.WithActiveCell(cell, selection);
            if (viewport is { } first)
            {
                WorkbookLimits.ValidatePosition(first.Row, first.Column);
                view = view.HasFreeze ? view with { PaneTopLeftCell = new(Math.Max(first.Row, view.FrozenRows), Math.Max(first.Column, view.FrozenColumns)) }
                    : view with { TopLeftCell = first };
            }
            if (view != sheet.View)
                _snapshot = _snapshot.WithSheets(_snapshot.Sheets.Select(s => s.Id == sheetId ? s.WithView(view) : s));
            if (_snapshot.ActiveSheetId != sheetId)
            {
                EnqueueScriptEvent("sheet.deactivate", _snapshot.GetSheet(_snapshot.ActiveSheetId));
                _snapshot = _snapshot.WithActiveSheet(sheetId);
                EnqueueScriptEvent("sheet.activate", sheet);
            }
        }
    }

    private CommandResult ExecuteCore(DocumentCommand command, long? expectedRevision, ScriptActionRequest? action = null, CancellationToken cancellationToken = default, ImmutableArray<string> diagnostics = default, bool acceptValidationWarnings = false, VirtualFileSet? transientFiles = null, bool includeWithPreviousEdit = false, bool cellPaste = false, bool replacePreviousPaste = false)
    {
        RequireWritable();
        ArgumentNullException.ThrowIfNull(command);
        DocumentChange? change = null;
        CommandResult result;
        lock (_gate)
        {
            ThrowIfClosed();
            if (action is not null)
            {
                cancellationToken.ThrowIfCancellationRequested();
                action.CancellationToken.ThrowIfCancellationRequested();
                if (!Matches(action.Stamp) || _activeActionId != action.OperationId ||
                    (action.ConsoleSource is null ? !_scriptsEnabled || !_snapshot.ScriptModules.HasActions || _activeConsoleSource is not null
                        : action.ConsoleSource != _activeConsoleSource))
                    throw new InvalidOperationException(MessageText.Get("动作已过期或未授权，请重新运行。"));
            }
            CheckRevision(expectedRevision);
            var before = _snapshot;
            var replaced = replacePreviousPaste ? _undo.Last : null;
            if (replacePreviousPaste)
            {
                if (replaced is null || !replaced.Value.IsCellPaste || replaced.Value.After.Revision != before.Revision ||
                    _redo.Count != 0 || before.Revision <= _savedRevision)
                    throw new InvalidOperationException(MessageText.Get("粘贴选项已过期，请重新粘贴。"));
                // Keep navigation while preparing and validating against the original destination.
                var original = replaced.Value.Start.Restore();
                before = original.WithSheets(original.Sheets.Select(s =>
                    s.WithView(_snapshot.GetSheet(s.Id).View))).WithActiveSheet(_snapshot.ActiveSheetId).WithRevision(_snapshot.Revision);
            }
            if (before.FileState?.FormulaReadOnly == true && action?.ConsoleSource is null) throw new InvalidOperationException(MessageText.Get(WorkbookFileState.FormulaReadOnlyMessage));
            var draft = command.Prepare(before); // No session state is changed until every check succeeds.
            ExtendedObjectSafety.ValidateEdit(before, draft.Snapshot, command, draft.StructureChanged);
            PivotSafety.ValidateEdit(before,draft.Snapshot,command,draft.StructureChanged);
            draft = draft with { Snapshot = PivotSafety.MarkSourceChanges(before,draft.Snapshot) };
            FormulaSpillSafety.ValidateEdit(before, draft.Snapshot, draft.StructureChanged);
            if (draft.StructureChanged && command is not (CreatePivotCommand or RefreshPivotCommand or RemovePivotCommand) && !draft.CalculationUnchanged && !ReferenceEquals(before,draft.Snapshot))
                draft = draft with { Snapshot = FormulaSpillSafety.DropDerivedAfterStructure(draft.Snapshot) };
            if (command is not ApplyActionPatchCommand { ProtectionValidatedByModel: true })
                ProtectionSafety.Validate(before, draft.Snapshot, command);
            if (draft.Snapshot.Sheets.Any(s => WorksheetOutline.HasGroups(s) && s.Data.AllFilters.Any(f => f.Columns.Count > 0)))
                throw new NotSupportedException(MessageText.Get("分组与活动筛选的混合编辑暂未对齐 Excel；请先展开并取消分组，或清除筛选条件。"));
            // Visibility aggregates also depend on filter metadata and displayed filter labels.
            // Conservatively recalculate these workbooks for presentation-only commands.
            if (draft.CalculationUnchanged && !ReferenceEquals(draft.Snapshot, before) && Formulas.SubtotalFunctions.Present(draft.Snapshot))
                draft = draft with { CalculationUnchanged = false };
            TableSafety.ValidateEdit(before, draft.Snapshot);
            var inputChanges = draft.Changes.Where(c => c.Before?.Content.WithStyle(0) != c.After?.Content.WithStyle(0)).Select(c => c.Address).ToArray();
            if (inputChanges.Length > 0 && before.FileState?.CompatibilityDiagnostics.Any(d => d.Feature.Contains("dataValidation", StringComparison.OrdinalIgnoreCase)) == true)
                throw new NotSupportedException(MessageText.Get("工作簿含尚未支持的数据验证，不能确认输入限制；本次修改未应用。原规则随原文件保留。"));
            var constrained = inputChanges.Where(a => draft.Snapshot.Sheets.FirstOrDefault(s => s.Id == a.SheetId)?.Data.Validations.Any(v => v.ShowError && v.Contains(new(a.Row, a.Column))) == true).ToArray();
            if (constrained.Length > 0)
            {
                if (_validation is null) throw new NotSupportedException(MessageText.Get("此会话未配置数据验证计算器，修改未应用。"));
                var failures = _validation.Check(draft.Snapshot, constrained);
                if (failures.Count > 0 && (!acceptValidationWarnings || failures.Any(f => f.Alert == ValidationAlert.Stop)))
                    throw new DataValidationException(failures);
            }
            cancellationToken.ThrowIfCancellationRequested();
            if (replaced is not null)
            {
                draft = draft with
                {
                    Changes = ActualChanges(_snapshot, draft.Snapshot, replaced.Value.Changes.Concat(draft.Changes).DistinctBy(c => c.Address).ToImmutableArray()),
                    StructureChanged = replaced.Value.StructureChanged || draft.StructureChanged,
                    CalculationUnchanged = false
                };
                before = _snapshot;
            }
            if (ReferenceEquals(draft.Snapshot, before))
            {
                if (action is not null)
                {
                    AdvanceCalculationGeneration(); _diagnostics = diagnostics; AppendConsole(diagnostics);
                    if (transientFiles is not null) _transientFiles = transientFiles;
                    if (action.Model is { } storageModel) _sessionStorage = storageModel.SessionStorageResult;
                    if (action.Model?.HasSelectedRange == true) PublishScriptSelection();
                }
                return new(false, before.Revision);
            }
            else
            {
                var sourceChanged = command is UpdateScriptSourceCommand or UpdateScriptModulesCommand or UpdateScriptSignatureCommand || !ReferenceEquals(before.ScriptModules, draft.Snapshot.ScriptModules);
                var revised = draft.Snapshot.WithRevision(checked(before.Revision + 1));
                var after = draft.CalculationUnchanged ? CarryCalculationRevision(revised, before.Revision) : Invalidate(revised);
                var previous = replaced ?? (includeWithPreviousEdit && _redo.Count == 0 && before.Revision > _savedRevision &&
                    _undo.Last?.Value.After.Revision == before.Revision ? _undo.Last : null);
                HistoryEntry? entry = null;
                if (!sourceChanged)
                {
                    var first = previous?.Value;
                    var compact = !draft.StructureChanged &&
                        (command is FormatRangesCommand or SetCellProtectionCommand or
                            ICellFormattingCommand { TargetCount: > WorkbookLimits.MaxStandardFormatCells } || first?.Formatting is not null);
                    var changes = draft.Changes;
                    var origin = before;
                    if (first is not null)
                    {
                        origin = first.Formatting?.Restore(first.Before, before, false) ?? first.Start.Restore();
                        changes = ActualChanges(origin, after, first.Addresses.Concat(changes.Select(c => c.Address)).Distinct());
                    }
                    if (compact)
                        entry = CaptureFormatting(origin, after, changes, first is null && draft.CalculationUnchanged);
                    else
                    {
                        var prior = _undo.Last?.Value;
                        var start = first is { Formatting: null } ? first.Start :
                            HistoryFrame.Capture(origin, prior?.Formatting is null ? prior?.End : null);
                        entry = new(start, HistoryFrame.Capture(after, start), changes,
                            draft.StructureChanged || first?.StructureChanged == true, first is null && draft.CalculationUnchanged)
                        {
                            IsCellPaste = cellPaste || first?.IsCellPaste == true,
                            HasSelectedRange = action?.Model?.HasSelectedRange == true || first?.HasSelectedRange == true
                        };
                    }
                }
                if (entry is not null && entry.StandaloneBytes > HistoryBudgetBytes)
                    throw new InvalidOperationException(MessageText.Get("此操作超过撤销历史容量，尚未修改工作簿。请缩小操作范围。"));
                cancellationToken.ThrowIfCancellationRequested();
                if (!sourceChanged)
                {
                    foreach (var redo in _redo) _historyBytes -= redo.Bytes;
                    _redo.Clear();
                }
                if (entry is not null)
                {
                    if (previous is not null) { _historyBytes -= previous.Value.Bytes; _undo.Remove(previous); }
                    _undo.AddLast(entry);
                    _historyBytes += entry.Bytes;
                    TrimHistory();
                }
                if (sourceChanged)
                {
                    ResetScriptRuntime();
                    _scriptsEnabled = false;
                    _scriptEvents.Clear();
                    _scriptGeneration = checked(_scriptGeneration + 1);
                }
                AdvanceCalculationGeneration();
                _snapshot = after;
                if (action?.Model?.HasSelectedRange == true) PublishScriptSelection();
                if (transientFiles is not null) _transientFiles = transientFiles;
                if (action?.Model is { } storageModel) _sessionStorage = storageModel.SessionStorageResult;
                if (action is null) QueueChangeEvents(before, after, draft.Changes);
                if (action is not null || !draft.CalculationUnchanged) { _diagnostics = diagnostics.IsDefault ? [] : diagnostics; AppendConsole(_diagnostics); }
                change = new(after.Revision, ActualChanges(before, after, draft.Changes), draft.StructureChanged)
                { CalculationUnchanged = draft.CalculationUnchanged };
                QueueNotification(change);
                result = new(true, after.Revision) { CalculationUnchanged = draft.CalculationUnchanged };
            }
        }
        PublishNotifications();
        return result;
    }

    public Task<CommandResult> ExecuteAsync(DocumentCommand command, long? expectedRevision = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        return Task.FromResult(Execute(command, expectedRevision));
    }

    public ScriptActionRequest BeginAction(string? name, ScriptEvent? scriptEvent = null) => BeginActionCore(name, scriptEvent, null);
    private ScriptActionRequest BeginActionCore(string? name, ScriptEvent? scriptEvent, string? consoleSource)
    {
        RequireWritable();
        ScriptActionRequest request;
        lock (_gate)
        {
            ThrowIfClosed();
            if (consoleSource is null && (!_scriptsEnabled || !_snapshot.ScriptModules.HasActions)) throw new InvalidOperationException(MessageText.Get("请先启用包含 actions 绑定的脚本。"));
            if (name is not null && (string.IsNullOrWhiteSpace(name) || name.Length > 128 || name.Any(char.IsControl))) throw new ArgumentException(MessageText.Get("动作名称无效。"));
            if (scriptEvent is not null && (scriptEvent.SessionId != SessionId || !ScriptEventNames.All.Contains(scriptEvent.Name) || name != ScriptEventNames.Prefix + scriptEvent.Name) ||
                scriptEvent is null && name?.StartsWith(ScriptEventNames.Prefix, StringComparison.Ordinal) == true) throw new ArgumentException(MessageText.Get("事件调用身份无效。"));
            AdvanceCalculationGeneration();
            _activeCalculation = new CancellationTokenSource();
            _activeActionId = Guid.NewGuid();
            _activeConsoleSource = consoleSource;
            if (consoleSource is not null) AppendConsole([consoleSource], "input");
            request = new(new(SessionId, _snapshot.Revision, _calculationGeneration, _scriptGeneration), _activeActionId, name, _snapshot, _activeCalculation.Token)
            { Owner = this, Files = _transientFiles, Event = scriptEvent, ConsoleSource = consoleSource, Network = Network, UserFilePicker = UserFilePicker,
                RuntimeLifetime = consoleSource is null ? _runtimeLifetime.Token : default };
            if (name is not null) request = request with { Model = CreateScriptModel(request) };
        }
        try
        {
            if (_virtualFiles is not null && name is not null)
            {
                request.CancellationToken.ThrowIfCancellationRequested();
                var captured = request;
                request = request with { DeferredFiles = new(() => new VirtualFileSet(_virtualFiles.Capture(captured.Snapshot).Entries.Values.Concat(captured.Files.Entries.Values))) };
                request.CancellationToken.ThrowIfCancellationRequested();
            }
            return request;
        }
        catch (Exception error)
        {
            TryFailCalculation(request.Stamp, "文件快照失败：" + error.Message, disableScripts: false);
            if (error is NotSupportedException) throw new InvalidOperationException(MessageText.Get("当前工作簿不能构建安全的脚本文件快照：") + error.Message, error);
            throw;
        }
    }

    public bool CompleteActionDiscovery(ScriptActionRequest request)
    {
        lock (_gate)
        {
            if (!_scriptsEnabled || !Matches(request.Stamp) || _activeActionId != request.OperationId || request.Name is not null) return false;
            AdvanceCalculationGeneration();
            return true;
        }
    }

    // Validate and stamp the same draft a commit would produce, without publishing a change
    // to this session, replaying script code or marking the open document as saved.
    internal WorkbookSnapshot CaptureActionCopy(ScriptActionRequest request, ImmutableArray<VirtualFileEdit> packageEdits, CancellationToken cancellation)
    {
        if (request.Model is null || request.Name is null || request.Event is not null || request.ConsoleSource is not null ||
            !request.Snapshot.ScriptModules.EntriesFor("actions").Contains(request.Name))
            throw new InvalidOperationException("A live user Action is required to save a workbook copy.");
        var result = new ScriptActionResult(request.OperationId, request.Stamp.InputRevision, request.Name, [], []) { FileEdits = packageEdits };
        if (!packageEdits.IsEmpty) _ = request.Files.Apply(packageEdits);
        using var preview = new DocumentSession(request.Snapshot, HistoryBudgetBytes, _validation);
        preview.ExecuteCore(new ApplyActionPatchCommand(request, result, _virtualFiles), request.Stamp.InputRevision, cancellationToken: cancellation);
        return preview.Snapshot;
    }

    public CommandResult CommitAction(ScriptActionRequest request, ScriptActionResult result, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(request);
        ArgumentNullException.ThrowIfNull(result);
        if (request.Name is null) throw new InvalidOperationException(MessageText.Get("动作发现请求不能提交变更。"));
        try
        {
            if (result.FileEdits.IsDefault) throw new InvalidOperationException(MessageText.Get("缺少文件变更。"));
            if (request.ConsoleSource is not null && request.Snapshot.FileState?.FormulaReadOnly == true && (!result.Edits.IsEmpty || !result.FileEdits.IsEmpty))
                throw new InvalidOperationException(MessageText.Get(WorkbookFileState.FormulaReadOnlyMessage));
            var transient = result.FileEdits.IsEmpty ? null : new VirtualFileSet(request.Files.Apply(result.FileEdits).Entries.Values.Where(e => !e.Path.StartsWith("//xlsq/", StringComparison.Ordinal)));
            return ExecuteCore(new ApplyActionPatchCommand(request, result, _virtualFiles), request.Stamp.InputRevision, request, cancellationToken, result.Logs, transientFiles: transient);
        }
        catch (Exception error)
        {
            lock (_gate)
            {
                if (request.RuntimeLifetime.CanBeCanceled && request.RuntimeLifetime == _runtimeLifetime.Token)
                {
                    ResetScriptRuntime();
                    // A rejected transaction discards its execution contexts, including
                    // any UDF work performed by provisional formula reads.
                    _snapshot = Invalidate(_snapshot);
                    QueueNotification(new(_snapshot.Revision, [], false, CalculationOnly: true));
                }
                if (Matches(request.Stamp) && _activeActionId == request.OperationId)
                {
                    AdvanceCalculationGeneration();
                    _diagnostics = [error.Message];
                    if (!result.Logs.IsDefault) AppendConsole(result.Logs);
                    AppendConsole([error.Message], level: ScriptConsoleLevel.Error);
                }
            }
            PublishNotifications();
            throw;
        }
    }

    public bool Undo(long? expectedRevision = null) => UndoWithResult(expectedRevision).Changed;
    public bool Redo(long? expectedRevision = null) => RedoWithResult(expectedRevision).Changed;
    public CommandResult UndoWithResult(long? expectedRevision = null) => MoveHistory(redo: false, expectedRevision);
    public CommandResult RedoWithResult(long? expectedRevision = null) => MoveHistory(redo: true, expectedRevision);

    private CommandResult MoveHistory(bool redo, long? expectedRevision)
    {
        RequireWritable();
        DocumentChange change;
        CommandResult result;
        lock (_gate)
        {
            ThrowIfClosed();
            CheckRevision(expectedRevision);
            if (redo ? _redo.Count == 0 : _undo.Count == 0) return new(false, _snapshot.Revision);
            var before = _snapshot;
            var entry = redo ? _redo.Peek() : _undo.Last!.Value;
            // Script text has its own editor history. Cell undo never reverts source or grants execution.
            var frame = redo ? entry.End : entry.Start;
            var restored = (entry.Formatting?.Restore(frame.Stored, before, redo) ?? frame.Stored).WithScriptModules(before.ScriptModules)
                .WithRevision(checked(before.Revision + 1));
            // Presentation history must use the current caches, not historical results that
            // may predate a script change, a failed calculation or a newer manual calculation.
            _snapshot = entry.CalculationUnchanged
                ? CarryCalculationRevision(entry.Formatting is null ? RestoreCurrentCalculations(restored, before) : restored, before.Revision)
                : Invalidate(restored, frame);
            AdvanceCalculationGeneration();
            if (redo) { _redo.Pop(); _undo.AddLast(entry); }
            else { _undo.RemoveLast(); _redo.Push(entry); }
            if (entry.HasSelectedRange) PublishScriptSelection();
            if (!entry.CalculationUnchanged) _diagnostics = [];
            change = new(_snapshot.Revision, ActualChanges(before, _snapshot, entry.Addresses), entry.StructureChanged, IsUndoOrRedo: true)
            { CalculationUnchanged = entry.CalculationUnchanged };
            QueueChangeEvents(before, _snapshot, change.Cells, history: true);
            QueueNotification(change);
            result = new(true, _snapshot.Revision) { CalculationUnchanged = entry.CalculationUnchanged };
        }
        PublishNotifications();
        return result;
    }

    public void SetScriptsEnabled(bool enabled) => SetScriptsEnabled(enabled, revokeNetworkConsent: !enabled);

    /// <summary>Stop execution for source editing or trust verification without forgetting session network consent.</summary>
    public void InvalidateScriptExecution() => SetScriptsEnabled(false, revokeNetworkConsent: false);

    private void SetScriptsEnabled(bool enabled, bool revokeNetworkConsent)
    {
        DocumentChange change;
        lock (_gate)
        {
            ThrowIfClosed();
            if (enabled) RequireWritable();
            else if (IsReadOnly) return;
            if (enabled && _snapshot.FileState?.FormulaReadOnly == true) throw new InvalidOperationException(MessageText.Get(WorkbookFileState.FormulaReadOnlyMessage));
            if (enabled && !_snapshot.ScriptModules.CanExecute) throw new NotSupportedException(MessageText.Get(ScriptModuleSet.MigrationMessage));
            // Reapply also invalidates an in-flight compile of the same source.
            if (revokeNetworkConsent) Network.Revoke();
            ResetScriptRuntime();
            _scriptsEnabled = enabled;
            _registeredEvents = null;
            _scriptEvents.Clear();
            if (enabled && _snapshot.ScriptModules.HasActions && !_openedEvent) { _openedEvent = true; EnqueueScriptEvent("workbook.open"); EnqueueScriptEvent("sheet.activate", _snapshot.GetSheet(_snapshot.ActiveSheetId)); }
            _scriptGeneration = checked(_scriptGeneration + 1);
            AdvanceCalculationGeneration();
            _snapshot = Invalidate(_snapshot);
            _diagnostics = [];
            change = new(_snapshot.Revision, [], false, CalculationOnly: true);
            QueueNotification(change);
        }
        PublishNotifications();
    }

    public CalculationRequest BeginCalculation() => BeginCalculation(background: false);

    internal CalculationRequest BeginCalculation(bool background)
    {
        RequireWritable();
        lock (_gate)
        {
            ThrowIfClosed();
            if (background && _scriptsEnabled) throw new InvalidOperationException("Script calculations require foreground execution.");
            AdvanceCalculationGeneration();
            _activeCalculation = new CancellationTokenSource();
            return new(new(SessionId, _snapshot.Revision, _calculationGeneration, _scriptGeneration), _snapshot, _scriptsEnabled)
            { CancellationToken = _activeCalculation.Token, RuntimeLifetime = _runtimeLifetime.Token };
        }
    }

    public bool TryCommitCalculation(CalculationResult result)
    {
        ArgumentNullException.ThrowIfNull(result);
        DocumentChange change;
        lock (_gate)
        {
            if (IsReadOnly || !Matches(result.Stamp)) return false;
            _snapshot = ApplyCalculation(_snapshot, result, out var changes);
            _diagnostics = result.Diagnostics;
            AppendConsole(_diagnostics);
            AdvanceCalculationGeneration(); // A completed request is single-use.
            // Keep the latest result for redo, without changing any input revision or execution permission.
            if (_undo.Last is { } last && last.Value.Formatting is null && last.Value.After.Revision == _snapshot.Revision)
            {
                _historyBytes -= last.Value.Bytes;
                last.Value = last.Value with { End = HistoryFrame.Capture(_snapshot, last.Value.Start) };
                _historyBytes += last.Value.Bytes;
                TrimHistory();
            }
            EnqueueScriptEvent("workbook.calculated");
            change = new(_snapshot.Revision, changes, false, CalculationOnly: true);
            QueueNotification(change);
        }
        PublishNotifications();
        return true;
    }

    public bool TryFailCalculation(CalculationStamp stamp, string message, bool disableScripts, IEnumerable<string>? logs = null)
    {
        DocumentChange change;
        lock (_gate)
        {
            if (IsReadOnly || !Matches(stamp)) return false;
            ResetScriptRuntime();
            _diagnostics = [message.Length > 4000 ? message[..4000] : message];
            if (logs is not null) AppendConsole(logs.Take(100));
            AppendConsole(_diagnostics, level: ScriptConsoleLevel.Error);
            if (disableScripts)
            {
                _scriptsEnabled = false;
                _scriptEvents.Clear();
                _scriptGeneration = checked(_scriptGeneration + 1);
            }
            AdvanceCalculationGeneration();
            _snapshot = Invalidate(_snapshot);
            change = new(_snapshot.Revision, [], false, CalculationOnly: true);
            QueueNotification(change);
        }
        PublishNotifications();
        return true;
    }

    // Rebase the captured package's lineage, including cell history, under the document's
    // save gate. Distinct states can be authored virtual-package edits and remain undoable.
    // MarkSaved publishes notifications outside the IO gate.
    internal void BindSavedFileState(WorkbookFileState? previous, WorkbookFileState state)
    {
        lock (_gate)
        {
            if (_closed) return;
            var snapshots = new Dictionary<WorkbookSnapshot, WorkbookSnapshot>();
            WorkbookSnapshot Bind(WorkbookSnapshot snapshot)
            {
                if (!ReferenceEquals(snapshot.FileState, previous)) return snapshot;
                if (!snapshots.TryGetValue(snapshot, out var bound))
                    snapshots.Add(snapshot, bound = snapshot.WithFileState(state));
                return bound;
            }
            HistoryEntry BindEntry(HistoryEntry entry) => entry with
            {
                Start = entry.Start with { Stored = Bind(entry.Before) },
                End = entry.End with { Stored = Bind(entry.After) }
            };
            _snapshot = Bind(_snapshot);
            for (var node = _undo.First; node is not null; node = node.Next) node.Value = BindEntry(node.Value);
            var redo = _redo.ToArray(); _redo.Clear();
            foreach (var entry in redo.Reverse()) _redo.Push(BindEntry(entry));
            _historyBytes = _undo.Sum(entry => entry.Bytes) + _redo.Sum(entry => entry.Bytes);
        }
    }

    public bool MarkSaved(Guid sessionId, long capturedRevision)
    {
        lock (_gate)
        {
            if (_closed || sessionId != SessionId || capturedRevision > _snapshot.Revision || capturedRevision < _savedRevision) return false;
            _savedRevision = capturedRevision;
            EnqueueScriptEvent("workbook.saved");
            QueueNotification(new(_snapshot.Revision, [], false, CalculationOnly: true));
        }
        PublishNotifications();
        return true;
    }

    private bool Matches(CalculationStamp stamp) => !_closed && stamp.SessionId == SessionId && stamp.InputRevision == _snapshot.Revision
        && stamp.CalculationGeneration == _calculationGeneration && stamp.ScriptGeneration == _scriptGeneration;

    private static WorkbookSnapshot Invalidate(WorkbookSnapshot snapshot, HistoryFrame? history = null)
    {
        var anyChanged = false;
        var scalars = new ScalarCalculations();
        var invalidated = new Dictionary<CellCalculation, CellCalculation>();
        var sheets = snapshot.Sheets.Select(sheet =>
        {
            if (!sheet.HasFormulas && !sheet.HasSpills) return sheet;
            var cells = sheet.Cells.ToBuilder();
            var changed = false;
            foreach (var (position, cell) in sheet.Cells.EnumerateSpecialCells())
            {
                if (cell.Content.Kind != CellContentKind.Formula && cell.SpillOwner is null) continue;
                if (cell.SpillOwner is { } owner && sheet.GetCell(owner.Row, owner.Column)?.Content.Kind != CellContentKind.Formula)
                {
                    if (cell.Content.StyleId == sheet.GetInheritedStyleId(position.Row, position.Column)) cells.Remove(position);
                    else cells[position] = new(cell.Content);
                    changed = true; continue;
                }
                var old = cell.Calculation;
                if (history is null && old is not null && invalidated.TryGetValue(old, out var shared))
                {
                    cells[position] = new(cell.Content, shared, cell.SpillOwner);
                    changed = true;
                    continue;
                }
                var state = old?.State == CalculationState.Blocked ? CalculationState.Blocked
                    : old?.Value is null ? CalculationState.Dirty : CalculationState.Stale;
                var stamp = history?.Version(sheet.Id, cell);
                var invalid = scalars.Share(stamp is { } version ? version.Apply(old!, state) :
                    old is not null && old.State == state ? old :
                    new(old?.Value, state, old?.InputRevision ?? snapshot.Revision,
                        old?.CalculationGeneration ?? 0, old?.ScriptGeneration ?? 0, old?.Diagnostics, old?.Array, old?.BlockedSpill));
                if (ReferenceEquals(invalid, old)) continue;
                if (history is null && old is not null && invalidated.Count < 256) invalidated.Add(old, invalid);
                cells[position] = new(cell.Content, invalid, cell.SpillOwner);
                changed = true;
            }
            anyChanged |= changed;
            return !changed ? sheet : sheet.HasSpills ? sheet.WithCells(cells.ToImmutable()) : sheet.WithScalarCaches(cells.ToImmutable());
        }).ToArray();
        return anyChanged ? snapshot.WithSheets(sheets) : snapshot;
    }

    private static WorkbookSnapshot RestoreCurrentCalculations(WorkbookSnapshot restored, WorkbookSnapshot current) =>
        restored.WithSheets(restored.Sheets.Select(sheet =>
        {
            var currentSheet = current.GetSheet(sheet.Id);
            var cells = sheet.Cells.ToBuilder();
            foreach (var (position, cell) in sheet.Cells.EnumerateSpecialCells())
                if (cell.Content.Kind == CellContentKind.Formula || cell.SpillOwner is not null)
                    cells[position] = new(cell.Content, currentSheet.GetCell(position.Row, position.Column)?.Calculation, cell.SpillOwner);
            return sheet.WithCells(cells.ToImmutable());
        }));

    // Presentation edits cannot change formula inputs. Carry only results valid for the previous
    // revision; stale/blocked/missing caches stay that way. Generation advancement still rejects
    // late calculations/actions. Content/structure undo still invalidates calculations.
    private static WorkbookSnapshot CarryCalculationRevision(WorkbookSnapshot snapshot, long previousRevision)
    {
        var scalars = new ScalarCalculations();
        return snapshot.WithSheets(snapshot.Sheets.Select(sheet =>
        {
            WorksheetCellStore.Builder? cells = null;
            foreach (var (position, cell) in sheet.Cells.EnumerateSpecialCells())
                if ((cell.Content.Kind == CellContentKind.Formula || cell.SpillOwner is not null) && cell.Calculation is { } cache)
                {
                    var carried = scalars.Share(cache.InputRevision == previousRevision && cache.State is CalculationState.Fresh or CalculationState.Error
                        ? new(cache.Value, cache.State, snapshot.Revision, cache.CalculationGeneration,
                            cache.ScriptGeneration, cache.Diagnostics, cache.Array, cache.BlockedSpill) : cache);
                    if (ReferenceEquals(carried, cache)) continue;
                    cells ??= sheet.Cells.ToBuilder();
                    cells[position] = new(cell.Content, carried, cell.SpillOwner);
                }
            return cells is null ? sheet : sheet.WithCells(cells.ToImmutable());
        }));
    }

    private void TrimHistory()
    {
        while (_historyBytes > HistoryBudgetBytes && _undo.First is { } first)
        {
            _historyBytes -= first.Value.Bytes;
            _undo.RemoveFirst();
            // The oldest surviving frame now owns the shared baseline charge.
            if (_undo.First is { } next)
            {
                var start = next.Value.Start;
                _historyBytes += start.FullBytes - start.AddedBytes;
                next.Value = next.Value with { Start = start with { AddedBytes = start.FullBytes } };
            }
            DiscardedHistoryCount++;
        }
    }

    private static ImmutableArray<CellChange> ActualChanges(WorkbookSnapshot before, WorkbookSnapshot after, ImmutableArray<CellChange> changes) =>
        ActualChanges(before, after, changes.Select(c => c.Address));

    private static ImmutableArray<CellChange> ActualChanges(WorkbookSnapshot before, WorkbookSnapshot after, IEnumerable<CellAddress> addresses) =>
        addresses.Select(a => new CellChange(a,
            before.Sheets.FirstOrDefault(s => s.Id == a.SheetId)?.GetCell(a.Row, a.Column),
            after.Sheets.FirstOrDefault(s => s.Id == a.SheetId)?.GetCell(a.Row, a.Column))).ToImmutableArray();

    private void CheckRevision(long? expected)
    {
        if (expected.HasValue && expected != _snapshot.Revision) throw new InvalidOperationException(MessageText.Get("文档已发生变化，请重新提交操作。"));
    }
    private void AdvanceCalculationGeneration()
    {
        _activeActionId = Guid.Empty;
        _activeConsoleSource = null;
        _calculationGeneration = checked(_calculationGeneration + 1);
        CancelActiveCalculation();
    }

    private void CancelActiveCalculation()
    {
        var active = _activeCalculation;
        _activeCalculation = null;
        if (active is null) return;
        try { active.Cancel(); }
        catch (AggregateException) { System.Diagnostics.Trace.TraceError("Calculation cancellation callback failed."); }
        finally { active.Dispose(); }
    }

    private void ThrowIfClosed() => ObjectDisposedException.ThrowIf(_closed, this);
    private void QueueNotification(DocumentChange change) => _notifications.Enqueue(change with { Snapshot = _snapshot, SessionId = SessionId });

    private void PublishNotifications()
    {
        lock (_gate)
        {
            if (_publishing) return;
            _publishing = true;
        }
        while (true)
        {
            DocumentChange change;
            Delegate[] handlers;
            lock (_gate)
            {
                if (!_notifications.TryDequeue(out change!)) { _publishing = false; return; }
                handlers = Changed?.GetInvocationList() ?? [];
            }
            foreach (EventHandler<DocumentChange> handler in handlers)
            {
                // A faulty observer cannot turn an already committed transaction into a reported failure.
                try { handler(this, change); }
                catch (Exception exception) { System.Diagnostics.Trace.TraceError($"Document observer failed: {exception.GetType().Name}"); }
            }
        }
    }

    public void Dispose()
    {
        lock (_gate)
        {
            if (_closed) return;
            _closed = true;
            _runtimeLifetime.Cancel(); _runtimeLifetime.Dispose();
            Network.Dispose();
            CancelActiveCalculation();
            _scriptsEnabled = false;
            _undo.Clear(); _redo.Clear(); _historyBytes = 0;
            _notifications.Clear();
            Changed = null;
            _scriptEvents.Clear(); _transientFiles = VirtualFileSet.Empty; _sessionStorage = ScriptStorage.Empty;
        }
    }

    private void ResetScriptRuntime()
    {
        Network.InvalidatePendingAuthorization();
        var previous = _runtimeLifetime; _runtimeLifetime = new();
        previous.Cancel(); previous.Dispose();
        // A lost initialized heap cannot be reconstructed by replaying startup code.
        if (_snapshot.ScriptModules.HasInitialization)
        {
            _scriptsEnabled = false;
            _registeredEvents = null;
            _scriptEvents.Clear();
        }
    }

    internal void InvalidateScriptRuntime(CancellationToken lifetime)
    {
        lock (_gate)
            if (!_closed && lifetime.CanBeCanceled && lifetime == _runtimeLifetime.Token)
                ResetScriptRuntime();
    }

    private sealed record HistoryEntry(HistoryFrame Start, HistoryFrame End, ImmutableArray<CellChange> Changes, bool StructureChanged, bool CalculationUnchanged)
    {
        public WorkbookSnapshot Before => Start.Stored;
        public WorkbookSnapshot After => End.Stored;
        public long StandaloneBytes => Bytes + Start.FullBytes - Start.AddedBytes;
        public bool IsCellPaste { get; init; }
        public bool HasSelectedRange { get; init; }
        public FormattingHistory? Formatting { get; init; }
        public IEnumerable<CellAddress> Addresses => Formatting?.Addresses(Before) ?? Changes.Select(c => c.Address);
        // Unchanged immutable input and metadata are shared. Count changed payloads and copied formula caches.
        public long Bytes => 1024L + (Formatting?.Bytes ?? Changes.Sum(change => Estimate(change.Before) + Estimate(change.After) + 256L))
            + Start.AddedBytes + End.AddedBytes
            + After.LocalStorage.HistoryBytesFrom(Before.LocalStorage)
            + (ReferenceEquals(Before.PackageFiles, After.PackageFiles) ? 0 : Before.PackageFiles.Bytes + After.PackageFiles.Bytes)
            + (ReferenceEquals(Before.FileState, After.FileState) ? 0 : (Before.FileState?.OriginalWorkbook.Length ?? 0L) + (After.FileState?.OriginalWorkbook.Length ?? 0L))
            + Before.DefinedNames.Sum(n => 128L + 2L * (n.Name.Length + n.Formula.Length + n.Comment.Length))
            + After.DefinedNames.Sum(n => 128L + 2L * (n.Name.Length + n.Formula.Length + n.Comment.Length))
            + RemovedSheetMetadata(Before, After) + RemovedSheetMetadata(After, Before)
            + ChangedRangeStyles(Before, After) + ChangedRangeStyles(After, Before)
            + ChangedDataMetadata(Before, After) + ChangedDataMetadata(After, Before)
            + ChangedPresentationMetadata(Before, After) + ChangedPresentationMetadata(After, Before)
            + (StructureChanged ? 512L * Math.Abs(After.Sheets.Length - Before.Sheets.Length) : 0);
        private static long ChangedRangeStyles(WorkbookSnapshot from, WorkbookSnapshot to) => from.Sheets
            .Where(s => !s.Data.RangeStyles.IsEmpty &&
                s.Data.RangeStyles != (to.Sheets.FirstOrDefault(other => other.Id == s.Id)?.Data.RangeStyles ?? default))
            .Sum(s => RangeStyleIndex.For(s.Data.RangeStyles).Bytes);
        private static long ChangedDataMetadata(WorkbookSnapshot from, WorkbookSnapshot to) => from.Sheets
            .Where(s =>
            {
                var other = to.Sheets.FirstOrDefault(sheet => sheet.Id == s.Id)?.Data;
                return !ReferenceEquals(s.Data, other) && (other is null || (s.Data with { RangeStyles = other.RangeStyles }) != other);
            })
            .Sum(s => 128L + 96L * s.Data.ExcelColumnBands.Length + 64L * s.Data.IgnoredErrors.Length + 2L * (s.Data.PhoneticProperties?.FontXml.Length ?? 0) + s.Data.ThreadComments.Sum(c => 256L + 2L * (c.Content.Length + c.Author.Length + (c.UserId?.Length ?? 0) + (c.ProviderId?.Length ?? 0))) + s.Data.Pivots.Sum(p => p.EstimatedBytes) + s.Data.Charts.Sum(c => c.EstimatedBytes) + s.Data.Validations.Sum(v => v.EstimatedBytes) + s.Data.ConditionalFormats.Sum(v => v.EstimatedBytes) + (s.Data.Filter?.Columns.Values.Sum(c => 256L + c.DateGroups.Length * 64L + (c.Values?.Sum(v => 32L + v.Length * 2L) ?? 0) +
                ((c.First?.Operand.Length ?? 0) + (c.Second?.Operand.Length ?? 0)) * 2L) ?? 0) +
                64L * (s.Data.Filter?.SavedFilteredRows?.Count ?? 0) +
                (s.Data.Sort?.Keys.Sum(k => 128L + k.CustomOrder.Sum(v => 32L + v.Length * 2L)) ?? 0) +
                s.Data.Tables.Sum(t => 1024L + t.Style.Elements.Length * 512L + t.Columns.Sum(c => 512L + 2L * (c.Name.Length + (c.CalculatedFormula?.Length ?? 0) + (c.TotalsFormula?.Length ?? 0) + (c.TotalsLabel?.Length ?? 0))) +
                    (t.Filter?.Columns.Values.Sum(c => 256L + c.DateGroups.Length * 64L + (c.Values?.Sum(v => 32L + v.Length * 2L) ?? 0) + ((c.First?.Operand.Length ?? 0) + (c.Second?.Operand.Length ?? 0)) * 2L) ?? 0) +
                    (t.Sort?.Keys.Sum(k => 128L + k.CustomOrder.Sum(v => 32L + v.Length * 2L)) ?? 0)));
        private static long RemovedSheetMetadata(WorkbookSnapshot from, WorkbookSnapshot to) => from.Sheets
            .Where(s => !to.Sheets.Any(other => other.Id == s.Id))
            .Sum(s => 96L * (s.Rows.Count + s.Columns.Count) + s.Images.Sum(image => 128L + image.Data.Length)
                + s.MergedCells.Sum(merge => 32L + merge.Length * 2L) + Notes(s) + Printing(s));
        private static long Notes(WorksheetSnapshot s) => s.Annotations.NoteDrawing.Length + s.Annotations.Notes.Sum(n => 256L + n.Value.Author.Length * 2L + n.Value.Text.Text.Length * 2L + n.Value.Text.Runs.Length * 128L)
            + s.Annotations.Links.Sum(link => 256L + 2L * ((link.Value.Target?.Length ?? 0) + (link.Value.Location?.Length ?? 0) + (link.Value.Display?.Length ?? 0) + (link.Value.Tooltip?.Length ?? 0)));
        private static long Printing(WorksheetSnapshot s) => 512L + s.Printing.PrinterSettings.Length + 48L * (s.Printing.Areas.Length + s.Printing.Titles.Length + s.Printing.RowBreaks.Length + s.Printing.ColumnBreaks.Length) +
            (s.Printing.HeaderFooter is { } h ? new[] { h.OddHeader, h.EvenHeader, h.FirstHeader, h.OddFooter, h.EvenFooter, h.FirstFooter }.Sum(t => (t?.Length ?? 0) * 2L) : 0);
        private static long ChangedPresentationMetadata(WorkbookSnapshot from, WorkbookSnapshot to)
        {
            long bytes = from.Styles.Length > to.Styles.Length ? (from.Styles.Length - to.Styles.Length) * 2048L : 0;
            foreach (var s in from.Sheets)
            {
                var other = to.Sheets.FirstOrDefault(t => t.Id == s.Id); if (other is null) continue;
                if (!s.Images.Equals(other.Images)) bytes += s.Images.Sum(i => 256L + (other.Images.Any(j => i.Data.Equals(j.Data)) ? 0 : i.Data.Length));
                bytes += s.Rows.Count(p => !other.Rows.TryGetValue(p.Key, out var value) || value != p.Value) * 192L;
                bytes += s.Columns.Count(p => !other.Columns.TryGetValue(p.Key, out var value) || value != p.Value) * 192L;
                if (!ReferenceEquals(s.Annotations, other.Annotations)) bytes += Notes(s);
                if (!ReferenceEquals(s.Printing, other.Printing)) bytes += Printing(s);
            }
            return bytes;
        }
        private static long Estimate(CellSnapshot? cell) => cell is null ? 0 : 256L + 2L * (cell.Content.PhoneticProperties?.FontXml.Length ?? 0)
            + (cell.Content.Kind == CellContentKind.Formula ? cell.Content.FormulaText.Length * 2L
                : cell.Content.RichText is { } rich ? RichTextEditing.EstimatedBytes(rich)
                : cell.Content.LiteralValue.Kind == CellValueKind.Text ? cell.Content.LiteralValue.TextValue.Length * 2L : 0);
    }
}
