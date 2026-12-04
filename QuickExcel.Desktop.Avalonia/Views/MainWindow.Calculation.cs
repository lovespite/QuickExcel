using Avalonia.Controls;
using Avalonia.Threading;
using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.Presentation;

namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private readonly DispatcherTimer _calculationTimer = new() { Interval = TimeSpan.FromMilliseconds(180) };
    private DocumentSession? _observedSession;
    private bool _calculationPending, _windowClosed;
    private Task _automaticCalculation = Task.CompletedTask;
    private bool CanAutoCalculate => _settings.Value.Calculation != DesktopCalculationMode.Manual;
    private string? _calculationFailure;
    private CancellationTokenSource? _calculationCancellation, _statisticsCancellation;
    private readonly TextBlock _selectionStatistics = new() { Margin = new(12, 5) };
    private void InstallCalculation()
    {
        _calculationTimer.Tick += async (_, _) =>
        {
            if (_working || _execution.IsRunning || _workspace.IsBusy || _scriptCancellation is not null || _closePending || _grid.IsEditing || _formulaDirty || _grid.IsComposing || _formula.IsComposing || _grid.IsSelectionDragging || _sheetPress is not null) return;
            if (!_automaticCalculation.IsCompleted) return;
            _calculationTimer.Stop();
            if (!_calculationPending || _windowClosed || !CanAutoCalculate) return;
            if (Document.ScriptsEnabled || (_tablesPending && _settings.Value.Calculation == DesktopCalculationMode.Automatic))
                await PerformAsync(CalculatePendingAsync);
            else
                await (_automaticCalculation = CalculateInBackgroundAsync());
        };
        Closed += (_, _) =>
        {
            _windowClosed = true; _calculationTimer.Stop(); _calculationCancellation?.Cancel(); _statisticsCancellation?.Cancel();
            if (_observedSession is not null) _observedSession.Changed -= OnDocumentChanged;
        };
    }
    private void ObserveDocument()
    {
        var session = Document.Session;
        if (ReferenceEquals(_observedSession, session)) return;
        if (_observedSession is not null)
        {
            _observedSession.Changed -= OnDocumentChanged;
            _observedSession.UserFilePicker = null;
        }
        _observedSession = session;
        _automaticCalculation = Task.CompletedTask;
        session.Changed += OnDocumentChanged;
        session.UserFilePicker = (request, begin, token) => SelectScriptFilesAsync(session, request, begin, token);
        _calculationTimer.Stop(); _calculationPending = false; _calculationFailure = null;
        _dataTables.Clear(); _tablesPending = false;
        if (!Document.IsReadOnly && ChartData.NeedsCalculation(Document.Snapshot))
        {
            _calculationPending = true;
            ScheduleCalculation();
        }
    }
    private void OnDocumentChanged(object? sender, DocumentChange change)
    {
        void Apply()
        {
            if (_windowClosed || !ReferenceEquals(sender, Document.Session)) return;
            RefreshScriptActions();
            if (!change.CalculationOnly && Document.IsDirty)
                _recoveryStatus.Text = _lastRecovery is { } recovery
                    ? UiText.Get("恢复草稿：") + recovery.CapturedUtc.ToLocalTime().ToString("HH:mm:ss") + UiText.Get(" · 有未记录编辑")
                    : UiText.Get("尚无完整恢复副本");
            if (!change.CalculationOnly && !change.CalculationUnchanged)
            {
                _calculationPending = true;
                ObserveDataTableChange(change);
                ScheduleCalculation();
            }
        }
        if (Dispatcher.UIThread.CheckAccess()) Apply(); else Dispatcher.UIThread.Post(Apply);
    }
    private void ScheduleCalculation()
    {
        _calculationTimer.Stop();
        if (_settings.Value.Calculation == DesktopCalculationMode.Automatic && _tablesPending) _calculationPending = true;
        if (Document.IsReadOnly || !_calculationPending) return;
        if (CanAutoCalculate) _calculationTimer.Start();
        else _status.Text = UiText.Get("有待重算的公式，可按 F9 或在保存时计算。");
    }
    private Task CalculatePendingAsync() => CanAutoCalculate ? CalculatePendingCoreAsync(false) : Task.CompletedTask;
    private async Task CalculateInBackgroundAsync()
    {
        var document = Document;
        var revision = document.Snapshot.Revision;
        bool Current() => !_windowClosed && ReferenceEquals(Document, document) && !document.Session.IsClosed;
        var progress = UiText.Get("正在重新计算…");
        _status.Text = progress;
        try
        {
            var accepted = await document.CalculateInBackgroundAsync();
            if (!Current()) return;
            if (!accepted || document.Snapshot.Revision != revision || document.ScriptsEnabled)
            {
                ScheduleCalculation();
                return;
            }
            _calculationPending = false;
            _calculationFailure = null;
            if (_status.Text == progress) _status.Text = UiText.Get("重算完成");
            Synchronize();
        }
        catch (Exception ex)
        {
            if (!Current()) return;
            if (document.Snapshot.Revision != revision) { ScheduleCalculation(); return; }
            _calculationFailure = ex.Message;
            ReportError(UiText.Get("计算未完成，保留输入及上次结果：") + ex.Message);
        }
    }

    private async Task CalculatePendingCoreAsync(bool forceFull)
    {
        if (Document.IsReadOnly) return;
        if (!_calculationPending) return;
        _calculationTimer.Stop();
        using var cancellation = new CancellationTokenSource();
        using var feedback = BeginExecution(UiText.Get("正在重新计算…"), cancellation);
        _calculationCancellation = cancellation;
        try
        {
            // Save, print and F9 must see the latest accepted generation.
            await _automaticCalculation.WaitAsync(cancellation.Token);
            if (!forceFull && !_calculationPending) return;
            _calculationPending = true;
            _calculationTimer.Stop();
            if (_settings.Value.Calculation != DesktopCalculationMode.Partial && (forceFull || _tablesPending))
                await RefreshDataTableValuesAsync(cancellation.Token, automatic: !forceFull);
            if (await _workspace.CalculateAsync(cancellation.Token, forceFull)) { _calculationPending = false; _calculationFailure = null; _status.Text = UiText.Get("重算完成"); }
        }
        catch (Exception ex)
        {
            _calculationFailure = ex.Message;
            var message = UiText.Get("计算未完成，保留输入及上次结果：") + ex.Message;
            if (ex is OperationCanceledException) _status.Text = message;
            else ReportError(message);
        }
        finally { _calculationCancellation = null; QueueStatistics(); }
    }
    private async Task<bool> FlushEditsAsync()
    {
        if (!await CommitEditorsAsync()) return false;
        await CalculatePendingAsync(); return true;
    }
    private void QueueStatistics()
    {
        _statisticsCancellation?.Cancel(); if (_windowClosed) return;
        var cancellation = new CancellationTokenSource(); _statisticsCancellation = cancellation;
        var document = Document; var snapshot = document.Snapshot; var sheet = snapshot.ActiveSheetId;
        var ranges = _grid.SelectionRanges.Take(SelectionStatistics.MaxRanges + 1).Select(Rectangle).ToArray();
        _ = ComputeAsync();
        async Task ComputeAsync()
        {
            try
            {
                await Task.Delay(80, cancellation.Token);
                var result = await Task.Run(() => SelectionStatistics.Compute(snapshot, sheet, ranges, cancellationToken: cancellation.Token), cancellation.Token);
                if (cancellation.IsCancellationRequested || _windowClosed || !ReferenceEquals(document, Document) || Document.Snapshot.Revision != snapshot.Revision) return;
                string Number(double? value) => value?.ToString("G12") ?? "—";
                _selectionStatistics.Text = !result.Complete ? result.Limitation : result.Numbers == 0 ? UiText.Format($"计数：{result.Count:N0}") :
                    UiText.Format($"平均值：{Number(result.Average)}   计数：{result.Count:N0}   求和：{Number(result.Sum)}");
                if (result.OldCaches > 0 || result.MissingResults > 0) _selectionStatistics.Text += UiText.Get(" · 含待重算结果");
                ToolTip.SetTip(_selectionStatistics, UiText.Format($"仅统计可见行列，重叠选区不重复计数。\n数值 {result.Numbers:N0}；错误 {result.Errors:N0}；旧缓存 {result.OldCaches:N0}；缺失结果 {result.MissingResults:N0}。"));
            }
            catch (OperationCanceledException) { }
            catch (InvalidOperationException ex) { if (!cancellation.IsCancellationRequested) { _selectionStatistics.Text = UiText.Get("筛选待更新"); ToolTip.SetTip(_selectionStatistics, ex.Message); } }
            finally { if (ReferenceEquals(_statisticsCancellation, cancellation)) _statisticsCancellation = null; cancellation.Dispose(); }
        }
    }
}
