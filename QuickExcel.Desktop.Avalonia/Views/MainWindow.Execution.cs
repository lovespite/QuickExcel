namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private ExecutionOverlay _execution = null!;
    private ExecutionOverlay? _scriptExecution;
    private bool NonExecutionBusy => _workspace.IsBusy && !_execution.IsRunning;

    private IDisposable BeginExecution(string title, CancellationTokenSource cancellation) =>
        BeginFeedback(overlay => overlay.Begin(title, cancellation));

    private IDisposable BeginSaving(string path) => BeginFeedback(overlay => overlay.BeginSaving(path));

    private IDisposable BeginFeedback(Func<ExecutionOverlay, IDisposable> begin)
    {
        var main = begin(_execution);
        try { return new ExecutionScope(main, _scriptExecution is { } scripts ? begin(scripts) : null); }
        catch { main.Dispose(); throw; }
    }

    private sealed class ExecutionScope(IDisposable main, IDisposable? scripts) : IDisposable
    {
        public void Dispose() { scripts?.Dispose(); main.Dispose(); }
    }
}
