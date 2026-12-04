using System.Diagnostics;
using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Threading;

namespace QuickExcel.Desktop.Avalonia;

/// <summary>Keeps short operations visually quiet; input and command guards remain active.</summary>
internal sealed class ExecutionOverlay : global::Avalonia.Controls.Grid
{
    private const int ShowDelayMilliseconds = 100;
    private readonly Window _owner;
    private readonly Control _content;
    private readonly Func<bool> _isComposing;
    private readonly Action<bool>? _visibilityChanged;
    private readonly Border _overlay;
    private readonly TextBlock _title = new() { FontSize = 16, FontWeight = FontWeight.SemiBold, Foreground = Brushes.Black, HorizontalAlignment = HorizontalAlignment.Center };
    internal TextBlock FileName { get; } = new() { MaxWidth = 420, MaxLines = 1, TextTrimming = TextTrimming.CharacterEllipsis,
        Foreground = Brushes.Black, HorizontalAlignment = HorizontalAlignment.Center };
    internal Button Cancel { get; } = new() { Content = UiText.Get("取消  Esc"), HorizontalAlignment = HorizontalAlignment.Center, MinWidth = 112 };
    private readonly RotateTransform _rotation = new();
    private readonly DispatcherTimer _timer = new();
    private readonly Stopwatch _elapsed = new();
    private CancellationTokenSource? _cancellation;
    private IInputElement? _previousFocus;
    private bool _contentHitTestVisible;
    private Scope? _scope;
    internal bool IsRunning => _scope is not null;
    internal bool IsOverlayVisible => _overlay.IsVisible;

    internal ExecutionOverlay(Window owner, Control content, Func<bool> isComposing, Action<bool>? visibilityChanged = null)
    {
        _owner = owner; _content = content; _isComposing = isComposing; _visibilityChanged = visibilityChanged;
        var spinner = new global::Avalonia.Controls.Shapes.Path
        {
            Width = 36, Height = 36, HorizontalAlignment = HorizontalAlignment.Center,
            Data = Geometry.Parse("M 18,3 A 15,15 0 1 1 3,18"), Stroke = Brush.Parse("#1967D2"), StrokeThickness = 3,
            RenderTransform = _rotation, RenderTransformOrigin = RelativePoint.Center
        };
        AutomationProperties.SetName(spinner, UiText.Get("正在加载"));
        AutomationProperties.SetName(Cancel, UiText.Get("取消执行（Esc）"));
        var panel = new StackPanel { Spacing = 14 };
        panel.Children.Add(spinner); panel.Children.Add(_title); panel.Children.Add(FileName); panel.Children.Add(Cancel);
        _overlay = new Border
        {
            IsVisible = false, Background = Brush.Parse("#66000000"),
            Child = new Border { Background = Brushes.White, CornerRadius = new(10), Padding = new(36, 28), MinWidth = 250,
                HorizontalAlignment = HorizontalAlignment.Center, VerticalAlignment = VerticalAlignment.Center, Child = panel }
        };
        Children.Add(content); Children.Add(_overlay);
        Cancel.Click += (_, _) => CancelExecution();
        _timer.Tick += (_, _) => Update();
        owner.AddHandler(KeyDownEvent, OnKeyDown, RoutingStrategies.Tunnel);
        owner.AddHandler(TextInputEvent, (_, e) => { if (IsRunning) e.Handled = true; }, RoutingStrategies.Tunnel);
        owner.Activated += (_, _) => { if (_overlay.IsVisible && Cancel.IsVisible) Cancel.Focus(); };
        owner.Closed += (_, _) => { _cancellation?.Cancel(); End(); };
    }

    internal IDisposable Begin(string title, CancellationTokenSource cancellation) => Begin(title, cancellation, null);

    internal IDisposable BeginOpening(string? path) => Begin(UiText.Get("正在打开工作簿…"), null, Path.GetFileName(path));

    internal IDisposable BeginSaving(string path) => Begin(UiText.Get("正在保存工作簿…"), null, Path.GetFileName(path));

    private IDisposable Begin(string title, CancellationTokenSource? cancellation, string? fileName)
    {
        if (IsRunning) throw new InvalidOperationException(UiText.Get("已有计算或脚本正在执行。"));
        _cancellation = cancellation; _title.Text = title; Cancel.Content = UiText.Get("取消  Esc"); Cancel.IsEnabled = true;
        Cancel.IsVisible = cancellation is not null;
        FileName.Text = fileName; FileName.IsVisible = !string.IsNullOrEmpty(fileName);
        ToolTip.SetTip(FileName, fileName);
        // Do not toggle IsEnabled: Fluent's disabled styles flash even when work finishes in one frame.
        _contentHitTestVisible = _content.IsHitTestVisible; _content.IsHitTestVisible = false;
        _elapsed.Restart(); _timer.Interval = TimeSpan.FromMilliseconds(ShowDelayMilliseconds); _timer.Start();
        return _scope = new Scope(this);
    }

    private void Update()
    {
        if (!IsRunning || _elapsed.ElapsedMilliseconds < ShowDelayMilliseconds) return;
        _rotation.Angle = _elapsed.Elapsed.TotalMilliseconds * .36 % 360;
        if (_overlay.IsVisible) return;
        _previousFocus = _owner.FocusManager?.GetFocusedElement();
        _visibilityChanged?.Invoke(true); _overlay.IsVisible = true;
        _timer.Interval = TimeSpan.FromMilliseconds(33);
        if (_owner.IsActive && Cancel.IsVisible) Cancel.Focus();
    }

    private void OnKeyDown(object? sender, KeyEventArgs e)
    {
        if (!IsRunning || e.Handled) return;
        if (_cancellation is null) { e.Handled = true; return; }
        if (e.Key == Key.Escape && !_isComposing()) { CancelExecution(); e.Handled = true; return; }
        // The cancel button owns its normal keyboard activation; all underlying editors stay unchanged.
        if (!_overlay.IsVisible || !Cancel.IsKeyboardFocusWithin || e.Key is not (Key.Enter or Key.Space)) e.Handled = true;
    }

    private void CancelExecution()
    {
        _cancellation?.Cancel(); Cancel.Content = UiText.Get("正在取消…");
    }

    private void End()
    {
        if (!IsRunning) return;
        _timer.Stop(); _elapsed.Stop(); _cancellation = null; _scope = null;
        var restoreFocus = _overlay.IsKeyboardFocusWithin;
        _overlay.IsVisible = false; _content.IsHitTestVisible = _contentHitTestVisible;
        _visibilityChanged?.Invoke(false);
        if (restoreFocus && _owner.IsActive) _previousFocus?.Focus();
        _previousFocus = null;
    }

    private sealed class Scope(ExecutionOverlay owner) : IDisposable
    {
        public void Dispose() { if (ReferenceEquals(owner._scope, this)) owner.End(); }
    }
}
