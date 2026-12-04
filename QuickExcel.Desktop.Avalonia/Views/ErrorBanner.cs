using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Layout;
using Avalonia.Media;

namespace QuickExcel.Desktop.Avalonia;

internal sealed class ErrorBanner : Border
{
    private readonly SelectableTextBlock _message = new()
    {
        TextWrapping = TextWrapping.Wrap, Foreground = Brush.Parse("#722520")
    };
    private readonly ScrollViewer _scroll;
    internal string? Message => _message.Text;
    internal Button Dismiss { get; } = new()
    {
        Content = "×", FontSize = 19, Padding = new(8, 0), Background = Brushes.Transparent,
        Foreground = Brush.Parse("#722520"), VerticalAlignment = VerticalAlignment.Top
    };

    internal ErrorBanner()
    {
        IsVisible = false;
        Background = Brush.Parse("#FFF0EE"); BorderBrush = Brush.Parse("#BA3026");
        BorderThickness = new(4, 0, 0, 1); Padding = new(12, 8);
        var panel = new DockPanel();
        var label = new TextBlock { Text = UiText.Get("错误"), FontWeight = FontWeight.Bold,
            Foreground = BorderBrush, Margin = new(0, 3, 14, 0) };
        ToolTip.SetTip(Dismiss, UiText.Get("关闭错误提示"));
        AutomationProperties.SetName(Dismiss, UiText.Get("关闭错误提示"));
        Dismiss.Click += (_, _) => Clear();
        _scroll = new ScrollViewer { Content = _message, MaxHeight = 96, Margin = new(0, 3, 12, 0),
            HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled, VerticalScrollBarVisibility = ScrollBarVisibility.Auto };
        DockPanel.SetDock(Dismiss, Dock.Right);
        panel.Children.Add(Dismiss); panel.Children.Add(label); panel.Children.Add(_scroll);
        Child = panel;
    }

    internal void Show(string message)
    {
        if (IsVisible && Message == message) return;
        _message.Text = message;
        _scroll.Offset = default;
        IsVisible = true;
    }

    internal void Clear()
    {
        IsVisible = false;
        _message.Text = null;
    }
}
