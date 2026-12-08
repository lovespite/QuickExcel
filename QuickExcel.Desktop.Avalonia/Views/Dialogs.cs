using Avalonia;
using Avalonia.Controls;
using Avalonia.Layout;
using QuickExcel.Domain;
using QuickExcel.Presentation;
using QuickExcel.Storage;

namespace QuickExcel.Desktop.Avalonia;

internal enum SaveDecision { Cancel, Save, Discard }
internal static class Dialogs
{
    public static Task<SaveDecision> Unsaved(Window owner) => Choose(owner, UiText.Get("保存更改"), UiText.Get("保存当前工作簿后再继续？"),
        [(UiText.Get("保存"), SaveDecision.Save), (UiText.Get("不保存"), SaveDecision.Discard), (UiText.Get("取消"), SaveDecision.Cancel)], SaveDecision.Cancel);
    public static Task<bool> Confirm(Window owner, string title, string message) => Choose(owner, title, message,
        [(UiText.Get("确定"), true), (UiText.Get("取消"), false)], false);
    public static Task<bool> MissingRecentFile(Window owner, string path) => Choose(owner, UiText.Get("文件不存在"),
        UiText.Format($"文件不存在，可能已被移动或删除。\n\n{path}\n\n是否从历史文件中移除此记录？"),
        [(UiText.Get("移除记录"), true), (UiText.Get("保留记录"), false)], false);

    public static async Task<WorkbookOpenMode> OpenMode(Window owner, string name, WorkbookFileState? state, bool fileIsReadOnly)
    {
        var writePassword = !fileIsReadOnly && state?.FileSharing?.HasWritePassword == true;
        var prompt = fileIsReadOnly ? UiText.Get("此文件当前只能以只读方式打开。") : writePassword
            ? UiText.Get("请输入修改密码以编辑工作簿，或选择只读打开。") : UiText.Get("此工作簿建议以只读方式打开。");
        var window = Window(owner, UiText.Get("选择打开方式"));
        var panel = new StackPanel { Margin = new(20), Spacing = 14, MaxWidth = 540 };
        var label = new TextBlock { Text = name + "\n" + prompt, TextWrapping = global::Avalonia.Media.TextWrapping.Wrap };
        panel.Children.Add(label);
        var input = new TextBox { PasswordChar = '●', MinWidth = 280, IsVisible = writePassword };
        panel.Children.Add(input);
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8, HorizontalAlignment = HorizontalAlignment.Right };
        var read = new Button { Content = UiText.Get("只读打开"), IsDefault = !writePassword };
        var edit = new Button { Content = UiText.Get("编辑打开"), IsVisible = !fileIsReadOnly, IsDefault = writePassword };
        var cancel = new Button { Content = UiText.Get("取消"), IsCancel = true };
        read.Click += (_, _) => window.Close(WorkbookOpenMode.ReadOnly);
        edit.Click += async (_, _) =>
        {
            if (writePassword)
            {
                var password = input.Text ?? "";
                edit.IsEnabled = read.IsEnabled = false;
                var valid = await Task.Run(() => TypedWorkbookStorage.AuthorizeWriteReservation(state!, password));
                if (!window.IsVisible) return;
                edit.IsEnabled = read.IsEnabled = true;
                if (!valid)
                {
                    label.Text = name + "\n" + UiText.Get("修改密码不正确，请重试或选择只读打开。");
                    input.Focus(); input.SelectAll(); return;
                }
            }
            window.Close(WorkbookOpenMode.Edit);
        };
        cancel.Click += (_, _) => window.Close(WorkbookOpenMode.Cancel);
        buttons.Children.Add(read); buttons.Children.Add(edit); buttons.Children.Add(cancel);
        panel.Children.Add(buttons); window.Content = panel;
        window.Opened += (_, _) => { if (writePassword) input.Focus(); else read.Focus(); };
        return await (owner is MainWindow main ? main.ShowOwnedAsync<WorkbookOpenMode>(window) : window.ShowDialog<WorkbookOpenMode>(owner));
    }
    public static async Task<string?> Text(Window owner, string title, string label, string initial, bool password = false)
    {
        var input = new TextBox { Text = initial, MinWidth = 300, PasswordChar = password ? '●' : '\0' };
        var window = Window(owner, title); var panel = new StackPanel { Spacing = 14, Margin = new(20) };
        panel.Children.Add(new TextBlock { Text = label }); panel.Children.Add(input);
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 10, HorizontalAlignment = HorizontalAlignment.Right };
        var ok = new Button { Content = UiText.Get("确定"), IsDefault = true }; var cancel = new Button { Content = UiText.Get("取消"), IsCancel = true };
        ok.Click += (_, _) => window.Close(input.Text ?? ""); cancel.Click += (_, _) => window.Close(null);
        buttons.Children.Add(ok); buttons.Children.Add(cancel); panel.Children.Add(buttons); window.Content = panel;
        window.Opened += (_, _) => { input.Focus(); input.SelectAll(); };
        return await (owner is MainWindow main ? main.ShowOwnedAsync<string?>(window) : window.ShowDialog<string?>(owner));
    }
    private static Task<T> Choose<T>(Window owner, string title, string message, (string Text, T Value)[] choices, T cancelled)
    {
        var window = Window(owner, title); var selected = false;
        var panel = new StackPanel { Spacing = 20, Margin = new(20), MaxWidth = 620 };
        panel.Children.Add(new ScrollViewer { MaxHeight = 380, Content = new TextBlock { Text = message, TextWrapping = global::Avalonia.Media.TextWrapping.Wrap } });
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 10, HorizontalAlignment = HorizontalAlignment.Right };
        foreach (var choice in choices)
        {
            var button = new Button { Content = choice.Text, MinWidth = 80 };
            button.Click += (_, _) => { selected = true; window.Close(choice.Value); }; buttons.Children.Add(button);
        }
        panel.Children.Add(buttons); window.Content = panel;
        window.Closing += (_, e) => { if (!selected) { e.Cancel = true; selected = true; window.Close(cancelled); } };
        return owner is MainWindow main ? main.ShowOwnedAsync<T>(window) : window.ShowDialog<T>(owner);
    }
    private static Window Window(Window owner, string title) => new()
    { Title = title, SizeToContent = SizeToContent.WidthAndHeight, WindowStartupLocation = WindowStartupLocation.CenterOwner, CanResize = false, ShowInTaskbar = false };
}
