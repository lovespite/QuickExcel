using CandidateRow = QuickExcel.Presentation.FilterChecklist.Row;
using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Controls.Templates;
using Avalonia.Data;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Layout;
using Avalonia.Media;
using Avalonia.Styling;
using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.Presentation;

namespace QuickExcel.Desktop.Avalonia;

internal sealed record FilterChoice(string Action, ColumnFilter? Filter = null);

/// <summary>A disposable column menu. Candidate state belongs to models, never recycled visual containers.</summary>
internal sealed class FilterPanel : Border
{

    public event Action<FilterChoice?>? Completed;
    private readonly TextBlock _error = new() { Foreground = Brushes.Firebrick, TextWrapping = TextWrapping.Wrap, IsVisible = false };
    private readonly TextBox _search = new() { Name = "FilterSearch", PlaceholderText = UiText.Get("搜索") };
    private TextBox? _firstValue;
    public void FocusSearch() { if (_search.IsEffectivelyVisible && _search.IsEffectivelyEnabled) _search.Focus(); else _firstValue?.Focus(); }

    public FilterPanel(string title, IReadOnlyList<FilterCandidate> candidates, ColumnFilter? current, string? candidateError = null)
    {
        Width = 340; Padding = new(10); Background = Brushes.White; BorderBrush = Brushes.LightGray; BorderThickness = new(1);
        CornerRadius = new(4); AutomationProperties.SetName(this, title);
        var checklist = new FilterChecklist(candidates, current?.Stored);
        var panel = new StackPanel { Spacing = 2 };
        panel.Children.Add(new TextBlock { Text = title, FontWeight = FontWeight.SemiBold, Margin = new(5, 0, 5, 4) });
        Button Command(string name, string label, Action action, bool menu = true)
        {
            var button = new Button { Name = name, Content = label, HorizontalAlignment = HorizontalAlignment.Stretch,
                HorizontalContentAlignment = HorizontalAlignment.Left, Padding = new(10, menu ? 3 : 5) };
            if (menu) { button.Background = Brushes.Transparent; button.BorderThickness = new(0); }
            AutomationProperties.SetName(button, label); button.Click += (_, _) => Guard(action); return button;
        }
        panel.Children.Add(Command("FilterAscending", UiText.Get("↑  升序"), () => Completed?.Invoke(new("ascending"))));
        panel.Children.Add(Command("FilterDescending", UiText.Get("↓  降序"), () => Completed?.Invoke(new("descending"))));
        panel.Children.Add(new Separator());
        var clear = Command("FilterClear", UiText.Get("清除此列的筛选"), () => Completed?.Invoke(new("clear"))); clear.IsEnabled = current is not null; panel.Children.Add(clear);
        panel.Children.Add(Command("FilterClearAll", UiText.Get("清除全部筛选条件"), () => Completed?.Invoke(new("clear-all"))));
        panel.Children.Add(Command("FilterColor", UiText.Get("按基础颜色筛选…"), () => Completed?.Invoke(new("color"))));
        panel.Children.Add(Command("FilterTop", UiText.Get("前后 N 项 / 百分比…"), () => Completed?.Invoke(new("top"))));
        var dateCommand = DateMenu(current?.Stored);
        panel.Children.Add(dateCommand);
        if (current?.Stored is { DateGroups.IsEmpty: false } dates)
            ToolTip.SetTip(dateCommand, UiText.Get("日期分组") + " " + string.Join(", ", dates.DateGroups.Take(5)) + (dates.DateGroups.Length > 5 ? " …" : ""));
        if (current?.Stored?.Top is { } top)
            panel.Children.Add(new TextBlock { Text = (top.Bottom ? UiText.Get("最小值优先") : UiText.Get("最大值优先")) + " " + top.Count + (top.Percent ? "%" : UiText.Get("项")), Margin = new(8, 0) });
        if (current?.Stored?.Color is { } color)
            panel.Children.Add(new TextBlock { Text = (color.Font ? UiText.Get("字体颜色") : UiText.Get("填充颜色")) + ": " + (color.Argb ?? UiText.Get("无填充")), Margin = new(8, 0), TextWrapping = TextWrapping.Wrap });
        var custom = new ToggleButton { Name = "FilterCustom", Content = UiText.Get("自定义条件筛选"), IsChecked = current?.First is not null,
            Background = Brushes.Transparent, BorderThickness = new(0),
            HorizontalAlignment = HorizontalAlignment.Stretch, HorizontalContentAlignment = HorizontalAlignment.Left, Padding = new(10, 5) };
        panel.Children.Add(custom); panel.Children.Add(new Separator());
        var values = new StackPanel { Spacing = 4 }; panel.Children.Add(values);
        AutomationProperties.SetName(_search, UiText.Get("搜索筛选值")); values.Children.Add(_search);
        // Mixed is a display state; user toggles must alternate checked/unchecked rather than cycle through null.
        var all = new CheckBox { Name = "FilterSelectAll", Content = UiText.Get("(全选)"), IsThreeState = false, Margin = new(8, 0) }; values.Children.Add(all);
        var list = new ListBox { Name = "FilterCandidates", Height = 220, SelectionMode = SelectionMode.Single,
            Background = Brushes.White, BorderBrush = Brushes.LightGray, BorderThickness = new(1),
            ItemTemplate = new FuncDataTemplate<CandidateRow>((item, _) =>
            {
                if (item is null) return null;
                var box = new CheckBox { Content = item.Label, Margin = new(0), MinHeight = 26 };
                var name = item.Date?.ToString() ?? item.Label;
                AutomationProperties.SetName(box, name);
                ToolTip.SetTip(box, UiText.Format($"{name}（{item.Count:N0} 项）"));
                box.Bind(ToggleButton.IsCheckedProperty,
                    CompiledBinding.Create((CandidateRow value) => value.Selected, source: item, mode: BindingMode.TwoWay));
                if (item.Date is null) return box;
                var row = new StackPanel { Orientation = Orientation.Horizontal, Margin = new(20 * item.Depth, 0, 0, 0) };
                if (item.Expandable)
                {
                    var expand = new Button { Name = "FilterExpand", Width = 20, Height = 24, MinHeight = 0, Padding = new(0),
                        Background = Brushes.Transparent, BorderThickness = new(0), HorizontalContentAlignment = HorizontalAlignment.Center };
                    void Update()
                    {
                        expand.Content = item.Expanded ? "⊟" : "⊞";
                        AutomationProperties.SetName(expand, (item.Expanded ? UiText.Get("折叠") : UiText.Get("展开")) + " " + name);
                    }
                    expand.Click += (_, _) => Guard(() => { item.Toggle(); Update(); });
                    Update(); row.Children.Add(expand);
                }
                else box.Margin = new(20, 0, 0, 0);
                row.Children.Add(box); return row;
            }) };
        ScrollViewer.SetHorizontalScrollBarVisibility(list, ScrollBarVisibility.Disabled); values.Children.Add(list);
        list.Styles.Add(new Style(s => s.OfType<ListBoxItem>()) { Setters = { new Setter(PaddingProperty, new Thickness(6, 0)), new Setter(MinHeightProperty, 26d) } });
        var empty = new TextBlock { Text = UiText.Get("没有匹配的值"), Margin = new(8), IsVisible = false }; values.Children.Add(empty);
        IDisposable? allBinding = null;
        void Refresh()
        {
            allBinding?.Dispose();
            checklist.Search(_search.Text ?? "");
            list.ItemsSource = checklist.Rows;
            empty.IsVisible = checklist.Rows.Count == 0;
            all.IsEnabled = !empty.IsVisible;
            allBinding = all.Bind(ToggleButton.IsCheckedProperty,
                CompiledBinding.Create((CandidateRow value) => value.Selected, source: checklist.Root, mode: BindingMode.TwoWay));
        }
        _search.TextChanged += (_, _) => Guard(Refresh);
        Refresh();

        var conditions = new StackPanel { Spacing = 6 }; panel.Children.Add(conditions);
        string[] operators = [UiText.Get("文本等于"), UiText.Get("文本包含"), UiText.Get("文本开头"), UiText.Get("文本结尾"), UiText.Get("数字等于"), UiText.Get("大于"), UiText.Get("大于等于"), UiText.Get("小于"), UiText.Get("小于等于"), UiText.Get("日期不早于"), UiText.Get("日期不晚于"), UiText.Get("等于"), UiText.Get("不等于"), UiText.Get("小于"), UiText.Get("小于等于"), UiText.Get("大于"), UiText.Get("大于等于")];
        ComboBox Operator(string name, string label, FilterTerm? term)
        {
            var box = new ComboBox { Name = name, ItemsSource = operators, SelectedIndex = (int)(term?.Operator ?? FilterOperator.TextContains), HorizontalAlignment = HorizontalAlignment.Stretch };
            AutomationProperties.SetName(box, label); conditions.Children.Add(box); return box;
        }
        var first = Operator("FilterFirstOperator", UiText.Get("第一个条件"), current?.First);
        var value1 = new TextBox { Name = "FilterFirstValue", Text = current?.First?.Operand ?? "", PlaceholderText = UiText.Get("条件值") }; conditions.Children.Add(value1);
        _firstValue = value1;
        AutomationProperties.SetName(value1, UiText.Get("第一个条件值"));
        var combine = new ComboBox { Name = "FilterCombine", ItemsSource = new[] { UiText.Get("仅第一个条件"), UiText.Get("并且"), UiText.Get("或者") }, SelectedIndex = current?.Second is null ? 0 : current.UseOr ? 2 : 1, HorizontalAlignment = HorizontalAlignment.Stretch };
        conditions.Children.Add(combine); AutomationProperties.SetName(combine, UiText.Get("组合条件"));
        var second = Operator("FilterSecondOperator", UiText.Get("第二个条件"), current?.Second);
        var value2 = new TextBox { Name = "FilterSecondValue", Text = current?.Second?.Operand ?? "", PlaceholderText = UiText.Get("第二个条件值") }; conditions.Children.Add(value2);
        AutomationProperties.SetName(value2, UiText.Get("第二个条件值"));
        void Combine() { second.IsEnabled = value2.IsEnabled = combine.SelectedIndex > 0; }
        combine.SelectionChanged += (_, _) => Combine(); Combine();
        conditions.Children.Add(new TextBlock { Text = UiText.Get("数字使用小数点；日期使用 yyyy-MM-dd。"), FontSize = 12, TextWrapping = TextWrapping.Wrap });
        void Mode() { values.IsVisible = custom.IsChecked != true; conditions.IsVisible = custom.IsChecked == true; }
        custom.IsCheckedChanged += (_, _) => Mode(); Mode();
        if (candidateError is not null) { values.IsEnabled = false; custom.IsChecked = true; ShowError(candidateError); }

        void Apply()
        {
            if (custom.IsChecked != true && candidateError is not null) throw new InvalidOperationException(candidateError);
            var filter = custom.IsChecked != true ? checklist.Apply() :
                new(First: new((FilterOperator)first.SelectedIndex, value1.Text ?? ""),
                    Second: combine.SelectedIndex == 0 ? null : new((FilterOperator)second.SelectedIndex, value2.Text ?? ""), UseOr: combine.SelectedIndex == 2);
            filter.Validate();
            Completed?.Invoke(new("apply", filter));
        }
        var buttons = new StackPanel { Orientation = Orientation.Horizontal, Spacing = 8, HorizontalAlignment = HorizontalAlignment.Right, Margin = new(0, 8, 0, 0) };
        buttons.Children.Add(Command("FilterApply", UiText.Get("确定"), Apply, false)); buttons.Children.Add(Command("FilterCancel", UiText.Get("取消"), () => Completed?.Invoke(null), false));
        var footer = new StackPanel { Spacing = 4 }; footer.Children.Add(_error); footer.Children.Add(buttons);
        var root = new DockPanel(); DockPanel.SetDock(footer, Dock.Bottom); root.Children.Add(footer);
        root.Children.Add(new ScrollViewer { Content = panel, HorizontalScrollBarVisibility = ScrollBarVisibility.Disabled }); Child = root;
        KeyboardNavigation.SetTabNavigation(this, KeyboardNavigationMode.Cycle);
        AddHandler(KeyDownEvent, (_, e) =>
        {
            if (dateCommand.Flyout?.IsOpen == true) return;
            if (e.Key == Key.Escape) { e.Handled = true; Completed?.Invoke(null); }
            else if (e.Key == Key.Enter && e.Source is not ComboBox && !first.IsDropDownOpen && !second.IsDropDownOpen && !combine.IsDropDownOpen)
            { e.Handled = true; Guard(Apply); }
        }, RoutingStrategies.Bubble);
    }
    private Button DateMenu(AutoFilterColumn? current)
    {
        var menu = new MenuFlyout { Placement = PlacementMode.RightEdgeAlignedTop };
        var caption = new DockPanel();
        var arrow = new TextBlock { Text = "❯" };
        DockPanel.SetDock(arrow, Dock.Right); caption.Children.Add(arrow);
        var label = new TextBlock { Text = UiText.Get("日期筛选"), TextTrimming = TextTrimming.CharacterEllipsis };
        caption.Children.Add(label);
        var button = new Button { Name = "FilterDateMenu", Content = caption, Flyout = menu,
            HorizontalAlignment = HorizontalAlignment.Stretch, HorizontalContentAlignment = HorizontalAlignment.Stretch,
            Background = Brushes.Transparent, BorderThickness = new(0), Padding = new(10, 3) };
        AutomationProperties.SetName(button, label.Text);
        var rule = current?.Calendar;
        void Add(string text, FilterChoice choice, bool active)
        {
            var item = new MenuItem { Header = text };
            if (active)
            {
                item.Icon = new TextBlock { Text = "✓" };
                label.Text += "  ·  " + text.TrimEnd('…');
                if (rule?.From is { } from) label.Text += " " + from.ToString("yyyy-MM-dd");
                if (rule?.To is { } to) label.Text += (rule.From is null ? " " : " – ") + to.ToString("yyyy-MM-dd");
                ToolTip.SetTip(button, label.Text);
            }
            item.Click += (_, _) => Guard(() => { menu.Hide(); Completed?.Invoke(choice); });
            menu.Items.Add(item);
        }
        Add(UiText.Get("早于…"), new("before"), rule is { From: null, To: not null });
        Add(UiText.Get("晚于…"), new("after"), rule is { From: not null, To: null });
        Add(UiText.Get("介于…"), new("between"), rule is { From: not null, To: not null });
        void Periods(params ConditionalDatePeriod[] periods)
        {
            menu.Items.Add(new Separator());
            foreach (var period in periods)
                Add(MainWindow.DatePeriodLabels[(int)period], new("apply", new(Stored: new(calendar: new(Period: period)))), rule?.Period == period);
        }
        Periods(ConditionalDatePeriod.Yesterday, ConditionalDatePeriod.Today, ConditionalDatePeriod.Tomorrow, ConditionalDatePeriod.Last7Days);
        Periods(ConditionalDatePeriod.LastWeek, ConditionalDatePeriod.ThisWeek, ConditionalDatePeriod.NextWeek);
        Periods(ConditionalDatePeriod.LastMonth, ConditionalDatePeriod.ThisMonth, ConditionalDatePeriod.NextMonth);
        menu.Items.Add(new Separator());
        Add(UiText.Get("按年月日筛选…"), new("dates"), false);
        return button;
    }
    private void ShowError(string message) { _error.Text = message; _error.IsVisible = true; }
    private void Guard(Action action)
    {
        try { _error.IsVisible = false; action(); }
        catch (Exception ex) { ShowError(ex.Message); }
    }
}
