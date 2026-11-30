using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Layout;
using Avalonia.Media;
using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private readonly Canvas _validationOverlay = new() { ClipToBounds = true };
    private readonly ComboBox _validationValues = new()
    {
        MinWidth = 0, MinHeight = 0, Padding = new(0), IsVisible = false, CornerRadius = new(4),
        Background = Brush.Parse("#16766B"), BorderBrush = Brush.Parse("#105F56"), BorderThickness = new(1),
        Resources =
        {
            ["ComboBoxBackgroundPointerOver"] = Brush.Parse("#10665D"), ["ComboBoxBorderBrushPointerOver"] = Brush.Parse("#0C534B"),
            ["ComboBoxBackgroundPressed"] = Brush.Parse("#0B5049"), ["ComboBoxBorderBrushPressed"] = Brush.Parse("#093C36"),
            ["ComboBoxBackgroundUnfocused"] = Brush.Parse("#10665D"), ["ComboBoxBackgroundBorderBrushFocused"] = Brush.Parse("#093C36")
        }
    };
    private readonly Border _validationHint = new()
    {
        IsVisible = false, IsHitTestVisible = false, Padding = new(11, 7), CornerRadius = new(5),
        Background = Brush.Parse("#F7FCFA"), BorderBrush = Brush.Parse("#8FB9AF"), BorderThickness = new(1),
        BoxShadow = new BoxShadows(new BoxShadow { Blur = 7, OffsetY = 2, Color = Color.FromArgb(35, 20, 52, 45) })
    };
    private readonly TextBlock _validationHintTitle = new()
    {
        FontWeight = FontWeight.SemiBold, Foreground = Brush.Parse("#165B50"), TextWrapping = TextWrapping.Wrap, Margin = new(0, 0, 0, 2)
    };
    private readonly TextBlock _validationHintMessage = new() { Foreground = Brush.Parse("#243C36"), TextWrapping = TextWrapping.Wrap, TextTrimming = TextTrimming.CharacterEllipsis };
    private (Guid Session, CellAddress Address, long Revision)? _validationOwner;
    private Popup? _validationPopup;
    private sealed record ValidationValue(CellValue Value)
    {
        public string Label { get; } = CellInput.DisplayText(Value);
        public override string ToString() => Label;
    }
    private Task<ValidationValue[]>? _validationChoices;
    private Task<ValidationValue[]> ValidationChoicesAsync()
    {
        if (_validationChoices is not null) return _validationChoices;
        var snapshot = Document.Snapshot;
        var sheet = snapshot.Sheets[SheetIndex];
        var cell = _grid.Current;
        var rule = sheet.Data.Validations.First(v => v.Contains(cell) && v.Kind == ValidationKind.List);
        return _validationChoices = Task.Run(() =>
        {
            if (_services.Calculator is not IWorkbookValidation validation) throw new NotSupportedException(UiText.Get("数据验证计算器不可用。"));
            return validation.ListValues(snapshot, sheet.Id, cell, rule).Select(v => new ValidationValue(v)).ToArray();
        });
    }
    private void InstallValidation()
    {
        var hintBody = new DockPanel();
        DockPanel.SetDock(_validationHintTitle, Dock.Top);
        hintBody.Children.Add(_validationHintTitle);
        hintBody.Children.Add(_validationHintMessage);
        _validationHint.Child = hintBody;
        _validationOverlay.Children.Add(_validationHint);
        _validationOverlay.Children.Add(_validationValues);
        AutomationProperties.SetName(_validationValues, UiText.Get("选择列表值"));
        ToolTip.SetTip(_validationValues, UiText.Get("选择列表值"));
        _validationValues.TemplateApplied += (_, e) =>
        {
            // The Fluent template reserves a 32-DIP glyph column plus space for text.
            // Give the arrow the full button face while retaining the native list and keyboard behavior.
            var glyph = e.NameScope.Get<PathIcon>("DropDownGlyph");
            e.NameScope.Get<Border>("Background").MinWidth = 0;
            ((global::Avalonia.Controls.Grid)glyph.Parent!).ColumnDefinitions = new("0,*");
            glyph.Margin = new(0);
            glyph.HorizontalAlignment = HorizontalAlignment.Center;
            glyph.Width = 12; glyph.Height = 8;
            glyph.Data = Geometry.Parse("M0 1.6 L1.6 0 L6 4.4 L10.4 0 L12 1.6 L6 7.6 Z");
            glyph.Foreground = Brushes.White;
            _validationPopup = e.NameScope.Get<Popup>("PART_Popup");
            _validationPopup.PlacementTarget = _grid;
            _validationPopup.Placement = PlacementMode.BottomEdgeAlignedLeft;
            PositionValidationControls();
        };
        _grid.ViewportChanged += PositionValidationControls;
        _validationOverlay.SizeChanged += (_, _) => PositionValidationControls();
        _grid.DrawingObjectSelectionChanged += PositionValidationControls;
        _validationValues.DropDownOpened += async (_, _) =>
        {
            CloseValidationMatches();
            var owner = _validationOwner;
            try
            {
                if (owner is null || _grid.IsComposing || _formula.IsComposing)
                { _validationValues.IsDropDownOpen = false; return; }
                var choices = await ValidationChoicesAsync();
                if (owner != _validationOwner || !_validationValues.IsDropDownOpen) return;
                _validationValues.SelectedIndex = -1;
                _validationValues.ItemsSource = choices;
            }
            catch (Exception ex) { if (owner == _validationOwner) { Error(ex); _validationValues.IsDropDownOpen = false; } }
        };
        _validationValues.SelectionChanged += async (_, _) =>
        {
            if (_validationOwner is not { } owner || _validationValues.SelectedItem is not ValidationValue value) return;
            await PerformAsync(async () =>
            {
                if (_grid.IsEditing || _formulaDirty)
                {
                    if (_grid.IsComposing || _formula.IsComposing) return;
                    var editor = _grid.IsEditing ? _grid.CellEditor : _formula;
                    SetValidationDraft(editor, value);
                    await CommitEditorsAsync();
                    return;
                }
                if (!await CommitEditorsAsync() || _validationOwner is not { } current ||
                    current.Session != owner.Session || current.Address != owner.Address) return;
                var address = owner.Address;
                var style = Document.Snapshot.GetSheet(address.SheetId).GetStyleId(address.Row, address.Column);
                await ExecuteAsync(new SetCellsCommand([new(address, CellContent.FromLiteral(value.Value, style))]), current.Revision);
            });
        };
        _validationValues.DropDownClosed += (_, _) =>
        {
            if (_validationValues.IsKeyboardFocusWithin) _grid.CellEditor.Focus();
        };
    }
    private void UpdateValidation()
    {
        var snapshot = Document.Snapshot;
        var cell = _grid.Current;
        var rule = _grid.IsCurrentCellSelected ? snapshot.Sheets[SheetIndex].Data.Validations.FirstOrDefault(v => v.Contains(cell)) : null;
        var previous = _validationOwner;
        _validationOwner = rule is { Kind: ValidationKind.List, ShowDropDown: true } && !_grid.IsCellReadOnly(cell)
            ? (Document.Session.SessionId, new(snapshot.ActiveSheetId, cell.Row, cell.Column), snapshot.Revision) : null;
        if (previous != _validationOwner)
        {
            CloseValidationMatches();
            _validationChoices = null;
            _validationLiteral = null;
            _validationValues.IsDropDownOpen = false;
            _validationValues.ItemsSource = null;
        }
        _validationHintTitle.Text = rule is { ShowInput: true } ? rule.InputTitle ?? UiText.Get("录入提示") : null;
        _validationHintMessage.Text = rule is { ShowInput: true } ? rule.InputMessage ?? UiText.Get("此单元格设置了数据验证。") : null;
        PositionValidationControls();
    }
    private void PositionValidationControls()
    {
        Rect? anchor = (_validationOwner != null || _validationHintMessage.Text != null) && _grid.SelectedDrawingObject is null
            ? _grid.GetCellBounds(_grid.Current) : null;
        if (anchor is { } visibleCell) _validationMatchPopup.PlacementRect = visibleCell;
        else CloseValidationMatches();
        if (anchor is { } hintCell && _validationHintMessage.Text != null)
        {
            _validationHint.IsVisible = true;
            PositionValidationHint(hintCell);
        }
        else _validationHint.IsVisible = false;
        if (_validationOwner is null || anchor is not { } cell)
        {
            _validationValues.IsDropDownOpen = false;
            _validationValues.IsVisible = false;
            return;
        }

        // Leave room for the filter arrow and the fill handle on the cell border.
        var rightInset = _grid.HasFilterButton(_grid.Current) ? 22 * _grid.Zoom : 2;
        var width = Math.Min(26, cell.Width - rightInset);
        var height = Math.Min(22, cell.Height - 4);
        _validationValues.IsVisible = width >= 10 && height >= 8;
        if (!_validationValues.IsVisible) { _validationValues.IsDropDownOpen = false; return; }
        _validationValues.Width = width;
        _validationValues.Height = height;
        Canvas.SetLeft(_validationValues, cell.Right - rightInset - width);
        Canvas.SetTop(_validationValues, cell.Center.Y - height / 2);
        if (_validationPopup is { } popup)
        {
            popup.PlacementRect = cell;
            popup.MinWidth = Math.Clamp(cell.Width, 150, 400);
            if (popup.Child is { } list) list.MinWidth = popup.MinWidth;
        }
    }
    private void PositionValidationHint(Rect cell)
    {
        const double gap = 7;
        var view = _grid.CellViewportBounds;
        _validationHint.MaxWidth = Math.Min(300, view.Width);
        _validationHint.MaxHeight = view.Height;
        _validationHint.Measure(view.Size);
        var size = _validationHint.DesiredSize;

        var x = cell.Right + gap;
        var y = cell.Top;
        if (x + size.Width > view.Right)
        {
            x = cell.Left - gap - size.Width;
            if (x < view.Left)
            {
                x = cell.Left;
                y = cell.Bottom + gap;
                if (y + size.Height > view.Bottom && cell.Top - view.Top > view.Bottom - cell.Bottom)
                    y = cell.Top - gap - size.Height;
            }
        }
        Canvas.SetLeft(_validationHint, Math.Clamp(x, view.Left, Math.Max(view.Left, view.Right - size.Width)));
        Canvas.SetTop(_validationHint, Math.Clamp(y, view.Top, Math.Max(view.Top, view.Bottom - size.Height)));
    }
    private async Task EditValidationAsync()
    {
        if (!await FlushEditsAsync()) return;
        var snapshot = Document.Snapshot; var sheet = snapshot.Sheets[SheetIndex]; var selected = Rectangle(SelectedRange());
        var matches = sheet.Data.Validations.Where(v => v.Ranges.Any(r => r.Top <= selected.Bottom && r.Bottom >= selected.Top && r.Left <= selected.Right && r.Right >= selected.Left)).ToArray();
        if (matches.Length > 1) throw new InvalidOperationException(UiText.Get("选区包含多个验证规则，请选择一个规则内的单元格。"));
        var old = matches.FirstOrDefault(); var ranges = old?.Ranges.ToArray() ?? [selected];
        var dialog = new FieldsDialog(UiText.Get("数据验证")).Note(UiText.Get("应用范围：") + string.Join(" ", ranges.Select(r => r.ToString())))
            .Choice("kind", UiText.Get("允许"), [UiText.Get("任何值"), UiText.Get("整数"), UiText.Get("小数"), UiText.Get("列表"), UiText.Get("日期"), UiText.Get("文本长度"), UiText.Get("自定义公式")], (int)(old?.Kind ?? ValidationKind.Whole))
            .Choice("operator", UiText.Get("条件"), [UiText.Get("介于"), UiText.Get("不介于"), UiText.Get("等于"), UiText.Get("不等于"), UiText.Get("小于"), UiText.Get("小于等于"), UiText.Get("大于"), UiText.Get("大于等于")], (int)(old?.Comparison ?? ValidationOperator.Between))
            .Text("first", UiText.Get("条件 1 / 列表来源 / 公式"), old?.Formula1 ?? "=1").Text("second", UiText.Get("条件 2（介于或不介于）"), old?.Formula2 ?? "=10")
            .Check("blank", UiText.Get("允许空白"), old?.AllowBlank ?? true).Check("dropdown", UiText.Get("显示列表下拉框"), old?.ShowDropDown ?? true)
            .Check("input", UiText.Get("显示输入提示"), old?.ShowInput ?? true).Text("inputTitle", UiText.Get("提示标题"), old?.InputTitle ?? "").Text("inputText", UiText.Get("提示内容"), old?.InputMessage ?? "")
            .Check("error", UiText.Get("显示错误提示"), old?.ShowError ?? true).Choice("alert", UiText.Get("错误样式"), [UiText.Get("停止（拒绝输入）"), UiText.Get("警告（允许确认）"), UiText.Get("信息（允许确认）")], (int)(old?.Alert ?? ValidationAlert.Stop))
            .Text("errorTitle", UiText.Get("错误标题"), old?.ErrorTitle ?? "").Text("errorText", UiText.Get("错误内容"), old?.ErrorMessage ?? "");
        WorksheetValidation Read()
        {
            var kind = (ValidationKind)dialog.Index("kind"); var comparison = (ValidationOperator)dialog.Index("operator");
            string? Optional(string key) => string.IsNullOrEmpty(dialog.String(key)) ? null : dialog.String(key);
            return new(ranges, kind, kind == ValidationKind.None ? null : dialog.String("first"),
                kind is ValidationKind.Whole or ValidationKind.Decimal or ValidationKind.Date or ValidationKind.TextLength && comparison is ValidationOperator.Between or ValidationOperator.NotBetween ? dialog.String("second") : null,
                comparison, dialog.Boolean("blank"), dialog.Boolean("dropdown"), dialog.Boolean("input"), dialog.Boolean("error"), (ValidationAlert)dialog.Index("alert"),
                Optional("inputTitle"), Optional("inputText"), Optional("errorTitle"), Optional("errorText"));
        }
        dialog.Validate = () => Read().ValidateBinding(snapshot, sheet.Id);
        if (await dialog.ShowAsync(this)) await ExecuteAsync(new SetValidationCommand(sheet.Id, Read()), snapshot.Revision);
    }
    private async Task RemoveValidationAsync()
    {
        if (!await FlushEditsAsync()) return;
        var snapshot = Document.Snapshot; var sheet = snapshot.Sheets[SheetIndex]; var range = Rectangle(SelectedRange());
        var affected = sheet.Data.Validations.Where(v => v.Ranges.Any(r => r.Top <= range.Bottom && r.Bottom >= range.Top && r.Left <= range.Right && r.Right >= range.Left)).ToArray();
        if (affected.Length == 0) return;
        if (await Dialogs.Confirm(this, UiText.Get("清除数据验证"), UiText.Get("将清除以下完整区域的规则，已有值保留，可撤销：\n") + string.Join("\n", affected.Select(v => string.Join(" ", v.Ranges)))))
            await ExecuteAsync(new RemoveValidationCommand(sheet.Id, range), snapshot.Revision);
    }
}
