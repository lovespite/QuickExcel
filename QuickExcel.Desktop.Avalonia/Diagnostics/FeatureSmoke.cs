using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media.Imaging;
using Avalonia.Rendering.Composition;
using Avalonia.Threading;
using Avalonia.VisualTree;
using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.Presentation;

namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private async Task RunDataFeatureChecksAsync(Action<bool, string> check)
    {
        static void Click(Window window, string caption) => window.GetVisualDescendants().OfType<Button>().Single(b => b.Content as string == caption).RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        static T Named<T>(Window window, string name) where T : Control => window.GetVisualDescendants().OfType<T>().Single(c => AutomationProperties.GetName(c) == name);
        void KeyOnFocus(Key key, KeyModifiers modifiers = KeyModifiers.None, bool release = false) =>
            ((InputElement)FocusManager!.GetFocusedElement()!).RaiseEvent(new KeyEventArgs
            { RoutedEvent = release ? KeyUpEvent : KeyDownEvent, Key = key, KeyModifiers = modifiers });
        void AltDown(Key alt)
        {
            KeyOnFocus(alt, KeyModifiers.Alt);
            KeyOnFocus(Key.Down, KeyModifiers.Alt);
            KeyOnFocus(Key.Down, KeyModifiers.Alt, release: true);
            KeyOnFocus(alt, release: true);
        }
        await _operation;
        _workspace.New(); ShowBook(); var sheet = Document.Snapshot.ActiveSheetId;
        _workspace.Editor.SetCells(0, GridClipboard.Prepare("品名\t数量\n甲\t2\n乙\t3\n丙\t1", new(0, 0, 0, 0), false)); Synchronize();
        _grid.SelectRange(new(0, 0, 3, 1), new(0, 0));
        _dialogDriver = async window =>
        {
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
            check(window is SortDialog, "Advanced sort opens native sort dialog"); Named<ComboBox>(window, "排序列").SelectedIndex = 1; Click(window, "排序");
        };
        await SortAsync(null);
        check(Document.GetCellValue(0, 0, 0) == "品名" && Document.GetCellValue(0, 1, 0) == "丙" && Document.GetCellValue(0, 3, 0) == "乙", "Native multi-level sort keeps header and moves complete records");
        await History(false); check(Document.GetCellValue(0, 1, 0) == "甲", "Native sort has one undo entry");
        await History(true); await CalculateAsync();
        await EstablishFilterAsync(); _grid.Select(new(0, 1));
        _filterDriver = async panel =>
        {
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
            check(_filterPopup?.IsOpen == true, "Header filtering opens an anchored floating panel");
            check(!_menu.IsOpen && !_menu.IsKeyboardFocusWithin && !_validationValues.IsDropDownOpen,
                "Alt+Down on a filter header opens only the column filter");
            panel.GetVisualDescendants().OfType<ToggleButton>().Single(b => b.Name == "FilterCustom").IsChecked = true;
            panel.GetVisualDescendants().OfType<ComboBox>().Single(b => b.Name == "FilterFirstOperator").SelectedIndex = (int)FilterOperator.Greater;
            panel.GetVisualDescendants().OfType<TextBox>().Single(b => b.Name == "FilterFirstValue").Text = "1";
            panel.GetVisualDescendants().OfType<Button>().Single(b => b.Name == "FilterApply").RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
        };
        _grid.CellEditor.Focus();
        AltDown(Key.RightAlt);
        await _operation;
        check(CurrentView.IsFilteredOut(Document.Snapshot, 0, 1) && !CurrentView.IsFilteredOut(Document.Snapshot, 0, 2), "Native custom filter persists conditions and applies row projection");
        check(_grid.GetCellBounds(new(1, 0)) is null, "Filtered rows disappear from grid geometry");
        _grid.SelectRange(new(0, 2, 3, 2), new(0, 2)); ((MemoryClipboard)_clipboard).Value = new("paste"); var before = Document.Snapshot;
        try { await PasteAsync("all"); throw new InvalidOperationException("Filtered paste succeeded"); }
        catch (InvalidOperationException ex) when (ex.Message != "Filtered paste succeeded") { check(ReferenceEquals(before, Document.Snapshot), "Filtered external paste rejects atomically without remapping"); }
        await ClearFiltersAsync(); check(!CurrentView.IsFilteredOut(Document.Snapshot, 0, 1), "Clear filter conditions restores visible rows"); await RemoveFilterAsync();
        _grid.SelectRange(new(0, 0, 3, 1), new(0, 0));
        _dialogDriver = async window =>
        {
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
            var form = (FieldsDialog)window; ((TextBox)form.Input("name")).Text = "Sales"; Click(window, "确定");
        };
        await CreateTableAsync(); check(Document.Snapshot.Sheets[0].Data.Tables.Single().Name == "Sales", "Native table creation commits persisted table and style");
        await History(false); check(Document.Snapshot.Sheets[0].Data.Tables.IsEmpty, "Table creation is one undo entry");
        await History(true); var table = Document.Snapshot.Sheets[0].Data.Tables.Single();
        await ExecuteAsync(new SetTableCalculatedColumnCommand(sheet, table.Id, table.Columns[1].Id, "=LEN(A2)+2")); await CalculateAsync();
        check(Document.GetCellValue(0, 3, 1) == "3", "Calculated table column uses shared evaluator");
        await History(false);
        var formulas = WorkbookSearch.Find(Document.Snapshot, 0, new("甲", SearchScope.Selection), selected: a => a.SheetId == sheet);
        await ExecuteAsync(WorkbookSearch.Replace(formulas, new("甲", SearchScope.Selection), "替换"));
        check(Document.GetCellValue(0, 2, 0) == "替换", "Shared search applies one explicit replacement"); await History(false);
        _grid.Select(new(1, 0)); await ExecuteAsync(new SetCellProtectionCommand(sheet, new(1, 0, 1, 0), false));
        await ExecuteAsync(new SetProtectionCommand(sheet, new()));
        check(_grid.BeginEdit(), "Unlocked cell remains editable on protected sheet"); _grid.Cancel();
        _grid.Select(new(2, 0)); check(!_grid.BeginEdit(), "Locked protected cell refuses native editor");
        await ExecuteAsync(new SetProtectionCommand(sheet, null));
        _grid.Select(new(8, 0));
        _dialogDriver = async window =>
        {
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
            var form = (FieldsDialog)window; ((ComboBox)form.Input("kind")).SelectedIndex = (int)ValidationKind.List;
            ((TextBox)form.Input("first")).Text = "=\"甲,乙\"";
            ((TextBox)form.Input("inputTitle")).Text = "品名";
            ((TextBox)form.Input("inputText")).Text = "请从列表中选择品名。";
            Click(window, "确定");
        };
        await EditValidationAsync();
        await _operation;
        await CalculatePendingAsync();
        async Task CheckPickerPosition(string label)
        {
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
            var cell = _grid.GetCellBounds(_grid.Current)!.Value;
            var topLeft = _validationValues.TranslatePoint(default, _grid)!.Value;
            var picker = new Rect(topLeft, _validationValues.Bounds.Size);
            check(_validationHint.IsEffectivelyVisible && _validationHint.Bounds.Left >= cell.Right &&
                Math.Abs(_validationHint.Bounds.Top - cell.Top) <= 1 && _validationValues.IsEffectivelyVisible && cell.Contains(picker) && picker.Left > cell.Center.X &&
                _validationPopup?.PlacementRect == cell && _validationPopup.PlacementTarget == _grid, label);
        }
        check(_validationHintTitle.Text == "品名" && _validationHintMessage.Text == "请从列表中选择品名。", "The selected cell shows its rule's title and message");
        await CheckPickerPosition("Validation arrow and popup are anchored to the active cell");
        var viewport = (Control)_grid.Parent!;
        using (var image = new RenderTargetBitmap(PixelSize.FromSize(viewport.Bounds.Size, 1), new Vector(96, 96)))
        {
            image.Render(viewport);
            image.Save(Path.Combine(Program.SmokeDirectory!, "validation-cell.png"), PngBitmapEncoderOptions.Default);
        }
        await ElementComposition.GetElementVisual(_validationValues)!.Compositor.RequestCommitAsync();
        var pickerPoint = _validationValues.TranslatePoint(new Rect(_validationValues.Bounds.Size).Center, this)!.Value;
        var cellPoint = _grid.TranslatePoint(_grid.GetCellBounds(_grid.Current)!.Value.Center, this)!.Value;
        var arrowHit = this.InputHitTest(pickerPoint) as Visual;
        var cellHit = this.InputHitTest(cellPoint) as Visual;
        var hintPoint = _validationHint.TranslatePoint(new Rect(_validationHint.Bounds.Size).Center, this)!.Value;
        check(this.InputHitTest(hintPoint) is Visual underHint && _grid.IsVisualAncestorOf(underHint), "The hint lets pointer input reach the cells beneath it");
        check(arrowHit != null && (arrowHit == _validationValues || _validationValues.IsVisualAncestorOf(arrowHit)) &&
            cellHit != null && _grid.IsVisualAncestorOf(cellHit), "The arrow and cell body have independent pointer targets");
        _grid.CellEditor.Focus();
        AltDown(Key.LeftAlt);
        await ValidationChoicesAsync();
        await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
        check(_validationValues.IsDropDownOpen && _validationValues.ItemCount == 2, "Alt+Down opens the active cell's validation choices");
        check(!_menu.IsOpen && !_menu.IsKeyboardFocusWithin && _filterPopup is null,
            "Releasing Alt after opening the validation list leaves the main menu closed");
        var choice = (ComboBoxItem)_validationValues.ContainerFromIndex(1)!;
        check(choice.Bounds.Width >= 100, "The open list has room to read values beside a compact cell arrow");
        choice.Focus();
        choice.RaiseEvent(new KeyEventArgs { RoutedEvent = KeyDownEvent, Key = Key.Enter });
        await _operation;
        check(Document.GetCellValue(0, 8, 0) == "乙", "Native validation list commits selected typed value");
        check(!_validationValues.IsDropDownOpen && _grid.CellEditor.IsFocused, "Confirming a list choice returns keyboard input to the cell");
        KeyOnFocus(Key.LeftAlt, KeyModifiers.Alt);
        KeyOnFocus(Key.LeftAlt, release: true);
        check(_menu.IsOpen, "Pressing and releasing Alt alone still activates the main menu");
        _menu.Close(); _grid.CellEditor.Focus();
        await History(false); check(Document.GetCellInput(0, 8, 0) == "", "Validation-list choice is one undo entry");
        _grid.Select(new(80, 12));
        check(!_validationValues.IsVisible && !_validationHint.IsVisible, "Moving selection to an ordinary cell hides both validation controls");
        _grid.Select(new(8, 0));
        await FreezeAsync(1, 1); await ZoomAsync(125);
        _grid.ScrollTo(80, 60);
        await CheckPickerPosition("Validation arrow follows the zoomed cell in the frozen column while scrolling");
        _validationValues.IsDropDownOpen = true;
        _grid.ScrollTo(0, 1500);
        check(!_validationValues.IsVisible && !_validationValues.IsDropDownOpen && !_validationHint.IsVisible, "Scrolling the active cell out of view hides its hint and list");
        _grid.ScrollTo(0, 0); await ZoomAsync(100); await FreezeAsync(0, 0);
        await ExecuteAsync(new MergeCellsCommand(sheet, new(8, 0, 8, 2)));
        await CheckPickerPosition("Validation arrow uses the right edge of the merged cell");
        await History(false);
        await ExecuteAsync(new SetValidationCommand(sheet, new([new(8, 0, 8, 0)], ValidationKind.List, "=\"甲,乙\"", showDropDown: false)));
        check(!_validationValues.IsVisible && _validationHint.IsVisible, "Turning off the dropdown preserves the validation prompt");
        await History(false);
        await ExecuteAsync(new SetValidationCommand(sheet, new([new(8, 0, 8, 0)], ValidationKind.List, "=\"甲,乙\"", showInput: false)));
        check(_validationValues.IsVisible && !_validationHint.IsVisible, "Turning off the input prompt preserves the dropdown");
        await History(false);
        var view = _grid.CellViewportBounds;
        var edge = _grid.HitTestCell(new(view.Right - 2, view.Bottom - 2))!.Value;
        await ExecuteAsync(new SetValidationCommand(sheet, new([new(edge.Row, edge.Column, edge.Row, edge.Column)],
            ValidationKind.Whole, "=1", "=10", inputTitle: "数量", inputMessage: "输入 1 至 10 的整数。")));
        _grid.SelectRange(new(edge.Row, edge.Column, edge.Row, edge.Column), edge);
        await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
        check(_validationHint.IsEffectivelyVisible && !_validationValues.IsVisible && _validationHintTitle.Text == "数量" &&
            view.Inflate(1).Contains(_validationHint.Bounds) && _validationHint.Bounds.Right <= _grid.GetCellBounds(edge)!.Value.Left,
            "A numeric validation prompt switches to the new cell and fits to its left at the bottom-right edge");
        await RunValidationCompletionChecksAsync(check);
        _grid.Select(new(8, 0));
        var rule1 = new ConditionalFormatRule([new(1, 1, 3, 1)], ConditionalFormatKind.CellIs, 1, new(FillColor: "FFFF0000"), "=2", comparison: ConditionalComparison.GreaterThan);
        var rule2 = new ConditionalFormatRule([new(1, 1, 3, 1)], ConditionalFormatKind.UniqueValues, 2, new(Bold: true));
        await ExecuteAsync(new SetConditionalFormatsCommand(sheet, [rule1, rule2]));
        _dialogDriver = async window => { await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background); Click(window, "下移"); Click(window, "应用"); };
        await ConditionalFormatsAsync();
        check(Document.Snapshot.Sheets[0].Data.ConditionalFormats[0].Kind == ConditionalFormatKind.UniqueValues, "Native rule manager commits reordered priorities");
        await History(false); check(Document.Snapshot.Sheets[0].Data.ConditionalFormats[0].Kind == ConditionalFormatKind.CellIs, "Rule manager is one undo transaction");
        _grid.Select(new(12, 10)); _workspace.Editor.SetCell(0, 12, 10, "'1,234.5"); Synchronize();
        void CleanDriver(bool apply)
        {
            _dialogDriver = async window =>
            {
                await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
                _dialogDriver = async preview => { await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background); Click(preview, apply ? "应用" : "取消"); };
                Click(window, "确定");
            };
        }
        CleanDriver(false); var revision = Document.Snapshot.Revision; await ConvertNumbersAsync();
        check(Document.Snapshot.Revision == revision && Document.Snapshot.Sheets[0].GetCell(12, 10)!.Value.Kind == CellValueKind.Text, "Cancel native cleaning preview preserves original input");
        CleanDriver(true); await ConvertNumbersAsync();
        check(Document.Snapshot.Sheets[0].GetCell(12, 10)!.Value == CellValue.FromNumber(1234.5), "Native cleaning preview commits explicit numeric conversion");
        await History(false); check(Document.Snapshot.Sheets[0].GetCell(12, 10)!.Value.Kind == CellValueKind.Text, "Cleaning batch has one undo entry");
        _grid.Select(new(4, 0));
        _dialogDriver = async window =>
        { await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background); ((TextBox)((FieldsDialog)window).Input("text")).Text = "原生批注"; Click(window, "确定"); };
        await NoteAsync(); check(Document.Snapshot.Sheets[0].Annotations.Notes[new(4, 0)].Text.Text == "原生批注", "Native note editor commits note metadata");
        _grid.SelectRange(new(0, 0, 3, 1), new(0, 0));
        _dialogDriver = async window =>
        { await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background); ((TextBox)((FieldsDialog)window).Input("title")).Text = "数量"; Click(window, "确定"); };
        await ChartsAsync(); check(Document.Snapshot.Sheets[0].Data.Charts.Single().Title == "数量", "Native chart editor creates shared chart model");
        _dialogDriver = async window =>
        {
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
            var form = (FieldsDialog)window; ((ComboBox)form.Input("orientation")).SelectedIndex = 1; ((TextBox)form.Input("areas")).Text = "A1:B4";
            ((TextBox)form.Input("rows")).Text = "1:1"; ((TextBox)form.Input("header")).Text = "&C报表 &P/&N"; Click(window, "确定");
        };
        await PageSettingsAsync(); var printing = Document.Snapshot.Sheets[0].Printing;
        check(printing.Setup?.Orientation == "landscape" && printing.Areas.Length == 1 && printing.Titles.Length == 1 && printing.HeaderFooter?.OddHeader == "&C报表 &P/&N", "Native page settings preserve layout, area, titles and header as one command");
        await History(false); check(Document.Snapshot.Sheets[0].Printing.IsEmpty, "Page settings have one undo entry"); await History(true);
        _grid.SelectRange(new(20, 0, 22, 0), new(20, 0));
        _dialogDriver = async window => { await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background); Click(window, "确定"); };
        await GroupAsync(false); check(WorksheetOutline.Groups(Document.Snapshot.Sheets[0], SheetAxis.Row).Count == 1, "Native grouping preserves row metadata");
        _dialogDriver = async window =>
        { await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background); ((ComboBox)((FieldsDialog)window).Input("state")).SelectedIndex = 1; Click(window, "确定"); };
        await OutlineAsync(); check(Document.Snapshot.Sheets[0].Rows[20].Hidden, "Native outline dialog collapses group through command"); await History(false);
    }
}
