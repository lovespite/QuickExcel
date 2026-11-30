using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Presenters;
using Avalonia.Input;
using Avalonia.Threading;
using Avalonia.VisualTree;
using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private async Task RunValidationCompletionChecksAsync(Action<bool, string> check)
    {
        var sheet = Document.Snapshot.ActiveSheetId;
        var target = new CellPosition(7, 3);
        var source = new[] { CellValue.FromText("Apple"), CellValue.FromText("Apricot"), CellValue.FromText("北京"),
            CellValue.FromText("1234"), CellValue.FromNumber(1235), CellValue.FromText("Apple") };
        await ExecuteAsync(new SetCellsCommand(source.Select((value, i) => new CellEdit(new(sheet, 8 + i, 7), CellContent.FromLiteral(value)))));
        await ExecuteAsync(new SetValidationCommand(sheet, new([new(7, 3, 7, 3)], ValidationKind.List, "=$H$9:$H$14")));
        await CalculatePendingAsync();
        var editor = _grid.CellEditor;
        async Task Type(TextBox box, string text)
        {
            box.RaiseEvent(new TextInputEventArgs { RoutedEvent = TextInputEvent, Text = text });
            if (_validationChoices is { } pending) await pending;
            await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
        }
        static void KeyPress(TextBox box, Key key) => box.RaiseEvent(new KeyEventArgs { RoutedEvent = KeyDownEvent, Key = key });

        _grid.Select(target);
        var revision = Document.Snapshot.Revision;
        await Type(editor, "ap");
        check(_validationMatchPopup.IsOpen && _validationMatches.ItemCount == 2 && editor.Text == "ap" &&
            editor.IsFocused && Document.Snapshot.Revision == revision, "Typing filters validation choices by prefix without changing the cell");
        KeyPress(editor, Key.Down); KeyPress(editor, Key.Enter);
        check(_grid.Current == new CellPosition(8, 3) && Document.Snapshot.GetSheet(sheet).GetCell(7, 3)?.Value == source[1],
            "Arrows and Enter commit the selected candidate and navigate normally");
        await History(false);
        check(Document.Snapshot.GetSheet(sheet).GetCell(7, 3) is null, "A completed validation entry is a single undo operation");

        _grid.Select(target);
        await Type(editor, "北");
        check(editor.Text == "北京" && editor.SelectedText == "京" && Document.Snapshot.GetSheet(sheet).GetCell(7, 3) is null,
            "A unique prefix completes only the editable draft and selects its suffix");
        KeyPress(editor, Key.Escape);
        check(!_validationMatchPopup.IsOpen && editor.Text == "北" && _grid.IsEditing, "Escape dismisses the match and restores exactly what was typed");
        await Type(editor, "海");
        check(!_validationMatchPopup.IsOpen && editor.Text == "北海" && !await _grid.CommitAsync(), "Unmatched input remains subject to the original stop validation");
        _grid.Cancel();

        _grid.Select(target); await Type(editor, "123");
        KeyPress(editor, Key.Tab);
        check(Document.Snapshot.GetSheet(sheet).GetCell(7, 3)?.Value == source[3] && _grid.Current == new CellPosition(7, 4),
            "Tab keeps a numeric-looking text candidate typed as text and moves right");
        await History(false);
        _grid.Select(target); _formula.Focus(); _formula.SelectAll();
        await Type(_formula, "1235");
        KeyPress(_formula, Key.Enter);
        check(Document.Snapshot.GetSheet(sheet).GetCell(7, 3)?.Value == source[4], "Formula-bar completion retains a range candidate's numeric type");
        await History(false);

        _grid.Select(target); await Type(editor, "a");
        var presenter = editor.GetVisualDescendants().OfType<TextPresenter>().Single();
        presenter.PreeditText = "zhong";
        check(!_validationMatchPopup.IsOpen && !await _grid.CommitAsync(), "An active IME preedit hides validation choices and blocks commit");
        presenter.PreeditText = null; _grid.Cancel();
        _grid.Select(target); await Type(editor, "=SU");
        check(!_validationMatchPopup.IsOpen && editor.Text == "=SU", "Formula drafts bypass validation-list completion");
        _grid.Cancel();

        _grid.Select(target); await Type(editor, "ap");
        var clicked = (ListBoxItem)_validationMatches.ContainerFromIndex(1)!;
        var root = TopLevel.GetTopLevel(clicked)!;
        using (var pointer = new Pointer(178, PointerType.Mouse, true))
        {
            var point = clicked.TranslatePoint(new(5, 5), root)!.Value;
            clicked.RaiseEvent(new PointerPressedEventArgs(clicked, pointer, root, point, 1,
                new PointerPointProperties(RawInputModifiers.LeftMouseButton, PointerUpdateKind.LeftButtonPressed), KeyModifiers.None, 1));
        }
        check(!_grid.IsEditing && !_validationMatchPopup.IsOpen && Document.Snapshot.GetSheet(sheet).GetCell(7, 3)?.Value == source[1],
            "Clicking a suggestion commits one typed choice without validating the incomplete prefix");
        await History(false);
        await ExecuteAsync(new SetCellsCommand([new(new(sheet, 10, 7), CellContent.FromLiteral(CellValue.FromText("北海")))]));
        await CalculatePendingAsync();
        _grid.Select(target); await Type(editor, "北");
        check(editor.Text == "北海" && editor.SelectedText == "海", "Range-backed suggestions reflect edits to their source");
        KeyPress(editor, Key.Back);
        check(editor.Text == "北" && editor.SelectionStart == editor.SelectionEnd, "Deleting an inline suffix does not immediately insert it again");
        editor.SelectAll(); await Type(editor, "invalid");
        _validationValues.Focus();
        _validationValues.IsDropDownOpen = true;
        await ValidationChoicesAsync();
        await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
        _validationValues.SelectedIndex = 0; await _operation;
        check(!_grid.IsEditing && Document.Snapshot.GetSheet(sheet).GetCell(7, 3)?.Value == source[0],
            "The full dropdown can replace an unmatched draft without first committing the invalid text");
        await History(false);
        _grid.Cancel();
    }
}
