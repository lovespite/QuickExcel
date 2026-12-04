using Avalonia;
using Avalonia.Controls;
using Avalonia.Controls.Presenters;
using Avalonia.Input;
using Avalonia.Media;
using Avalonia.Threading;
using Avalonia.VisualTree;
using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.Grid.Avalonia;
using QuickExcel.Presentation;
using SkiaSharp;

namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private async Task RunFormulaReferenceChecksAsync(Action<bool, string> check, Func<string, Task<string>> capture)
    {
        // These gestures are routed below, not injected through the OS pointer.
        // Keep a stationary real mouse from setting CellEditor.IsPointerOver and intercepting them.
        var hitTestVisible = _grid.IsHitTestVisible;
        _grid.IsHitTestVisible = false;
        try
        {
            await RunFormulaReferenceGesturesAsync(check);
            await CheckStoredFormulaHighlightsAsync(check, capture);
        }
        finally { _grid.IsHitTestVisible = hitTestVisible; }
    }

    private async Task RunFormulaReferenceGesturesAsync(Action<bool, string> check)
    {
        var canvas = (Canvas)((global::Avalonia.Controls.Grid)_grid.Content!).Children[0];
        using var pointer = new Pointer(126, PointerType.Mouse, true);
        ulong timestamp = 0;
        Point PointFor(CellPosition cell)
        {
            var bounds = _grid.GetCellBounds(new(cell.Row < 0 ? 5 : cell.Row, cell.Column < 0 ? 3 : cell.Column))!.Value;
            return canvas.TranslatePoint(new(cell.Column < 0 ? _grid.CellViewportBounds.Left - 10 : bounds.Center.X,
                cell.Row < 0 ? _grid.CellViewportBounds.Top - 10 : bounds.Center.Y), this)!.Value;
        }
        void Move(CellPosition cell)
        {
            canvas.RaiseEvent(new PointerEventArgs(InputElement.PointerMovedEvent, canvas, pointer, this, PointFor(cell), ++timestamp,
                new PointerPointProperties(RawInputModifiers.LeftMouseButton, PointerUpdateKind.Other), KeyModifiers.None));
        }
        void Down(CellPosition cell)
        {
            canvas.RaiseEvent(new PointerPressedEventArgs(canvas, pointer, this, PointFor(cell), ++timestamp,
                new PointerPointProperties(RawInputModifiers.LeftMouseButton, PointerUpdateKind.LeftButtonPressed), KeyModifiers.None, 1));
        }
        void Up(CellPosition cell) => canvas.RaiseEvent(new PointerReleasedEventArgs(canvas, pointer, this, PointFor(cell), ++timestamp,
            new PointerPointProperties(RawInputModifiers.None, PointerUpdateKind.LeftButtonReleased), KeyModifiers.None, MouseButton.Left));
        InputElement Focused() => (InputElement)FocusManager!.GetFocusedElement()!;
        void TypeText(string text) => Focused().RaiseEvent(new TextInputEventArgs { RoutedEvent = TextInputEvent, Text = text });

        _grid.ScrollTo(0, 0);
        Down(new(-1, 0)); Up(new(-1, 0));
        check(FormulaEditing.Address(SelectedRange()) == "A:A", "Column header selection retains its axis for names and print areas");
        Down(new(5, -1)); Up(new(5, -1));
        check(FormulaEditing.Address(SelectedRange()) == "6:6", "Row header selection retains its axis for names and print areas");
        _grid.Select(new(4, 3));
        _formula.Focus(); _formula.Text = "=SUM()";
        _formula.CaretIndex = _formula.SelectionStart = _formula.SelectionEnd = 5;
        await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
        var before = Document.Snapshot;
        Down(new(-1, 0)); Move(new(-1, 2)); Up(new(-1, 2));
        check(_formula.Text == "=SUM(A:C)" && _formula.IsKeyboardFocusWithin, $"Column header drag inserts a whole-column reference ({_formula.Text})");
        Down(new(7, -1)); Move(new(5, -1)); Up(new(5, -1));
        check(_formula.Text == "=SUM(6:8)" && ReferenceEquals(before, Document.Snapshot), "Reverse row header drag replaces the draft reference");
        Down(new(5, 0));
        check(_formula.Text == "=SUM(A6)" && _formulaGesture is not null && _grid.Current == new CellPosition(4, 3),
            "Formula-bar pointer press retains its draft after grid focus changes");
        Move(new(7, 1));
        Up(new(7, 1));
        check(_formula.Text == "=SUM(A6:B8)" && _formula.IsKeyboardFocusWithin && _formulaGesture is null && !_grid.IsSelectionDragging,
            "Formula-bar pointer drag replaces one reference and restores text focus on release");
        check(ReferenceEquals(before, Document.Snapshot), "Formula reference picking never commits an unfinished draft");
        TypeText(",");
        check(_formula.Text == "=SUM(A6:B8,)", "Typing after a drag inserts at the reference end and preserves the closing parenthesis");
        Down(new(5, 2)); Move(new(6, 3));
        check(_grid.HighlightedReferences.SequenceEqual([new GridRange(5, 0, 7, 1), new(5, 2, 6, 3)]),
            "Dragging the next reference updates its outline while preserving the first argument's outline");
        Up(new(6, 3));
        Down(new(5, 2)); Up(new(5, 2));
        TypeText("+1");
        check(_formula.Text == "=SUM(A6:B8,C6+1)" && _grid.Current == new CellPosition(4, 3),
            "Typing after a single-cell pick preserves the address in the next argument");
        check(await CommitFormulaAsync() && Document.GetCellInput(0, 4, 3) == "=SUM(A6:B8,C6+1)",
            "Pointer-picked formula commits only to its original cell");
        check(_grid.HighlightedReferences.Count == 0, "Committing the formula clears its outlines");
        await History(false);
        check(Document.GetCellInput(0, 4, 3) == "", "All pointer-picked references commit as one undo entry");

        _grid.Select(new(4, 4)); _grid.BeginEdit();
        _grid.CellEditor.Text = "=SUM()";
        _grid.CellEditor.CaretIndex = _grid.CellEditor.SelectionStart = _grid.CellEditor.SelectionEnd = 5;
        await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
        before = Document.Snapshot;
        Down(new(5, -1)); Up(new(5, -1));
        check(_grid.CellEditor.Text == "=SUM(6:6)" && _grid.IsEditing, "In-cell row header click retains the original draft");
        Down(new(5, 0));
        Move(new(7, 1)); Up(new(7, 1));
        check(_grid.CellEditor.Text == "=SUM(A6:B8)" && _grid.IsEditing && _grid.CellEditor.IsKeyboardFocusWithin &&
            _grid.Current == new CellPosition(4, 4) && ReferenceEquals(before, Document.Snapshot),
            $"In-cell pointer drag preserves the editor, original owner and uncommitted draft (text={_grid.CellEditor.Text}, editing={_grid.IsEditing}, focus={_grid.CellEditor.IsKeyboardFocusWithin}, current={_grid.Current}, sameSnapshot={ReferenceEquals(before, Document.Snapshot)}, pointerOver={_grid.CellEditor.IsPointerOver})");
        Focused().RaiseEvent(new KeyEventArgs { RoutedEvent = KeyDownEvent, Key = Key.F4 });
        TypeText(",1");
        check(_grid.CellEditor.Text == "=SUM($A$6:$B$8,1)", "F4 and typing preserve the picked range in the cell editor");
        _grid.Cancel();
        check(ReferenceEquals(before, Document.Snapshot), "Cancelling a pointer-picked formula leaves the workbook unchanged");

        _grid.Select(new(4, 3)); _formula.Focus(); _formula.Text = "plain text";
        await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);
        Down(new(5, 0)); Up(new(5, 0));
        check(_grid.Current == new CellPosition(5, 0) && Document.GetCellInput(0, 4, 3) == "plain text" && _formulaGesture is null,
            "Ordinary text still commits and navigates on a grid click");
        await History(false);
    }

    private async Task CheckStoredFormulaHighlightsAsync(Action<bool, string> check, Func<string, Task<string>> capture)
    {
        const string stored = "=SUM(B5:C6,D7,A8,D7)+LEN(\"G9\")";
        var owner = new CellPosition(4, 4);
        GridRange[] expected = [new(4, 1, 5, 2), new(6, 3, 6, 3), new(7, 0, 7, 0)];
        // Make the whole draft visible in the native in-cell editor, including its quoted address.
        await ExecuteAsync(new SetAxisMetadataCommand(Document.Snapshot.ActiveSheetId, SheetAxis.Column, owner.Column, 1, 40));
        _workspace.Editor.SetCell(0, owner.Row, owner.Column, stored); Synchronize(); _grid.Select(owner);
        var revision = Document.Snapshot.Revision;
        check(_grid.CellEditor.IsKeyboardFocusWithin && !_grid.IsEditing && _grid.HighlightedReferences.Count == 0,
            "Selecting a stored formula leaves reference marks off until editing starts");
        using var baseline = SKBitmap.Decode(await capture("formula-references-before-focus"));
        _formula.Focus();
        check(!_formulaDirty && _grid.HighlightedReferences.SequenceEqual(expected), "Formula-bar focus shows three distinct references and skips the quoted address");
        _formula.SelectionStart = _formula.SelectionEnd = _formula.CaretIndex = stored.IndexOf("G9", StringComparison.Ordinal) + 1;
        check(_grid.HighlightedReferences.SequenceEqual(expected), "Moving the formula caret into quoted text keeps all reference marks");
        _formula.SelectionStart = _formula.SelectionEnd = _formula.CaretIndex = stored.Length;
        using var marked = SKBitmap.Decode(await capture("formula-reference-bar-colors"));
        for (var i = 0; i < expected.Length; i++)
        {
            var range = expected[i];
            var local = _grid.GetCellBounds(new(range.Top, range.Left))!.Value;
            var cell = new Rect(_grid.TranslatePoint(local.TopLeft, this)!.Value, local.Size);
            var color = FormulaReferenceColors.At(i);
            var borderPixels = new Rect(cell.Left + 4, cell.Top, cell.Width - 8, 5);
            check(FormulaBorderCoverage(marked, baseline, borderPixels, color) > .95,
                $"Reference {range} has a solid border in color {i + 1}");
            var center = cell.Center;
            var previous = baseline.GetPixel((int)center.X, (int)center.Y);
            byte Tint(byte background, byte accent) => (byte)((background * 231 + accent * 24 + 127) / 255);
            var tint = Color.FromRgb(Tint(previous.Red, color.R), Tint(previous.Green, color.G), Tint(previous.Blue, color.B));
            check(FormulaInkCount(marked, new Rect((int)center.X, (int)center.Y, 1, 1), tint, 2) == 1,
                $"Reference {range} has a light interior tint matching its border");
        }
        CheckFormulaTextColors(_formula, marked, check, "Formula bar");
        _grid.CellEditor.Focus();
        check(_grid.HighlightedReferences.Count == 0, "Leaving the formula bar clears the unmodified formula's outlines");
        check(_grid.BeginEdit() && _grid.HighlightedReferences.SequenceEqual(expected), "Beginning in-cell editing with existing keyboard focus shows every reference");
        _grid.CellEditor.SelectionStart = _grid.CellEditor.SelectionEnd = _grid.CellEditor.CaretIndex = stored.Length;
        using var inCell = SKBitmap.Decode(await capture("formula-reference-colors"));
        CheckFormulaTextColors(_grid.CellEditor, inCell, check, "In-cell editor");
        CheckFormulaTextColors(_formula, inCell, check, "Matching formula bar during in-cell editing");
        var editorPresenter = _grid.CellEditor.GetVisualDescendants().OfType<TextPresenter>().Single();
        editorPresenter.PreeditText = "zhong";
        check(_grid.IsComposing && _grid.HighlightedReferences.Count == 0 && _grid.CellEditor.Text == stored,
            "Composition suppresses reference marks while preserving the formula draft");
        editorPresenter.PreeditText = null;
        check(!_grid.IsComposing && _grid.HighlightedReferences.SequenceEqual(expected) &&
            _grid.HighlightedReferenceMarks.Select(mark => mark.ColorIndex).SequenceEqual([0, 1, 2]) && _grid.CellEditor.Text == stored,
            "Ending composition restores three original reference colors and the same draft");
        _grid.CellEditor.Text = "plain text";
        check(_grid.HighlightedReferences.Count == 0, "Replacing a formula with text clears its outlines while editing");
        _grid.CellEditor.Text = "=SUM(F7,";
        check(_grid.HighlightedReferences.SequenceEqual([new GridRange(6, 5, 6, 5)]), "Editing an incomplete formula immediately replaces stale reference marks");
        _grid.Cancel();
        check(_grid.HighlightedReferences.Count == 0 && Document.Snapshot.Revision == revision && Document.GetCellInput(0, owner.Row, owner.Column) == stored,
            "Cancelling in-cell editing clears draft outlines and preserves the stored formula and revision");
        await CheckFormulaBarDragAfterCellChangeAsync(owner, stored, check);
        await History(false);
        await History(false);
    }

    private async Task CheckFormulaBarDragAfterCellChangeAsync(CellPosition owner, string stored, Action<bool, string> check)
    {
        _formula.Focus();
        _formula.CaretIndex = stored.Length;
        _grid.Select(new(owner.Row, owner.Column + 1));
        check(_formula.Text == "", "Formula bar passes through an empty cell before reloading the formula");
        _grid.Select(owner);
        await Dispatcher.UIThread.InvokeAsync(() => { }, DispatcherPriority.Background);

        var presenter = _formula.GetVisualDescendants().OfType<TextPresenter>().Single();
        var end = presenter.TextLayout.HitTestTextPosition(stored.Length);
        var from = presenter.TranslatePoint(new Point(end.X + 24, end.Center.Y), this)!.Value;
        var index = stored.Length - 2;
        var character = presenter.TextLayout.HitTestTextPosition(index);
        var to = presenter.TranslatePoint(new Point(character.X, character.Center.Y), this)!.Value;
        var source = (InputElement)this.InputHitTest(from)!;
        using var pointer = new Pointer(127, PointerType.Mouse, true);
        pointer.Capture(source);
        // Routed events bypass the platform mouse device's focus handoff.
        _formula.Focus(NavigationMethod.Pointer);
        source.RaiseEvent(new PointerPressedEventArgs(source, pointer, this, from, 1,
            new PointerPointProperties(RawInputModifiers.LeftMouseButton, PointerUpdateKind.LeftButtonPressed), KeyModifiers.None, 1));
        check(_formula.IsKeyboardFocusWithin && presenter.CaretIndex == stored.Length && _formula.CaretIndex == stored.Length,
            $"Pressing the blank area after the formula places both carets at the end (source={source.GetType().Name}, focus={_formula.IsKeyboardFocusWithin}, display={presenter.CaretIndex}, edit={_formula.CaretIndex}, end={stored.Length})");
        var captured = (InputElement)pointer.Captured!;
        captured.RaiseEvent(new PointerEventArgs(InputElement.PointerMovedEvent, captured, pointer, this, to, 2,
            new PointerPointProperties(RawInputModifiers.LeftMouseButton, PointerUpdateKind.Other), KeyModifiers.None));
        captured.RaiseEvent(new PointerReleasedEventArgs(captured, pointer, this, to, 3,
            new PointerPointProperties(RawInputModifiers.None, PointerUpdateKind.LeftButtonReleased), KeyModifiers.None, MouseButton.Left));
        check(presenter.SelectionStart == stored.Length && presenter.SelectionEnd == index && _formula.SelectedText == stored[index..],
            "Dragging left highlights the same two trailing characters selected for editing");
        _formula.RaiseEvent(new TextInputEventArgs { RoutedEvent = TextInputEvent, Text = "1" });
        check(_formula.Text == stored[..index] + "1", "Typing replaces the highlighted formula suffix");
        _formula.RaiseEvent(new KeyEventArgs { RoutedEvent = KeyDownEvent, Key = Key.Escape });
    }

    private void CheckFormulaTextColors(TextBox editor, SKBitmap pixels, Action<bool, string> check, string source)
    {
        var presenter = editor.GetVisualDescendants().OfType<TextPresenter>().Single();
        var origin = presenter.TranslatePoint(default, this)!.Value;
        var interior = new Rect(editor.TranslatePoint(default, this)!.Value, editor.Bounds.Size).Deflate(2);
        var formula = editor.Text!;
        void Token(string text, int start, Color color)
        {
            var index = formula.IndexOf(text, start, StringComparison.Ordinal);
            var left = presenter.TextLayout.HitTestTextPosition(index).X;
            var right = presenter.TextLayout.HitTestTextPosition(index + text.Length).X;
            var area = new Rect(origin.X + left, interior.Top, right - left, interior.Height).Intersect(interior);
            check(FormulaInkCount(pixels, area, color, 32) >= 2, $"{source} renders {text} at character {index} in {color}");
        }
        var red = FormulaReferenceColors.At(1);
        Token("B5:C6", 0, FormulaReferenceColors.At(0));
        Token("D7", 0, red);
        Token("A8", 0, FormulaReferenceColors.At(2));
        Token("D7", formula.IndexOf("A8", StringComparison.Ordinal) + 2, red);
        var foreground = ((ISolidColorBrush)presenter.Foreground!).Color;
        Token("+", 0, foreground);
        Token("\"G9\"", 0, foreground);
    }

    // A thin antialiased border covers a fraction of each pixel. Count columns containing
    // the expected accent blended over the original image to distinguish a continuous line from dashes.
    private static double FormulaBorderCoverage(SKBitmap image, SKBitmap baseline, Rect edge, Color color)
    {
        var first = (int)Math.Ceiling(edge.Left);
        var end = (int)Math.Floor(edge.Right);
        var columns = 0;
        for (var x = first; x < end; x++)
        for (var y = (int)Math.Floor(edge.Top); y <= (int)Math.Ceiling(edge.Bottom); y++)
        {
            var bg = baseline.GetPixel(x, y);
            var ink = image.GetPixel(x, y);
            var dr = color.R - bg.Red; var dg = color.G - bg.Green; var db = color.B - bg.Blue;
            var distance = dr * dr + dg * dg + db * db;
            if (distance == 0) continue;
            var coverage = ((ink.Red - bg.Red) * dr + (ink.Green - bg.Green) * dg + (ink.Blue - bg.Blue) * db) / (double)distance;
            if (coverage is < .55 or > 1.05 || Math.Abs(ink.Red - bg.Red - coverage * dr) > 8 ||
                Math.Abs(ink.Green - bg.Green - coverage * dg) > 8 || Math.Abs(ink.Blue - bg.Blue - coverage * db) > 8) continue;
            columns++;
            break;
        }
        return columns / (double)(end - first);
    }

    private static int FormulaInkCount(SKBitmap bitmap, Rect area, Color color, int tolerance)
    {
        var count = 0;
        for (var y = Math.Max(0, (int)Math.Ceiling(area.Top)); y < Math.Min(bitmap.Height, (int)Math.Ceiling(area.Bottom)); y++)
        for (var x = Math.Max(0, (int)Math.Ceiling(area.Left)); x < Math.Min(bitmap.Width, (int)Math.Ceiling(area.Right)); x++)
        {
            var pixel = bitmap.GetPixel(x, y);
            if (Math.Abs(pixel.Red - color.R) <= tolerance && Math.Abs(pixel.Green - color.G) <= tolerance &&
                Math.Abs(pixel.Blue - color.B) <= tolerance) count++;
        }
        return count;
    }
}
