using Avalonia;
using Avalonia.Automation;
using Avalonia.Controls;
using Avalonia.Controls.Primitives;
using Avalonia.Input;
using Avalonia.Interactivity;
using Avalonia.Media;
using Avalonia.Styling;
using Avalonia.VisualTree;
using QuickExcel.Domain;
using QuickExcel.Grid.Avalonia;

namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private readonly Popup _validationMatchPopup = new() { Placement = PlacementMode.BottomEdgeAlignedLeft };
    private readonly ListBox _validationMatches = new() { MinWidth = 150, MaxWidth = 400, MaxHeight = 200, Focusable = false };
    private CompositionTextBox? _matchEditor;
    private (CompositionTextBox Editor, ValidationValue Choice)? _validationLiteral;
    private string? _inlinePrefix;
    private int _matchRequest;
    private bool _settingValidationText;

    private void InstallValidationCompletion()
    {
        _validationMatches.Styles.Add(new Style(s => s.OfType<ListBoxItem>())
        {
            Setters = { new Setter(FocusableProperty, false), new Setter(PaddingProperty, new Thickness(8, 3)) }
        });
        AutomationProperties.SetName(_validationMatches, UiText.Get("选择列表值"));
        var keyboardHint = new TextBlock
        {
            Text = UiText.Get("↑↓ 选择 · Enter / Tab 确认"), FontSize = 11, Foreground = Brush.Parse("#536860"), Margin = new(8, 3)
        };
        _validationMatchPopup.Child = new Border
        {
            Background = Brushes.White, BorderBrush = Brush.Parse("#8FB9AF"), BorderThickness = new(1),
            CornerRadius = new(4), Padding = new(2), Child = new StackPanel { Children = { _validationMatches, keyboardHint } }
        };
        _validationMatchPopup.PlacementTarget = _grid;
        _book.Children.Insert(0, _validationMatchPopup);

        foreach (var editor in new[] { _grid.CellEditor, _formula })
        {
            string? beforeComposition = null;
            editor.PropertyChanged += (_, e) =>
            {
                if (e.Property != TextBox.TextProperty || _settingValidationText) return;
                if (_validationLiteral?.Editor == editor) _validationLiteral = null;
                if (editor.IsKeyboardFocusWithin) _ = UpdateValidationMatchesAsync(editor, inline: false);
            };
            // TextInput bubbles after the native editor has inserted the committed text and moved its caret.
            editor.AddHandler(TextInputEvent, (_, e) =>
            {
                if (!string.IsNullOrEmpty(e.Text)) _ = UpdateValidationMatchesAsync(editor, inline: true);
            }, RoutingStrategies.Bubble, handledEventsToo: true);
            editor.CompositionChanged += () =>
            {
                if (editor.IsComposing)
                {
                    beforeComposition ??= editor.Text ?? "";
                    CloseValidationMatches();
                }
                else if (beforeComposition is { } before)
                {
                    beforeComposition = null;
                    if (editor.IsKeyboardFocusWithin) _ = UpdateValidationMatchesAsync(editor, inline: editor.Text != before);
                }
            };
            editor.AddHandler(PointerPressedEvent, (_, _) =>
            { if (_matchEditor == editor) CloseValidationMatches(); }, RoutingStrategies.Tunnel);
            editor.LostFocus += (_, _) => { if (_matchEditor == editor) CloseValidationMatches(); };
        }
        _book.AddHandler(KeyDownEvent, ValidationMatchKeyDown, RoutingStrategies.Tunnel);
        _validationMatches.AddHandler(PointerPressedEvent, async (_, e) =>
        {
            if (_matchEditor is not { } editor || !CanSuggestValidation(editor) ||
                !e.GetCurrentPoint(_validationMatches).Properties.IsLeftButtonPressed || e.Source is not Visual source) return;
            var item = source as ListBoxItem ?? source.FindAncestorOfType<ListBoxItem>();
            if (item?.Content is not ValidationValue choice) return;
            e.Handled = true;
            SetValidationDraft(editor, choice);
            CloseValidationMatches();
            if (editor == _formula) await CommitFormulaAsync(); else await _grid.CommitAsync();
        }, RoutingStrategies.Tunnel);
        _grid.DraftEnded += () =>
        {
            if (_matchEditor == _grid.CellEditor) CloseValidationMatches();
            if (_validationLiteral?.Editor == _grid.CellEditor) _validationLiteral = null;
        };
        Deactivated += (_, _) => CloseValidationMatches();
        Closed += (_, _) => CloseValidationMatches();
    }

    private bool CanSuggestValidation(CompositionTextBox editor) =>
        _validationOwner is { } owner && owner.Session == Document.Session.SessionId && owner.Revision == Document.Snapshot.Revision &&
        !_synchronizing && !_workspace.IsBusy && !_execution.IsRunning &&
        _grid.SelectedDrawingObject is null && !_validationValues.IsDropDownOpen && !_grid.IsComposing && !_formula.IsComposing &&
        editor.IsKeyboardFocusWithin && !editor.IsReadOnly && (editor == _formula ? _formulaDirty : _grid.IsEditing);

    private async Task UpdateValidationMatchesAsync(CompositionTextBox editor, bool inline)
    {
        var prefix = editor.Text;
        if (!CanSuggestValidation(editor) || string.IsNullOrEmpty(prefix) || prefix.StartsWith('=') ||
            _grid.GetCellBounds(_grid.Current) is null)
        {
            if (_matchEditor == editor) CloseValidationMatches();
            return;
        }
        _matchEditor = editor;
        _inlinePrefix = null;
        var request = ++_matchRequest;
        try
        {
            var choices = await ValidationChoicesAsync();
            if (request != _matchRequest || !CanSuggestValidation(editor) || editor.Text != prefix ||
                _grid.GetCellBounds(_grid.Current) is not { } cell) return;
            var matches = choices.Where(c => c.Value.Kind is not (CellValueKind.Blank or CellValueKind.Error) &&
                    c.Label.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                .DistinctBy(c => c.Value).OrderByDescending(c => c.Label.Equals(prefix, StringComparison.OrdinalIgnoreCase))
                .Take(50).ToArray();
            if (matches.Length == 0) { CloseValidationMatches(); return; }
            _validationMatches.ItemsSource = matches;
            _validationMatches.SelectedIndex = 0;
            _validationMatches.ScrollIntoView(0);
            _validationMatchPopup.PlacementRect = cell;
            _validationMatches.MinWidth = Math.Clamp(cell.Width, 150, 400);
            _validationMatchPopup.IsOpen = true;
            if (inline && matches is [var only] && only.Label.Length > prefix.Length &&
                editor.SelectionStart == editor.SelectionEnd && editor.CaretIndex == prefix.Length)
            {
                _inlinePrefix = prefix;
                SetValidationDraft(editor, only, prefix.Length);
            }
        }
        catch (Exception ex)
        {
            if (request == _matchRequest) { CloseValidationMatches(); Error(ex); }
        }
    }

    private void ValidationMatchKeyDown(object? sender, KeyEventArgs e)
    {
        if (e.Handled || e.KeyModifiers != KeyModifiers.None || !_validationMatchPopup.IsOpen ||
            _matchEditor is not { } editor || !CanSuggestValidation(editor)) return;
        switch (e.Key)
        {
            case Key.Up:
            case Key.Down:
                var next = Math.Clamp(_validationMatches.SelectedIndex + (e.Key == Key.Up ? -1 : 1), 0, _validationMatches.ItemCount - 1);
                _validationMatches.SelectedIndex = next;
                _validationMatches.ScrollIntoView(next);
                e.Handled = true;
                break;
            case Key.Escape:
                if (_inlinePrefix is { } prefix && editor.SelectionStart != editor.SelectionEnd)
                {
                    editor.Text = prefix;
                    editor.CaretIndex = editor.SelectionStart = editor.SelectionEnd = prefix.Length;
                }
                CloseValidationMatches();
                e.Handled = true;
                break;
            case Key.Enter:
            case Key.Tab:
                if (_validationMatches.SelectedItem is ValidationValue choice) SetValidationDraft(editor, choice);
                CloseValidationMatches();
                // The editor's usual Enter/Tab handler commits and navigates once.
                if (editor == _formula && e.Key == Key.Tab)
                {
                    e.Handled = true;
                    _ = PerformAsync(async () => { if (await CommitFormulaAsync()) _grid.Select(_grid.Current); });
                }
                break;
            case Key.Left:
            case Key.Right:
            case Key.Home:
            case Key.End:
                CloseValidationMatches();
                break;
        }
    }

    private void SetValidationDraft(CompositionTextBox editor, ValidationValue choice, int? suffixStart = null)
    {
        _settingValidationText = true;
        try
        {
            editor.Text = choice.Label;
            editor.CaretIndex = choice.Label.Length;
            editor.SelectionStart = suffixStart ?? choice.Label.Length;
            editor.SelectionEnd = choice.Label.Length;
            _validationLiteral = (editor, choice);
        }
        finally { _settingValidationText = false; }
    }

    private void CloseValidationMatches()
    {
        if (_matchEditor is null) return;
        _matchRequest++;
        _validationMatchPopup.IsOpen = false;
        _validationMatches.ItemsSource = null;
        _matchEditor = null;
        _inlinePrefix = null;
    }
}
