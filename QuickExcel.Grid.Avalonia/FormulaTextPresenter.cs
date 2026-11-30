using Avalonia;
using Avalonia.Controls.Presenters;
using Avalonia.Media;
using Avalonia.Media.Immutable;
using Avalonia.Media.TextFormatting;
using Avalonia.Utilities;
using QuickExcel.Presentation;

namespace QuickExcel.Grid.Avalonia;

public sealed class FormulaTextPresenter : TextPresenter
{
    private IReadOnlyList<FormulaReferenceSpan> _spans = [];
    private string? _markedText;

    protected override void OnPropertyChanged(AvaloniaPropertyChangedEventArgs change)
    {
        base.OnPropertyChanged(change);
        if (change.Property == TextProperty)
        {
            // The TextBox can send positions before its replacement text reaches this presenter.
            // Reapply the bound positions against the new text length.
            CoerceValue(CaretIndexProperty);
            CoerceValue(SelectionStartProperty);
            CoerceValue(SelectionEndProperty);
        }
    }

    internal void SetReferences(string? text, IReadOnlyList<FormulaReferenceSpan> spans)
    {
        _markedText = text;
        _spans = spans;
        InvalidateTextLayout();
    }

    protected override TextLayout CreateTextLayout()
    {
        var native = base.CreateTextLayout();
        if (_spans.Count == 0 || Text != _markedText || !string.IsNullOrEmpty(PreeditText)) return native;

        // The native presenter supplies the exact constraints used for wrapping, scrolling and caret placement.
        using (native)
        {
            var typeface = new Typeface(FontFamily, FontStyle, FontWeight, FontStretch);
            var overrides = new List<ValueSpan<TextRunProperties>>(_spans.Count + 2);
            var selectionStart = Math.Min(SelectionStart, SelectionEnd);
            var selectionEnd = Math.Max(SelectionStart, SelectionEnd);
            var selectedBrush = ShowSelectionHighlight && selectionStart != selectionEnd ? SelectionForegroundBrush : null;
            void Add(int start, int end, IBrush brush)
            {
                if (end > start)
                    overrides.Add(new(start, end - start, new GenericTextRunProperties(typeface, FontSize, foregroundBrush: brush, fontFeatures: FontFeatures)));
            }
            foreach (var span in _spans)
            {
                var end = span.Start + span.Length;
                var brush = new ImmutableSolidColorBrush(FormulaReferenceColors.At(span.ColorIndex));
                if (selectedBrush is null || span.Start >= selectionEnd || end <= selectionStart)
                    Add(span.Start, end, brush);
                else
                {
                    Add(span.Start, selectionStart, brush);
                    Add(selectionEnd, end, brush);
                }
            }
            if (selectedBrush is not null)
            {
                Add(selectionStart, selectionEnd, selectedBrush);
                overrides.Sort((left, right) => left.Start.CompareTo(right.Start));
            }
            return new TextLayout(Text, typeface, FontSize, Foreground, TextAlignment, TextWrapping,
                flowDirection: FlowDirection, maxWidth: native.MaxWidth, maxHeight: native.MaxHeight,
                lineHeight: LineHeight, letterSpacing: LetterSpacing, fontFeatures: FontFeatures, textStyleOverrides: overrides);
        }
    }
}
