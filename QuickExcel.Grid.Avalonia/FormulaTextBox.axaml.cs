using Avalonia.Controls.Primitives;
using QuickExcel.Presentation;

namespace QuickExcel.Grid.Avalonia;

public sealed partial class FormulaTextBox : CompositionTextBox
{
    private IReadOnlyList<FormulaReferenceSpan> _spans = [];
    private string? _markedText;
    public FormulaTextBox() => InitializeComponent();

    public void SetFormulaReferenceSpans(IReadOnlyList<FormulaReferenceSpan> spans)
    {
        var text = spans.Count == 0 ? null : Text;
        if (text == _markedText && _spans.SequenceEqual(spans)) return;
        _markedText = text;
        _spans = spans.ToArray();
        if (NativePresenter is FormulaTextPresenter presenter) presenter.SetReferences(text, _spans);
    }

    protected override void OnApplyTemplate(TemplateAppliedEventArgs e)
    {
        base.OnApplyTemplate(e);
        if (NativePresenter is FormulaTextPresenter presenter) presenter.SetReferences(_markedText, _spans);
    }
}
