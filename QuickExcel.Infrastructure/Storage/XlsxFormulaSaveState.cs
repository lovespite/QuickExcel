using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.Formulas;

namespace QuickExcel.Storage;

/// <summary>Computes the formula preservation state of newly written OOXML from the model being serialized.</summary>
internal static class XlsxFormulaSaveState
{
    internal static IReadOnlyList<PreservedFormula> ForWrite(WorkbookSnapshot snapshot,
        IReadOnlyList<WorkbookPartBinding> bindings, CancellationToken cancellation)
    {
        var preserved = new List<PreservedFormula>();
        CheckDeclarations(snapshot, bindings, "xl/workbook.xml", preserved, writing: true);
        long inspectedOpaqueArrayCells = 0;
        for (var i = 0; i < snapshot.Sheets.Length; i++)
        {
            var sheet = snapshot.Sheets[i];
            var part = bindings[i].Part;
            var owned = new HashSet<CellPosition>();
            foreach (var (position, cell) in sheet.Cells.EnumerateSpecialCells())
            {
                cancellation.ThrowIfCancellationRequested();
                if (cell.Content.Kind != CellContentKind.Formula) continue;
                var formula = cell.Content.FormulaText;
                FormulaNode? parsed = null;
                try { parsed = FormulaSyntax.Parse(formula); }
                catch (Exception ex) when (ex is FormatException or OverflowException) { }

                var supportedFunctions = true;
                if (parsed is not null)
                {
                    foreach (var node in FormulaSyntax.Walk(parsed))
                    {
                        if (node is not FunctionNode function) continue;
                        if (!StandardFunctions.Signatures.ContainsKey(function.Name)) supportedFunctions = false;
                        else if (!StandardFunctions.AcceptsArguments(function.Name, function.Arguments.Count))
                            throw InvalidArity(sheet.Name + "!" + TypedWorkbookXml.Reference(position));
                    }
                }
                if (cell.Content.DynamicArray && PreserveArray(sheet, position, cell, part, parsed is not null && supportedFunctions,
                        owned, preserved, ref inspectedOpaqueArrayCells, cancellation)) continue;
                if (parsed is null)
                {
                    var source = XlsxStructuredFormula.Read(XlsxStructuredFormula.Write(formula)).TrimStart('=');
                    preserved.Add(new(SyntaxKind(source), part, sheet.Name, TypedWorkbookXml.Reference(position), null, source));
                    continue;
                }
                try { BindCell(parsed, snapshot, sheet.Id, position, cell.Content.DynamicArray, cell.Content.DynamicArray); }
                catch (Exception ex) when (ex is FormatException or OverflowException)
                {
                    preserved.Add(BindingFailure(part, sheet.Name, position, SavedCellSource(formula)));
                }
            }
        }
        return preserved;
    }

    internal static PreservedFormulaKind SyntaxKind(string source) =>
        System.Text.RegularExpressions.Regex.IsMatch(source, @"(?:'[^']*\[[^\]]+\][^']*'|\[[^\]]+\][^!]+)!")
            ? PreservedFormulaKind.ExternalReference : source.Contains('[') ? PreservedFormulaKind.StructuredReference : PreservedFormulaKind.UnsupportedSyntax;

    internal static PreservedFormula BindingFailure(string part, string sheet, CellPosition position, string formula) =>
        new(formula.Contains('[') ? PreservedFormulaKind.StructuredReference : PreservedFormulaKind.UnsupportedSyntax,
            part, sheet, TypedWorkbookXml.Reference(position), null, formula);

    // Binding diagnostics use the imported cell spelling, including the cell reader's
    // second pass for bracketed references and its normalization of OOXML function names.
    private static string SavedCellSource(string formula)
    {
        var imported = XlsxStructuredFormula.Read(XlsxStructuredFormula.Write(formula));
        return ExcelFormulaNames.Decode(XlsxStructuredFormula.Read(imported));
    }

    internal static void BindCell(FormulaNode expression, WorkbookSnapshot snapshot, SheetId sheet, CellPosition position,
        bool arrayContext, bool nativeArray)
    {
        var bound = FormulaBinding.Bind(expression, snapshot, sheet, position, arrayContext);
        if (!nativeArray && bound is ReferenceNode { SourceExpression: FunctionNode { Name: "OFFSET" or "INDIRECT" } } reference &&
            ConditionalRanges.Shape(reference) != (1, 1))
            throw new FormatException("旧 OFFSET/INDIRECT 多格结果缺少动态数组标记，隐式交叉语义尚未建模；保留原公式和缓存。");
    }

    internal static void CheckDeclarations(WorkbookSnapshot snapshot, IReadOnlyList<WorkbookPartBinding> bindings,
        string workbookPart, List<PreservedFormula> preserved, bool writing)
    {
        foreach (var name in snapshot.DefinedNames)
        {
            if (writing && name.Name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("名称使用了 Excel 保留的内置名称前缀：" + name.Name);
            if (writing && FormulaSyntax.Walk(FormulaSyntax.Parse(name.Formula)).OfType<FunctionNode>()
                    .Any(f => StandardFunctions.Signatures.ContainsKey(f.Name) && !StandardFunctions.AcceptsArguments(f.Name, f.Arguments.Count)))
                throw InvalidArity("名称 " + name.Name);
            try { _ = FormulaBinding.Bind(new FunctionNode("SUM", [new NameNode(name.Name)]), snapshot, name.Scope ?? snapshot.Sheets[0].Id); }
            catch (Exception ex) when (ex is FormatException or OverflowException)
            {
                var source = writing ? ExcelFormulaNames.Decode(XlsxStructuredFormula.Read(XlsxStructuredFormula.Write(name.Formula))) : name.Formula;
                preserved.Add(new(PreservedFormulaKind.DefinedName, workbookPart, name.Scope is { } scope ? snapshot.GetSheet(scope).Name : "(工作簿)", name.Name, null, source));
            }
        }
        for (var i = 0; i < snapshot.Sheets.Length; i++)
        {
            var sheet = snapshot.Sheets[i];
            foreach (var table in sheet.Data.Tables)
            foreach (var (column, index) in table.Columns.Select((c, index) => (c, index)))
            foreach (var (formula, row) in new[] { (column.CalculatedFormula, table.Range.Top + (table.HeaderRow ? 1 : 0)), (column.TotalsFormula, table.Range.Bottom) })
            {
                if (formula is null) continue;
                var savedFormula = writing ? XlsxStructuredFormula.Read(XlsxStructuredFormula.Write(formula)) : formula;
                var parsed = false;
                try
                {
                    var expression = FormulaSyntax.Parse(savedFormula);
                    parsed = true;
                    _ = FormulaBinding.Bind(expression, snapshot, sheet.Id, new(row, table.Range.Left + index));
                }
                catch (Exception ex) when (ex is FormatException or OverflowException)
                {
                    // The table reader reports malformed syntax in the table part, in
                    // addition to its workbook binding diagnostic in the worksheet.
                    if (writing && !parsed)
                        preserved.Add(new(PreservedFormulaKind.StructuredReference, $"xl/tables/table{table.Id}.xml",
                            sheet.Name, table.Range.ToString(), table.Range.ToString(), savedFormula));
                    preserved.Add(new(PreservedFormulaKind.StructuredReference, bindings[i].Part, sheet.Name, table.Range.ToString(), table.Range.ToString(), savedFormula));
                }
            }
        }
    }

    private static InvalidOperationException InvalidArity(string location) =>
        new(MessageText.Format($"{location} 的函数参数个数不在受支持范围内。请修正公式，或使用明确的值/可移植公式导出。"));

    // A blank literal has no value element on disk. A formula with an explicitly cached
    // blank does have one. Array cache completeness depends on this distinction.
    private static bool PreserveArray(WorksheetSnapshot sheet, CellPosition anchor, CellSnapshot cell, string part,
        bool supported, HashSet<CellPosition> owned, List<PreservedFormula> preserved, ref long inspectedOpaqueArrayCells,
        CancellationToken cancellation)
    {
        var array = cell.Calculation?.Array;
        var range = new CellRectangle(anchor.Row, anchor.Column, anchor.Row + (array?.Rows ?? 1) - 1, anchor.Column + (array?.Columns ?? 1) - 1);
        WorkbookLimits.ValidatePosition(range.Bottom, range.Right);
        if (supported && range.Count + owned.Count > WorkbookLimits.MaxCells)
            throw new InvalidDataException("动态数组缓存超过元素预算。");
        var complete = true;
        for (var row = range.Top; row <= range.Bottom && (supported || complete); row++)
        for (var column = range.Left; column <= range.Right; column++)
        {
            cancellation.ThrowIfCancellationRequested();
            var position = new CellPosition(row, column);
            var member = sheet.GetCell(row, column);
            if (supported)
            {
                if (!owned.Add(position)) throw new InvalidDataException("动态数组缓存区域重叠。");
                if (position != anchor && member?.Content.Kind == CellContentKind.Formula)
                    throw new InvalidDataException("动态数组子格含独立公式。");
            }
            var hasValue = member is not null && (member.Content.Kind == CellContentKind.Formula
                ? member.Calculation?.Value is not null : member.Value.Kind != CellValueKind.Blank);
            if (!hasValue || supported && member!.Content.RichText is not null) complete = false;
            if (!supported && (++inspectedOpaqueArrayCells > WorkbookLimits.MaxCells || !complete)) { complete = false; break; }
        }
        if (supported && complete) return false;
        var address = TypedWorkbookXml.Reference(anchor);
        var source = supported ? SavedCellSource(cell.Content.FormulaText) : XlsxStructuredFormula.Write(cell.Content.FormulaText)[1..];
        var savedRange = !supported && range.Count == 1 ? address : range.ToString();
        preserved.Add(new(PreservedFormulaKind.DynamicArray, part, sheet.Name, address, savedRange, source, complete));
        return true;
    }
}
