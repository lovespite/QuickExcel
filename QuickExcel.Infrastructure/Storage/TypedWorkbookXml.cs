using QuickExcel.Core;
using System.Globalization;
using System.Collections.Immutable;
using System.Xml.Linq;
using QuickExcel.Domain;
using static QuickExcel.Storage.PackageIO;
using static QuickExcel.Storage.TypedStyles;
using static QuickExcel.Storage.XlsxPackage;

namespace QuickExcel.Storage;

internal sealed record TypedWorkbookRead(WorkbookSnapshot Snapshot, IReadOnlyList<WorkbookPartBinding> Bindings,
    IReadOnlyList<string> Issues, IReadOnlyList<CompatibilityDiagnostic> Diagnostics, bool HasWorkbookView, IReadOnlyList<PreservedFormula> PreservedFormulas,
    IReadOnlyList<PreservedCellAttachment> PreservedAttachments, bool IsStrict, XlsxOfficeMetadata.SourceHeaders OfficeMetadata,
    WorkbookFileSharing? FileSharing);

internal sealed record TypedWorkbookWrite(byte[] Bytes, IReadOnlyList<WorkbookPartBinding> Bindings,
    XlsxOfficeMetadata.SourceHeaders OfficeMetadata, IReadOnlyList<CompatibilityDiagnostic> Diagnostics,
    IReadOnlyList<PreservedCellAttachment> PreservedAttachments);

internal static class TypedWorkbookXml
{
    internal static readonly XNamespace Quick = "urn:quickexcel:cell-error:v2";
    private const string ErrorExtension = "urn:quickexcel:cell-error:v2";
    private const string SheetType = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

    public static TypedWorkbookRead Read(byte[] bytes, FileReadBudget budget, IReadOnlyDictionary<string, WorksheetSnapshot>? rangeSheets = null)
    {
        var package = new XlsxPackage(bytes, budget);
        try { return Read(package, budget, rangeSheets); }
        catch (Exception exception) when (exception is InvalidDataException or FormatException or OverflowException or ArgumentException or NotSupportedException)
        { package.AttachRejection(exception); throw; }
    }
    private static TypedWorkbookRead Read(XlsxPackage package, FileReadBudget budget, IReadOnlyDictionary<string, WorksheetSnapshot>? rangeSheets)
    {
        var workbookPart = package.RelatedByType("", "officeDocument", true)!;
        package.RequireType(workbookPart, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
        var root = package.XmlPart(workbookPart).Root!;
        if (root.Name != Main + "workbook") throw new InvalidDataException("无效工作簿。");
        if (root.Elements(Main + "workbookPr").Count() > 1) throw new InvalidDataException("工作簿属性重复。");
        var textCompatibility = XlsxTextCompatibility.Read(package, root, workbookPart);
        ReadCalculationChain(package, workbookPart);
        var sharing = XlsxFileSharing.Read(root, package, workbookPart);
        package.Shape(XlsxTextCompatibility.Shape(root), "fileSharing workbookPr bookViews sheets definedNames calcPr pivotCaches", "conformance", workbookPart);
        if ((string?)root.Attribute("conformance") is { } conformance && conformance != (package.IsStrict ? "strict" : "transitional"))
            throw new InvalidDataException("工作簿一致性类别与命名空间不一致。");
        if (root.Element(Main + "workbookPr") is { } pr) package.Shape(pr, "", "date1904", workbookPart);
        if (root.Element(Main + "calcPr") is { } calc)
        {
            package.Shape(calc, "", "calcId fullCalcOnLoad forceFullCalc", workbookPart);
            foreach (var flag in new[] { "fullCalcOnLoad", "forceFullCalc" })
                if (calc.Attribute(flag) is { } value) _ = Bool(value.Value);
            if (calc.Attribute("calcId") is { } id && !uint.TryParse(id.Value, NumberStyles.None, CultureInfo.InvariantCulture, out _))
                throw new InvalidDataException("计算引擎版本编号无效。");
        }
        var dateSystem = Bool((string?)root.Element(Main + "workbookPr")?.Attribute("date1904")) ? ExcelDateSystem.Mac1904 : ExcelDateSystem.Windows1900;
        var styles = TypedStyles.Read(package, workbookPart);
        var textReader = new XlsxCellText(package, workbookPart);
        var dynamicMetadata = XlsxDynamicArrays.Read(package, workbookPart);
        var richErrors = XlsxRichErrors.Read(package, workbookPart);
        var strings = new List<XlsxTextValue>();
        var stylesPart = package.RelatedByType(workbookPart, "styles");
        var stringsPart = package.RelatedByType(workbookPart, "sharedStrings");
        if (stringsPart is not null)
        {
            package.RequireType(stringsPart, "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
            var sst = package.XmlPart(stringsPart).Root!;
            if (sst.Name != Main + "sst") throw new InvalidDataException("无效共享字符串。");
            foreach (var item in sst.Elements(Main + "si"))
            {
                using var sourceRange = package.SourceRange(stringsPart, "sharedStrings[" + strings.Count + "]");
                if (strings.Count >= WorkbookLimits.MaxCells) throw new InvalidDataException("共享字符串过多。");
                strings.Add(textReader.Read(item, stringsPart));
            }
        }
        package.PrepareSharedLocations();
        var sheets = new List<WorksheetSnapshot>();
        var bindings = new List<WorkbookPartBinding>();
        var officeMetadata = new XlsxOfficeMetadata.SourceHeaders(root, textCompatibility, package.IsStrict);
        var sheetIds = new HashSet<string>();
        var sheetPaths = new HashSet<string>();
        long cellCount = 0;
        var selectedTabs = 0;
        var preservedFormulas = new List<PreservedFormula>();
        var nativeDynamicLocations = new HashSet<(string Part, string Cell)>();
        long inspectedArrayCells = 0;
        foreach (var definition in root.Element(Main + "sheets")?.Elements(Main + "sheet") ?? [])
        {
            package.SetReadContext(workbookPart, "sheet:" + (string?)definition.Attribute("name"), "workbook/sheet");
            budget.Check();
            if (sheets.Count >= WorkbookLimits.MaxSheets) throw new InvalidDataException("工作表数量超过限制。");
            foreach (var attribute in definition.Attributes().Where(a => !a.IsNamespaceDeclaration && a.Name != Rel + "id" && a.Name.LocalName is not ("name" or "sheetId" or "state")))
                package.Loss($"{workbookPart}: 工作表属性 {attribute.Name} 未建模", "sheet/@" + attribute.Name.LocalName, workbookPart,
                    sheetName: Decode(Attr(definition, "name")));
            var sheetId = Attr(definition, "sheetId");
            if (Int(sheetId, int.MaxValue) == 0 || !sheetIds.Add(Int(sheetId, int.MaxValue).ToString(CultureInfo.InvariantCulture))) throw new InvalidDataException("工作表编号无效或重复。");
            var path = package.Related(workbookPart, Attr(definition, Rel + "id"), "worksheet");
            var rangeSheet = rangeSheets?.GetValueOrDefault(path);
            if (rangeSheet is not null && rangeSheet.Data.RangeStyles.Any(v => v.StyleId >= styles.Count))
                throw new InvalidDataException("区域引用了不存在的样式。");
            if (!sheetPaths.Add(path)) throw new InvalidDataException("多张工作表指向同一部件。");
            package.RequireType(path, SheetType);
            package.RegisterSheet(path, Decode(Attr(definition, "name")));
            var visibility = XlsxViews.Visibility(definition);
            var sheet = package.XmlPart(path).Root!;
            if (sheet.Name != Main + "worksheet") throw new InvalidDataException("无效工作表部件。");
            if (sheet.Elements(Main + "sheetFormatPr").Count() > 1) throw new InvalidDataException("工作表默认格式重复。");
            package.Shape(sheet, "autoFilter sortState tableParts dataValidations conditionalFormatting dimension sheetPr sheetViews sheetFormatPr cols sheetData sheetProtection mergeCells hyperlinks printOptions pageMargins pageSetup headerFooter rowBreaks colBreaks drawing legacyDrawing", "", path);
            var sharedFormulas = ReadSheetReferences(sheet, path, package, budget, ref cellCount, out var hasArrayFormula);
            var dynamicRanges = new Dictionary<CellPosition, CellRectangle>();
            var cells = WorksheetCellStore.Empty.ToBuilder();
            var cachedCells = new HashSet<CellPosition>();
            var firstPreserved = preservedFormulas.Count;
            var rows = new Dictionary<int, RowMetadata>();
            var columns = new Dictionary<int, ColumnMetadata>();
            var excelBands = new List<ExcelColumnBand>();
            foreach (var column in sheet.Element(Main + "cols")?.Elements(Main + "col") ?? [])
            {
                package.SetReadContext(path, "columns:" + (string?)column.Attribute("min") + ":" + (string?)column.Attribute("max"), "worksheet/column");
                package.Shape(column, "", "min max width hidden style customWidth bestFit outlineLevel collapsed", path);
                var min = Int(Attr(column, "min"), PrintRange.MaxColumns);
                var max = Int(Attr(column, "max"), PrintRange.MaxColumns);
                if (min == 0 || max < min) throw new InvalidDataException("列范围无效。");
                var metadata = new ColumnMetadata(OptionalDouble(column.Attribute("width")), Bool((string?)column.Attribute("hidden")), Style(column, "style", styles.Count))
                { OutlineLevel = Int((string?)column.Attribute("outlineLevel") ?? "0", 7), Collapsed = Bool((string?)column.Attribute("collapsed")), BestFit = Bool((string?)column.Attribute("bestFit")) };
                if (column.Attribute("style") is not null) package.RegisterSharedUsage(stylesPart, "cellXfs[" + metadata.StyleId + "]", path, $"columns:{min}:{max}");
                if (max > WorkbookLimits.MaxColumns)
                {
                    budget.Parse(96);
                    excelBands.Add(new(Math.Max(WorkbookLimits.MaxColumns + 1, min), max, metadata));
                }
                for (var col = min - 1; col < Math.Min(max, WorkbookLimits.MaxColumns); col++)
                {
                    budget.Parse(96);
                    if (!columns.TryAdd(col, metadata)) throw new InvalidDataException("列定义重叠。");
                }
            }
            foreach (var row in sheet.Element(Main + "sheetData")?.Elements(Main + "row") ?? [])
            {
                var rowAddress = Attr(row, "r");
                package.SetReadContext(path, "row:" + rowAddress, "worksheet/row");
                budget.Check();
                var rowIndex = Int(rowAddress, WorkbookLimits.MaxRows) - 1;
                package.Shape(row, "c", "r ht hidden s customHeight customFormat spans outlineLevel collapsed", path);
                var rowMetadata = new RowMetadata(OptionalDouble(row.Attribute("ht")) / 0.75, Bool((string?)row.Attribute("hidden")),
                    Style(row, "s", styles.Count), Bool((string?)row.Attribute("customFormat")))
                { OutlineLevel = Int((string?)row.Attribute("outlineLevel") ?? "0", 7), Collapsed = Bool((string?)row.Attribute("collapsed")), Descent = XlsxOfficeMetadata.Descent(row) };
                if (rowMetadata != new RowMetadata() || row.Attribute("s") is not null || row.Attribute("customFormat") is not null) rows.Add(rowIndex, rowMetadata);
                if (rowMetadata.ApplyStyle) package.RegisterSharedUsage(stylesPart, "cellXfs[" + rowMetadata.StyleId + "]", path, "row:" + (rowIndex + 1));
                foreach (var element in row.Elements(Main + "c"))
                {
                    var address = Attr(element, "r");
                    package.SetReadContext(path, address, "worksheet/cell");
                    budget.Check();
                    var position = Position(address);
                    if (position.Row != rowIndex) throw new InvalidDataException("单元格地址与所在行不一致。");
                    var parts = package.ReadCellParts(element, path);
                    var cellMetadata = Int((string?)element.Attribute("cm") ?? "0", WorkbookLimits.MaxCells);
                    if (cellMetadata > 0 && (string?)parts.Formula?.Attribute("t") != "array")
                        package.Loss("动态数组元数据未附着到数组公式锚点。", "dynamic-array/anchor", path, element);
                    if (cellMetadata > 0 && !dynamicMetadata.Contains(cellMetadata))
                        package.Loss("单元格元数据未能绑定到支持的动态数组属性。", "cell/metadata", path, element);
                    var style = element.Attribute("s") is not null ? Style(element, "s", styles.Count)
                        : rangeSheet?.GetRangeStyleId(position.Row, position.Column)
                            ?? (rowMetadata.ApplyStyle ? rowMetadata.StyleId : columns.GetValueOrDefault(position.Column)?.StyleId ?? 0);
                    var value = Value(element, parts, strings, package, path, textReader, dateSystem, out var text);
                    value = XlsxRichErrors.Apply(element, value, richErrors, package, path);
                    var blockedSpill = XlsxRichErrors.SpillExtent(element, richErrors);
                    if (package.HasSharedLocations)
                    {
                        var cellReference = Reference(position);
                        package.RegisterSharedUsage(stylesPart, "cellXfs[" + style + "]", path, cellReference);
                        if ((string?)element.Attribute("t") == "s")
                            package.RegisterSharedUsage(stringsPart, "sharedStrings[" + Int(parts.Value!.Value, strings.Count - 1) + "]", path, cellReference);
                    }
                    if (hasArrayFormula && (parts.Value is not null || parts.Inline is not null)) cachedCells.Add(position);
                    if (parts.Formula is null && text?.Rich is null && text?.Phonetic is null && blockedSpill is null)
                    {
                        if (!cells.TryAddLiteral(position, value, style)) throw new InvalidDataException("单元格地址重复。");
                        continue;
                    }
                    CellSnapshot cell;
                    if (parts.Formula is { } formula)
                    {
                        package.Shape(formula, "", "t si ref", path);
                        string expression;
                        var preserved = false;
                        var dynamicArray = false;
                        try
                        {
                            if ((string?)formula.Attribute("t") == "array")
                            {
                                var range = Attr(formula, "ref"); ValidateRange(range);
                                if (!CellRectangle.Parse(range).Contains(position.Row, position.Column)) throw new InvalidDataException("数组公式主格不在结果区域内。");
                                expression = formula.Value;
                                if (dynamicMetadata.Contains(cellMetadata))
                                {
                                    var decoded = QuickExcel.Formulas.ExcelFormulaNames.Decode("=" + expression.TrimStart('='));
                                    try
                                    {
                                        var arrayExpression = QuickExcel.Formulas.FormulaSyntax.Parse(decoded);
                                        dynamicArray = QuickExcel.Formulas.FormulaSyntax.Walk(arrayExpression).OfType<QuickExcel.Formulas.FunctionNode>()
                                            .All(f => QuickExcel.Formulas.StandardFunctions.Signatures.ContainsKey(f.Name));
                                    }
                                    catch (Exception error) when (error is FormatException or OverflowException) { }
                                }
                                if (dynamicArray)
                                {
                                    dynamicRanges.Add(position, CellRectangle.Parse(range));
                                    nativeDynamicLocations.Add((path, Reference(position)));
                                }
                                else
                                {
                                    preservedFormulas.Add(new(element.Attribute("cm") is null ? PreservedFormulaKind.Array : PreservedFormulaKind.DynamicArray,
                                        path, Decode(Attr(definition, "name")), Reference(position), range, expression));
                                    preserved = true;
                                }
                            }
                            else expression = sharedFormulas.Expand(formula, position);
                        }
                        catch (NotSupportedException ex)
                        {
                            if ((string?)formula.Attribute("t") == "shared")
                            {
                                expression = sharedFormulas.Source(formula, position);
                                preservedFormulas.Add(new(PreservedFormulaKind.Shared, path, Decode(Attr(definition, "name")), Reference(position), (string?)formula.Attribute("ref"), expression));
                                preserved = true;
                            }
                            else
                            throw new WorkbookFeatureRejectedException(new("xlsx.formula-rejected", CompatibilityKind.Rejected,
                                "formula/" + ((string?)formula.Attribute("t") ?? "normal"), ex.Message, path,
                                Decode(Attr(definition, "name")), (string?)formula.Attribute("ref") ?? Reference(position)), ex);
                        }
                        if (expression.Length == 0) throw new InvalidDataException("公式内容缺失。");
                        var importText = XlsxStructuredFormula.Read("=" + expression.TrimStart('='));
                        // Historically table references pass through a second normalization before
                        // entering the model. Preserve that behavior for expressions using brackets.
                        var modelText = !preserved && importText.Contains('[') ? XlsxStructuredFormula.Read(importText) : importText;
                        var content = CellContent.FromFormula(modelText, out var syntaxParsed, style, dynamicArray);
                        if (!preserved && importText != content.FormulaText)
                        {
                            // Compatibility diagnostics describe the imported expression, even when
                            // its in-memory spelling differs (for example, OOXML function prefixes).
                            try { _ = QuickExcel.Formulas.FormulaSyntax.Parse(importText); syntaxParsed = true; }
                            catch (Exception ex) when (ex is FormatException or OverflowException) { syntaxParsed = false; }
                        }
                        if (!preserved && !syntaxParsed)
                        {
                            expression = importText.TrimStart('=');
                            preservedFormulas.Add(new(XlsxFormulaSaveState.SyntaxKind(expression), path, Decode(Attr(definition, "name")), Reference(position), null, expression));
                        }
                        cell = new(content,
                            new CellCalculation(parts.Value is null ? null : value, CalculationState.Stale, 0, 0, 0, blockedSpill: blockedSpill));
                    }
                    else
                    {
                        var content = text?.Rich is { } rich ? CellContent.FromRichText(rich, style) : CellContent.FromLiteral(value, style);
                        if (text?.Phonetic is { } preference) content = content with { PhoneticProperties = preference };
                        cell = new(content, blockedSpill is null ? null : new(value, CalculationState.Stale, 0, 0, 0, blockedSpill: blockedSpill));
                    }
                    if (!cells.TryAdd(position, cell)) throw new InvalidDataException("单元格地址重复。");
                }
            }
            package.SetReadContext(path, null, "worksheet/layout");
            var view = sheet.Element(Main + "sheetViews")?.Element(Main + "sheetView");
            for (var p = firstPreserved; p < preservedFormulas.Count; p++)
            {
                var info = preservedFormulas[p];
                if (info.Kind is not (PreservedFormulaKind.Array or PreservedFormulaKind.DynamicArray) || info.Range is null) continue;
                var range = CellRectangle.Parse(info.Range); var complete = true;
                for (var row = range.Top; row <= range.Bottom && complete; row++)
                for (var column = range.Left; column <= range.Right; column++)
                {
                    if ((inspectedArrayCells & 1023) == 0) budget.Check();
                    if (++inspectedArrayCells > WorkbookLimits.MaxCells || !cachedCells.Contains(new(row, column))) { complete = false; break; }
                }
                preservedFormulas[p] = info with { HasCompleteCache = complete };
            }
            var viewState = XlsxViews.ReadSheet(package, path, sheet);
            if (Bool((string?)view?.Attribute("tabSelected"))) selectedTabs++;
            var format = sheet.Element(Main + "sheetFormatPr");
            if (format is not null) package.Shape(format, "", "defaultRowHeight customHeight defaultColWidth baseColWidth outlineLevelRow outlineLevelCol", path);
            var defaultColumnWidth = OptionalDouble(format?.Attribute("defaultColWidth")) ?? 8.43;
            double? modeledDefaultWidth = defaultColumnWidth;
            // Canonicalize QuickExcel's historical wide first column and default width without allocating blank cells.
            if (defaultColumnWidth == WorkbookLimits.DefaultColumnWidth(1))
            {
                modeledDefaultWidth = null;
                if (!columns.ContainsKey(0)) columns.Add(0, new(defaultColumnWidth));
                else if (columns[0] == new ColumnMetadata(WorkbookLimits.DefaultColumnWidth(0))) columns.Remove(0);
            }
            var properties = sheet.Element(Main + "sheetPr");
            if (properties is not null) package.Shape(properties, "tabColor outlinePr pageSetUpPr", "filterMode", path);
            var tabColor = properties?.Element(Main + "tabColor");
            if (tabColor is not null) package.Shape(tabColor, "", "rgb theme", path);
            var tabTheme = tabColor?.Attribute("theme") is { } theme ? Int(theme.Value, 11) : (int?)null;
            if (tabTheme is not null && tabColor!.Attribute("rgb") is not null) throw new InvalidDataException("工作表标签颜色来源冲突。");
            var merges = sheet.Element(Main + "mergeCells")?.Elements(Main + "mergeCell").Select(e => Attr(e, "ref")).ToArray() ?? [];
            foreach (var merge in merges) ValidateRange(merge);
            var imageGeometry = new WorksheetSnapshot(SheetId.New(), "Geometry", rows: rows, columns: columns, defaultRowHeight: OptionalDouble(format?.Attribute("defaultRowHeight")) / 0.75, data: new() { DefaultColumnWidth = modeledDefaultWidth });
            var images = TypedImages.Read(package, path, sheet, imageGeometry);
            var dataState = XlsxFiltering.Read(package, workbookPart, path, sheet) with
            { DefaultColumnWidth = modeledDefaultWidth, ImplicitColumnWidth = format?.Attribute("defaultColWidth") is null, Charts = XlsxCharts.Read(package, workbookPart, path, sheet, imageGeometry), Protection = XlsxProtection.Read(package, path, sheet), Outline = XlsxOutline.Read(package, path, sheet), Tables = XlsxTables.Read(package, workbookPart, path, sheet, preservedFormulas, Decode(Attr(definition, "name"))),
                Validations = XlsxValidation.Read(package, path, sheet), ConditionalFormats = XlsxConditionalFormatting.Read(package, workbookPart, path, sheet),
                CustomDefaultRowHeight = Bool((string?)format?.Attribute("customHeight")),
                DefaultRowDescent = XlsxOfficeMetadata.Descent(format), IgnoredErrors = XlsxOfficeMetadata.ReadIgnoredErrors(sheet),
                ExcelColumnBands = [.. excelBands.OrderBy(b => b.First)], RangeStyles = rangeSheet?.Data.RangeStyles ?? [],
                PhoneticProperties = XlsxOfficeMetadata.ReadPhonetic(package, workbookPart, path, sheet) };
            var threads = XlsxThreadedComments.Read(package, workbookPart, path, Decode(Attr(definition, "name")));
            dataState = dataState with { ThreadComments = threads?.Models ?? [], CommentFallback = threads?.Fallback is not null };
            var modeledSheet = new WorksheetSnapshot(SheetId.New(), Decode(Attr(definition, "name")), cells.ToImmutable(), rows, columns, merges, images,
                view?.Attribute("showGridLines") is null || Bool((string?)view.Attribute("showGridLines")), OptionalDouble(format?.Attribute("defaultRowHeight")) / 0.75,
                tabTheme is null ? (string?)tabColor?.Attribute("rgb") : textReader.Colors.Read(tabColor, package, path),
                viewState, visibility, XlsxPrinting.Read(package, path, sheet), XlsxAnnotations.Read(package, path, sheet, textReader), dataState);
            if (dynamicRanges.Count != 0)
                modeledSheet = XlsxDynamicArrays.ApplyCaches(modeledSheet, dynamicRanges, cachedCells, package, path, preservedFormulas);
            sheets.Add(XlsxFiltering.ReadHidden(package, path, sheet, modeledSheet, styles, dateSystem));
            bindings.Add(new(sheetId, path));
            officeMetadata.CaptureSheet(path, sheet);
        }
        package.SetReadContext(workbookPart, null, "workbook/model");
        if (sheets.Count == 0) throw new InvalidDataException("工作簿没有工作表。");
        if (selectedTabs > 1) package.Loss(workbookPart + ": 成组选择工作表尚不支持编辑。", "sheetViews/grouped-tabs", workbookPart);
        var window = XlsxViews.ReadWorkbook(package, workbookPart, root, sheets);
        var names = new List<QuickExcel.Formulas.DefinedName>();
        var printNames = new HashSet<(int, string)>();
        var rejectedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var inspectedNames = 0;
        foreach (var element in root.Element(Main + "definedNames")?.Elements() ?? [])
        {
            package.SetReadContext(workbookPart, (string?)element.Attribute("name"), "definedName");
            budget.Check();
            if (++inspectedNames > 4096) throw new InvalidDataException("名称数量超过 4096。");
            package.Shape(element, "", (string?)element.Attribute("name") == "_xlnm._FilterDatabase" ? "name localSheetId hidden" :
                ((string?)element.Attribute("name"))?.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase) == true ? "name localSheetId" : "name localSheetId comment", workbookPart);
            var name = Attr(element, "name");
            var scopeIndex = element.Attribute("localSheetId") is { } local ? Int(local.Value, sheets.Count - 1) : -1;
            if (name == "_xlnm._FilterDatabase")
            {
                var expected = scopeIndex < 0 ? null : XlsxFiltering.WriteName(sheets[scopeIndex], scopeIndex);
                if (!printNames.Add((scopeIndex, name))) throw new InvalidDataException("重复的筛选名称。");
                if (expected is null || QuickExcel.Formulas.FormulaSyntax.Print(QuickExcel.Formulas.FormulaSyntax.Parse("=" + Decode(element.Value))) != expected.Value)
                    package.Loss("筛选名称未能绑定到已建模筛选区域，保留原包。", "definedName/" + name, workbookPart, element);
                continue;
            }
            if (name is "_xlnm.Print_Area" or "_xlnm.Print_Titles")
            {
                if (!printNames.Add((scopeIndex, name))) throw new InvalidDataException("重复的打印名称。");
                try
                {
                    if (scopeIndex < 0) throw new NotSupportedException("打印名称必须为工作表局部名称。");
                    var target = sheets[scopeIndex];
                    sheets[scopeIndex] = target.WithPrinting(XlsxPrinting.ReadName(target, Decode(element.Value), name == "_xlnm.Print_Titles"));
                }
                catch (Exception e) when (e is NotSupportedException or ArgumentException or FormatException or OverflowException)
                { package.Loss($"{workbookPart}: 打印名称 {name} 未支持：{e.Message}", "definedName/" + name, workbookPart, range: element.Value,
                    sheetName: scopeIndex < 0 ? null : sheets[scopeIndex].Name); }
                continue;
            }
            var definition = new QuickExcel.Formulas.DefinedName(name, XlsxStructuredFormula.Read("=" + element.Value.TrimStart('=')), scopeIndex < 0 ? null : sheets[scopeIndex].Id,
                Decode((string?)element.Attribute("comment") ?? ""));
            try
            {
                _ = new WorkbookSnapshot(Guid.NewGuid(), 0, dateSystem, sheets, styles: styles, definedNames: [definition]);
                if (name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase)) throw new ArgumentException("内置名称尚未建模。");
                names.Add(definition);
            }
            catch (Exception e) when (e is ArgumentException or FormatException or OverflowException)
            {
                package.Loss($"{workbookPart}: 名称 {name} 未支持：{e.Message}", "definedName/" + name, workbookPart,
                    range: element.Value, sheetName: scopeIndex < 0 ? null : sheets[scopeIndex].Name);
                rejectedNames.Add(name);
                if (!name.StartsWith("_xlnm.", StringComparison.OrdinalIgnoreCase))
                    preservedFormulas.Add(new(PreservedFormulaKind.DefinedName, workbookPart,
                        scopeIndex < 0 ? "(工作簿)" : sheets[scopeIndex].Name, name, null, element.Value));
            }
        }
        package.SetReadContext(workbookPart, null, "workbook/model");
        var snapshot = new WorkbookSnapshot(Guid.NewGuid(), 0, dateSystem, sheets, styles: styles, definedNames: names, activeSheetId: window.Active, window: window.Window, textCompatibilityVersion: textCompatibility);
        var preservedLocations = preservedFormulas.Select(f => (f.Part, f.Cell)).ToHashSet();
        XlsxFormulaSaveState.CheckDeclarations(snapshot, bindings, workbookPart, preservedFormulas, writing: false);
        // Names can hide unsupported syntax or circular/oversized binding behind an otherwise simple formula.
        foreach (var sheet in sheets)
        foreach (var (position, cell) in sheet.Cells.EnumerateSpecialCells())
        {
            budget.Check();
            if (cell.Content.Kind != CellContentKind.Formula) continue;
            var part = bindings[sheets.IndexOf(sheet)].Part;
            var address = Reference(position);
            if (preservedLocations.Contains((part, address))) continue;
            try
            {
                var parsed = QuickExcel.Formulas.FormulaSyntax.Parse(cell.Content.FormulaText);
                if (rejectedNames.Count != 0 && QuickExcel.Formulas.FormulaSyntax.Walk(parsed).OfType<QuickExcel.Formulas.NameNode>().Any(n => rejectedNames.Contains(n.Name)))
                    throw new FormatException("公式引用了未建模的名称。");
                XlsxFormulaSaveState.BindCell(parsed, snapshot, sheet.Id, position, cell.Content.DynamicArray, nativeDynamicLocations.Contains((part, address)));
            }
            catch (Exception e) when (e is FormatException or OverflowException)
            {
                preservedFormulas.Add(XlsxFormulaSaveState.BindingFailure(part, sheet.Name, position, cell.Content.FormulaText));
            }
        }
        XlsxMetadata.Inspect(package, snapshot);
        var validatedSheets = snapshot.Sheets.Select((s, i) =>
        {
            var accepted = s.Data.Validations.Where(v =>
            {
                try { v.ValidateBinding(snapshot, s.Id); return true; }
                catch (Exception ex) when (ex is FormatException or NotSupportedException or OverflowException)
                {
                    package.Loss("验证公式不能安全执行，保留原规则并限制编辑：" + ex.Message, "worksheet/dataValidation",
                        bindings[i].Part, range: string.Join(" ", v.Ranges), sheetName: s.Name);
                    return false;
                }
            }).ToImmutableArray();
            var conditionals = s.Data.ConditionalFormats;
            try { foreach (var rule in conditionals) rule.ValidateBinding(snapshot, s.Id); }
            catch (Exception ex) when (ex is FormatException or NotSupportedException or OverflowException)
            {
                package.Loss("条件格式公式不能安全执行，整组规则随原包保留：" + ex.Message, "worksheet/conditionalFormatting", bindings[i].Part, sheetName: s.Name);
                conditionals = [];
            }
            return accepted.Length == s.Data.Validations.Length && conditionals.Length == s.Data.ConditionalFormats.Length ? s :
                s.WithData(s.Data with { Validations = accepted, ConditionalFormats = conditionals });
        }).ToArray();
        snapshot = snapshot.WithSheets(validatedSheets);
        snapshot = XlsxPivots.Read(package,workbookPart,root,snapshot,bindings);
        package.FinishInventory();
        return new(snapshot, bindings,
            package.Issues.ToArray(), package.Diagnostics, root.Element(Main + "bookViews") is not null, preservedFormulas, package.PreservedAttachments, package.IsStrict, officeMetadata, sharing);
    }

    private static int Style(XElement element, string name, int count) => Int((string?)element.Attribute(name) ?? "0", count - 1);
    private static CellValue Value(XElement element, CellParts parts, List<XlsxTextValue> strings, XlsxPackage package, string path, XlsxCellText textReader, ExcelDateSystem dateSystem, out XlsxTextValue? text)
    {
        text = null;
        var type = (string?)element.Attribute("t");
        if (type == "inlineStr" && (parts.Value is not null || parts.Formula is not null) ||
            type != "inlineStr" && parts.Inline is not null) throw new InvalidDataException("单元格类型与内容冲突。");
        var value = parts.Value;
        CellValue result;
        switch (type)
        {
            case "inlineStr":
                if (parts.Inline is not { } inline) throw new InvalidDataException("内联文本内容缺失。");
                text = textReader.Read(inline, path); result = CellValue.FromText(text.Text); break;
            case "str": result = value is null ? CellValue.Blank : CellValue.FromText(Decode(value.Value)); break;
            case "s": text = strings[Int(value?.Value ?? "", strings.Count - 1)]; result = CellValue.FromText(text.Text); break;
            case "b": result = value is null ? CellValue.Blank : CellValue.FromBoolean(Bool(value.Value)); break;
            case "d": result = value is null ? CellValue.Blank : XlsxStrict.DateValue(value.Value, dateSystem); break;
            case "e":
                if (value is null || !CellInput.TryFromErrorText(value.Value, out result) || result.ErrorCode is CellErrorCode.Calculation or CellErrorCode.Spill)
                    throw new InvalidDataException("错误单元格代码无效；#CALC! 必须使用富值元数据和 #VALUE! 回退值。");
                break;
            case null or "n":
                if (value is null || value.Value.Length == 0) result = CellValue.Blank;
                else if (double.TryParse(value.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number) && double.IsFinite(number)) result = CellValue.FromNumber(number);
                else throw new InvalidDataException("数值单元格不是有限数值。");
                break;
            default: throw new NotSupportedException($"不支持的单元格类型：{type}");
        }
        foreach (var ext in parts.Extensions?.Elements() ?? [])
        {
            if ((string?)ext.Attribute("uri") == ErrorExtension && ext.Element(Quick + "error") is { } error)
            {
                if (type != "e" || value?.Value != "#VALUE!" || !Enum.TryParse<CellErrorCode>((string?)error.Attribute("code"), out var code) || code is not (CellErrorCode.Script or CellErrorCode.Cycle))
                    throw new InvalidDataException("宿主错误扩展无效。");
                result = CellValue.FromError(code);
            }
            else package.Loss($"{path}: 单元格扩展未建模", "cell/extLst", path, element);
        }
        return result;
    }

    public static byte[] Write(WorkbookSnapshot snapshot, bool valuesOnly, CancellationToken cancellationToken, bool recoveryOverlay = false,
        bool rangeStylesInPackage = false) =>
        WriteCore(snapshot, valuesOnly, cancellationToken, recoveryOverlay, rangeStylesInPackage, false, out _);

    internal static TypedWorkbookWrite WriteWithMetadata(WorkbookSnapshot snapshot, CancellationToken cancellationToken)
    {
        WriteCore(snapshot, false, cancellationToken, recoveryOverlay: false, rangeStylesInPackage: false,
            captureMetadata: true, out var result);
        return result!;
    }

    private static byte[] WriteCore(WorkbookSnapshot snapshot, bool valuesOnly, CancellationToken cancellationToken,
        bool recoveryOverlay, bool rangeStylesInPackage, bool captureMetadata, out TypedWorkbookWrite? result)
    {
        result = null;
        var headers = captureMetadata ? new Dictionary<string, XElement>(snapshot.Sheets.Length, StringComparer.Ordinal) : null;
        var bindings = captureMetadata ? new List<WorkbookPartBinding>(snapshot.Sheets.Length) : null;
        var threads = captureMetadata ? new XlsxThreadedComments.WrittenThreads() : null;
        if (!valuesOnly && snapshot.FileState?.FormulaReadOnly == true) throw new InvalidOperationException(MessageText.Get(WorkbookFileState.FormulaReadOnlyMessage));
        if (!valuesOnly && snapshot.Sheets.Any(s => s.Cells.EnumerateSpecialCells().Select(p => p.Value).Any(c => c.Content.DynamicArray &&
            (c.Calculation is not { State: CalculationState.Fresh or CalculationState.Error } cache || cache.InputRevision != snapshot.Revision))))
            throw new InvalidOperationException("动态数组结果尚未完成本轮重算，请重算后保存公式文件；旧溢出区域不能作为新的可编辑数据写出。");
        long allocation = snapshot.Styles.Length * 2048L, imageBytes = 0;
        // Keep the existing conservative write budget even though rows are streamed.
        var cellAllocations = new Dictionary<SheetId, long>();
        // Repeated plain literals can otherwise multiply XML/text costs on re-import.
        var shared = new Dictionary<string, int>(StringComparer.Ordinal);
        var compactText = snapshot.Sheets.Sum(s => s.Cells.Count) >= 100_000;
        foreach (var sheet in snapshot.Sheets)
        {
            cancellationToken.ThrowIfCancellationRequested();
            long cellAllocation = sheet.Cells.Count * 1280L;
            allocation += (sheet.Rows.Count + sheet.Columns.Count + sheet.Data.ExcelColumnBands.Length) * 256L;
            allocation += sheet.Data.Charts.Sum(c => c.EstimatedBytes * 4);
            foreach (var filter in sheet.Data.AllFilters)
                allocation += (filter.Range.Bottom - filter.Range.Top + 1L) * 256L + filter.Columns.Values.Sum(c =>
                    c.DateGroups.Length * 128L + (c.Values?.Sum(v => (long)v.Length) ?? 0) * 8L + ((c.First?.Operand.Length ?? 0) + (c.Second?.Operand.Length ?? 0)) * 8L + 512L);
            allocation += sheet.Data.Tables.Sum(t => 2048L + t.Style.Elements.Length * 512L + t.Columns.Sum(c => 512L + 8L * (c.Name.Length + (c.CalculatedFormula?.Length ?? 0) + (c.TotalsFormula?.Length ?? 0) + (c.TotalsLabel?.Length ?? 0))));
            allocation += sheet.Data.Validations.Sum(v => v.EstimatedBytes * 4);
            allocation += sheet.Data.ConditionalFormats.Sum(v => v.EstimatedBytes * 4);
            // A name or sheet edit can invalidate a rule after it was originally created.
            foreach (var rule in sheet.Data.Validations) rule.ValidateBinding(snapshot, sheet.Id);
            foreach (var rule in sheet.Data.ConditionalFormats) rule.ValidateBinding(snapshot, sheet.Id);
            foreach (var sort in sheet.Data.Tables.Select(t => t.Sort).Append(sheet.Data.Sort).OfType<WorksheetSortState>())
                allocation += sort.Keys.Sum(k => 1024L + k.CustomOrder.Sum(v => (long)v.Length) * 8L);
            foreach (var (_, cell) in sheet.Cells.EnumerateViews())
            {
                if (cell.FormulaText is { } formulaText) cellAllocation += formulaText.Length * 4L;
                if (cell.Value.Kind == CellValueKind.Text) cellAllocation += cell.Value.TextValue.Length * 8L;
                if (compactText && cell.ContentKind == CellContentKind.Literal && cell.Value.Kind == CellValueKind.Text &&
                    cell.RichText is null && cell.PhoneticProperties is null && cell.SpillOwner is null)
                {
                    var text = cell.Value.TextValue;
                    if (shared.ContainsKey(text)) shared[text] = 1;
                    else if (shared.Count < 65_536) shared.Add(text, 0);
                }
                if (cell.RichText is { } rich) cellAllocation += RichAllocation(rich);
            }
            foreach (var link in sheet.Annotations.Links.Values)
                allocation += 512L + 8L * (link.Target?.Length ?? 0) + 8L * (link.Location?.Length ?? 0) + 8L * (link.Display?.Length ?? 0) + 8L * (link.Tooltip?.Length ?? 0);
            foreach (var note in sheet.Annotations.Notes.Values) allocation += 512L + note.Author.Length * 8L + note.Text.Text.Length * 8L + RichAllocation(note.Text);
            foreach (var comment in sheet.Data.ThreadComments) allocation += 512L + 8L * (comment.Content.Length + comment.Author.Length + (comment.UserId?.Length ?? 0) + (comment.ProviderId?.Length ?? 0));
            cellAllocations.Add(sheet.Id, cellAllocation);
            imageBytes += sheet.Images.Sum(image => (long)image.Data.Length);
            imageBytes += sheet.Printing.PrinterSettings.Length;
            imageBytes += sheet.Annotations.NoteDrawing.Length;
        }
        if (allocation + cellAllocations.Values.Max() > FileReadBudget.MaxParsedBytes || imageBytes > FileReadBudget.MaxFileBytes)
            throw new InvalidDataException("写出 XML/图片预算超限，请缩小工作簿。");
        var parts = new Dictionary<string, byte[]>();
        // A sparse recovery overlay has incomplete ranges and may contain pending edits.
        // Keep chart definitions but never derive cached points from those partial ranges.
        var chartSource = recoveryOverlay
            ? new WorkbookSnapshot(snapshot.DocumentId, snapshot.Revision, snapshot.DateSystem,
                snapshot.Sheets.Select(s => new WorksheetSnapshot(s.Id, s.Name)))
            : snapshot;
        var officeMetadata = new XlsxOfficeMetadata.Writer(snapshot, cancellationToken);
        var workbook = new XElement(Main + "workbook", new XAttribute(XNamespace.Xmlns + "r", Rel),
            valuesOnly ? null : XlsxFileSharing.Write(snapshot.FileState?.FileSharing),
            new XElement(Main + "workbookPr", new XAttribute("date1904", snapshot.DateSystem == ExcelDateSystem.Mac1904 ? 1 : 0)));
        workbook.Add(XlsxViews.WriteWorkbook(snapshot));
        var sheets = new XElement(Main + "sheets");
        var rels = new XElement(PackageRel + "Relationships");
        var types = new XElement(ContentTypes + "Types",
            new XElement(ContentTypes + "Default", new XAttribute("Extension", "rels"), new XAttribute("ContentType", "application/vnd.openxmlformats-package.relationships+xml")),
            new XElement(ContentTypes + "Default", new XAttribute("Extension", "xml"), new XAttribute("ContentType", "application/xml")));
        void Override(string path, string type) => types.Add(new XElement(ContentTypes + "Override", new XAttribute("PartName", "/" + path), new XAttribute("ContentType", type)));
        Override("xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
        Override("xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");
        rels.Add(Relationship("styles", "styles", "styles.xml"));
        if (shared.Count > 0)
        {
            if (shared.Where(p => p.Value != 0).Sum(p => 512L + p.Key.Length * 8L) + allocation > FileReadBudget.MaxParsedBytes)
                throw new InvalidDataException("写出共享字符串预算超限。");
            var strings = new XElement(Main + "sst");
            var index = 0;
            foreach (var (text, repeated) in shared.ToArray())
            {
                if (repeated == 0) { shared.Remove(text); continue; }
                shared[text] = index++;
                strings.Add(new XElement(Main + "si", XlsxCellText.Text(text)));
            }
            if (index > 0)
            {
                parts["xl/sharedStrings.xml"] = XmlBytes(new XDocument(strings));
                rels.Add(Relationship("sharedStrings", "sharedStrings", "sharedStrings.xml"));
                Override("xl/sharedStrings.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml");
            }
        }
        var richErrorKeys = XlsxRichErrors.Write(snapshot, parts, rels, types);
        if (!valuesOnly) XlsxDynamicArrays.Write(snapshot, parts, rels, types);
        var rootRels = new XElement(PackageRel + "Relationships", Relationship("workbook", "officeDocument", "xl/workbook.xml"));
        XlsxMetadata.Write(snapshot, parts, rootRels, types, cancellationToken);
        parts["_rels/.rels"] = XmlBytes(new XDocument(rootRels));
        var stylePackage = XlsxStylePreservation.Write(snapshot, cancellationToken);
        var preferences = new Dictionary<WorksheetPhoneticProperties, XElement>();
        XElement FontPreference(WorksheetPhoneticProperties preference)
        {
            if (!preferences.TryGetValue(preference, out var xml))
                preferences.Add(preference, xml = XlsxOfficeMetadata.WriteFontPreference(preference, stylePackage.Styles.Root!));
            return new XElement(xml);
        }
        parts["xl/styles.xml"] = XmlBytes(stylePackage.Styles);
        if (stylePackage.Theme is { } theme)
        {
            parts["xl/theme/theme1.xml"] = theme;
            Override("xl/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml");
            rels.Add(Relationship("theme", "theme", "theme/theme1.xml"));
        }
        for (var i = 0; i < snapshot.Sheets.Length; i++)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var sheet = snapshot.Sheets[i];
            var path = $"xl/worksheets/sheet{i + 1}.xml";
            var definition = new XElement(Main + "sheet", new XAttribute("name", Encode(sheet.Name)), new XAttribute("sheetId", i + 1), new XAttribute(Rel + "id", $"sheet{i + 1}"),
                sheet.Visibility == SheetVisibility.Visible ? null : new XAttribute("state", sheet.Visibility == SheetVisibility.Hidden ? "hidden" : "veryHidden"));
            sheets.Add(definition);
            bindings?.Add(new((string)definition.Attribute("sheetId")!, path));
            rels.Add(Relationship($"sheet{i + 1}", "worksheet", $"worksheets/sheet{i + 1}.xml"));
            Override(path, SheetType);
            var root = new XElement(Main + "worksheet", new XAttribute(XNamespace.Xmlns + "r", Rel));
            var today = DateTime.Today;
            var filteredRows = QuickExcel.Core.WorksheetFilterEngine.Evaluate(sheet, snapshot.Styles, snapshot.DateSystem, snapshot.Revision, valuesOnly, cancellationToken, today);
            var exportSheet = XlsxFiltering.ExportCalendar(sheet, snapshot.DateSystem, today, out var calendarExtension);
            if (sheet.TabColor is not null || sheet.Printing.Properties is not null || sheet.Data.AllFilters.Any() || sheet.Data.Outline is not null)
                root.Add(new XElement(Main + "sheetPr", sheet.Data.AllFilters.Any() ? new XAttribute("filterMode", sheet.Data.AllFilters.Any(f => f.Columns.Count > 0) ? 1 : 0) : null, sheet.TabColor is not null ? new XElement(Main + "tabColor", new XAttribute("rgb", sheet.TabColor)) : null,
                    XlsxOutline.Write(sheet.Data.Outline), XlsxPrinting.WriteProperties(sheet.Printing)));
            root.Add(XlsxViews.WriteSheet(sheet, sheet.Id == snapshot.ActiveSheetId));
            root.Add(new XElement(Main + "sheetFormatPr", new XAttribute("defaultRowHeight", (sheet.DefaultRowHeight ?? 31) * 0.75), sheet.Data.ImplicitColumnWidth ? null : new XAttribute("defaultColWidth", sheet.Data.DefaultColumnWidth ?? WorkbookLimits.DefaultColumnWidth(1)),
                sheet.Data.CustomDefaultRowHeight ? new XAttribute("customHeight", "1") : null,
                sheet.Data.DefaultRowDescent is { } descent ? new XAttribute(XlsxOfficeMetadata.Ac + "dyDescent", descent) : null));
            var outputColumns = sheet.Columns;
            if (sheet.Data.DefaultColumnWidth is null && !outputColumns.ContainsKey(0)) outputColumns = outputColumns.Add(0, new(WorkbookLimits.DefaultColumnWidth(0)));
            if (outputColumns.Count > 0 || !sheet.Data.ExcelColumnBands.IsEmpty)
                root.Add(new XElement(Main + "cols", ColumnBands(outputColumns).Concat(sheet.Data.ExcelColumnBands).Select(b =>
                    new XElement(Main + "col", new XAttribute("min", b.First), new XAttribute("max", b.Last),
                        b.Format.Width is { } width ? new XAttribute("width", width) : null,
                        b.Format.Width.HasValue ? new XAttribute("customWidth", 1) : null, new XAttribute("hidden", b.Format.Hidden ? 1 : 0),
                        new XAttribute("style", b.Format.StyleId), b.Format.BestFit ? new XAttribute("bestFit", 1) : null,
                        b.Format.OutlineLevel > 0 ? new XAttribute("outlineLevel", b.Format.OutlineLevel) : null, b.Format.Collapsed ? new XAttribute("collapsed", 1) : null))));
            if (allocation + cellAllocations[sheet.Id] + parts.Values.Sum(p => (long)p.Length) > FileReadBudget.MaxParsedBytes)
                throw new InvalidDataException("写出 XML/图片预算超限，请缩小工作簿。");
            IEnumerable<XElement> Rows()
            {
                var grouped = sheet.Cells.Keys.ToLookup(p => p.Row, p => p.Column);
                foreach (var rowIndex in grouped.Select(g => g.Key).Union(sheet.Rows.Keys).Union(filteredRows).Order())
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    var row = new XElement(Main + "row", new XAttribute("r", rowIndex + 1));
                    if (sheet.Rows.TryGetValue(rowIndex, out var metadata))
                    {
                        if (metadata.Height.HasValue) row.Add(new XAttribute("ht", metadata.Height.Value * 0.75), new XAttribute("customHeight", 1));
                        if (metadata.Hidden) row.Add(new XAttribute("hidden", 1));
                        if (metadata.StyleId != 0 || metadata.ApplyStyle || metadata == new RowMetadata()) row.Add(new XAttribute("s", metadata.StyleId));
                        if (metadata.ApplyStyle) row.Add(new XAttribute("customFormat", 1));
                        if (metadata.OutlineLevel > 0) row.Add(new XAttribute("outlineLevel", metadata.OutlineLevel));
                        if (metadata.Collapsed) row.Add(new XAttribute("collapsed", 1));
                        if (metadata.Descent is { } rowDescent) row.Add(new XAttribute(XlsxOfficeMetadata.Ac + "dyDescent", rowDescent));
                    }
                    if (filteredRows.Contains(rowIndex)) row.SetAttributeValue("hidden", 1);
                    foreach (var column in grouped[rowIndex].Order())
                    {
                        var position = new CellPosition(rowIndex, column);
                        var cell = sheet.Cells.GetView(position);
                        var inheritsRange = rangeStylesInPackage && !sheet.Data.RangeStyles.IsEmpty &&
                            cell.StyleId == sheet.GetRangeStyleId(position.Row, position.Column);
                        var xml = WriteCell(position, cell, valuesOnly, richErrorKeys, shared, inheritsRange);
                        if (cell.PhoneticProperties is { } preference) xml.Element(Main + "is")?.Add(FontPreference(preference));
                        row.Add(xml);
                    }
                    yield return row;
                }
            }
            var data = new XElement(Main + "sheetData");
            root.Add(data);
            root.Add(XlsxProtection.Write(sheet.Data.Protection));
            var sortState = XlsxFiltering.WriteSort(sheet.Data.Sort, stylePackage.Styles.Root!);
            var nestedSort = sheet.Data.Filter is { } autoFilter && sheet.Data.Sort is { } sort && sort.Range.Top > autoFilter.Range.Top &&
                autoFilter.Range.Contains(sort.Range.Top, sort.Range.Left) && autoFilter.Range.Contains(sort.Range.Bottom, sort.Range.Right);
            root.Add(XlsxFiltering.WriteFilter(exportSheet.Data.Filter, nestedSort ? sortState : null, stylePackage.Styles.Root!));
            if (!nestedSort) root.Add(sortState);
            if (sheet.MergedCells.Length > 0)
            {
                foreach (var merge in sheet.MergedCells) ValidateRange(merge);
                root.Add(new XElement(Main + "mergeCells", new XAttribute("count", sheet.MergedCells.Length), sheet.MergedCells.Select(m => new XElement(Main + "mergeCell", new XAttribute("ref", m)))));
            }
            if (sheet.Data.PhoneticProperties is { } sheetPreference) root.Add(FontPreference(sheetPreference));
            root.Add(XlsxConditionalFormatting.Write(sheet, stylePackage.Styles.Root!));
            root.Add(XlsxValidation.Write(sheet));
            XlsxAnnotations.WriteLinks(sheet.Annotations, root);
            XlsxPrinting.WriteSheet(sheet.Printing, root);
            XlsxOfficeMetadata.WriteIgnoredErrors(sheet, root);
            TypedImages.Write(sheet, i + 1, parts, root, types);
            XlsxCharts.Write(chartSource, sheet, i + 1, parts, root, types);
            XlsxPrinting.WritePrinter(sheet.Printing, i + 1, parts, types);
            XlsxAnnotations.Write(sheet.Annotations, i + 1, parts, root, types);
            XlsxTables.Write(exportSheet, i + 1, parts, root, types, stylePackage.Styles.Root!, valuesOnly);
            var filterExtensions = XlsxFiltering.WriteHidden(sheet, filteredRows);
            filterExtensions?.Add(calendarExtension);
            root.Add(filterExtensions);
            XlsxConditionalFormatting.WriteExtensions(sheet, root);
            officeMetadata.WriteSheet(sheet, root, stylePackage.Theme is not null);
            headers?.Add(path, XlsxOfficeMetadata.SourceHeaders.ProjectSheet(root));
            // Write each row once, directly into this part. Keep all other worksheet
            // components in schema order, sharing the root's namespace declarations.
            var outputSheet = new XStreamingElement(root.Name, root.Attributes(), root.Elements().Select(e =>
                ReferenceEquals(e, data) ? (object)new XStreamingElement(data.Name, Rows()) : e));
            parts[path] = StreamXmlBytes(outputSheet);
        }
        parts["xl/styles.xml"] = XmlBytes(stylePackage.Styles);
        workbook.Add(sheets);
        if (!snapshot.DefinedNames.IsEmpty || snapshot.Sheets.Any(s => s.Printing.HasReferences || s.Data.Filter is not null))
        {
            var names = new XElement(Main + "definedNames");
            foreach (var name in snapshot.DefinedNames)
            {
                var element = new XElement(Main + "definedName", new XAttribute("name", name.Name), XlsxStructuredFormula.Write(name.Formula).TrimStart('='));
                if (name.Scope is { } scope) element.SetAttributeValue("localSheetId", snapshot.Sheets.IndexOf(snapshot.GetSheet(scope)));
                if (name.Comment.Length != 0) element.SetAttributeValue("comment", Encode(name.Comment));
                names.Add(element);
            }
            for (var i = 0; i < snapshot.Sheets.Length; i++) { names.Add(XlsxPrinting.WriteNames(snapshot.Sheets[i], i)); names.Add(XlsxFiltering.WriteName(snapshot.Sheets[i], i)); }
            // Excel resolves same-spelling local/global names incorrectly when appended copies split
            // their groups. Match its serialization: name groups, local scopes before the global name.
            names.ReplaceNodes(names.Elements().OrderBy(n => (string)n.Attribute("name")!, StringComparer.OrdinalIgnoreCase)
                .ThenByDescending(n => (int?)n.Attribute("localSheetId") ?? -1).ToArray());
            workbook.Add(names);
        }
        workbook.Add(new XElement(Main + "calcPr", new XAttribute("fullCalcOnLoad", 1)));
        if (!valuesOnly) XlsxPivots.Write(snapshot,parts,workbook,rels,types,cancellationToken);
        XlsxThreadedComments.Write(snapshot, parts, rels, types, cancellationToken, threads);
        workbook.Add(XlsxTextCompatibility.Write(snapshot));
        officeMetadata.WriteWorkbook(workbook, snapshot.TextCompatibilityVersion);
        parts["xl/workbook.xml"] = XmlBytes(new XDocument(workbook));
        parts["xl/_rels/workbook.xml.rels"] = XmlBytes(new XDocument(rels));
        parts["[Content_Types].xml"] = XmlBytes(new XDocument(types));
        XlsxStrict.PreserveVariant(snapshot, parts, cancellationToken);
        var bytes = ZipWorkbookParts(parts);
        if (headers is not null)
        {
            // Like the reader, keep the normalized names even when the physical ZIP is Strict.
            var source = new XlsxOfficeMetadata.SourceHeaders(workbook, snapshot.TextCompatibilityVersion, officeMetadata.IsStrict, headers);
            result = new(bytes, bindings!, source, threads!.Diagnostics, threads.Attachments);
        }
        return bytes;
    }

    // Excel's calculation chain is a disposable ordering hint. The writer emits fullCalcOnLoad.
    private static void ReadCalculationChain(XlsxPackage package, string workbookPart)
    {
        if (package.RelatedByType(workbookPart, "calcChain") is not { } path) return;
        package.RequireType(path, "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml");
        var chain = package.XmlPart(path).Root!;
        if (chain.Name != Main + "calcChain") throw new InvalidDataException("无效的计算链部件。");
        package.Shape(chain, "c", "", path);
        foreach (var cell in chain.Elements(Main + "c"))
        {
            package.Budget.Check();
            package.Shape(cell, "", "r i l s t a", path);
            _ = Position(Attr(cell, "r"));
            if (cell.Attribute("i") is { } sheetId) _ = Int(sheetId.Value, int.MaxValue);
            foreach (var flag in cell.Attributes().Where(a => a.Name.LocalName is "l" or "s" or "t" or "a")) _ = Bool(flag.Value);
        }
    }

    private static IEnumerable<ExcelColumnBand> ColumnBands(IReadOnlyDictionary<int, ColumnMetadata> columns)
    {
        ExcelColumnBand? band = null;
        foreach (var (index, format) in columns.OrderBy(p => p.Key))
        {
            if (band is not null && index == band.Last && band.Format == format)
                band = band with { Last = index + 1 };
            else
            {
                if (band is not null) yield return band;
                band = new(index + 1, index + 1, format);
            }
        }
        if (band is not null) yield return band;
    }

    private static long RichAllocation(RichCellText rich) => rich.Runs.Sum(run => 512L +
        ((run.Font?.Name?.Length ?? 0) + (run.Font?.EastAsianName?.Length ?? 0)) * 8L);

    private static XElement WriteCell(CellPosition position, CellReadData cell, bool valuesOnly, IReadOnlyDictionary<XlsxRichErrors.ErrorKey,int> richErrorKeys, Dictionary<string, int> shared, bool inheritsRange)
    {
        var result = new XElement(Main + "c", new XAttribute("r", Reference(position)), inheritsRange ? null : new XAttribute("s", cell.StyleId));
        var formula = !valuesOnly && cell.ContentKind == CellContentKind.Formula;
        if (formula)
        {
            var expression = new XElement(Main + "f", XlsxStructuredFormula.Write(cell.FormulaText!)[1..]);
            if (cell.DynamicArray)
            {
                var array = cell.Calculation?.Array;
                var range = new CellRectangle(position.Row, position.Column, position.Row + (array?.Rows ?? 1) - 1, position.Column + (array?.Columns ?? 1) - 1);
                expression.SetAttributeValue("t", "array");
                expression.SetAttributeValue("ref", range.Count == 1 ? Reference(position) : range.ToString());
                result.SetAttributeValue("cm", 1);
            }
            result.Add(expression);
        }
        if (formula && cell.Calculation?.Value is null) return result;
        var value = cell.Value;
        switch (value.Kind)
        {
            case CellValueKind.Blank: if (formula) result.Add(new XElement(Main + "v")); break;
            case CellValueKind.Text:
                if (!formula && cell.RichText is null && cell.PhoneticProperties is null && shared.TryGetValue(value.TextValue, out var index))
                {
                    result.SetAttributeValue("t", "s");
                    result.Add(new XElement(Main + "v", index));
                    break;
                }
                result.SetAttributeValue("t", formula ? "str" : "inlineStr");
                result.Add(formula ? new XElement(Main + "v", Encode(value.TextValue)) : cell.RichText is { } rich ? XlsxCellText.Write(Main + "is", rich) : new XElement(Main + "is", XlsxCellText.Text(value.TextValue))); break;
            case CellValueKind.Number: result.Add(new XElement(Main + "v", value.NumberValue.ToString("R", CultureInfo.InvariantCulture))); break;
            case CellValueKind.Boolean: result.SetAttributeValue("t", "b"); result.Add(new XElement(Main + "v", value.BooleanValue ? "1" : "0")); break;
            case CellValueKind.Error:
                result.SetAttributeValue("t", "e");
                var hostError = value.ErrorCode is CellErrorCode.Script or CellErrorCode.Cycle;
                var richError = value.ErrorCode is CellErrorCode.Calculation or CellErrorCode.Spill;
                result.Add(new XElement(Main + "v", hostError || richError ? "#VALUE!" : CellInput.DisplayText(value)));
                if (richError) result.SetAttributeValue("vm", richErrorKeys[XlsxRichErrors.Key(cell)]);
                if (hostError && !valuesOnly) result.Add(new XElement(Main + "extLst", new XElement(Main + "ext", new XAttribute("uri", ErrorExtension), new XElement(Quick + "error", new XAttribute("code", value.ErrorCode)))));
                break;
        }
        return result;
    }
    public static XElement Relationship(string id, string type, string target) => new(PackageRel + "Relationship",
        new XAttribute("Id", id), new XAttribute("Type", Rel.NamespaceName + "/" + type), new XAttribute("Target", target));

    // Resolve omitted attributes in the in-memory XML so shared formula masters (including
    // those following their dependents), cell values and compatibility diagnostics agree.
    private static SharedFormulaExpander ReadSheetReferences(XElement sheet, string path, XlsxPackage package, FileReadBudget budget, ref long cellCount, out bool hasArrayFormula)
    {
        var sharedFormulas = new SharedFormulaExpander();
        hasArrayFormula = false;
        var seenRows = new HashSet<int>();
        var nextRow = 0;
        foreach (var row in sheet.Element(Main + "sheetData")?.Elements(Main + "row") ?? [])
        {
            var rowAddress = row.Attribute("r");
            package.SetReadContext(path, "row:" + (rowAddress?.Value ?? (nextRow + 1).ToString(CultureInfo.InvariantCulture)), "worksheet/row");
            budget.Parse(128);
            int rowIndex;
            if (rowAddress is not null) rowIndex = Int(rowAddress.Value, WorkbookLimits.MaxRows) - 1;
            else
            {
                var anchor = row.Elements(Main + "c").Attributes("r").FirstOrDefault();
                rowIndex = anchor is null ? nextRow : Position(anchor.Value).Row;
                budget.Parse(128); // Same charge as an XML attribute read from the package.
                row.SetAttributeValue("r", rowIndex + 1);
                package.SetReadContext(path, "row:" + (rowIndex + 1), "worksheet/row");
            }
            if (rowIndex < 0 || rowIndex >= WorkbookLimits.MaxRows || !seenRows.Add(rowIndex))
                throw new InvalidDataException("工作表行重复或无效。");
            nextRow = rowIndex + 1;

            string? previousAddress = null;
            foreach (var cell in row.Elements(Main + "c"))
            {
                var address = (string?)cell.Attribute("r");
                budget.Parse(320);
                if (++cellCount > WorkbookLimits.MaxCells) throw new InvalidDataException("单元格累计数量超过限制。");
                if (address is null)
                {
                    var column = previousAddress is null ? 0 : Position(previousAddress).Column + 1;
                    if (column >= WorkbookLimits.MaxColumns) throw new InvalidDataException("列地址超过限制。");
                    budget.Parse(128);
                    address = Reference(new(rowIndex, column));
                    cell.SetAttributeValue("r", address);
                }
                package.SetReadContext(path, address, "worksheet/cell");
                if (cell.Element(Main + "f") is { } formula)
                {
                    var formulaType = (string?)formula.Attribute("t");
                    if (formulaType == "array") hasArrayFormula = true;
                    else if (formulaType == "shared" && formula.Value.Length > 0) sharedFormulas.AddMaster(formula, Position(address));
                }
                previousAddress = address;
            }
        }
        return sharedFormulas;
    }

    public static CellPosition Position(string reference)
    {
        var index = 0; var column = 0;
        while (index < reference.Length && reference[index] is >= 'A' and <= 'Z')
        {
            column = checked(column * 26 + reference[index++] - 'A' + 1);
            if (column > WorkbookLimits.MaxColumns) throw new InvalidDataException("列地址超过限制。");
        }
        var row = Int(reference[index..], WorkbookLimits.MaxRows);
        if (column == 0 || row == 0) throw new InvalidDataException("无效单元格地址。");
        return new(row - 1, column - 1);
    }
    public static string Reference(CellPosition position)
    {
        var column = position.Column + 1; var text = "";
        while (column > 0) { text = (char)('A' + (column - 1) % 26) + text; column = (column - 1) / 26; }
        return text + (position.Row + 1).ToString(CultureInfo.InvariantCulture);
    }
    private static void ValidateRange(string range)
    {
        var pieces = range.Split(':');
        if (pieces.Length is < 1 or > 2) throw new InvalidDataException("合并范围无效。");
        var start = Position(pieces[0]); var end = Position(pieces[^1]);
        if (end.Row < start.Row || end.Column < start.Column) throw new InvalidDataException("合并范围倒置。");
    }
}
