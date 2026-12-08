using System.Text.RegularExpressions;
using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.Formulas;

namespace QuickExcel.Presentation;

public readonly record struct FormulaTextEdit(int Start, int Length, string Text);
public sealed record FormulaCompletion(int Start, int Length, string[] Names);
public sealed record FormulaCallHint(string Name, int Argument, string Signature);
public sealed record FormulaReference(GridRange Range, string? Sheet);
public readonly record struct FormulaReferenceMark(GridRange Range, int ColorIndex);
public readonly record struct FormulaReferenceSpan(int Start, int Length, int ColorIndex);
public sealed record FormulaReferenceMap(IReadOnlyList<FormulaReferenceMark> Ranges, IReadOnlyList<FormulaReferenceSpan> Spans)
{
    public static FormulaReferenceMap Empty { get; } = new([], []);
}

/// <summary>Bounded lexical assistance for incomplete drafts; never evaluates or commits a formula.</summary>
public static class FormulaEditing
{
    private sealed record Token(int Start, int Length, string Kind, string Text);
    private static readonly Regex Reference = new(@"\G(?:(?:'(?:''|[^'])*'|[\p{L}_\\][\p{L}\p{N}_.\\]*)!)?(?:\$?[A-Za-z]{1,3}\$?[1-9][0-9]*(?:\s*:\s*\$?[A-Za-z]{1,3}\$?[1-9][0-9]*)?|\$?[A-Za-z]{1,3}\s*:\s*\$?[A-Za-z]{1,3}|\$?[1-9][0-9]*\s*:\s*\$?[1-9][0-9]*)(?![\p{L}\p{N}_.$\\])", RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100));
    private static bool Word(char c) => char.IsLetterOrDigit(c) || c is '_' or '.' or '$' or '\\';
    private static List<Token> Tokens(string text)
    {
        var result = new List<Token>();
        if (!text.StartsWith('=') || text.Length > 8192 || text.Contains('[') || text.Contains(']')) return result;
        for (var i = 1; i < text.Length;)
        {
            var start = i; var c = text[i];
            if (c == '"')
            {
                i++;
                while (i < text.Length) { if (text[i++] != '"') continue; if (i < text.Length && text[i] == '"') { i++; continue; } break; }
                result.Add(new(start, i - start, "text", text[start..i])); continue;
            }
            if (char.IsAsciiDigit(c) && !Reference.Match(text, i).Success || c == '.' && i + 1 < text.Length && char.IsAsciiDigit(text[i + 1]))
            {
                i++; while (i < text.Length && (char.IsAsciiDigit(text[i]) || text[i] == '.')) i++;
                if (i < text.Length && text[i] is 'e' or 'E') { i++; if (i < text.Length && text[i] is '+' or '-') i++; while (i < text.Length && char.IsAsciiDigit(text[i])) i++; }
                result.Add(new(start, i - start, "number", text[start..i])); continue;
            }
            if (char.IsLetterOrDigit(c) || c is '$' or '\'' or '_' or '\\')
            {
                var match = Reference.Match(text, i);
                if (match.Success)
                {
                    var after = i + match.Length; while (after < text.Length && char.IsWhiteSpace(text[after])) after++;
                    if (after == text.Length || text[after] is not ('(' or '!'))
                    {
                        try
                        {
                            if (FormulaSyntax.Parse("=" + match.Value) is ReferenceNode)
                            { i += match.Length; result.Add(new(start, match.Length, "reference", match.Value)); continue; }
                        }
                        catch (Exception ex) when (ex is FormatException or OverflowException or ArgumentException) { }
                    }
                }
                if (c == '\'')
                {
                    i++; while (i < text.Length) { if (text[i++] != '\'') continue; if (i < text.Length && text[i] == '\'') { i++; continue; } break; }
                    result.Add(new(start, i - start, "qualifier", text[start..i])); continue;
                }
                i++; while (i < text.Length && Word(text[i])) i++;
                result.Add(new(start, i - start, "word", text[start..i])); continue;
            }
            i++; if (!char.IsWhiteSpace(c)) result.Add(new(start, 1, c.ToString(), c.ToString()));
        }
        return result;
    }

    public static FormulaCompletion? Complete(string text, int caret)
    {
        var token = Tokens(text).LastOrDefault(t => t.Kind == "word" && t.Start < caret && t.Start + t.Length >= caret);
        if (token is null) return null;
        var prefix = text[token.Start..caret];
        var names = StandardFunctions.Signatures.Keys.Where(n => n.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)).Order(StringComparer.Ordinal).Take(8).ToArray();
        return names.Length == 0 ? null : new(token.Start, token.Length, names);
    }
    public static string Signature(string name)
    {
        var parameters = name.ToUpperInvariant() switch
        {
            "SEQUENCE" => UiText.Get("行数, [列数], [起始值], [步长]"),
            "FILTER" => UiText.Get("数组, 筛选条件, [无结果时的值]"),
            "SORT" => UiText.Get("数组, [排序索引], [排序方向], [按列排序]"),
            "UNIQUE" => UiText.Get("数组, [按列比较], [仅出现一次]"),
            "LET" => UiText.Get("名称1, 值1, [名称2, 值2], …, 计算式"),
            "OFFSET" => UiText.Get("本簿引用, 行偏移, 列偏移, [高度], [宽度]（偏移和尺寸须为常量）"),
            "INDIRECT" => UiText.Get("本簿地址文本, [A1 模式]（地址和模式须为常量）"),
            "VAR.S" or "VAR.P" or "STDEV.S" or "STDEV.P" or "MEDIAN" => UiText.Get("数值1, [数值2], …"),
            "SUBTOTAL" => UiText.Get("函数编号, 引用1, [引用2], …"),
            "TEXTBEFORE" or "TEXTAFTER" => UiText.Get("文本, 分隔符, [序号], [匹配模式], [匹配末尾], [未找到值]"),
            "TEXTSPLIT" => UiText.Get("文本, 列分隔符, [行分隔符], [忽略空白], [匹配模式], [填充值]"),
            "TAKE" or "DROP" => UiText.Get("数组, 行数, [列数]"),
            "SORTBY" => UiText.Get("数组, 排序数组1, [排序方向1], …"),
            "ROW" or "COLUMN" => UiText.Get("[引用]"), "ROWS" or "COLUMNS" => UiText.Get("数组或引用"),
            "IFS" => UiText.Get("条件1, 结果1, [条件2, 结果2], …"),
            "SWITCH" => UiText.Get("表达式, 值1, 结果1, [值2, 结果2], [默认值]"),
            "SUMPRODUCT" => UiText.Get("数组1, [数组2], …"),
            "IF" => "logical_test, value_if_true, [value_if_false]", "IFERROR" => "value, value_if_error",
            "ROUND" => "number, num_digits", "LEFT" or "RIGHT" => "text, [num_chars]", "MID" => "text, start_num, num_chars",
            "VLOOKUP" => "lookup_value, table_array, col_index_num, [range_lookup]", "MATCH" => "lookup_value, lookup_array, [match_type]",
            "INDEX" => "array, row_num, [column_num]", "TODAY" or "NOW" => "", "ABS" => "number",
            "LEN" or "TRIM" or "UPPER" or "LOWER" => "text", "NOT" => "logical",
            "AND" or "OR" => "logical1, [logical2], ", "CONCATENATE" => "text1, [text2], ",
            "SUM" or "AVERAGE" or "MIN" or "MAX" or "COUNT" or "COUNTA" or "PRODUCT" => "number1, [number2], ",
            "SUMIF" => "range, criteria, [sum_range]",
            "AVERAGEIF" => "range, criteria, [average_range]",
            "COUNTIF" => "range, criteria",
            "COUNTIFS" => "criteria_range1, criteria1, [criteria_range2, criteria2], ",
            "SUMIFS" => "sum_range, criteria_range1, criteria1, ",
            "AVERAGEIFS" => "average_range, criteria_range1, criteria1, ",
            "COUNTBLANK" => "range",
            "LARGE" or "SMALL" => "array, k",
            "RANK.EQ" => "number, ref, [order]",
            "HLOOKUP" => "lookup_value, table_array, row_index, [range_lookup]",
            "XLOOKUP" => UiText.Get("lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode: 1/-1]（模式须为常量）"),
            "XMATCH" => UiText.Get("lookup_value, lookup_array, [match_mode], [search_mode: 1/-1]（模式须为常量）"),
            "DATE" => "year, month, day", "TIME" => "hour, minute, second",
            "YEAR" or "MONTH" or "DAY" or "HOUR" or "MINUTE" or "SECOND" => "serial_number",
            "EDATE" or "EOMONTH" => "start_date, months", "WEEKDAY" => "serial_number, [return_type]",
            "WORKDAY" => "start_date, days, [holidays]", "NETWORKDAYS" => "start_date, end_date, [holidays]",
            "ROUNDUP" or "ROUNDDOWN" => "number, num_digits", "INT" => "number", "MOD" => "number, divisor",
            "TEXT" => "value, format_text", "VALUE" => "text", "SUBSTITUTE" => "text, old_text, new_text, [instance_num]",
            "REPLACE" => "old_text, start_num, num_chars, new_text", "FIND" or "SEARCH" => "find_text, within_text, [start_num]",
            "TEXTJOIN" => "delimiter, ignore_empty, text1, [text2], ", "CONCAT" => "text1, [text2], ",
            "ISBLANK" or "ISNUMBER" or "ISTEXT" or "ISERROR" => "value", "IFNA" => "value, value_if_na",
            _ => StandardFunctions.Signatures.TryGetValue(name, out var count) ? UiText.Format($"参数 {count.Min}–{count.Max}") : ""
        };
        return name + "(" + parameters + ")";
    }
    public static FormulaCallHint? Hint(string text, int caret)
    {
        var stack = new Stack<(string? Name, int Argument)>(); Token? previous = null;
        foreach (var token in Tokens(text).Where(t => t.Start < caret))
        {
            if (token.Kind == "(") stack.Push((previous?.Kind == "word" ? previous.Text.ToUpperInvariant() : null, 1));
            else if (token.Kind == ")" && stack.Count > 0) stack.Pop();
            else if (token.Kind == "," && stack.Count > 0) { var frame = stack.Pop(); stack.Push((frame.Name, frame.Argument + 1)); }
            previous = token;
        }
        foreach (var frame in stack)
            if (frame.Name is { } name && StandardFunctions.Signatures.ContainsKey(name)) return new(name, frame.Argument, Signature(name));
        return null;
    }
    public static FormulaTextEdit? ToggleReference(string text, int start, int length)
    {
        var tokens = Tokens(text).Where(t => t.Kind == "reference" && (length == 0 ? t.Start <= start && t.Start + t.Length >= start : t.Start < start + length && t.Start + t.Length > start)).ToArray();
        if (tokens.Length == 0) return null;
        var first = tokens[0].Start; var end = tokens[^1].Start + tokens[^1].Length; var replacement = text[first..end];
        foreach (var token in tokens.Reverse())
        {
            var reference = (ReferenceNode)FormulaSyntax.Parse("=" + token.Text);
            static (bool Column, bool Row) Cycle(bool col, bool row) => (col, row) switch { (false, false) => (true, true), (true, true) => (false, true), (false, true) => (true, false), _ => (false, false) };
            var a = Cycle(reference.ColumnAbsolute, reference.RowAbsolute); var b = Cycle(reference.EndColumnAbsolute, reference.EndRowAbsolute);
            if (reference.WholeColumns) { a = (!reference.ColumnAbsolute, false); b = (!reference.EndColumnAbsolute, false); }
            if (reference.WholeRows) { a = (false, !reference.RowAbsolute); b = (false, !reference.EndRowAbsolute); }
            var updated = reference with { ColumnAbsolute = a.Column, RowAbsolute = a.Row, EndColumnAbsolute = b.Column, EndRowAbsolute = b.Row };
            // Preserve the exact sheet spelling and whitespace outside the reference body.
            var prefixLength = token.Text.LastIndexOf('!') + 1;
            var value = token.Text[..prefixLength] + FormulaSyntax.Print(updated with { Sheet = null });
            replacement = replacement.Remove(token.Start - first, token.Length).Insert(token.Start - first, value);
        }
        return new(first, end - first, replacement);
    }
    public static FormulaTextEdit? ReferenceSlot(string text, int start, int length)
    {
        if (!text.StartsWith('=') || start < 1 || start + length > text.Length || text.Length > 8192 || text.Contains('[') || text.Contains(']')) return null;
        var tokens = Tokens(text);
        var reference = tokens.FirstOrDefault(t => t.Kind == "reference" && t.Start <= start && t.Start + t.Length >= start + length);
        if (reference is not null) return new(reference.Start, reference.Length, "");
        if (tokens.Any(t => t.Kind is "text" or "qualifier" && t.Start < start && t.Start + t.Length >= start)) return null;
        if (length > 0) return null;
        var previous = start - 1; while (previous >= 0 && char.IsWhiteSpace(text[previous])) previous--;
        return previous >= 0 && "=+-*/^&(<>,:".Contains(text[previous]) ? new(start, 0, "") : null;
    }
    /// <summary>Resolves the reference token under/next to the caret for read-only cell highlighting.</summary>
    public static FormulaReference? ReferenceAt(string text, int caret)
    {
        if (!text.StartsWith('=') || text.Length > 8192 || text.Contains('[') || text.Contains(']')) return null;
        caret = Math.Clamp(caret, 0, text.Length);
        try
        {
            var token = Tokens(text).FirstOrDefault(t => t.Kind == "reference" && t.Start <= caret && caret <= t.Start + t.Length);
            if (token is null) return null;
            if (FormulaSyntax.Parse("=" + token.Text) is not ReferenceNode reference) return null;
            return new(Selection(reference), reference.Sheet);
        }
        catch (Exception ex) when (ex is FormatException or OverflowException or RegexMatchTimeoutException or ArgumentException) { return null; }
    }

    /// <summary>Pairs draft text with its referenced rectangles using one color per sheet and address.</summary>
    public static FormulaReferenceMap ReferenceMap(string text, WorkbookSnapshot workbook, SheetId sheet, CellPosition origin)
    {
        if (!text.StartsWith('=') || text.Length > 8192) return FormulaReferenceMap.Empty;
        var colors = new Dictionary<(SheetId, GridRange), int>();
        var marks = new List<FormulaReferenceMark>();
        var spans = new List<FormulaReferenceSpan>();
        var operandColors = new Dictionary<FormulaNode, int?>();
        int? Color(ReferenceNode reference)
        {
            var owner = reference.Sheet is null ? sheet : workbook.Sheets.FirstOrDefault(s =>
                s.Name.Equals(reference.Sheet, StringComparison.OrdinalIgnoreCase))?.Id;
            if (owner is null) return null;
            var range = new GridRange(reference.Row, reference.Column, reference.EndRow, reference.EndColumn);
            if (colors.TryGetValue((owner.Value, range), out var color)) return color;
            color = colors.Count;
            colors.Add((owner.Value, range), color);
            if (owner == sheet) marks.Add(new(range, color));
            return color;
        }
        foreach (var (node, start, length) in TryReadOperands(text) ?? DraftOperands(text))
        {
            if (node is ReferenceNode direct)
            {
                if (Color(direct) is { } color) spans.Add(new(start, length, color));
                continue;
            }
            if (!operandColors.TryGetValue(node, out var operandColor))
            {
                var colorsForOperand = ResolveOperand(node, workbook, sheet, origin).Select(Color).OfType<int>().Distinct().ToArray();
                // An expression-valued name can depend on several distinct rectangles.
                operandColors[node] = operandColor = colorsForOperand.Length == 1 ? colorsForOperand[0] : null;
            }
            if (operandColor is { } index) spans.Add(new(start, length, index));
        }
        return new(marks, spans);
    }

    private static ReferenceNode[] ResolveOperand(FormulaNode node, WorkbookSnapshot workbook, SheetId sheet, CellPosition origin)
    {
        try
        {
            if (node is StructuredReferenceNode table && StructuredReferences.Bind(table, workbook, sheet, origin) is ReferenceNode range)
                return [range];
            if (node is NameNode name && (FormulaBinding.ResolveName(workbook, sheet, name) is not null ||
                StructuredReferences.Resolve(workbook, sheet, origin, new(name.Name, Sheet: name.Sheet)) is not null))
                return FormulaSyntax.Walk(FormulaBinding.Bind(name, workbook, sheet, origin)).OfType<ReferenceNode>().ToArray();
        }
        catch (Exception ex) when (ex is FormatException or OverflowException or ArgumentException) { }
        return [];
    }

    private static (FormulaNode Node, int Start, int Length)[]? TryReadOperands(string text)
    {
        try { return FormulaSyntax.ReferenceOperands(text).ToArray(); }
        catch (Exception ex) when (ex is FormatException or OverflowException or ArgumentException) { return null; }
    }

    // A missing argument or closing parenthesis is normal while typing. Recover complete operands
    // with the same reference grammar, keeping quoted names, strings and bracketed table selectors intact.
    private static IEnumerable<(FormulaNode Node, int Start, int Length)> DraftOperands(string text)
    {
        var start = 1;
        for (var i = start; i <= text.Length; i++)
        {
            var c = i < text.Length ? text[i] : '\0';
            if (c is '"' or '\'')
            {
                while (++i < text.Length)
                {
                    if (text[i] != c) continue;
                    if (i + 1 == text.Length || text[i + 1] != c) break;
                    i++;
                }
                continue;
            }
            if (c == '[')
            {
                var end = i;
                try { StructuredReferences.Token(text, ref end); }
                catch (FormatException) { yield break; }
                i = end - 1;
                continue;
            }
            if (i != text.Length && !"=+-*/^&<>%,()".Contains(c)) continue;
            if (i > start && c != '(')
            {
                var operand = text.AsSpan(start, i - start).TrimEnd().TrimEnd(':').TrimEnd().ToString();
                if (operand.Length > 0 && TryReadOperands(operand) is { } parsed)
                    foreach (var part in parsed) yield return (part.Node, start + part.Start, part.Length);
            }
            start = i + 1;
        }
    }

    public static GridRange Selection(ReferenceNode reference) => new(reference.Row, reference.Column, reference.EndRow, reference.EndColumn)
    {
        WholeAxis = reference.WholeColumns ? SheetAxis.Column : reference.WholeRows ? SheetAxis.Row : null
    };

    public static string Address(GridRange range, string? sheet = null, bool absolute = false) =>
        FormulaSyntax.Print(new ReferenceNode(sheet, range.Top, range.Left, range.Bottom, range.Right,
            absolute, absolute, absolute, absolute, range.Count > 1,
            WholeColumns: range.WholeAxis == SheetAxis.Column, WholeRows: range.WholeAxis == SheetAxis.Row));
}
