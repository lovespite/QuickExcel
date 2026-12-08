using System.Security.Cryptography;
using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Storage;

public sealed record WorkbookSavePart(string Part, string Action, string Reason);

public sealed partial class TypedWorkbookStorage
{
    private static bool HasWorkbookViews(WorkbookSnapshot snapshot) => snapshot.ActiveSheetId != snapshot.Sheets[0].Id || snapshot.Window != new WorkbookWindow() ||
        snapshot.Sheets.Any(s => s.Visibility != SheetVisibility.Visible || s.View != new WorksheetView());

    // Only the canonical empty v3 module is representable by a script-free XLSX.
    // Comments, disabled scripts, custom bindings and signatures are still user content.
    public static bool RequiresScriptContainer(WorkbookSnapshot snapshot)
    {
        var scripts = snapshot.ScriptModules;
        return snapshot.LocalStorage.Entries.Count != 0 || snapshot.PackageFiles.Entries.Count != 0 || scripts.ScriptApiVersion != 3 || scripts.Signature is not null || scripts.Modules.Count != 1 ||
            !scripts.Modules.TryGetValue("main", out var main) || main != new ScriptModule("scripts/main.js", "") ||
            !scripts.EntryModules.SequenceEqual(["main"]) || !scripts.Bindings.SequenceEqual([new ScriptBinding("main", "formula-functions")]);
    }

    public static IReadOnlyList<WorkbookSavePart> InspectSavePlan(WorkbookSnapshot snapshot)
    {
        if (snapshot.FileState is { } original && ContentEquals(snapshot, original.OriginalModel) &&
            !(original.SourceFormatVersion == 2 && RangeStylePackage.Present(snapshot)))
            return snapshot.Sheets.Any(s => s.Data.Charts.Any(c => c.IsExtended)) ?
                [new("*", "preserve-package", "工作簿内容未变，保留原包部件；脚本另由 XLSQ 保存。"),
                 new("ChartEx", "repair-excel-compatibility", "写出 XLSX 时补齐缺失的图表样式依赖，并移除会导致 Excel 拒绝文件的系列轴引用；保留筛选和完整源数据。")] :
                [new("*", "preserve-package", "工作簿内容未变，原 XLSX 整包保留；脚本另由 XLSQ 保存。")];
        var result = new List<WorkbookSavePart>
        {
            new("xl/workbook.xml; xl/worksheets/*; relationships", "rebuild", "由当前模型重建工作表、公式、名称、行列与关系；保留已验证的 Excel 版本/标识、行排版、拼音字体和错误提示范围。"),
            new("xl/styles.xml; xl/theme/*", "validated-preserve-or-rebuild", "仅保留已验证的命名样式、XF 与主题；单格修改追加组件。")
        };
        if (RangeStylePackage.Present(snapshot))
            result.Add(new("xl/worksheets/*", "project-range-styles", "XLSQ 单独保存区域样式。写出 XLSX 时转换为行列样式和必要的逐格格式，超出容量则停止保存。"));
        result.AddRange(XlsxMetadata.Plan(snapshot));
        result.AddRange(SaveIssues(snapshot).Select(issue => new WorkbookSavePart("unmodeled", "block-or-explicit-copy", issue)));
        return result;
    }

    private static WorkbookSaveResult SaveXlsx(string path, WorkbookSnapshot snapshot, bool discardUnsupported,
        CancellationToken cancellationToken, FileVersion? expected)
    {
        var bytes = BuildXlsx(path, snapshot, discardUnsupported, cancellationToken, out var state);
        Action<string>? verify = null;
        if (snapshot.FileState is { IsPasswordEncrypted: true } source)
        {
            var envelope = XlsxEncryption.For(source);
            bytes = envelope.Encrypt(bytes, cancellationToken);
            verify = temp => envelope.Verify(temp, state, cancellationToken);
            XlsxEncryption.Envelopes.Add(state, envelope);
        }
        CarryWriteGrant(snapshot.FileState, state);
        var result = new WorkbookSaveResult(new(Convert.ToHexString(SHA256.HashData(bytes))), state);
        PackageIO.AtomicWrite(path, bytes, verify, cancellationToken, expected);
        return result;
    }

    private static byte[] BuildXlsx(string path, WorkbookSnapshot snapshot, bool discardUnsupported, CancellationToken cancellationToken,
        out WorkbookFileState saved, bool workbookPartOnly = false)
    {
        if (!workbookPartOnly && snapshot.LocalStorage.Entries.Count > 0) throw new InvalidOperationException(
            MessageText.Get("此工作簿含 localStorage 数据，主文件必须保存为 XLSQ。导出的 XLSX 副本不包含脚本存储。"));
        if (!workbookPartOnly && RequiresScriptContainer(snapshot)) throw new InvalidOperationException(
            MessageText.Get("此工作簿含 JavaScript、模块或签名，主文件必须保存为 XLSQ。交付 Excel 请使用明确的 XLSX 导出副本；导出不会标记主文件已保存。"));
        var source = snapshot.FileState;
        var preserve = !discardUnsupported && source is not null && ContentEquals(snapshot, source.OriginalModel);
        if (!discardUnsupported && !preserve && snapshot.FileState is { CompatibilityIssues.Length: > 0 } incompatible)
            throw new WorkbookCompatibilityException(incompatible.CompatibilityIssues);
        if (RangeStylePackage.Present(snapshot) && snapshot.FileState is { SourceFormatVersion: 2 } package)
        {
            // An XLSQ workbook part alone does not contain its range styles.
            if (package.FormulaReadOnly) throw new InvalidOperationException(MessageText.Get(WorkbookFileState.FormulaReadOnlyMessage));
            if (!discardUnsupported && package.CompatibilityIssues.Length != 0)
                throw new WorkbookCompatibilityException(package.CompatibilityIssues);
            preserve = false;
        }
        var baseline = snapshot.WithFileState(null);
        if (preserve && source is not null)
        {
            // Only the storage reader or writer can associate a model with these exact
            // bytes. WorkbookFileState itself is publicly constructible.
            var original = source.OriginalWorkbook.ToArray();
            if (!XlsxOfficeMetadata.HasOriginalBytes(source, original))
                throw new InvalidDataException(MessageText.Get("无法确认原始工作簿与当前模型的对应关系。"));
            var bytes = XlsxCharts.RepairPreservedExtendedCharts(original, snapshot, cancellationToken);
            saved = new(path, 0, bytes, baseline, source.SheetParts, source.CompatibilityIssues,
                compatibilityDiagnostics: source.CompatibilityDiagnostics, preservedFormulas: source.PreservedFormulas,
                preservedAttachments: source.PreservedAttachments) { IsPasswordEncrypted = source.IsPasswordEncrypted, FileSharing = source.FileSharing };
            XlsxOfficeMetadata.RememberRewritten(saved, source);
            return bytes;
        }
        var projected = XlsxRangeStyles.Project(snapshot, cancellationToken);
        var written = TypedWorkbookXml.WriteWithMetadata(projected, cancellationToken);
        var formulas = XlsxFormulaSaveState.ForWrite(projected, written.Bindings, cancellationToken);
        saved = new(path, 0, written.Bytes, baseline, written.Bindings, [], compatibilityDiagnostics: written.Diagnostics,
            preservedFormulas: formulas, preservedAttachments: written.PreservedAttachments)
            { IsPasswordEncrypted = source?.IsPasswordEncrypted == true, FileSharing = source?.FileSharing };
        XlsxOfficeMetadata.Remember(saved, written.OfficeMetadata);
        return written.Bytes;
    }
}
