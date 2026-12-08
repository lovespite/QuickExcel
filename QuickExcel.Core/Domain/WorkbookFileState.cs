using System.Collections.Immutable;
using System.Text;
using QuickExcel.Core;

namespace QuickExcel.Domain;

public enum ScriptLanguage { JavaScript, TypeScript }
public sealed record ScriptModule(string Path, string Source, ScriptLanguage Language = ScriptLanguage.JavaScript,
    string Description = "", string ActionDisplayName = "");
public sealed record ScriptBinding(string Module, string Kind);
// Public certificate and signature only; private keys and trust decisions never enter a workbook.
public sealed record ScriptSignature(int Version, string Algorithm, string Certificate, string Value);

/// <summary>Source metadata only. It never carries execution authorization.</summary>
public sealed class ScriptModuleSet
{
    /// <summary>File API used for new workbooks and product information. Legacy source keeps its declared version.</summary>
    public const int CurrentApiVersion = 4;
    public const string TypeScriptOptions = "ts5.9.3-es2022-esnext-strict-isolated-verbatim-define-v1";
    /// <summary>Descriptions are inert single-line metadata shown in the action picker; they never affect execution.</summary>
    public const int MaximumDescriptionLength = 200;
    public const int MaximumActionDisplayNameLength = 128;
    public ScriptModuleSet(IEnumerable<KeyValuePair<string, ScriptModule>> modules, IEnumerable<string> entryModules,
        long revision = 0, long bindingRevision = 0, int scriptApiVersion = 3, IEnumerable<ScriptBinding>? bindings = null,
        ScriptSignature? signature = null)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(revision);
        ArgumentOutOfRangeException.ThrowIfNegative(bindingRevision);
        if (scriptApiVersion is not (1 or 2 or 3 or 4)) throw new ArgumentException("Unsupported script API version.");
        Modules = modules.ToImmutableDictionary(StringComparer.Ordinal);
        EntryModules = entryModules.ToImmutableArray();
        if (Modules.Count is < 1 or > 64 || EntryModules.Length is < 1 or > 64 ||
            EntryModules.Distinct(StringComparer.Ordinal).Count() != EntryModules.Length || EntryModules.Any(id => !Modules.ContainsKey(id)))
            throw new ArgumentException("Invalid script module/entry mapping.");
        Bindings = (bindings ?? EntryModules.Select(id => new ScriptBinding(id, "formula-functions"))).ToImmutableArray();
        if (Bindings.Length is < 1 or > 128 || Bindings.Distinct().Count() != Bindings.Length ||
            Bindings.Any(b => b is null || !EntryModules.Contains(b.Module) ||
                (b.Kind is not ("formula-functions" or "actions") && (scriptApiVersion < 4 || b.Kind is not ("events" or "initialization")))) ||
            EntryModules.Any(id => !Bindings.Any(b => b.Module == id)) ||
            scriptApiVersion == 4 && (Bindings.GroupBy(b => b.Module).Any(g => g.Count() != 1) || Bindings.Count(b => b.Kind == "initialization") > 1) ||
            scriptApiVersion < 2 && Bindings.Any(b => b.Kind == "actions"))
            throw new ArgumentException("Invalid script bindings or action API version.");
        var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var (id, module) in Modules)
        {
            if (!IsValidModuleId(id) ||
                module is null || !Enum.IsDefined(module.Language) || module.Language == ScriptLanguage.TypeScript && scriptApiVersion < 2 ||
                module.Description is null || module.Description.Length > MaximumDescriptionLength || module.Description.Any(char.IsControl) ||
                module.Source is null || module.Path is null || module.Path.Length > 512 || module.Path.Any(char.IsControl) || !module.Path.StartsWith("scripts/", StringComparison.Ordinal) ||
                module.Path.Split('/').Any(s => s.Length == 0 || s is "." or "..") ||
                module.Path.IndexOfAny(['\\', ':', '%', '?', '#']) >= 0 || !paths.Add(module.Path))
                throw new ArgumentException("Invalid script module identity or path.");
            if (module.ActionDisplayName is null || module.ActionDisplayName.Length > MaximumActionDisplayNameLength ||
                module.ActionDisplayName.Any(c => char.IsControl(c) || c is '\u2028' or '\u2029') ||
                module.ActionDisplayName.Length > 0 && (string.IsNullOrWhiteSpace(module.ActionDisplayName) || !Bindings.Contains(new ScriptBinding(id, "actions"))))
                throw new ArgumentException(MessageText.Get("操作显示名称必须是 1–128 个字符的单行文本，仅可用于 Actions 模块。"));
        }
        Revision = revision;
        BindingRevision = bindingRevision;
        ScriptApiVersion = scriptApiVersion;
        Signature = signature;
    }
    public ImmutableDictionary<string, ScriptModule> Modules { get; }
    public static bool IsValidModuleId(string? id) => id is { Length: >= 1 and <= 128 } && id is not ("." or "..") &&
        id.All(c => char.IsAsciiLetterOrDigit(c) || c is '_' or '-' or '.');
    public ImmutableArray<string> EntryModules { get; }
    public long Revision { get; }
    public long BindingRevision { get; }
    public int ScriptApiVersion { get; }
    public ImmutableArray<ScriptBinding> Bindings { get; }
    public ScriptSignature? Signature { get; }
    public ScriptModuleSet WithSignature(ScriptSignature? signature) => Signature == signature ? this : new(
        Modules, EntryModules, Revision, BindingRevision, ScriptApiVersion, Bindings, signature);
    public bool HasActions => Bindings.Any(b => b.Kind is "actions" or "events" or "initialization");
    public string GetActionDisplayName(string id) =>
        Modules.TryGetValue(id, out var module) && module.ActionDisplayName.Length > 0 ? module.ActionDisplayName : id;
    public bool HasInitialization => Bindings.Any(b => b.Kind == "initialization");
    public ImmutableArray<string> ActionContextEntries => EntryModules.Where(id => Bindings.Any(b => b.Module == id && b.Kind is "actions" or "events" or "initialization")).ToImmutableArray();
    public bool HasTypeScript => Modules.Values.Any(m => m.Language == ScriptLanguage.TypeScript);
    public ImmutableArray<string> EntriesFor(string kind) => EntryModules.Where(id => Bindings.Any(b => b.Module == id && b.Kind == kind)).ToImmutableArray();
    public string PrimarySource => Modules[EntryModules[0]].Source;
    public bool CanExecuteSingleSource => ScriptApiVersion is 3 or 4 && Modules.Count == 1 && EntryModules.Length == 1;
    public bool CanExecute => ScriptApiVersion is 3 or 4;
    public const string MigrationMessage = "脚本使用已废弃的 API v1/v2，需要按 QuickExcel API v4 重写，或移除全部脚本后保存。";
    public static ScriptModuleSet Single(string source, int scriptApiVersion = 3) => new(
        [new KeyValuePair<string, ScriptModule>("main", new("scripts/main.js", source))], ["main"], scriptApiVersion: scriptApiVersion);
    public ScriptModuleSet WithPrimarySource(string source) => source == PrimarySource ? this : new(
        Modules.SetItem(EntryModules[0], Modules[EntryModules[0]] with { Source = source }), EntryModules,
        checked(Revision + 1), BindingRevision, ScriptApiVersion, Bindings);
}

public sealed record WorkbookPartBinding(string WorkbookSheetId, string Part);
public sealed record PreservedCellAttachment(string Feature, string SheetName, CellPosition Position);

public sealed record WorkbookFileSharing(bool ReadOnlyRecommended, string? UserName, string? ReservationPassword,
    string? AlgorithmName, string? HashValue, string? SaltValue, uint? SpinCount)
{
    public bool HasWritePassword => ReservationPassword is not null || AlgorithmName is not null ||
        HashValue is not null || SaltValue is not null || SpinCount is not null;
}

/// <summary>Immutable import provenance used to prevent silent loss of unsupported file content.</summary>
public sealed class WorkbookFileState
{
    public WorkbookFileState(string sourcePath, int sourceFormatVersion, IEnumerable<byte> originalWorkbook,
        WorkbookSnapshot originalModel, IEnumerable<WorkbookPartBinding> sheetParts, IEnumerable<string> compatibilityIssues,
        string? manifestJson = null, string? stateJson = null, IEnumerable<CompatibilityDiagnostic>? compatibilityDiagnostics = null,
        IEnumerable<PreservedFormula>? preservedFormulas = null, IEnumerable<PreservedCellAttachment>? preservedAttachments = null)
    {
        SourcePath = Path.GetFullPath(sourcePath);
        SourceFormatVersion = sourceFormatVersion;
        OriginalWorkbook = originalWorkbook.ToImmutableArray();
        OriginalModel = originalModel;
        SheetParts = sheetParts.ToImmutableArray();
        CompatibilityIssues = compatibilityIssues.Distinct().ToImmutableArray();
        CompatibilityDiagnostics = (compatibilityDiagnostics ?? CompatibilityIssues.Select(message => new CompatibilityDiagnostic(
            "xlsx.unmodeled", CompatibilityKind.PreservedOnly, "未建模内容", message))).Distinct().ToImmutableArray();
        ManifestJson = manifestJson;
        StateJson = stateJson;
        PreservedFormulas = preservedFormulas?.ToImmutableArray() ?? [];
        PreservedAttachments = preservedAttachments?.ToImmutableArray() ?? [];
    }
    public string SourcePath { get; }
    public int SourceFormatVersion { get; }
    public bool IsPasswordEncrypted { get; init; }
    public WorkbookFileSharing? FileSharing { get; init; }
    public ImmutableArray<byte> OriginalWorkbook { get; }
    public WorkbookSnapshot OriginalModel { get; }
    public ImmutableArray<WorkbookPartBinding> SheetParts { get; }
    public ImmutableArray<string> CompatibilityIssues { get; }
    public ImmutableArray<CompatibilityDiagnostic> CompatibilityDiagnostics { get; }
    public string? ManifestJson { get; }
    public string? StateJson { get; }
    public ImmutableArray<PreservedFormula> PreservedFormulas { get; }
    public ImmutableArray<PreservedCellAttachment> PreservedAttachments { get; }
    public bool FormulaReadOnly => !PreservedFormulas.IsEmpty;
    public const string FormulaReadOnlyMessage = "此工作簿含尚不能安全计算或变换的公式，当前以只读模式打开；可查看源码/来源缓存及另存原包，导航不会写入文件。请在 Excel 中修改，或明确导出已有缓存的值快照。";
    public bool RequiresMigration => SourceFormatVersion == 1;
}
