using QuickExcel.Domain;
using static QuickExcel.Runtime.SelectedFileSystem;

namespace QuickExcel.Runtime;

/// <summary>Identities of host-owned files and reserved output names for an entire job.</summary>
public sealed class AutomationFileScope
{
    private readonly HashSet<Identity> _files = [];
    private readonly Dictionary<Identity, HashSet<string>> _reserved = [];
    internal Target DirectoryTarget { get; }
    internal Identity DirectoryIdentity { get; }

    public AutomationFileScope(string path, IEnumerable<string> protectedPaths)
    {
        if (!Path.IsPathFullyQualified(path)) throw new ArgumentException("--safe-scope requires an absolute local directory.");
        path = Path.TrimEndingDirectorySeparator(Path.GetFullPath(path));
        if (path == Path.GetPathRoot(path)) throw new ArgumentException("--safe-scope cannot be a drive root.");
        using var chain = new Chain(path);
        var stamp = chain.Observe();
        if (stamp is not { Directory: true }) throw new DirectoryNotFoundException(path);
        DirectoryTarget = chain.Target;
        DirectoryIdentity = stamp.Id;
        foreach (var item in protectedPaths) Reserve(item);
    }

    internal void Reserve(string path)
    {
        var parent = WorkbookIdentity(Path.GetDirectoryName(path)!) ?? throw new DirectoryNotFoundException(path);
        if (!_reserved.TryGetValue(parent, out var names))
            _reserved.Add(parent, names = new(StringComparer.OrdinalIgnoreCase));
        names.Add(Path.GetFileName(path));
        ProtectExisting(path);
    }

    public void ProtectExisting(string path)
    {
        if (WorkbookIdentity(path) is { } id) _files.Add(id);
    }

    internal void RequireWritable(Target target, Stamp? stamp)
    {
        if (stamp is not null && _files.Contains(stamp.Id) ||
            _reserved.TryGetValue(target.Parents[^1], out var names) &&
            (names.Contains(Path.GetFileName(target.Path)) || stamp is not null && HasReservedName(target, names)))
            throw UserFileError.Denied();
    }
}

/// <summary>One external Action receives a fresh broker and side-effect receipt.</summary>
public sealed class AutomationActionAccess(AutomationFileScope? scope, string? inputPath = null, string? explicitOutput = null)
{
    private string? _selectedPath;
    private readonly string _outputDirectory = inputPath is null ? Environment.CurrentDirectory : Path.GetDirectoryName(inputPath)!;
    internal bool HasInput => inputPath is not null;
    internal bool HasExplicitOutput => explicitOutput is not null;
    public Action<bool, string>? ConsoleOutput { get; init; }
    public string? OutputPath => explicitOutput ?? _selectedPath;
    public WorkbookSnapshot? OutputSnapshot { get; private set; }

    internal void SelectOutput(WorkbookSnapshot snapshot)
    {
        if (!HasExplicitOutput) throw UserFileError.Invalid();
        // A named saveAs captures the state at invocation and takes precedence.
        OutputSnapshot ??= snapshot;
    }

    internal void StageOutput(string name, WorkbookSnapshot snapshot)
    {
        SelectedFileSystem.Name(name);
        if (!name.EndsWith(".xlsx", StringComparison.OrdinalIgnoreCase) ||
            string.IsNullOrWhiteSpace(Path.GetFileNameWithoutExtension(name)))
            throw new UserFileError("InvalidArgument", "saveAs requires an .xlsx filename with a nonempty stem.");
        var path = explicitOutput ?? Path.Combine(_outputDirectory, name);
        if (OutputPath is not null && !StringComparer.OrdinalIgnoreCase.Equals(OutputPath, path))
            throw new UserFileError("Conflict", "The Action already selected a different output filename.");
        if (OutputPath is null) scope?.Reserve(path);
        _selectedPath = path;
        OutputSnapshot = snapshot;
    }
    internal Target? Scope => scope?.DirectoryTarget;
    internal Identity? ScopeIdentity => scope?.DirectoryIdentity;
    public string FileEffects { get; private set; } = "none";
    public bool HttpPossiblySent { get; internal set; }
    internal void RequireWritable(Target target, Stamp? stamp) => scope?.RequireWritable(target, stamp);
    internal void RecordUncertainPublication() => FileEffects = "unknown";
    internal void RecordFilePublication()
    {
        if (FileEffects != "unknown") FileEffects = "published";
    }
}
