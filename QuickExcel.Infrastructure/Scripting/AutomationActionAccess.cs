using static QuickExcel.Runtime.SelectedFileSystem;

namespace QuickExcel.Runtime;

/// <summary>Identities of host-owned files and reserved output names for an entire job.</summary>
public sealed class AutomationFileScope
{
    public static bool SameDirectory(string first, string second) =>
        (WorkbookIdentity(first) ?? throw new DirectoryNotFoundException(first)) ==
        (WorkbookIdentity(second) ?? throw new DirectoryNotFoundException(second));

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
        foreach (var item in protectedPaths)
        {
            var parent = WorkbookIdentity(Path.GetDirectoryName(item)!) ?? throw new DirectoryNotFoundException(item);
            if (!_reserved.TryGetValue(parent, out var names))
                _reserved.Add(parent, names = new(StringComparer.OrdinalIgnoreCase));
            names.Add(Path.GetFileName(item));
            ProtectExisting(item);
        }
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
public sealed class AutomationActionAccess(AutomationFileScope? scope)
{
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
