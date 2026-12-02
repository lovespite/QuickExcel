using System.IO.Enumeration;
using System.Text;
using QuickExcel.Domain;
using QuickExcel.Runtime;

namespace QuickExcel.Desktop.Avalonia;

internal sealed record AutomationInput(string Input, string? Output);

internal sealed record AutomationJob(AutomationInput[] Files, ScriptModuleSet Modules, string[] Hosts,
    string? Report, AutomationFileScope? Scope)
{
    internal static AutomationJob Parse(string[] args)
    {
        if (args.Length < 2 || args[0] is not ("run" or "batch"))
            throw new ArgumentException("Expected run or batch. See quickxl-cli --help.");
        var batch = args[0] == "batch";
        var options = new Dictionary<string, string>(StringComparer.Ordinal);
        var hosts = new List<string>();
        for (var i = 2; i < args.Length; i += 2)
        {
            var key = args[i];
            if (i + 1 >= args.Length || string.IsNullOrWhiteSpace(args[i + 1]) || args[i + 1].StartsWith("--"))
                throw new ArgumentException($"Missing value for {key}.");
            var value = args[i + 1];
            if (key == "--allow-host") { hosts.Add(value); continue; }
            if (key is not ("--script" or "--out" or "--pattern" or "--out-dir" or "--report" or "--safe-scope" or "--permissions") ||
                batch && key == "--out" || !batch && key is ("--pattern" or "--out-dir") || !options.TryAdd(key, value))
                throw new ArgumentException($"Unexpected or duplicate option: {key}");
        }
        string Required(string key) => options.GetValueOrDefault(key) ?? throw new ArgumentException($"Missing {key}.");
        string[] permissions = options.TryGetValue("--permissions", out var list) ? list.Split(',', StringSplitOptions.TrimEntries) : [];
        var directory = options.GetValueOrDefault("--safe-scope");
        if (permissions.Any(p => p is not ("fs" or "network")) || permissions.Contains("fs") != (directory is not null) ||
            permissions.Contains("network") != (hosts.Count != 0))
            throw new ArgumentException("Pair fs with --safe-scope and network with one or more --allow-host options.");
        var allowed = ScriptNetworkBroker.NormalizeHosts(hosts);
        var scriptPath = FilePath(Required("--script"), ".js");
        var report = options.TryGetValue("--report", out var log) ? FilePath(log, ".jsonl") : null;
        var files = batch ? Enumerate(args[1], Required("--out-dir"), options.GetValueOrDefault("--pattern", "*.xlsx"))
            : [new AutomationInput(FilePath(args[1], ".xlsx"), options.TryGetValue("--out", out var output) ? FilePath(output, ".xlsx") : null)];
        foreach (var file in files)
        {
            if (string.Equals(file.Input, file.Output, StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("Input and output must differ.");
        }
        var scope = directory is null ? null : new AutomationFileScope(directory,
            files.SelectMany(f => new[] { f.Input, f.Output }).OfType<string>().Append(scriptPath).Concat(report is null ? [] : new[] { report }));
        using var stream = File.OpenRead(scriptPath);
        if (stream.Length > 1024 * 1024) throw new InvalidDataException("Script exceeds the 1 MiB module budget.");
        using var reader = new StreamReader(stream, new UTF8Encoding(false, true), detectEncodingFromByteOrderMarks: true);
        var source = reader.ReadToEnd();
        if (string.IsNullOrWhiteSpace(source)) throw new InvalidDataException("Empty Action script.");
        // NormalizeHosts only emits DNS/IP literals; there is no script interpolation from raw arguments.
        var declarations = string.Join("\n", allowed.Select(h => $"host.permissions.network.request('{h}');"));
        var modules = new ScriptModuleSet(new Dictionary<string, ScriptModule>
        {
            ["main"] = new("scripts/main.js", declarations),
            ["external"] = new("scripts/external.js", source)
        }, ["main", "external"], scriptApiVersion: 4, bindings: [new("main", "initialization"), new("external", "actions")]);
        return new(files, modules, allowed, report, scope);
    }

    private static string FilePath(string value, string extension)
    {
        var path = Path.GetFullPath(value);
        if (!string.Equals(Path.GetExtension(path), extension, StringComparison.OrdinalIgnoreCase) ||
            path[Path.GetPathRoot(path)!.Length..].Contains(':') || Path.GetFileName(path).IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            throw new ArgumentException($"Expected a {extension} file: {value}");
        if (!Directory.Exists(Path.GetDirectoryName(path))) throw new DirectoryNotFoundException(Path.GetDirectoryName(path));
        return path;
    }

    private static AutomationInput[] Enumerate(string source, string destination, string pattern)
    {
        var input = Path.TrimEndingDirectorySeparator(Path.GetFullPath(source));
        var output = Path.TrimEndingDirectorySeparator(Path.GetFullPath(destination));
        if (!Directory.Exists(output)) throw new DirectoryNotFoundException(output);
        if (AutomationFileScope.SameDirectory(input, output)) throw new ArgumentException("Batch output requires a separate directory.");
        if (pattern.Any(c => c != '*' && c != '?' && Path.GetInvalidFileNameChars().Contains(c)))
            throw new ArgumentException("--pattern must be a filename pattern.");
        var files = Directory.EnumerateFiles(input, "*", SearchOption.TopDirectoryOnly)
            .Where(p => Path.GetExtension(p).Equals(".xlsx", StringComparison.OrdinalIgnoreCase) &&
                !Path.GetFileName(p).StartsWith("~$") && FileSystemName.MatchesSimpleExpression(pattern, Path.GetFileName(p), true))
            .Order(StringComparer.OrdinalIgnoreCase).ThenBy(p => p, StringComparer.Ordinal)
            .Select(p => new AutomationInput(p, Path.Combine(output, Path.GetFileName(p)))).ToArray();
        if (files.Length == 0) throw new ArgumentException("No matching XLSX inputs.");
        if (files.DistinctBy(p => p.Output, StringComparer.OrdinalIgnoreCase).Count() != files.Length)
            throw new ArgumentException("Multiple inputs map to the same output.");
        return files;
    }
}
