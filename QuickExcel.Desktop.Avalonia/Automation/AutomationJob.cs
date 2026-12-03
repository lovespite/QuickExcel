using System.Text;
using QuickExcel.Domain;
using QuickExcel.Runtime;

namespace QuickExcel.Desktop.Avalonia;

internal sealed record AutomationJob(string ScriptPath, string? Input, string? Output, ScriptModuleSet Modules, string[] Hosts,
    string? Report, AutomationFileScope? Scope)
{
    internal static AutomationJob Parse(string[] args)
    {
        if (args.Length < 2 || args[0] != "run")
            throw new ArgumentException("Expected run ACTION.js or run ACTION.ts. See quickxl-cli --help.");
        var options = new Dictionary<string, string>(StringComparer.Ordinal);
        var positional = !args[1].StartsWith("--", StringComparison.Ordinal);
        var scriptFirst = positional && ScriptExtension(args[1]) is not null;
        if (positional) options.Add(scriptFirst ? "--script" : "--input", args[1]);
        var hosts = new List<string>();
        for (var i = positional ? 2 : 1; i < args.Length; i += 2)
        {
            var key = args[i];
            if (i + 1 >= args.Length || string.IsNullOrWhiteSpace(args[i + 1]) || args[i + 1].StartsWith("--"))
                throw new ArgumentException($"Missing value for {key}.");
            var value = args[i + 1];
            if (key == "--allow-host") { hosts.Add(value); continue; }
            if (key is not ("--script" or "--input" or "--out" or "--report" or "--safe-scope" or "--permissions") ||
                !options.TryAdd(key, value))
                throw new ArgumentException($"Unexpected or duplicate option: {key}");
        }
        var directory = options.GetValueOrDefault("--safe-scope");
        if (options.TryGetValue("--permissions", out var list) || !scriptFirst)
        {
            var permissions = list?.Split(',', StringSplitOptions.TrimEntries) ?? [];
            if (permissions.Any(p => p is not ("fs" or "network")) || permissions.Contains("fs") != (directory is not null) ||
                permissions.Contains("network") != (hosts.Count != 0))
                throw new ArgumentException("Pair fs with --safe-scope and network with one or more --allow-host options.");
        }
        var allowed = ScriptNetworkBroker.NormalizeHosts(hosts);
        var script = options.GetValueOrDefault("--script") ?? throw new ArgumentException("Expected a .js or .ts Action script.");
        var extension = ScriptExtension(script) ?? throw new ArgumentException("Expected a .js or .ts Action script.");
        var scriptPath = FilePath(script, extension);
        if (scriptPath.EndsWith(".d.ts", StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("A TypeScript declaration file cannot be run as an Action.");
        var input = options.TryGetValue("--input", out var book) ? FilePath(book, ".xlsx") : null;
        var output = options.TryGetValue("--out", out var target) ? FilePath(target, ".xlsx") : null;
        var report = options.TryGetValue("--report", out var log) ? FilePath(log, ".jsonl") : null;
        if (input is not null && string.Equals(input, output, StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException("Input and output must differ.");
        if (scriptFirst && directory is not null && !Path.IsPathRooted(directory))
            directory = Path.GetFullPath(directory);
        var scope = directory is null ? null : new AutomationFileScope(directory,
            new[] { input, output, scriptPath, report }.OfType<string>());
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
            ["external"] = new("scripts/external" + extension, source,
                extension == ".ts" ? ScriptLanguage.TypeScript : ScriptLanguage.JavaScript)
        }, ["main", "external"], scriptApiVersion: 4, bindings: [new("main", "initialization"), new("external", "actions")]);
        return new(scriptPath, input, output, modules, allowed, report, scope);
    }

    private static string? ScriptExtension(string path) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".js" => ".js",
        ".ts" => ".ts",
        _ => null
    };

    private static string FilePath(string value, string extension)
    {
        var path = Path.GetFullPath(value);
        if (!string.Equals(Path.GetExtension(path), extension, StringComparison.OrdinalIgnoreCase) ||
            path[Path.GetPathRoot(path)!.Length..].Contains(':') || Path.GetFileName(path).IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            throw new ArgumentException($"Expected a {extension} file: {value}");
        if (!Directory.Exists(Path.GetDirectoryName(path))) throw new DirectoryNotFoundException(Path.GetDirectoryName(path));
        return path;
    }
}
