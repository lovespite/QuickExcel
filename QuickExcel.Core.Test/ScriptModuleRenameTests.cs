using QuickExcel.Domain;
using static QuickExcel.Core.Test.M3CalculationTests;

namespace QuickExcel.Core.Test;

public sealed class ScriptModuleRenameTests
{
    private const string Importer =
        """import type { Input } from "task"; export { main } from 't\u0061sk'; const label = "task";""";

    private static ScriptModuleSet Modules() => new(new Dictionary<string, ScriptModule> {
        ["task"] = new("scripts/nested/import.js", "export function main() {}", Description: "Import records"),
        ["start"] = new("scripts/start.ts", Importer, ScriptLanguage.TypeScript),
        ["other"] = new("scripts/nested/occupied.js", "/* 'task' */")
    }, ["start", "task"], revision: 3, bindingRevision: 2, scriptApiVersion: 4,
        bindings: [new("start", "initialization"), new("task", "actions")], signature: new(1, "test", "test", "test"));

    [Fact]
    public void RenamesIdentitySourcePathAndOnlyTheReferencedLiteralsInOneCommit()
    {
        var original = Modules();
        var first = new ScriptModuleReference("start", Importer.IndexOf("\"task\"", StringComparison.Ordinal), 6);
        var reexport = new ScriptModuleReference("start", Importer.IndexOf(@"'t\u0061sk'", StringComparison.Ordinal), 11);
        var next = ScriptModuleRename.Apply(original, "task", "collect", [reexport, first]);
        using var session = new DocumentSession(Book(Sheet("Data")).WithScriptModules(original));
        session.Execute(new UpdateScriptModulesCommand(next));
        var result = session.Snapshot.ScriptModules;
        Assert.False(result.Modules.ContainsKey("task"));
        Assert.Equal(original.Modules["task"] with { Path = "scripts/nested/collect.js" }, result.Modules["collect"]);
        Assert.Equal("""import type { Input } from "collect"; export { main } from 'collect'; const label = "task";""", result.Modules["start"].Source);
        Assert.Same(original.Modules["other"], result.Modules["other"]);
        Assert.Equal(["start", "collect"], result.EntryModules.ToArray());
        Assert.Equal([new("start", "initialization"), new("collect", "actions")], result.Bindings.ToArray());
        Assert.Null(result.Signature);
        Assert.Equal(4, result.Revision);
        Assert.Equal(3, result.BindingRevision);
    }

    [Theory]
    [InlineData("")]
    [InlineData("..")]
    [InlineData("../bad")]
    [InlineData("中文")]
    [InlineData("other")]
    [InlineData("OCCUPIED")]
    [InlineData("__console__")]
    public void RejectsInvalidNamesAndDistinctIdsWithCollidingPaths(string newId) =>
        Assert.Throws<ArgumentException>(() => ScriptModuleRename.Validate(Modules(), "task", newId));

    [Fact]
    public void PreservesCustomizedPathAndSignatureWhenIdDoesNotChange()
    {
        var original = Modules();
        Assert.Same(original, ScriptModuleRename.Apply(original, "task", "task", []));
        var result = ScriptModuleRename.Apply(original, "task", "Task", []);
        Assert.Equal("scripts/nested/Task.js", result.Modules["Task"].Path);
    }

    [Theory]
    [InlineData(@"'t\u{61}sk'")]
    [InlineData(@"'ta\x73k'")]
    [InlineData("'ta\\\r\nsk'")]
    public void RewritesEscapedOrContinuedModuleSpecifiers(string literal)
    {
        var original = Modules();
        var changed = original.Modules.SetItem("start", original.Modules["start"] with { Source = "import " + literal });
        var modules = new ScriptModuleSet(changed, original.EntryModules, scriptApiVersion: 4, bindings: original.Bindings);
        var renamed = ScriptModuleRename.Apply(modules, "task", "collect", [new("start", "import ".Length, literal.Length)]);
        Assert.Equal("import 'collect'", renamed.Modules["start"].Source);
    }

    [Fact]
    public void RejectsStaleAndOverlappingDependencySpans()
    {
        var original = Modules();
        var first = new ScriptModuleReference("start", Importer.IndexOf("\"task\"", StringComparison.Ordinal), 6);
        foreach (ScriptModuleReference[] invalid in new ScriptModuleReference[][] {
            [first, first], [first with { Start = int.MaxValue }], [first with { Length = 4 }], [first with { Module = "missing" }]
        })
            Assert.Throws<InvalidOperationException>(() => ScriptModuleRename.Apply(original, "task", "renamed", invalid));
    }

    [Theory]
    [InlineData("//xlsq/scripts/nested/Renamed.js")]
    [InlineData("//xlsq/scripts/nested/renamed.js/details.txt")]
    public void CommitRejectsCollisionWithAnExistingPackageFile(string path)
    {
        var original = Modules();
        var snapshot = Book(Sheet("Data")).WithScriptModules(original)
            .WithPackageFiles(new VirtualFileSet([new(path, [1])]));
        Assert.Throws<ArgumentException>(() => ScriptModuleRename.Validate(original, "task", "renamed", snapshot.PackageFiles));
        using var session = new DocumentSession(snapshot);
        var renamed = ScriptModuleRename.Apply(original, "task", "renamed", []);
        Assert.Throws<ArgumentException>(() => session.Execute(new UpdateScriptModulesCommand(renamed)));
        Assert.Same(original, session.Snapshot.ScriptModules);
    }
}
