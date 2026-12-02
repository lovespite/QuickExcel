using System.Globalization;
using System.Text;
using QuickExcel.Domain;

namespace QuickExcel.Core;

/// <summary>UTF-16 span of a quoted module specifier in the indicated module's source.</summary>
public sealed record ScriptModuleReference(string Module, int Start, int Length);

public static class ScriptModuleRename
{
    public static void Validate(ScriptModuleSet current, string oldId, string newId, VirtualFileSet? files = null)
    {
        if (!current.CanExecute) throw new InvalidOperationException(MessageText.Get(ScriptModuleSet.MigrationMessage));
        if (!current.Modules.TryGetValue(oldId, out var module)) throw new ArgumentException(MessageText.Get("找不到要重命名的模块。"));
        if (oldId == newId) return;
        if (!ScriptModuleSet.IsValidModuleId(newId))
            throw new ArgumentException(MessageText.Get("模块 ID 须为 1–128 个英文字母、数字、下划线、连字符或点，且不能仅为 . 或 ..。"));
        if (current.Modules.ContainsKey(newId)) throw new ArgumentException(MessageText.Get("模块 ID 已存在。"));
        if (newId == "__console__" && current.Bindings.Any(b => b.Module == oldId && b.Kind == "actions"))
            throw new ArgumentException(MessageText.Get("此操作名称已由脚本控制台使用。"));
        var path = RenamedPath(module, newId);
        if (path.Length > 240) throw new ArgumentException(MessageText.Get("重命名后的模块文件路径超过 240 个字符。"));
        if (current.Modules.Any(p => p.Key != oldId && Conflicts(path, p.Value.Path)))
            throw new ArgumentException(MessageText.Get("重命名后的文件路径与其他模块冲突。"));
        if (files is not null) CheckPackagePath(path, files);
    }

    /// <summary>The editor's JS/TS parser supplies static dependency spans from a synchronized draft.
    /// Resolve every span against that exact source before submitting one UpdateScriptModulesCommand.</summary>
    public static ScriptModuleSet Apply(ScriptModuleSet current, string oldId, string newId,
        IReadOnlyList<ScriptModuleReference> references)
    {
        Validate(current, oldId, newId);
        if (oldId == newId) return current;
        var modules = current.Modules.ToBuilder();
        foreach (var group in references.GroupBy(r => r.Module, StringComparer.Ordinal))
        {
            if (!modules.TryGetValue(group.Key, out var module)) throw InvalidReference();
            var source = module.Source;
            var output = new StringBuilder(source.Length);
            var copied = 0;
            foreach (var span in group.OrderBy(r => r.Start))
            {
                if (span.Start < copied || span.Length < 2 || span.Start > source.Length - span.Length ||
                    !MatchesLiteral(source.AsSpan(span.Start, span.Length), oldId)) throw InvalidReference();
                output.Append(source, copied, span.Start - copied);
                output.Append(source[span.Start]).Append(newId).Append(source[span.Start]);
                if (output.Length > 1024 * 1024) throw SourceLimit();
                copied = span.Start + span.Length;
            }
            output.Append(source, copied, source.Length - copied);
            modules[group.Key] = module with { Source = output.ToString() };
        }
        if (modules.Values.Sum(m => (long)Encoding.UTF8.GetByteCount(m.Source)) > 1024 * 1024) throw SourceLimit();
        var renamed = modules[oldId];
        modules.Remove(oldId);
        modules.Add(newId, renamed with { Path = RenamedPath(renamed, newId) });
        return new(modules, current.EntryModules.Select(id => id == oldId ? newId : id), current.Revision, current.BindingRevision,
            current.ScriptApiVersion, current.Bindings.Select(b => b.Module == oldId ? b with { Module = newId } : b));
    }

    private static string RenamedPath(ScriptModule module, string newId) => module.Path[..(module.Path.LastIndexOf('/') + 1)] +
        newId + (module.Language == ScriptLanguage.TypeScript ? ".ts" : ".js");

    internal static void CheckPackagePaths(ScriptModuleSet previous, ScriptModuleSet next, VirtualFileSet files)
    {
        if (files.Entries.Count == 0) return;
        foreach (var (id, module) in next.Modules)
        {
            if (previous.Modules.TryGetValue(id, out var prior) && prior.Path == module.Path) continue;
            CheckPackagePath(module.Path, files);
        }
    }

    private static void CheckPackagePath(string modulePath, VirtualFileSet files)
    {
        var path = "//xlsq/" + modulePath;
        if (files.Entries.Values.Any(entry => path.Equals(entry.Path, StringComparison.OrdinalIgnoreCase) ||
            entry.Path.StartsWith(path + "/", StringComparison.OrdinalIgnoreCase) ||
            !entry.IsDirectory && path.StartsWith(entry.Path + "/", StringComparison.OrdinalIgnoreCase)))
            throw new ArgumentException(MessageText.Get("模块文件路径与工作簿中的虚拟文件冲突。"));
    }

    private static bool Conflicts(string path, string other) => path.Equals(other, StringComparison.OrdinalIgnoreCase) ||
        path.StartsWith(other + "/", StringComparison.OrdinalIgnoreCase) || other.StartsWith(path + "/", StringComparison.OrdinalIgnoreCase);

    private static InvalidOperationException InvalidReference() => new(MessageText.Get("模块引用与当前源码不一致。请重新打开脚本编辑器后重试。"));
    private static ArgumentException SourceLimit() => new(MessageText.Get("脚本总量不能超过 1 MiB。"));

    // IDs are ASCII. Verify the literal without interpreting any surrounding script.
    private static bool MatchesLiteral(ReadOnlySpan<char> literal, string id)
    {
        if (literal[0] is not ('\'' or '"' or '\x60') || literal[^1] != literal[0]) return false;
        var body = literal[1..^1];
        if (body.SequenceEqual(id)) return true;
        var read = 0;
        for (var i = 0; i < body.Length; i++)
        {
            var ch = body[i];
            if (ch == '\\')
            {
                if (++i == body.Length) return false;
                ch = body[i];
                if (ch is '\r' or '\n' or '\u2028' or '\u2029')
                {
                    if (ch == '\r' && i + 1 < body.Length && body[i + 1] == '\n') i++;
                    continue;
                }
                if (ch is 'x' or 'u')
                {
                    var start = i + 1;
                    var length = ch == 'x' ? 2 : 4;
                    var braced = ch == 'u' && start < body.Length && body[start] == '{';
                    if (braced)
                    {
                        start++;
                        length = body[start..].IndexOf('}');
                    }
                    if (length <= 0 || length > body.Length - start ||
                        !int.TryParse(body.Slice(start, length), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var scalar) ||
                        scalar is < 0 or > 127) return false;
                    ch = (char)scalar;
                    i = start + length - (braced ? 0 : 1);
                }
                else if (ch is 'b' or 'f' or 'n' or 'r' or 't' or 'v' || char.IsAsciiDigit(ch)) return false;
            }
            if (read >= id.Length || ch != id[read++]) return false;
        }
        return read == id.Length;
    }
}
