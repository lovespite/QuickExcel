using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.ScriptContracts;

namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private bool CanRenameScriptModule => !Document.IsReadOnly && Document.Snapshot.ScriptModules.CanExecute && _scriptCancellation is null &&
        _scriptPage is { Browser.IsReady: true, Drafts.IsReadOnly: false, Drafts.Failed: false } && _scriptDocument == Document.Session.SessionId;

    private async Task RenameScriptModuleAsync(string id)
    {
        if (!CanRenameScriptModule || _scriptPage is not { } page) return;
        var document = Document;
        var original = document.Snapshot.ScriptModules;
        if (!original.Modules.TryGetValue(id, out var module)) return;
        var isAction = original.Bindings.Contains(new ScriptBinding(id, "actions"));
        var dialog = new FieldsDialog(UiText.Get("重命名模块"))
            .Note(UiText.Format($"当前文件：{module.Path}"))
            .Text("id", UiText.Get("模块逻辑 ID"), id)
            .Note(UiText.Get("修改逻辑 ID 会同步重命名源文件，并更新脚本中的模块引用。"));
        if (isAction)
            dialog.Text("actionName", UiText.Get("操作显示名称（留空时使用逻辑 ID）"), module.ActionDisplayName);
        if (original.ScriptApiVersion == 4 && original.Bindings.Contains(new ScriptBinding(id, "formula-functions")))
            dialog.Note(UiText.Get("更改逻辑 ID 会改变自动命名的 UDF 函数前缀。请同步更新使用这些函数的公式。"));
        if (original.Signature is not null)
            dialog.Note(UiText.Get("重命名后需要重新签署脚本。"));

        string NewId() => dialog.String("id").Trim();
        string DisplayNameInput() => isAction ? dialog.String("actionName") : "";
        dialog.Validate = () =>
        {
            ScriptModuleRename.Validate(original, id, NewId(), document.Snapshot.PackageFiles);
            _ = SetActionDisplayName(original, id, DisplayNameInput());
        };
        if (!await ShowOwnedAsync<bool>(dialog, _scriptWindow)) return;
        var newId = NewId();
        var displayName = DisplayNameInput();
        if (newId == id && displayName == module.ActionDisplayName) return;
        void CheckCurrent(ScriptModuleSet expected)
        {
            if (!ReferenceEquals(page, _scriptPage) || !ReferenceEquals(document, Document) ||
                !ReferenceEquals(expected, document.Snapshot.ScriptModules))
                throw new InvalidOperationException(UiText.Get("脚本模块已变化，请重新打开重命名窗口。"));
        }

        CheckCurrent(original);
        await using var hold = page.HoldEdits();
        if (!await CommitEditorsAsync()) return;
        var current = document.Snapshot.ScriptModules;
        CheckCurrent(current);
        var next = current;
        if (newId != id)
        {
            if (BuiltInLibraryIdentity.EntryDefinitions.ContainsKey(newId) && (await page.GetModuleReferencesAsync(newId)).Count != 0)
            {
                var message = UiText.Format($"脚本已引用内置库“{newId}”。请为模块选择其他逻辑 ID。");
                if (_scriptStatus is not null) _scriptStatus.Text = message;
                throw new InvalidOperationException(message);
            }
            var references = await page.GetModuleReferencesAsync(id);
            next = ScriptModuleRename.Apply(current, id, newId, references);
        }
        next = SetActionDisplayName(next, newId, displayName);
        CheckCurrent(current);
        _workspace.Editor.Execute(new UpdateScriptModulesCommand(next));
        if (_selectedModule == id) _selectedModule = newId;
        await RefreshScriptPageAfterMutationAsync();
        Synchronize(); RefreshScriptChrome();
    }

    private static ScriptModuleSet SetActionDisplayName(ScriptModuleSet modules, string id, string displayName)
    {
        var module = modules.Modules[id];
        if (module.ActionDisplayName == displayName) return modules;
        return new(modules.Modules.SetItem(id, module with { ActionDisplayName = displayName }),
            modules.EntryModules, modules.Revision, modules.BindingRevision, modules.ScriptApiVersion, modules.Bindings);
    }
}
