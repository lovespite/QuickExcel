using System.Text.Json;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.VisualTree;
using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Desktop.Avalonia;

public sealed partial class MainWindow
{
    private async Task CheckScriptRenameAsync(Func<object, Task<JsonElement>> test, Func<string, Task> select,
        Action<bool, string> check)
    {
        const string action = "// JavaScript\r\nimport { value } from 'utility';\r\nexport function main(w) { w.getActiveCell().setValue(value); }\r\n";
        const string typescript = "import 'dayjs';\r\nconst message = 'utility';\r\nexport { value } from \"utility\";\r\n";
        _workspace.New();
        _workspace.Editor.Execute(new UpdateScriptModulesCommand(new(new Dictionary<string, ScriptModule>
        {
            ["main"] = new("scripts/main.js", "export function main() {}"),
            ["importRecords"] = new("scripts/import.js", action),
            ["utility"] = new("scripts/utility.js", "export const value = 1;"),
            ["barrel"] = new("scripts/barrel.ts", typescript, ScriptLanguage.TypeScript),
        }, ["main", "importRecords"], scriptApiVersion: 4,
            bindings: [new("main", "initialization"), new("importRecords", "actions")])));
        await OpenScriptsAsync();
        async Task Rename(Action<FieldsDialog> fill)
        {
            _dialogDriver = window =>
            {
                fill((FieldsDialog)window);
                window.GetVisualDescendants().OfType<Button>().Single(b => Equals(b.Content, UiText.Get("确定")))
                    .RaiseEvent(new RoutedEventArgs(Button.ClickEvent));
                return Task.CompletedTask;
            };
            _renameScriptMenu!.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent)); await _operation;
        }

        await select("utility");
        await test(new Dictionary<string, object?> { ["action"] = "edit", ["module"] = "utility", ["text"] = "export const value = 7;" });
        await Rename(dialog => ((TextBox)dialog.Input("id")).Text = "shared");
        var modules = Document.Snapshot.ScriptModules;
        check(_selectedModule == "shared" && _scriptFileTab!.Text == "shared.js" &&
            _scriptModuleGroups.Single(g => g.Kind is null).Picker.SelectedItem as string == "shared" &&
            modules.Modules["shared"].Source == "export const value = 7;",
            "File > Rename flushes the active Monaco draft and selects the renamed file and logical ID");
        check(modules.Modules["importRecords"].Source == action.Replace("from 'utility'", "from 'shared'") &&
            modules.Modules["barrel"].Source == typescript.Replace("from \"utility\"", "from \"shared\""),
            "Renaming preserves CRLF, updates both JavaScript imports and TypeScript re-exports, and leaves ordinary strings intact");
        await Rename(dialog => ((TextBox)dialog.Input("id")).Text = "dayjs");
        check(ReferenceEquals(modules, Document.Snapshot.ScriptModules) && _scriptStatus!.Text!.Contains("dayjs") &&
            _scriptPage!.Drafts.Models.ContainsKey("shared") && _selectedModule == "shared",
            "Renaming cannot redirect an existing import of a bundled library to the renamed workbook module");
        await select("importRecords");
        await Rename(dialog =>
        {
            check(dialog.String("id") == "importRecords" && dialog.String("actionName") == "",
                "The rename dialog shows the logical ID independently of the existing import.js filename");
            ((TextBox)dialog.Input("actionName")).Text = "导入核查记录";
        });
        modules = Document.Snapshot.ScriptModules;
        check(modules.Modules["importRecords"].Path == "scripts/import.js" && _scriptFileTab!.Text == "import.js" &&
            modules.GetActionDisplayName("importRecords") == "导入核查记录",
            "Editing the Action name alone preserves its existing filename and logical ID");
        if (DesktopServices.SupportsScripts)
        {
            await ApplyScriptsAsync();
            var descriptor = _availableScriptActions.Single(a => a.Name == "importRecords");
            _automationSearch.Text = "核查";
            check(_automationActions.Items.Cast<ScriptActionDescriptor>().SequenceEqual([descriptor]) &&
                _automationActions.ItemTemplate!.Build(descriptor) is StackPanel row &&
                row.Children.OfType<TextBlock>().Select(t => t.Text).SequenceEqual(["导入核查记录", "importRecords"]),
                "The action picker searches by display name and shows both the label and stable ID");
            _automationSearch.Text = "importRecords";
            var menu = _scriptRunMenu!.Items.OfType<MenuItem>().Single();
            check(_automationActions.ItemCount == 1 && Equals(menu.Header, "导入核查记录 (importRecords)"),
                "The action picker also searches by ID and the Run menu shows the renamed action");
            menu.RaiseEvent(new RoutedEventArgs(MenuItem.ClickEvent)); await _operation;
            check(Document.GetCellValue(0, 0, 0) == "7", "The renamed Run menu entry invokes the original action through its stable ID");
        }
        await CloseScriptWindowAsync();
    }
}
