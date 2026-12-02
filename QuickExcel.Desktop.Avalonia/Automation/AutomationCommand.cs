using System.Text;
using System.Text.Json.Nodes;
using QuickExcel.Calculation;
using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.Presentation;
using QuickExcel.Runtime;
using QuickExcel.Storage;

namespace QuickExcel.Desktop.Avalonia;

internal static class AutomationCommand
{
    private const string Help = """
        quickxl-cli run INPUT.xlsx --script ACTION.js [--out NEW.xlsx]
          Without --out, call await workbook.saveAs("name.xlsx") to save beside INPUT.xlsx.
        quickxl-cli batch INPUT_DIR --script ACTION.js --out-dir EXISTING_DIR [--pattern "*.xlsx"]
        Both commands accept [--report NEW.jsonl] [--permissions network,fs]
          network requires one or more --allow-host HOST options
          fs requires --safe-scope ABSOLUTE_LOCAL_DIRECTORY
        Exit codes: 0 success, 1 workbook failures, 2 configuration/report error, 3 cancelled.
        """;

    internal static int Run(string[] args)
    {
        if (args is ["--version"]) { Console.WriteLine(typeof(Program).Assembly.GetName().Version!.ToString(3)); return 0; }
        if (args is ["--help"] or ["-h"]) { Console.WriteLine(Help); return 0; }
        using var cancellation = new CancellationTokenSource();
        void Cancel(object? sender, ConsoleCancelEventArgs e) { e.Cancel = true; cancellation.Cancel(); }
        Console.CancelKeyPress += Cancel;
        try
        {
            var job = AutomationJob.Parse(args);
            var settings = ReadSettings();
            if (job.Hosts.Length != 0 && !settings.ScriptNetwork.AllowNetwork)
                throw new InvalidOperationException("Network access is disabled in QuickExcel settings.");
            using var report = job.Report is null ? null : new StreamWriter(
                new FileStream(job.Report, FileMode.CreateNew, FileAccess.Write, FileShare.Read), new UTF8Encoding(false)) { AutoFlush = true };
            if (job.Report is not null) job.Scope?.ProtectExisting(job.Report);
            int published = 0, failed = 0;
            foreach (var file in job.Files)
            {
                if (cancellation.IsCancellationRequested) break;
                var access = new AutomationActionAccess(job.Scope, file.Input, file.Output);
                string status = "ok", stage = "OpenFailed";
                string? error = null;
                try
                {
                    ProcessFile(file, job, access, settings.ScriptNetwork, cancellation.Token, ref stage);
                    published++;
                    if (file.Output is null) Console.Error.WriteLine($"Published {access.OutputPath}");
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    var cancelled = cancellation.IsCancellationRequested;
                    status = cancelled ? "cancelled" : "failed";
                    error = cancelled ? "Cancelled" : ex switch
                    {
                        WorkbookFileConflictException => "OutputConflict",
                        ScriptRuntimeFailureException runtime => runtime.Code,
                        OperationCanceledException => "ActionTimeout",
                        TimeoutException => "ActionTimeout",
                        WorkbookCompatibilityException => "UnsupportedWorkbook",
                        _ => stage
                    };
                    Console.Error.WriteLine($"{file.Input} [{error}] {ex.Message}");
                    if (!cancelled) failed++;
                }
                var row = new JsonObject
                {
                    ["input"] = file.Input, ["output"] = access.OutputPath, ["status"] = status,
                    ["workbookPublished"] = status == "ok", ["fileEffects"] = access.FileEffects,
                    ["httpEffects"] = access.HttpPossiblySent ? "possiblySent" : "none"
                };
                if (error is not null) row["errorCode"] = error;
                report?.WriteLine(row.ToJsonString());
                if (status == "ok") job.Scope?.ProtectExisting(access.OutputPath!);
            }
            Console.WriteLine($"selected={job.Files.Length} published={published} failed={failed} cancelled={cancellation.IsCancellationRequested}");
            return cancellation.IsCancellationRequested ? 3 : failed == 0 ? 0 : 1;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException) { Console.Error.WriteLine(ex.Message); return 2; }
        finally { Console.CancelKeyPress -= Cancel; }
    }

    private static DesktopPreferences ReadSettings()
    {
        var legacy = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "QuickExcel");
        var data = Path.Combine(legacy, "Avalonia");
        if (DesktopSettingsMigration.ImportOnce(legacy, data) is { } failure) throw new InvalidDataException(failure);
        var settings = new DesktopSettings(Path.Combine(data, "settings.json"));
        settings.Load();
        if (settings.Error is not null) throw new InvalidDataException(settings.Error);
        ScriptExecutionPolicy.Current.UserSetting = settings.Value.DisableScripts;
        ScriptExecutionPolicy.Current.RequireEnabled();
        return settings.Value;
    }

    private static void ProcessFile(AutomationInput file, AutomationJob job, AutomationActionAccess access,
        ScriptNetworkOptions network, CancellationToken token, ref string stage)
    {
        if (File.Exists(file.Output) || Directory.Exists(file.Output)) throw new WorkbookFileConflictException();
        TypedWorkbookStorage.CheckDirectoryWriteAccess(file.Output ?? file.Input);
        var storage = new TypedWorkbookStorage();
        TypedWorkbookStorage.CheckWriteAccess(file.Input);
        using var input = storage.AcquireReadOnlyFile(file.Input);
        var snapshot = storage.Open(file.Input, token);
        if (snapshot.FileState is { } state && (state.FormulaReadOnly || state.CompatibilityIssues.Length != 0))
            throw new WorkbookCompatibilityException(state.CompatibilityIssues.DefaultIfEmpty(WorkbookFileState.FormulaReadOnlyMessage));
        if (TypedWorkbookStorage.RequiresScriptContainer(snapshot)) throw new InvalidDataException("Expected a script-free XLSX workbook.");
        stage = "ActionFailed";
        using var document = new WorkbookDocument(snapshot.WithScriptModules(job.Modules),
            new(storage, new WorkbookCalculator(new ScriptWorkerRuntimeFactory()), new ScriptWorkerActionExecutor(automation: access)));
        document.Session.Network.Configure(network);
        document.Session.Network.Authorize = (requested, _) => requested.SequenceEqual(job.Hosts);
        try
        {
            document.EnableScriptsAndCalculate(token);
            document.RunAction("external", token);
        }
        finally
        {
            foreach (var line in document.Session.ConsoleEntries) Console.Error.WriteLine(line.Text);
        }
        stage = "SaveFailed";
        var output = access.OutputPath ?? throw new InvalidOperationException("Without --out, call await workbook.saveAs(\"name.xlsx\").");
        if (File.Exists(output) || Directory.Exists(output)) throw new WorkbookFileConflictException();
        var saved = access.OutputSnapshot ?? document.Snapshot;
        if (!ReferenceEquals(saved.ScriptModules, job.Modules))
            throw new InvalidOperationException("Changes to script modules or bindings require XLSQ.");
        // Calculate exactly the workbook captured by saveAs, including edits made before the call.
        using var result = new WorkbookDocument(saved.WithScriptModules(snapshot.ScriptModules),
            new(storage, new WorkbookCalculator(new ScriptWorkerRuntimeFactory())));
        stage = "CalculationFailed";
        if (!result.Calculate(token, forceFull: true) || result.Snapshot.Sheets.Any(s => s.Cells.Values.Any(c =>
            c.Content.Kind == CellContentKind.Formula && c.Calculation?.State is not (CalculationState.Fresh or CalculationState.Error))))
            throw new InvalidOperationException("Workbook calculation did not complete.");
        stage = "SaveFailed";
        storage.SaveChecked(output, result.Snapshot, false, new(null), token);
    }
}
