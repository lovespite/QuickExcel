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
        quickxl-cli run SCRIPT [--input INPUT.xlsx] [--out NEW.xlsx] [--report NEW.jsonl]
          SCRIPT is a .js or .ts file. TypeScript is type-checked before execution.
          --safe-scope DIR grants file access in an existing local directory, relative or absolute.
          --allow-host HOST grants network access to that exact host. Repeat for additional hosts.
          Without --input, main(workbook, host) receives null for workbook.
          Use host.createWorkbook() to create a blank workbook. Return a workbook to select it for --out.
          By default --out uses the input workbook or, without input, the sole created workbook.
          await workbook.saveAs("name.xlsx") selects a snapshot and filename. --out overrides the filename.
          Without --out, the filename is relative to the input directory or, without input, the working directory.
          Without --out or saveAs("name.xlsx"), no main workbook is published.
        quickxl-cli run [INPUT.xlsx] --script SCRIPT [--out NEW.xlsx] [--report NEW.jsonl]
          This form requires --permissions for extra access. Use an absolute directory for --safe-scope.
          In either form, an explicit --permissions list (fs, network or fs,network) must match the grants.
        Exit codes: 0 success, 1 execution or workbook failure, 2 configuration/report error, 3 cancelled.
        """;

    internal static int Run(string[] args)
    {
        Console.OutputEncoding = new UTF8Encoding(false);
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
            var access = new AutomationActionAccess(job.Scope, job.Input, job.Output) { ConsoleOutput = PrintScriptLine };
            string status = "ok", stage = "OpenFailed";
            string? error = null;
            string? publishedPath = null;
            try
            {
                cancellation.Token.ThrowIfCancellationRequested();
                publishedPath = Execute(job, access, settings.ScriptNetwork, cancellation.Token, ref stage);
                if (publishedPath is not null && job.Output is null) Console.Error.WriteLine($"Published {publishedPath}");
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                var cancelled = cancellation.IsCancellationRequested;
                status = cancelled ? "cancelled" : "failed";
                error = cancelled ? "Cancelled" : ex switch
                {
                    WorkbookFileConflictException => "OutputConflict",
                    ScriptCompilationException => "CompilationFailed",
                    ScriptRuntimeFailureException runtime => runtime.Code,
                    OperationCanceledException => "ActionTimeout",
                    TimeoutException => "ActionTimeout",
                    WorkbookCompatibilityException => "UnsupportedWorkbook",
                    _ => stage
                };
                Console.Error.WriteLine($"{job.Input ?? "run"} [{error}] {ex.Message}");
                if (ex is ScriptCompilationException compilation)
                {
                    foreach (var diagnostic in compilation.Diagnostics)
                    {
                        var file = diagnostic.Module is null or "external" ? job.ScriptPath : diagnostic.Module;
                        var position = diagnostic.Line is null ? "" : $"({diagnostic.Line},{diagnostic.Column})";
                        var prefix = diagnostic.Code.ValueKind == System.Text.Json.JsonValueKind.Number ? "TS" : "";
                        Console.Error.WriteLine($"{file}{position}: {prefix}{diagnostic.Code}: {diagnostic.Message}");
                    }
                }
            }
            if (report is not null)
            {
                var row = new JsonObject
                {
                    ["input"] = job.Input, ["output"] = access.OutputPath, ["status"] = status,
                    ["workbookPublished"] = publishedPath is not null, ["fileEffects"] = access.FileEffects,
                    ["httpEffects"] = access.HttpPossiblySent ? "possiblySent" : "none"
                };
                if (error is not null) row["errorCode"] = error;
                report.WriteLine(row.ToJsonString());
            }
            Console.WriteLine($"selected=1 published={(publishedPath is null ? 0 : 1)} failed={(status == "failed" ? 1 : 0)} cancelled={cancellation.IsCancellationRequested}");
            return cancellation.IsCancellationRequested ? 3 : error is null ? 0 : 1;
        }
        catch (Exception ex) when (ex is not OutOfMemoryException) { Console.Error.WriteLine(ex.Message); return 2; }
        finally { Console.CancelKeyPress -= Cancel; }
    }

    private static void PrintScriptLine(bool stderr, string text)
    {
        var writer = stderr ? Console.Error : Console.Out;
        var line = new StringBuilder();
        var bytes = 0;
        foreach (var rune in text.EnumerateRunes())
        {
            bytes += rune.Utf8SequenceLength;
            if (bytes > QuickExcel.ScriptContracts.WorkerProtocol.MaxLogBytes) break;
            // Do not forward terminal escape sequences from workbook data.
            if (!Rune.IsControl(rune) || rune.Value is '\n' or '\t') line.Append(rune);
        }
        writer.WriteLine(line.ToString());
        writer.Flush();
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

    private static string? Execute(AutomationJob job, AutomationActionAccess access,
        ScriptNetworkOptions network, CancellationToken token, ref string stage)
    {
        if (File.Exists(job.Output) || Directory.Exists(job.Output)) throw new WorkbookFileConflictException();
        if (job.Output is not null) TypedWorkbookStorage.CheckDirectoryWriteAccess(job.Output);
        var storage = new TypedWorkbookStorage();
        if (job.Input is not null) TypedWorkbookStorage.CheckWriteAccess(job.Input);
        using var input = job.Input is null ? null : storage.AcquireReadOnlyFile(job.Input);
        // The Action needs a session even when main receives no workbook.
        var snapshot = job.Input is null
            ? new WorkbookSnapshot(Guid.NewGuid(), 0, ExcelDateSystem.Windows1900, [new(SheetId.New(), "Sheet1")], textCompatibilityVersion: 2)
            : storage.Open(job.Input, token);
        if (snapshot.FileState is { } state && (state.FormulaReadOnly || state.CompatibilityIssues.Length != 0))
            throw new WorkbookCompatibilityException(state.CompatibilityIssues.DefaultIfEmpty(WorkbookFileState.FormulaReadOnlyMessage));
        if (TypedWorkbookStorage.RequiresScriptContainer(snapshot)) throw new InvalidDataException("Expected a script-free XLSX workbook.");
        stage = "ActionFailed";
        using var document = new WorkbookDocument(snapshot.WithScriptModules(job.Modules),
            new(storage, new WorkbookCalculator(new ScriptWorkerRuntimeFactory()), new ScriptWorkerActionExecutor(automation: access, autoFit: QuickExcel.Rendering.Skia.SkiaAutoFit.Create)));
        document.Session.Network.Configure(network);
        document.Session.Network.Authorize = (requested, _) => requested.SequenceEqual(job.Hosts);
        document.EnableScriptsAndCalculate(token);
        document.RunAction("external", token);
        stage = "SaveFailed";
        if (access.OutputPath is not { } output) return null;
        if (File.Exists(output) || Directory.Exists(output)) throw new WorkbookFileConflictException();
        var saved = access.OutputSnapshot ?? (job.Input is not null ? document.Snapshot :
            throw new InvalidOperationException("--out requires a workbook. Create one with host.createWorkbook(). If you create several, return the workbook to publish from main."));
        if (saved.DocumentId == snapshot.DocumentId)
        {
            if (!ReferenceEquals(saved.ScriptModules, job.Modules))
                throw new InvalidOperationException("Changes to script modules or bindings require XLSQ.");
            saved = saved.WithScriptModules(snapshot.ScriptModules);
        }
        if (TypedWorkbookStorage.RequiresScriptContainer(saved))
            throw new InvalidOperationException("Workbook scripts, storage and package files require XLSQ.");
        using var result = new WorkbookDocument(saved,
            new(storage, new WorkbookCalculator(new ScriptWorkerRuntimeFactory())));
        stage = "CalculationFailed";
        if (!result.Calculate(token, forceFull: true) || result.Snapshot.Sheets.Any(s => s.Cells.Values.Any(c =>
            c.Content.Kind == CellContentKind.Formula && c.Calculation?.State is not (CalculationState.Fresh or CalculationState.Error))))
            throw new InvalidOperationException("Workbook calculation did not complete.");
        stage = "SaveFailed";
        storage.SaveChecked(output, result.Snapshot, false, new(null), token);
        return output;
    }
}
