using System.Collections.Immutable;
using System.Text.Json;
using QuickExcel.Calculation;
using QuickExcel.Core;
using QuickExcel.Domain;
using QuickExcel.ScriptContracts;
using QuickExcel.Scripting;
using QuickExcel.Storage;
using static QuickExcel.Runtime.SelectedFileSystem;

namespace QuickExcel.Runtime;

internal sealed partial class ScriptUserFiles
{
    private readonly FileReadBudget _workbookReadBudget = new(cancellation);
    private readonly ScriptModelAdapter.CellBudget _workbookCellBudget = new();
    private sealed record MemoryBook(WorkbookDocument Document, ScriptModelAdapter Model)
    {
        internal bool Failed;
    }
    private readonly Dictionary<string, MemoryBook> _memoryBooks = [];

    private static WorkbookSnapshot BlankWorkbook(bool xlsq = false) =>
        new(Guid.NewGuid(), 0, ExcelDateSystem.Windows1900,
            [new WorksheetSnapshot(SheetId.New(), "Sheet1")], textCompatibilityVersion: 2,
            scriptModules: xlsq ? ScriptModuleSet.Single("", ScriptModuleSet.CurrentApiVersion) : null);

    private static WorkbookDocument PrivateDocument(WorkbookSnapshot snapshot) =>
        new(snapshot, new(new TypedWorkbookStorage(), new WorkbookCalculator(new ScriptWorkerRuntimeFactory())));

    private ScriptModelAdapter DraftModel(WorkbookDocument document)
    {
        var model = ScriptWorkbookModel.ForFileDraft(document, () =>
        {
            cancellation.ThrowIfCancellationRequested();
            _ = request.Model!.View; // The owning Action must still be authorized.
        });
        return new(request, cancellation, model, _workbookCellBudget, autoFit);
    }

    private string CreateMemoryWorkbook()
    {
        var id = Id();
        var document = PrivateDocument(BlankWorkbook());
        try { _memoryBooks.Add(id, new(document, DraftModel(document))); }
        catch { document.Dispose(); throw; }
        return id;
    }

    private WorkbookSnapshot MemorySnapshot(string id)
    {
        _ = request.Model!.View;
        if (!_memoryBooks.TryGetValue(id, out var book)) throw new UserFileError("InvalidReference", "Workbook handle expired.");
        if (book.Failed) throw new UserFileError("TransactionAborted", "Workbook draft was discarded.");
        return book.Document.Snapshot;
    }

    private WorkbookDocument LoadWorkbook(OpenFile file, bool keep)
    {
        var path = file.Entry.Target.Path;
        file.Data.Position = 0;
        var snapshot = keep ? TypedWorkbookStorage.ReadSelectedWorkbook(file.Data, path, _workbookReadBudget)
            : BlankWorkbook(TypedWorkbookStorage.IsXlsq(path));
        // Even a read grant needs private calculation commits. The broker gates every write
        // using the selected entry, and this private document never enables workbook scripts.
        return PrivateDocument(snapshot);
    }

    private MemoryStream EncodeWorkbook(WorkbookSnapshot snapshot, Entry target, string? copyType = null)
    {
        var bytes = TypedWorkbookStorage.WriteSelectedWorkbook(snapshot, target.Target.Path, cancellation, copyType);
        if (Reserved() + bytes.Length > DraftLimit) throw UserFileError.Limit();
        return new MemoryStream(bytes, writable: false);
    }

    private readonly Dictionary<string, Func<ImmutableArray<VirtualFileEdit>, WorkbookSnapshot>> _pendingCopies = [];

    private string BeginSaveAs(JsonElement args)
    {
        if (_pendingCopies.Count >= 16) throw UserFileError.Limit();
        var id = Id();
        if (args.GetArrayLength() == 1)
        {
            var snapshot = MemorySnapshot(args[0].GetString()!);
            _pendingCopies.Add(id, edits => edits.IsEmpty ? snapshot : throw UserFileError.Invalid());
        }
        else if (args.GetArrayLength() == 0 && automation is not { HasInput: false })
            _pendingCopies.Add(id, request.BeginSaveAs(cancellation));
        else throw UserFileError.Invalid();
        return id;
    }

    private static WorkbookSnapshot CaptureCopy(Func<ImmutableArray<VirtualFileEdit>, WorkbookSnapshot> capture, JsonElement fileEdits)
    {
        if (fileEdits.ValueKind != JsonValueKind.Array) throw UserFileError.Invalid();
        if (fileEdits.GetArrayLength() > VirtualFileProtocol.MaxEntries) throw UserFileError.Limit();
        var edits = fileEdits.Deserialize(WorkerProtocol.TypeInfo<VirtualEdit[]>()) ?? throw UserFileError.Invalid();
        VirtualFileProtocol.ValidateEdits(edits);
        if (edits.Any(e => !e.Path.StartsWith("//xlsq/", StringComparison.Ordinal))) throw UserFileError.Invalid();
        return capture(ScriptWorkerActionExecutor.DecodeFileEdits(edits));
    }

    private void SaveOutputAs(JsonElement args)
    {
        if (automation is null) throw new UserFileError("UnsupportedApi", "Saving by filename requires quickxl-cli.");
        if (args.GetArrayLength() != 3 || args[0].GetString() is not { } name ||
            args[1].GetString() is not { } source || !_pendingCopies.Remove(source, out var capture))
            throw UserFileError.Invalid();
        automation.StageOutput(name, CaptureCopy(capture, args[2]));
    }

    private void SaveAs(string targetId, JsonElement args)
    {
        if (args.GetArrayLength() != 4 || args[1].GetString() is not ("xlsx" or "xlsq") ||
            args[3].ValueKind != JsonValueKind.Array) throw UserFileError.Invalid();
        var sourceId = args[2].GetString() ?? throw UserFileError.Invalid();
        _pendingCopies.Remove(sourceId, out var capture);
        if (!_entries.TryGetValue(targetId, out var target) || target.Directory)
            throw new UserFileError("InvalidReference", "Expected a current file handle.");
        if (!target.CanWrite) throw UserFileError.Denied();
        using var chain = new Chain(target.Target.Path, target.Target.Parents);
        Verify(target, chain.Observe());
        RequireWriterAvailable(target);
        WorkbookSnapshot snapshot;
        if (capture is not null)
        {
            snapshot = CaptureCopy(capture, args[3]);
        }
        else
        {
            if (args[3].GetArrayLength() != 0) throw UserFileError.Invalid();
            if (!_streams.TryGetValue(sourceId, out var source) || source.Workbook is null)
                throw new UserFileError("InvalidReference", "Workbook handle expired.");
            if (source.Failed) throw new UserFileError("TransactionAborted", "Workbook draft was discarded.");
            if (SameTarget(source.Entry, target)) throw UserFileError.Conflict();
            snapshot = source.Workbook.Snapshot;
        }
        using var encoded = EncodeWorkbook(snapshot, target, args[1].GetString());
        PublishDraft(target, chain, encoded);
    }

    private ModelReply WorkbookModelCall(ModelCall call, JsonElement args)
    {
        if (args.ValueKind != JsonValueKind.Array || args.GetArrayLength() != 2) throw UserFileError.Invalid();
        var id = args[0].GetString() ?? throw UserFileError.Invalid();
        var operation = args[1];
        if (operation.ValueKind != JsonValueKind.Object || operation.EnumerateObject().Count() != 2 ||
            !operation.TryGetProperty("method", out var name) || name.ValueKind != JsonValueKind.String ||
            !operation.TryGetProperty("args", out var arguments) || arguments.ValueKind != JsonValueKind.Array)
            throw UserFileError.Invalid();
        var method = name.GetString()!;
        _memoryBooks.TryGetValue(id, out var book);
        _streams.TryGetValue(id, out var file);
        var model = book?.Model ?? file?.WorkbookModel ?? throw new UserFileError("InvalidReference", "Workbook handle expired.");
        if (book?.Failed == true || file?.Failed == true)
            throw new UserFileError("TransactionAborted", "Workbook draft was discarded.");
        // Memory books have the full object model, but no session storage or package files.
        if (book is not null && !ScriptCapabilities.Current.AllowsHost(method, arguments.GetArrayLength()))
            throw UserFileError.Unsupported();
        if (file is not null && !ScriptCapabilities.Current.AllowsSelectedHost(method, arguments.GetArrayLength()))
            throw new UserFileError("UnsupportedApi", "This operation is unavailable on a selected workbook.");
        var write = ScriptModelAdapter.IsWrite(method);
        void FailWrite()
        {
            if (!write) return;
            if (book is not null) book.Failed = true;
            if (file is not null) file.Failed = true;
        }
        try
        {
            if (file is not null)
            {
                var readsData = write ? method is "setApi:Range.copyFrom" or "setApi:RangeFormat.autofitColumns" or "setApi:RangeFormat.autofitRows"
                    : !IsWriteOnlyNavigation(method);
                if (write && !file.Entry.CanWrite || readsData && !file.Entry.CanRead)
                    throw UserFileError.Denied();
                if (method.StartsWith("getApi:", StringComparison.Ordinal) || method.StartsWith("setApi:", StringComparison.Ordinal))
                    Keys(arguments[0], "sheetId", "address", "side");
            }
            var operandIndex = method switch
            {
                "setApi:Range.copyFrom" => 0,
                "getApi:Range.getRangeEdge" or "getApi:Range.getExtendedRange" => 1,
                _ => -1
            };
            if (operandIndex >= 0 && arguments[1].GetArrayLength() > operandIndex &&
                arguments[1][operandIndex] is { ValueKind: JsonValueKind.Object } operand &&
                (!operand.TryGetProperty("selectedWorkbook", out var owner) || owner.ValueKind != JsonValueKind.String || owner.GetString() != id))
                throw new UserFileError("InvalidReference", "Range belongs to another workbook.");
            var revision = file?.Workbook!.Session.Revision;
            var reply = model.Call(call with { Request = operation });
            if (!reply.Ok) FailWrite();
            if (file is not null) file.Dirty |= file.Workbook!.Session.Revision != revision;
            return reply;
        }
        catch
        {
            FailWrite();
            throw;
        }
    }

    // Write-only opens start with a new document. Return only navigation and format
    // descriptors needed to reach write methods, never a previously stored cell or style.
    private static bool IsWriteOnlyNavigation(string method) => method is
        "sheet" or "sheets" or "active" or "getApi:Workbook.getFirstWorksheet" or "getApi:Workbook.getLastWorksheet" or
        "getApi:Worksheet.getNext" or "getApi:Worksheet.getPrevious" or
        "getApi:RangeFormat.getFont" or "getApi:RangeFormat.getProtection" or
        "getApi:RangeFormat.getBorders" or "getApi:RangeFormat.getRangeBorder";
}
