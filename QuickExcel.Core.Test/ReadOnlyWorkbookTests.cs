using System.Security.AccessControl;
using System.Security.Principal;
using QuickExcel.Calculation;
using QuickExcel.Domain;
using QuickExcel.Presentation;
using QuickExcel.Storage;
using static QuickExcel.Core.Test.M3CalculationTests;

namespace QuickExcel.Core.Test;

public sealed class ReadOnlyWorkbookTests : IDisposable
{
    private readonly string _directory = Path.Combine(AppContext.BaseDirectory, "test-data", "read-only-" + Guid.NewGuid().ToString("N"));
    private readonly TypedWorkbookStorage _storage = new();
    public ReadOnlyWorkbookTests() => Directory.CreateDirectory(_directory);
    public void Dispose() => Directory.Delete(_directory, true);
    private string PathFor(string name) => Path.Combine(_directory, name);
    private WorkbookWorkspace Create(TypedWorkbookStorage? storage = null)
    {
        storage ??= _storage;
        return new(new(storage, new WorkbookCalculator(new NoScripts())), new Files(storage));
    }
    private sealed class Files(TypedWorkbookStorage storage) : IWorkbookFileAccess
    {
        public IDisposable? AcquireExclusive(string path, bool allowMissing = false)
        {
            if (!allowMissing && !Path.GetExtension(path).Equals(".xlsq", StringComparison.OrdinalIgnoreCase)) TypedWorkbookStorage.CheckWriteAccess(path);
            return storage.AcquireExclusiveFile(path, allowMissing);
        }
        public IDisposable? AcquireReadOnly(string path) => storage.AcquireReadOnlyFile(path);
        public FileVersion ReadVersion(string path) => storage.ReadVersion(path);
        public OpenedWorkbook Open(string path, string? password = null) => new(storage.Open(path, default, password), storage.ReadVersion(path));
    }
    private string Seed(string name = "source.xlsq")
    {
        var path = Path.GetFullPath(PathFor(name));
        if (name.EndsWith(".csv")) File.WriteAllText(path, "42,hello\r\n");
        else _storage.Save(path, Book(Sheet("First", (0, 0, N(42))), Sheet("Second")));
        return path;
    }

    // Excel created the Agile fixture. The Standard fixture uses NPOI's AES-128
    // password verifier and key. Both open in desktop Excel with A2 evaluating to 42.
    [Theory]
    [InlineData("password-agile.xlsx")]
    [InlineData("password-standard.xlsx")]
    public async Task OpeningPasswordAllowsEditsAndProtectsEverySave(string name)
    {
        var source = PathFor(name);
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", name), source);
        using var workspace = Create();
        var previous = workspace.Document;
        Assert.False((await Assert.ThrowsAsync<WorkbookPasswordException>(() => workspace.OpenAsync(new(source)))).Incorrect);
        Assert.True((await Assert.ThrowsAsync<WorkbookPasswordException>(() => workspace.OpenAsync(new(source), password: "wrong"))).Incorrect);
        Assert.Same(previous, workspace.Document);
        Assert.False(workspace.IsBusy);
        await workspace.OpenAsync(new(source), password: "口令42!");
        Assert.False(workspace.IsReadOnly);
        var snapshot = workspace.Document.Snapshot;
        Assert.True(snapshot.FileState!.IsPasswordEncrypted);
        Assert.Equal("Budget", snapshot.Sheets[0].Name);
        Assert.Equal("Password fixture", snapshot.Sheets[0].GetCell(0, 0)!.Value.TextValue);
        Assert.Equal(42, snapshot.Sheets[0].GetCell(1, 0)!.Value.NumberValue);
        Assert.Equal(FileVersions.Read(source), workspace.Version);
        workspace.Editor.SetCell(0, 2, 0, "first edit");
        // These Excel-authored fixtures also contain unrelated unmodeled Excel metadata.
        await workspace.SaveAsync(new(source), discardUnsupported: true, overwriteOriginal: true);
        Assert.Throws<WorkbookPasswordException>(() => _storage.Open(source));
        Assert.Throws<WorkbookPasswordException>(() => _storage.Open(source, default, "wrong"));
        Assert.Equal("first edit", _storage.Open(source, default, "口令42!").Sheets[0].GetCell(2, 0)!.Value.TextValue);
        workspace.Editor.SetCell(0, 2, 0, "second edit");
        await workspace.SaveAsync(new(source));
        Assert.Equal("second edit", _storage.Open(source, default, "口令42!").Sheets[0].GetCell(2, 0)!.Value.TextValue);
        var original = File.ReadAllBytes(source);
        var copy = PathFor("copy.xlsx");
        await workspace.OpenAsync(new(source), readOnly: true, password: "口令42!");
        Assert.True(workspace.IsReadOnly);
        await workspace.SaveAsync(new(copy));
        Assert.False(workspace.IsReadOnly);
        Assert.Throws<WorkbookPasswordException>(() => _storage.Open(copy));
        Assert.True(_storage.Open(copy, default, "口令42!").FileState!.IsPasswordEncrypted);
        Assert.Equal(original, File.ReadAllBytes(source));
        await Assert.ThrowsAsync<InvalidOperationException>(() => workspace.SaveAsync(new(PathFor("plain.xlsq"))));
    }

    [Fact]
    public async Task CombinedProtectionRequiresBothPasswordsForInPlaceEditing()
    {
        var source = PathFor("combined.xlsx");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "password-combined.xlsx"), source);
        using var workspace = Create();
        await Assert.ThrowsAsync<WorkbookPasswordException>(() => workspace.OpenAsync(new(source), readOnly: true));
        await workspace.OpenAsync(new(source), password: "Open42!");
        Assert.True(workspace.IsReadOnly);
        var state = workspace.Document.Snapshot.FileState!;
        Assert.True(state.FileSharing!.ReadOnlyRecommended);
        Assert.True(state.FileSharing.HasWritePassword);
        Assert.False(TypedWorkbookStorage.AuthorizeWriteReservation(state, "Open42!"));
        Assert.Throws<InvalidOperationException>(() => _storage.Save(source, workspace.Document.Snapshot));
        await workspace.OpenAsync(new(source), password: "Open42!", chooseMode: (current, locked) =>
        {
            Assert.False(locked);
            Assert.True(TypedWorkbookStorage.AuthorizeWriteReservation(current!, "Edit42!"));
            return Task.FromResult(WorkbookOpenMode.Edit);
        });
        workspace.Editor.SetCell(0, 1, 1, "authorized");
        await workspace.SaveAsync(new(source), discardUnsupported: true, overwriteOriginal: true);
        workspace.Editor.SetCell(0, 2, 1, "again");
        await workspace.SaveAsync(new(source));
        var reopened = _storage.Open(source, default, "Open42!");
        Assert.Equal("again", reopened.Sheets[0].GetCell(2, 1)!.Value.TextValue);
        Assert.Equal(state.FileSharing, reopened.FileState!.FileSharing);
        Assert.Throws<InvalidOperationException>(() => _storage.Save(source, reopened));
        Assert.True(TypedWorkbookStorage.AuthorizeWriteReservation(reopened.FileState, "Edit42!"));
    }

    [Fact]
    public async Task LegacyWriteReservationOffersReadOnlyWithoutAnOpeningPassword()
    {
        var source = PathFor("write-reserved.xlsx");
        File.WriteAllBytes(source, Fixtures.WorkbookPackageFixture.Xlsx("", new Dictionary<string, string>
        {
            ["xl/workbook.xml"] = """
                <workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
                  <fileSharing userName="QuickExcel" reservationPassword="83AF"/>
                  <sheets><sheet name="Budget" sheetId="1" r:id="rId1"/></sheets>
                </workbook>
                """
        }));
        using var workspace = Create();
        var previous = workspace.Document;
        Assert.False(await workspace.OpenAsync(new(source), chooseMode: (_, _) => Task.FromResult(WorkbookOpenMode.Cancel)));
        Assert.Same(previous, workspace.Document);
        await workspace.OpenAsync(new(source));
        Assert.True(workspace.IsReadOnly);
        await workspace.OpenAsync(new(source), chooseMode: (state, locked) =>
        {
            Assert.False(locked);
            Assert.False(state!.FileSharing!.ReadOnlyRecommended);
            Assert.False(TypedWorkbookStorage.AuthorizeWriteReservation(state, "wrong"));
            Assert.True(TypedWorkbookStorage.AuthorizeWriteReservation(state, "password"));
            return Task.FromResult(WorkbookOpenMode.Edit);
        });
        workspace.Editor.SetCell(0, 0, 0, "verified");
        await workspace.SaveAsync(new(source));
        Assert.Equal("83AF", _storage.Open(source).FileState!.FileSharing!.ReservationPassword);
    }

    [Fact]
    public async Task EncryptedEditsNeverEnterPlaintextRecoveryOrReplaceAConflictingFile()
    {
        var source = PathFor("encrypted.xlsx");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "password-agile.xlsx"), source);
        using var workspace = Create();
        await workspace.OpenAsync(new(source), password: "口令42!");
        workspace.Editor.SetCell(0, 2, 0, "private draft");
        var snapshot = workspace.Document.Snapshot;
        var recovery = PathFor("recovery");
        using var lease = new WorkbookRecoveryStore(recovery).Start(Guid.NewGuid(), snapshot.DocumentId);
        Assert.Throws<InvalidOperationException>(() => lease.Capture(snapshot, source, workspace.Version, DateTimeOffset.UtcNow));
        Assert.All(Directory.EnumerateFiles(recovery, "*", SearchOption.AllDirectories), path => Assert.Equal("lease.json", Path.GetFileName(path)));
        var changed = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "password-standard.xlsx"));
        File.WriteAllBytes(source, changed);
        await Assert.ThrowsAsync<WorkbookFileConflictException>(() => workspace.SaveAsync(new(source), true, true));
        Assert.True(workspace.Document.IsDirty);
        Assert.Equal(changed, File.ReadAllBytes(source));
    }

    [Fact]
    public void PasswordProtectedXlsxRejectsDamagedAgileCiphertextWithCorrectPassword()
    {
        var source = PathFor("damaged.xlsx");
        File.Copy(Path.Combine(AppContext.BaseDirectory, "Fixtures", "password-agile.xlsx"), source);
        using (var file = OpenMcdf.RootStorage.Open(source, FileMode.Open, FileAccess.ReadWrite))
        using (var stream = file.OpenStream("EncryptedPackage"))
        {
            stream.Position = 4096;
            var value = stream.ReadByte();
            stream.Position--;
            stream.WriteByte((byte)(value ^ 1));
        }
        Assert.Throws<InvalidDataException>(() => _storage.Open(source, default, "口令42!"));
    }

    [Theory]
    [InlineData("source.xlsq")]
    [InlineData("source.xlsx")]
    [InlineData("source.csv")]
    public async Task ExplicitReadOnlyAllowsNavigationAndSharedReadsThenSaveAsBecomesEditable(string name)
    {
        var source = Seed(name); var bytes = File.ReadAllBytes(source);
        using var workspace = Create(); await workspace.OpenAsync(new(source), readOnly: true);
        Assert.True(workspace.IsReadOnly); Assert.True(workspace.Document.Session.IsReadOnly);
        Assert.False(workspace.Document.IsDirty); Assert.Equal("42", workspace.Document.GetCellValue(0, 0, 0));
        workspace.Document.Session.UpdateNavigation(workspace.Document.Snapshot.Sheets[^1].Id, new(2, 3));
        Assert.False(workspace.Document.IsDirty);
        using (var second = Create(new())) { await second.OpenAsync(new(source), readOnly: true); Assert.True(second.IsReadOnly); }
        Assert.Equal(bytes, File.ReadAllBytes(source));
        Assert.Empty(Directory.EnumerateFiles(_directory, "*.lock"));
        await Assert.ThrowsAsync<InvalidOperationException>(() => workspace.SaveAsync(new(source)));
        Assert.Throws<InvalidOperationException>(() => workspace.Document.Save(source));
        Assert.Throws<InvalidOperationException>(() => workspace.Document.SaveChecked(source, workspace.Version!));
        if (!name.EndsWith(".csv")) Assert.Throws<InvalidOperationException>(() => _storage.Save(source, workspace.Document.Snapshot));
        await Assert.ThrowsAsync<InvalidOperationException>(() => workspace.ExportAsync(new(source), false));

        var copy = PathFor("editable.xlsq");
        await workspace.SaveAsync(new(copy));
        Assert.False(workspace.IsReadOnly); Assert.False(workspace.Document.IsDirty); Assert.False(workspace.Document.ScriptsEnabled);
        Assert.Equal(copy, workspace.Document.Snapshot.FileState!.SourcePath);
        Assert.Equal(copy, workspace.FilePath); Assert.Equal(bytes, File.ReadAllBytes(source));
        workspace.Editor.SetCell(0, 0, 0, "99"); Assert.True(workspace.Document.IsDirty);
        await workspace.SaveAsync(new(copy));
        Assert.Throws<IOException>(() => { using var blocked = File.OpenRead(copy); });
        workspace.New(); Assert.Equal(99, new TypedWorkbookStorage().Open(copy).Sheets[0].GetCell(0, 0)!.Value.NumberValue);
    }

    [Fact]
    public void SessionRejectsEveryWritePathAndScriptExecutionBeforeAnyStateChange()
    {
        var snapshot = Book(Sheet("First", (0, 0, N(42))));
        using var session = new DocumentSession(snapshot, readOnly: true);
        var cell = new CellAddress(snapshot.ActiveSheetId, 0, 0);
        Assert.Throws<InvalidOperationException>(() => session.Execute(new SetCellsCommand([new(cell, CellInput.Parse("changed"))])));
        Assert.Throws<InvalidOperationException>(() => session.Execute(new AddSheetCommand("Other")));
        Assert.Throws<InvalidOperationException>(() => session.Execute(new SetAxisMetadataCommand(cell.SheetId, SheetAxis.Row, 0, 1, 50)));
        Assert.Throws<InvalidOperationException>(() => session.Execute(new UpdateScriptSourceCommand("host.functions.register('F',()=>1);")));
        Assert.Throws<InvalidOperationException>(() => session.Undo());
        Assert.Throws<InvalidOperationException>(() => session.Redo());
        Assert.Throws<InvalidOperationException>(() => session.SetScriptsEnabled(true));
        Assert.Throws<InvalidOperationException>(() => session.BeginAction("main"));
        Assert.Throws<InvalidOperationException>(() => session.BeginConsole("workbook.getActiveCell().setValue(1)"));
        Assert.Throws<InvalidOperationException>(() => session.BeginCalculation());
        session.SetScriptsEnabled(false);
        var stamp = new CalculationStamp(session.SessionId, snapshot.Revision, 0, 0);
        Assert.False(session.TryCommitCalculation(new(stamp, [])));
        Assert.False(session.TryFailCalculation(stamp, "not applicable", disableScripts: true));
        Assert.Same(snapshot, session.Snapshot); Assert.False(session.IsDirty); Assert.False(session.ScriptsEnabled);
    }

    [Theory]
    [InlineData("source.xlsq")]
    [InlineData("source.xlsx")]
    public async Task ReadOnlyFileAttributeAutomaticallyOpensReadOnly(string name)
    {
        if (!OperatingSystem.IsWindows()) return;
        var source = Seed(name); File.SetAttributes(source, FileAttributes.ReadOnly);
        try
        {
            using var workspace = Create(); await workspace.OpenAsync(new(source));
            Assert.True(workspace.IsReadOnly); Assert.Equal("42", workspace.Document.GetCellInput(0, 0, 0));
            Assert.Empty(Directory.EnumerateFiles(_directory, "*.lock"));
            await Assert.ThrowsAsync<InvalidOperationException>(() => workspace.SaveAsync(new(source)));
        }
        finally { File.SetAttributes(source, FileAttributes.Normal); }
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public async Task ActualWindowsWriteDenialFallsBackWithoutCreatingSourceDirectoryFiles(bool denyDirectoryCreation)
    {
        if (!OperatingSystem.IsWindows()) return;
        var folder = PathFor("restricted"); Directory.CreateDirectory(folder);
        var source = Seed("restricted/source.xlsq"); var bytes = File.ReadAllBytes(source);
        var directoryInfo = new DirectoryInfo(folder); var fileInfo = new FileInfo(source);
        var originalDirectory = directoryInfo.GetAccessControl(); var originalFile = fileInfo.GetAccessControl();
        var identity = WindowsIdentity.GetCurrent().User!;
        try
        {
            if (denyDirectoryCreation)
            {
                var denied = directoryInfo.GetAccessControl();
                denied.AddAccessRule(new(identity, FileSystemRights.CreateFiles, AccessControlType.Deny)); directoryInfo.SetAccessControl(denied);
                Assert.Throws<UnauthorizedAccessException>(() => File.WriteAllText(Path.Combine(folder, "probe"), "denied"));
            }
            else
            {
                var denied = fileInfo.GetAccessControl();
                denied.AddAccessRule(new(identity, FileSystemRights.WriteData, AccessControlType.Deny)); fileInfo.SetAccessControl(denied);
                Assert.Throws<UnauthorizedAccessException>(() => { using var probe = File.OpenWrite(source); });
            }
            using var workspace = Create(); await workspace.OpenAsync(new(source));
            Assert.True(workspace.IsReadOnly); Assert.False(workspace.Document.IsDirty);
            Assert.Equal(new[] { source }, Directory.GetFiles(folder)); Assert.Equal(bytes, File.ReadAllBytes(source));
            await workspace.SaveAsync(new(PathFor("copy.xlsq")));
            Assert.False(workspace.IsReadOnly); Assert.Equal(bytes, File.ReadAllBytes(source));
        }
        finally { directoryInfo.SetAccessControl(originalDirectory); fileInfo.SetAccessControl(originalFile); }
    }

    [Fact]
    public async Task SharingConflictDoesNotDowngradeToReadOnlyAndFailedSaveAsKeepsReadOnlySource()
    {
        var source = Seed(); var occupied = Seed("occupied.xlsq");
        using var writer = Create(new()); await writer.OpenAsync(new(occupied));
        using var reader = Create(); await reader.OpenAsync(new(source), readOnly: true);
        var original = reader.Document; var version = reader.Version;
        await Assert.ThrowsAsync<IOException>(() => reader.OpenAsync(new(occupied)));
        await Assert.ThrowsAsync<IOException>(() => reader.OpenAsync(new(occupied), readOnly: true));
        await Assert.ThrowsAsync<IOException>(() => reader.SaveAsync(new(occupied)));
        await Assert.ThrowsAsync<DirectoryNotFoundException>(() => reader.SaveAsync(new(PathFor("missing/copy.xlsq"))));
        Assert.Same(original, reader.Document); Assert.True(reader.IsReadOnly); Assert.False(reader.Document.IsDirty);
        Assert.False(reader.IsBusy); Assert.Equal(source, reader.FilePath); Assert.Equal(version, reader.Version);
    }

    [Fact]
    public async Task ReadDenialStillFailsAndPreservesTheCurrentWorkbook()
    {
        if (!OperatingSystem.IsWindows()) return;
        var source = Seed(); var info = new FileInfo(source); var original = info.GetAccessControl();
        using var workspace = Create(); workspace.Editor.SetCell(0, 0, 0, "pending"); var document = workspace.Document;
        try
        {
            var denied = info.GetAccessControl();
            denied.AddAccessRule(new(WindowsIdentity.GetCurrent().User!, FileSystemRights.ReadData, AccessControlType.Deny)); info.SetAccessControl(denied);
            await Assert.ThrowsAsync<UnauthorizedAccessException>(() => workspace.OpenAsync(new(source)));
            Assert.Same(document, workspace.Document); Assert.True(document.IsDirty); Assert.False(workspace.IsReadOnly);
            Assert.False(workspace.IsBusy); Assert.Empty(Directory.GetFiles(_directory, "*.lock"));
        }
        finally { info.SetAccessControl(original); }
    }
}
