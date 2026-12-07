using QuickExcel.Domain;
using QuickExcel.Storage;
using static QuickExcel.Core.Test.M3CalculationTests;

namespace QuickExcel.Core.Test;

public sealed class PreservedXlsxSaveTests : IDisposable
{
    private readonly string _directory = Path.Combine(AppContext.BaseDirectory, "test-data", "preserve-xlsx-" + Guid.NewGuid().ToString("N"));
    private readonly TypedWorkbookStorage _storage = new();
    public PreservedXlsxSaveTests() => Directory.CreateDirectory(_directory);
    public void Dispose() => Directory.Delete(_directory, true);
    private string PathOf(string name) => Path.Combine(_directory, name + ".xlsx");

    [Fact]
    public void UnchangedSaveAsRebindsSourceAndPreservesBytesAcrossRepeatedSaves()
    {
        var source = PathOf("source"); var copy = PathOf("copy");
        _storage.Save(source, Book(Sheet("Data", (0, 0, N(12)))));
        var book = _storage.Open(source); var original = File.ReadAllBytes(source);
        var saved = _storage.SaveWithState(copy, book, false, new(null));
        Assert.Equal(copy, saved.FileState.SourcePath);
        Assert.Equal(original, File.ReadAllBytes(copy));
        var rebound = book.WithFileState(saved.FileState);
        var again = _storage.SaveWithState(copy, rebound, false, saved.Version);
        Assert.Equal(saved.Version, again.Version);
        Assert.Equal(original, File.ReadAllBytes(copy));
        File.WriteAllBytes(copy, [42]);
        Assert.Throws<WorkbookFileConflictException>(() => _storage.SaveWithState(copy, rebound, false, again.Version));
        Assert.Equal(new byte[] { 42 }, File.ReadAllBytes(copy));
        Assert.Equal(original, File.ReadAllBytes(source));
    }

    [Fact]
    public void PublicFileStateCannotCertifyBytesFromADifferentWorkbook()
    {
        var first = PathOf("first"); var second = PathOf("second");
        _storage.Save(first, Book(Sheet("Data", (0, 0, N(12)))));
        _storage.Save(second, Book(Sheet("Data", (0, 0, N(99)))));
        var book = _storage.Open(first);
        var secondState = _storage.Open(second).FileState!;
        var counterfeit = new WorkbookFileState(first, 0, secondState.OriginalWorkbook, book.FileState!.OriginalModel,
            secondState.SheetParts, []);
        var target = PathOf("target");
        Assert.Throws<InvalidDataException>(() => _storage.SaveWithState(target, book.WithFileState(counterfeit), false, new(null)));
        Assert.False(File.Exists(target));
    }

    [Fact]
    public void ChangedCellInCertifiedWorkbookIsRebuiltAndReopened()
    {
        var path = PathOf("source");
        _storage.Save(path, Book(Sheet("Data", (0, 0, N(12)))));
        var book = _storage.Open(path); var sheet = book.Sheets[0];
        var changed = book.WithSheets([sheet.WithCells(sheet.Cells.SetItem(new(0, 0), N(99)))]);
        var copy = PathOf("changed");
        _storage.SaveWithState(copy, changed, false, new(null));
        Assert.Equal(99d, _storage.Open(copy).Sheets[0].GetCell(0, 0)!.Value.NumberValue);
        Assert.Equal(12d, _storage.Open(path).Sheets[0].GetCell(0, 0)!.Value.NumberValue);
    }
}
