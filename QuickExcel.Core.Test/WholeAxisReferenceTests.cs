using QuickExcel.Calculation;
using QuickExcel.Domain;
using QuickExcel.Formulas;
using QuickExcel.Presentation;
using QuickExcel.Storage;
using static QuickExcel.Core.Test.M3CalculationTests;

namespace QuickExcel.Core.Test;

public sealed class WholeAxisReferenceTests
{
    [Theory]
    [InlineData("5:5", "$5:$5")]
    [InlineData("5:8", "$5:$8")]
    [InlineData("N:N", "$N:$N")]
    [InlineData("A:C", "$A:$C")]
    [InlineData("A1:A200000", "$A$1:$A$200000")]
    public void EditorsAndPrintAreasRetainReferenceKind(string address, string absolute)
    {
        var selection = FormulaEditing.ReferenceAt("=" + address, 2)!.Range;
        Assert.Equal(address, FormulaEditing.Address(selection));
        Assert.Equal("'Data'!" + absolute, FormulaEditing.Address(selection, "Data", true));
        Assert.Equal(absolute, FormulaEditing.ToggleReference("=" + address, 2, 0)!.Value.Text);
        Assert.Equal(address, PrintRange.ParseArea(absolute).Address());
    }

    [Theory]
    [InlineData("0:1")]
    [InlineData("2:1")]
    [InlineData("1:200001")]
    [InlineData("1:A2")]
    [InlineData("A:2")]
    [InlineData("1.5:2")]
    [InlineData("1:2E3")]
    public void InvalidRowEndpointsAreRejected(string text) =>
        Assert.Throws<FormatException>(() => FormulaSyntax.Parse("=" + text));

    [Fact]
    public void CopyAndStructureEditsRespectTheReferencedAxis()
    {
        Assert.Equal("=SUM('Data'!$5:10,$6:$6)", FormulaCopy.Translate("=SUM(Data!$5:8,$6:$6)", new(1, 1), new(3, 7)));
        var data = Sheet("Data", (4, 0, N(2)));
        var report = Sheet("Report", (0, 0, F("=SUM(Data!5:8)")));
        using var session = new DocumentSession(Book(data, report).WithDefinedNames([new("Inputs", "='Data'!$5:$8")]));
        session.Execute(new ShiftAxisCommand(data.Id, SheetAxis.Column, 0, 1));
        session.Execute(new ShiftAxisCommand(data.Id, SheetAxis.Row, 6, 1));
        Assert.Contains("5:9", session.Snapshot.GetSheet(report.Id).GetCell(0, 0)!.Content.FormulaText);
        Assert.Equal("='Data'!$5:$9", session.Snapshot.DefinedNames[0].Formula);
        session.Execute(new ShiftAxisCommand(data.Id, SheetAxis.Row, 4, 5, delete: true));
        Assert.Contains("#REF!", session.Snapshot.GetSheet(report.Id).GetCell(0, 0)!.Content.FormulaText);
    }

    [Fact]
    public void LogicalWidthAndSparseDependenciesIncludeNewFarCells()
    {
        var data = Sheet("Data", (4, 0, N(2)));
        var report = Sheet("Report", (0, 0, F("=SUM(Data!5:5)")), (1, 0, F("=COLUMNS(Data!5:5)")),
            (2, 0, F("=COUNTBLANK(Data!5:5)")), (3, 0, F("=SUM(Data!A:A,Data!A1:A200000)")));
        using var session = new DocumentSession(Book(data, report));
        var calculator = new WorkbookCalculator(new NoScripts());
        var initial = calculator.Calculate(session.BeginCalculation());
        Assert.Equal(CellValue.FromNumber(16384), C(initial, report, 1).Value);
        Assert.Equal(CellValue.FromNumber(16383), C(initial, report, 2).Value);
        Assert.True(session.TryCommitCalculation(initial));
        session.Execute(new SetCellsCommand([new(new(data.Id, 4, WorkbookLimits.MaxColumns - 1), N(7).Content)]));
        var next = calculator.Calculate(session.BeginCalculation());
        Assert.Equal(CellValue.FromNumber(9), C(next, report).Value);
        Assert.Equal(CellValue.FromNumber(16382), C(next, report, 2).Value);
        Assert.Equal("'Data'!5:5", Assert.Single(FormulaAudit.Inspect(session.Snapshot, new(report.Id, 0, 0)).Precedents).Label);
        Assert.Equal(2, FormulaAudit.Inspect(session.Snapshot, new(report.Id, 3, 0)).Precedents.Count);
    }

    [Theory]
    [InlineData(".xlsx")]
    [InlineData(".xlsq")]
    public void FilesKeepAxisAndExplicitReferences(string extension)
    {
        const string formula = "=SUM('Data'!5:8,'Data'!A:A,'Data'!A1:A200000)";
        var book = Book(Sheet("Data", (4, 0, N(2))), Sheet("Report", (0, 0, F(formula))))
            .WithDefinedNames([new("Inputs", "='Data'!$5:$8")]);
        var path = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + extension);
        try
        {
            var storage = new TypedWorkbookStorage();
            storage.Save(path, book);
            var loaded = storage.Open(path);
            Assert.Equal(formula, loaded.Sheets[1].GetCell(0, 0)!.Content.FormulaText);
            Assert.Equal("='Data'!$5:$8", Assert.Single(loaded.DefinedNames).Formula);
        }
        finally { File.Delete(path); }
    }
}
