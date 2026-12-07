using System.Text;
using QuickExcel.Storage;

namespace QuickExcel.Core.Test;

public sealed class XmlReadBudgetTests
{
    [Theory]
    [InlineData("<worksheet><row xmlns:d='http://purl.oclc.org/ooxml/drawingml/main'><d:shade/></row></worksheet>", true)]
    [InlineData("<Relationship Type='http://purl.oclc.org/ooxml/officeDocument/relationships/worksheet'/>", true)]
    [InlineData("<row xmlns='http://schemas.openxmlformats.org/spreadsheetml/2006/main'><c><v>42</v></c></row>", false)]
    public void StrictMappingIsConsideredForNestedNamespacesAndRelationshipValues(string xml, bool expected)
    {
        _ = PackageIO.Xml(Encoding.UTF8.GetBytes(xml), new(CancellationToken.None), out var shouldMap);
        Assert.Equal(expected, shouldMap);
    }

    [Fact]
    public void DenseWorksheetFitsWithinScaledXmlBudget()
    {
        var xml = new StringBuilder($"<worksheet xmlns='{PackageIO.Main}'><sheetData>");
        for (var row = 1; row <= 10; row++)
        {
            xml.Append($"<row r='{row}'>");
            for (var column = 'A'; column <= 'J'; column++)
                xml.Append($"<c r='{column}{row}' s='1'><v>42</v></c>");
            xml.Append("</row>");
        }
        xml.Append("</sheetData></worksheet>");

        var budget = new FileReadBudget(CancellationToken.None, parsedLimit: 64 * 1024);
        var sheet = PackageIO.Xml(Encoding.UTF8.GetBytes(xml.ToString()), budget);
        Assert.Equal(100, sheet.Descendants(PackageIO.Main + "c").Count());
    }

    [Theory]
    [InlineData("<c/>")]
    [InlineData("<c></c>")]
    public void EmptyElementConsumesOneElementChargeRegardlessOfSyntax(string xml)
    {
        var budget = new FileReadBudget(CancellationToken.None, parsedLimit: 96);
        PackageIO.Xml(Encoding.UTF8.GetBytes(xml), budget);
        Assert.Throws<InvalidDataException>(() => budget.Parse(1));
    }

    [Fact]
    public void AttributeAndTextValuesCountTowardSharedBudgetAcrossParts()
    {
        var value = new string('中', 1024);
        var part = Encoding.UTF8.GetBytes($"<c r='A1' label='{value}'>{value}</c>");
        var partCost = 96 + 2 * 128 + 128 + 2 * (2 + 2 * value.Length);
        var budget = new FileReadBudget(CancellationToken.None, parsedLimit: 2 * partCost - 1);
        PackageIO.Xml(part, budget);
        Assert.Throws<InvalidDataException>(() => PackageIO.Xml(part, budget));
    }
}
