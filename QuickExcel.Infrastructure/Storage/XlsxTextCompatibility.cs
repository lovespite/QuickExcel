using System.Globalization;
using System.Xml.Linq;
using QuickExcel.Domain;
using static QuickExcel.Storage.XlsxPackage;
using static QuickExcel.Storage.PackageIO;

namespace QuickExcel.Storage;

internal static class XlsxTextCompatibility
{
    private const string Extension = "{D14903EA-33C4-47F7-8F05-3474C54BE107}";
    private static readonly XNamespace Version = "http://schemas.microsoft.com/office/spreadsheetml/2024/workbookCompatibilityVersion";
    public static int Read(XlsxPackage package, XElement root, string part)
    {
        if (root.Elements(Main + "extLst").Skip(1).Any()) throw new InvalidDataException("工作簿扩展列表重复。");
        var extensions = root.Elements(Main + "extLst").Elements(Main + "ext").Where(e => (string?)e.Attribute("uri") == Extension).ToArray();
        if (extensions.Length == 0) return 1;
        if (extensions.Length != 1 || extensions[0].Elements().Count() != 1 || extensions[0].Elements().Single().Name != Version + "version")
            throw new InvalidDataException("文本计算兼容版本扩展无效。");
        var element = extensions[0].Elements().Single();
        if (element.HasElements || !string.IsNullOrWhiteSpace(element.Value) || element.Attributes().Any(a => !a.IsNamespaceDeclaration && a.Name != "setVersion" && a.Name != "warnBelowVersion"))
            throw new InvalidDataException("文本计算兼容版本字段无效。");
        if (!int.TryParse((string?)element.Attribute("setVersion"), NumberStyles.None, CultureInfo.InvariantCulture, out var version) || version < 1)
            throw new InvalidDataException("文本计算兼容版本必须为正整数。");
        if (element.Attribute("warnBelowVersion") is { } warning && (!int.TryParse(warning.Value, NumberStyles.None, CultureInfo.InvariantCulture, out var below) || below < 1 || below > version))
            throw new InvalidDataException("文本计算兼容警告版本无效。");
        if (version >= 2 && (string?)element.Attribute("warnBelowVersion") != version.ToString(CultureInfo.InvariantCulture))
            package.Loss("兼容警告阈值未建模；受支持副本以当前版本为阈值。", "workbookCompatibilityVersion/warning", part);
        if (extensions[0].Attributes().Any(a => !a.IsNamespaceDeclaration && a.Name != "uri"))
            package.Loss("文本兼容扩展有未建模属性。", "workbookCompatibilityVersion/extension", part);
        if (version > 2) package.Loss("未知文本计算兼容版本；公式只读保留。", "workbookCompatibilityVersion", part);
        return version;
    }
    public static XElement Shape(XElement root)
    {
        var result = new XElement(root);
        result.Elements(Main + "extLst").Elements(Main + "ext").Where(e => (string?)e.Attribute("uri") == Extension || IsProducerExtension(e)).Remove();
        result.Elements(Main + "extLst").Where(e => !e.HasElements && !e.HasAttributes).Remove();
        return result;
    }
    internal static bool IsProducerExtension(XElement extension)
    {
        if (extension.Name != Main + "ext" || extension.Attributes().Any(a => !a.IsNamespaceDeclaration && a.Name != "uri") ||
            extension.Elements().Count() != 1 || !string.IsNullOrWhiteSpace(extension.Value)) return false;
        var content = extension.Elements().Single();
        static bool Only(XElement element, string attribute) =>
            element.Attributes().Where(a => !a.IsNamespaceDeclaration).Select(a => a.Name).SequenceEqual([(XName)attribute]);
        XNamespace features = "http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures";
        return (string?)extension.Attribute("uri") switch
        {
            "{140A7094-0E35-4892-8432-C4D2E57EDEB5}" => content.Name == XName.Get("workbookPr", "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main") &&
                !content.HasElements && Only(content, "chartTrackingRefBase") && (string?)content.Attribute("chartTrackingRefBase") is "0" or "1" or "true" or "false",
            "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}" => content.Name == features + "calcFeatures" && content.Attributes().All(a => a.IsNamespaceDeclaration) &&
                content.Elements().All(f => f.Name == features + "feature" && !f.HasElements && Only(f, "name") && ((string?)f.Attribute("name"))?.Length is > 0 and <= 255),
            "{7626C862-2A13-11E5-B345-FEFF819CDC9F}" => content.Name == XName.Get("extCalcPr", "http://schemas.libreoffice.org/") &&
                !content.HasElements && Only(content, "stringRefSyntax") && (string?)content.Attribute("stringRefSyntax") == "ExcelA1",
            _ => false
        };
    }

    internal static void PreserveExtensions(XElement source, XElement target, int originalTextVersion, int textVersion)
    {
        // Preserve an explicit version-one declaration (the canonical writer otherwise omits it).
        // For other versions the modeled writer owns the compatibility threshold.
        bool ExplicitVersionOne(XElement e) => originalTextVersion == 1 && textVersion == 1 &&
            (string?)e.Attribute("uri") == Extension && e.Attributes().All(a => a.IsNamespaceDeclaration || a.Name == "uri") &&
            e.Element(Version + "version") is { } v && (string?)v.Attribute("setVersion") == "1";
        var incoming = source.Element(Main + "extLst")?.Elements(Main + "ext").Where(e => IsProducerExtension(e) || ExplicitVersionOne(e)).ToArray();
        if (incoming is not { Length: > 0 }) return;
        var list = target.Element(Main + "extLst");
        if (list is null) target.Add(list = new XElement(Main + "extLst"));
        list.Add(incoming.Select(e => new XElement(e)));
    }
    public static XElement? Write(WorkbookSnapshot snapshot) => snapshot.TextCompatibilityVersion == 1 ? null : new(Main + "extLst",
        new XElement(Main + "ext", new XAttribute("uri", Extension),
            new XElement(Version + "version", new XAttribute(XNamespace.Xmlns + "xlwcv", Version),
                new XAttribute("setVersion", snapshot.TextCompatibilityVersion), new XAttribute("warnBelowVersion", snapshot.TextCompatibilityVersion))));
}
