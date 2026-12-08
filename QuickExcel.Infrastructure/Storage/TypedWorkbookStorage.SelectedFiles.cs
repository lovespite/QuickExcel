using QuickExcel.Domain;
using QuickExcel.Core;

namespace QuickExcel.Storage;

public sealed partial class TypedWorkbookStorage
{
    // The file broker owns the stream and publication. The path supplies provenance only.
    internal static WorkbookSnapshot ReadSelectedWorkbook(Stream input, string path, FileReadBudget budget) =>
        OpenBytes(PackageIO.ReadFile(input, budget), path, IsXlsq(path), budget);

    internal static byte[] WriteSelectedWorkbook(WorkbookSnapshot snapshot, string path, CancellationToken cancellation, string? copyType = null)
    {
        var packageFormat = copyType switch
        {
            null => IsXlsq(path), "xlsx" => false, "xlsq" => true,
            _ => throw new ArgumentException("Expected xlsx or xlsq.", nameof(copyType))
        };
        snapshot = PrepareReadOnlyFormulaSave(snapshot, false);
        GuardOriginal(path, snapshot, false, savingWorkbook: copyType is null);
        if (packageFormat)
        {
            if (snapshot.FileState?.IsPasswordEncrypted == true)
                throw new InvalidOperationException(MessageText.Get("请保存为 XLSX 以保留打开密码。"));
            var package = SerializePackage(snapshot, false, cancellation);
            VerifyPackage(path, snapshot, package, cancellation);
            return package;
        }
        var bytes = BuildXlsx(path, snapshot, false, cancellation, out _, workbookPartOnly: copyType == "xlsx");
        return snapshot.FileState is { IsPasswordEncrypted: true } source ? XlsxEncryption.For(source).Encrypt(bytes, cancellation) : bytes;
    }

    internal static bool IsXlsq(string path) => Path.GetExtension(path).ToLowerInvariant() switch
    {
        ".xlsq" => true,
        ".xlsx" => false,
        _ => throw new NotSupportedException("Expected an XLSX or XLSQ file.")
    };
}
