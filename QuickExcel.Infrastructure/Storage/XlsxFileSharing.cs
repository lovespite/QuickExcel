using System.Buffers.Binary;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using QuickExcel.Domain;
using static QuickExcel.Storage.PackageIO;

namespace QuickExcel.Storage;

public sealed partial class TypedWorkbookStorage
{
    // Grants belong to a single open, including its subsequent checked saves.
    private static readonly ConditionalWeakTable<WorkbookFileState, object> WriteGrants = new();

    public static bool AuthorizeWriteReservation(WorkbookFileState state, string password)
    {
        if (state.FileSharing is not { HasWritePassword: true } sharing) return true;
        if (!XlsxFileSharing.Matches(sharing, password)) return false;
        WriteGrants.GetOrCreateValue(state);
        return true;
    }

    private static void CarryWriteGrant(WorkbookFileState? source, WorkbookFileState saved)
    {
        if (source is not null && WriteGrants.TryGetValue(source, out _) && saved.FileSharing == source.FileSharing)
            WriteGrants.GetOrCreateValue(saved);
    }
}

internal static class XlsxFileSharing
{
    internal static WorkbookFileSharing? Read(XElement root, XlsxPackage package, string part)
    {
        var node = root.Elements(Main + "fileSharing").SingleOrDefault();
        if (node is null) return null;
        package.Shape(node, "", "readOnlyRecommended userName reservationPassword algorithmName hashValue saltValue spinCount", part);
        return new(TypedStyles.Bool((string?)node.Attribute("readOnlyRecommended")), (string?)node.Attribute("userName"),
            (string?)node.Attribute("reservationPassword"), (string?)node.Attribute("algorithmName"), (string?)node.Attribute("hashValue"),
            (string?)node.Attribute("saltValue"), (uint?)node.Attribute("spinCount"));
    }

    internal static XElement? Write(WorkbookFileSharing? sharing)
    {
        if (sharing is null) return null;
        var node = new XElement(Main + "fileSharing");
        if (sharing.ReadOnlyRecommended) node.SetAttributeValue("readOnlyRecommended", 1);
        node.SetAttributeValue("userName", sharing.UserName);
        node.SetAttributeValue("reservationPassword", sharing.ReservationPassword);
        node.SetAttributeValue("algorithmName", sharing.AlgorithmName);
        node.SetAttributeValue("saltValue", sharing.SaltValue);
        node.SetAttributeValue("hashValue", sharing.HashValue);
        node.SetAttributeValue("spinCount", sharing.SpinCount);
        return node;
    }

    internal static bool Matches(WorkbookFileSharing sharing, string password)
    {
        if (sharing.AlgorithmName is null && sharing.HashValue is null && sharing.SaltValue is null && sharing.SpinCount is null)
        {
            if (!ushort.TryParse(sharing.ReservationPassword, NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out var verifier)) return false;
            var encoding = CodePagesEncodingProvider.Instance.GetEncoding(CultureInfo.CurrentCulture.TextInfo.ANSICodePage) ?? Encoding.Latin1;
            var bytes = encoding.GetBytes(password);
            if (bytes.Length is 0 or > 255) return false;
            static int Rotate(int value) => ((value << 1) & 0x7fff) | ((value >> 14) & 1);
            int hash = 0;
            for (int i = bytes.Length - 1; i >= 0; i--) hash = Rotate(hash) ^ bytes[i];
            return (Rotate(hash) ^ bytes.Length ^ 0xce4b) == verifier;
        }
        var algorithm = sharing.AlgorithmName switch
        {
            "SHA-1" => HashAlgorithmName.SHA1, "SHA-256" => HashAlgorithmName.SHA256,
            "SHA-384" => HashAlgorithmName.SHA384, "SHA-512" => HashAlgorithmName.SHA512, _ => default
        };
        if (algorithm.Name is null || sharing.SpinCount is null or > 10_000_000 || sharing.SaltValue is not { Length: <= 1024 } salt ||
            sharing.HashValue is not { Length: <= 128 } encodedHash) return false;
        using var digest = IncrementalHash.CreateHash(algorithm);
        Span<byte> expected = stackalloc byte[64];
        Span<byte> saltBytes = stackalloc byte[768];
        if (!Convert.TryFromBase64String(encodedHash, expected, out var hashLength) || hashLength != digest.HashLengthInBytes ||
            !Convert.TryFromBase64String(salt, saltBytes, out var saltLength)) return false;
        digest.AppendData(saltBytes[..saltLength]);
        var input = Encoding.Unicode.GetBytes(password);
        digest.AppendData(input);
        CryptographicOperations.ZeroMemory(input);
        var hashBytes = digest.GetHashAndReset();
        Span<byte> counter = stackalloc byte[4];
        for (uint i = 0; i < sharing.SpinCount; i++)
        {
            BinaryPrimitives.WriteUInt32LittleEndian(counter, i);
            digest.AppendData(hashBytes);
            digest.AppendData(counter);
            digest.GetHashAndReset(hashBytes);
        }
        return CryptographicOperations.FixedTimeEquals(expected[..hashLength], hashBytes);
    }
}
