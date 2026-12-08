using System.Globalization;
using System.Security.Cryptography;
using System.Xml.Linq;

namespace QuickExcel.Storage;

internal static partial class XlsxEncryption
{
    private static readonly XNamespace Encryption = "http://schemas.microsoft.com/office/2006/encryption";
    private static readonly XNamespace PasswordKeys = "http://schemas.microsoft.com/office/2006/keyEncryptor/password";

    private static byte[] DecryptAgile(byte[] header, Stream package, int length, string? password, FileReadBudget budget, out byte[] packageKey)
    {
        var root = PackageIO.Xml(header[8..], budget).Root;
        if (root?.Name != Encryption + "encryption") throw Invalid();
        var data = AgileParameters.Read(root.Elements(Encryption + "keyData").Single());
        var encryptors = root.Elements(Encryption + "keyEncryptors").Single();
        var passwordEntry = encryptors.Elements(Encryption + "keyEncryptor")
            .SingleOrDefault(e => (string?)e.Attribute("uri") == PasswordKeys.NamespaceName) ?? throw Unsupported();
        var encryptedKey = passwordEntry.Elements(PasswordKeys + "encryptedKey").Single();
        var wrapping = AgileParameters.Read(encryptedKey);
        var iterations = Number(encryptedKey, "spinCount");
        if (iterations is < 0 or > 10_000_000) throw Invalid();
        var verifier = Binary(encryptedKey, "encryptedVerifierHashInput", Padded(wrapping.Salt.Length));
        var verifierHash = Binary(encryptedKey, "encryptedVerifierHashValue", Padded(wrapping.HashBytes));
        var wrappedKey = Binary(encryptedKey, "encryptedKeyValue", Padded(data.KeyBytes));
        var integrity = root.Elements(Encryption + "dataIntegrity").SingleOrDefault();
        var digest = PasswordHash(password, wrapping.Salt, wrapping.Hash, iterations, budget);
        using var aes = Aes.Create();
        byte[] Unwrap(byte[] cipher, ReadOnlySpan<byte> blockKey)
        {
            var key = Fit(wrapping.Derive(digest, blockKey), wrapping.KeyBytes);
            aes.SetKey(key);
            CryptographicOperations.ZeroMemory(key);
            return aes.DecryptCbc(cipher, Fit(wrapping.Salt, 16), PaddingMode.None);
        }
        try
        {
            var challenge = Unwrap(verifier, [0xfe, 0xa7, 0xd2, 0x76, 0x3b, 0x4b, 0x9e, 0x79]);
            var expected = Unwrap(verifierHash, [0xd7, 0xaa, 0x0f, 0x6d, 0x30, 0x61, 0x34, 0x4e]);
            var actual = CryptographicOperations.HashData(wrapping.Hash, challenge.AsSpan(0, wrapping.Salt.Length));
            if (!CryptographicOperations.FixedTimeEquals(actual, expected.AsSpan(0, wrapping.HashBytes)))
                throw new WorkbookPasswordException(true);
            var key = Unwrap(wrappedKey, [0x14, 0x6e, 0x0b, 0xe7, 0xab, 0xac, 0xd0, 0xd6]);
            aes.SetKey(key.AsSpan(0, data.KeyBytes));
            CryptographicOperations.ZeroMemory(key);
        }
        finally { CryptographicOperations.ZeroMemory(digest); }

        if (integrity is not null) VerifyIntegrity(integrity, data, aes, package, budget);
        packageKey = aes.Key;
        return ReadPayload(package, length, aes, data, budget);
    }

    private static void VerifyIntegrity(XElement integrity, AgileParameters data, Aes aes, Stream package, FileReadBudget budget)
    {
        // Excel writes a hash-sized HMAC key. MS-OFFCRYPTO also specifies salt-sized keys.
        var encryptedKey = Convert.FromBase64String((string?)integrity.Attribute("encryptedHmacKey") ?? throw Invalid());
        var keyLength = encryptedKey.Length == Padded(data.HashBytes) ? data.HashBytes : data.Salt.Length;
        if (encryptedKey.Length != Padded(keyLength)) throw Invalid();
        var key = aes.DecryptCbc(encryptedKey, data.Iv([0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6]), PaddingMode.None);
        var expected = aes.DecryptCbc(Binary(integrity, "encryptedHmacValue", Padded(data.HashBytes)),
            data.Iv([0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33]), PaddingMode.None);
        using var hmac = IncrementalHash.CreateHMAC(data.Hash, key.AsSpan(0, keyLength));
        CryptographicOperations.ZeroMemory(key);
        package.Position = 0; // The eight-byte length is authenticated with the ciphertext.
        var buffer = new byte[32 * 1024];
        int count;
        while ((count = package.Read(buffer)) > 0)
        {
            budget.Check();
            hmac.AppendData(buffer.AsSpan(0, count));
        }
        if (!CryptographicOperations.FixedTimeEquals(expected.AsSpan(0, data.HashBytes), hmac.GetHashAndReset()))
            throw Invalid();
    }

    private sealed record AgileParameters(HashAlgorithmName Hash, int HashBytes, int KeyBytes, byte[] Salt)
    {
        public static AgileParameters Read(XElement element)
        {
            if ((string?)element.Attribute("cipherAlgorithm") != "AES" || (string?)element.Attribute("cipherChaining") != "ChainingModeCBC"
                || Number(element, "blockSize") != 16) throw Unsupported();
            var bits = Number(element, "keyBits");
            if (bits is not (128 or 192 or 256)) throw Unsupported();
            var (hash, size) = (string?)element.Attribute("hashAlgorithm") switch
            {
                "SHA1" => (HashAlgorithmName.SHA1, 20), "SHA256" => (HashAlgorithmName.SHA256, 32),
                "SHA384" => (HashAlgorithmName.SHA384, 48), "SHA512" => (HashAlgorithmName.SHA512, 64),
                _ => throw Unsupported()
            };
            var saltSize = Number(element, "saltSize");
            if (Number(element, "hashSize") != size || saltSize is < 1 or > 65536) throw Invalid();
            return new(hash, size, bits / 8, Binary(element, "saltValue", saltSize));
        }

        public byte[] Derive(byte[] prefix, ReadOnlySpan<byte> blockKey) =>
            CryptographicOperations.HashData(Hash, [.. prefix, .. blockKey]);
        public byte[] Iv(ReadOnlySpan<byte> blockKey) => Fit(Derive(Salt, blockKey), 16);
    }

    private static int Number(XElement element, string name) =>
        int.TryParse((string?)element.Attribute(name), NumberStyles.None, CultureInfo.InvariantCulture, out var value) ? value : throw Invalid();

    private static byte[] Binary(XElement element, string name, int length)
    {
        var bytes = Convert.FromBase64String((string?)element.Attribute(name) ?? throw Invalid());
        return bytes.Length == length ? bytes : throw Invalid();
    }

    // Office truncates long key/IV material and extends short material with 0x36.
    private static byte[] Fit(byte[] bytes, int length)
    {
        var result = new byte[length];
        var count = Math.Min(bytes.Length, length);
        bytes.AsSpan(0, count).CopyTo(result);
        result.AsSpan(count).Fill(0x36);
        return result;
    }
}
