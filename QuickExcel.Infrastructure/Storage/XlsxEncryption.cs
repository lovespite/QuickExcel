using System.Buffers.Binary;
using System.Security.Cryptography;
using System.Text;
using OpenMcdf;
using QuickExcel.Core;

namespace QuickExcel.Storage;

public sealed class WorkbookPasswordException(bool incorrect) : IOException(MessageText.Get(incorrect
    ? "工作簿密码不正确，请重新输入。" : "此工作簿需要打开密码。"))
{
    public bool Incorrect { get; } = incorrect;
}

// MS-OFFCRYPTO 2.3.4. The compound file is only an envelope. Once unlocked, the
// original OPC package still goes through the ordinary bounded XLSX importer.
internal static partial class XlsxEncryption
{
    public static bool IsCompoundFile(ReadOnlySpan<byte> bytes) =>
        bytes.StartsWith((ReadOnlySpan<byte>)[0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);

    private static InvalidDataException Invalid() => new(MessageText.Get("加密工作簿的数据无效或已损坏。"));
    private static NotSupportedException Unsupported() => new(MessageText.Get("不支持此工作簿使用的加密方式。"));

    public static byte[] Decrypt(byte[] bytes, string? password, FileReadBudget budget, out Envelope envelope)
    {
        budget.Check();
        try
        {
            using var input = new MemoryStream(bytes, writable: false);
            using var container = RootStorage.Open(input, StorageModeFlags.LeaveOpen);
            if (!container.TryOpenStream("EncryptionInfo", out var infoStream))
                throw new NotSupportedException(MessageText.Get("此复合文档不是密码加密的 XLSX 工作簿。"));
            using var info = infoStream;
            if (info.Length is < 8 or > 256 * 1024 || !container.TryOpenStream("EncryptedPackage", out var packageStream)) throw Invalid();
            using var package = packageStream;
            var header = new byte[(int)info.Length];
            info.ReadExactly(header);
            Span<byte> size = stackalloc byte[8];
            package.ReadExactly(size);
            var length = BinaryPrimitives.ReadInt64LittleEndian(size);
            if (length is <= 0 or > FileReadBudget.MaxFileBytes || package.Length != 8 + Padded((int)length)) throw Invalid();

            var major = BinaryPrimitives.ReadUInt16LittleEndian(header);
            var minor = BinaryPrimitives.ReadUInt16LittleEndian(header.AsSpan(2));
            byte[] plain, key;
            bool agile = major == 4 && minor == 4;
            if (agile && BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(4)) == 0x40)
                plain = DecryptAgile(header, package, (int)length, password, budget, out key);
            else if (major is 2 or 3 or 4 && minor == 2)
                plain = DecryptStandard(header, package, (int)length, password, budget, out key);
            else throw Unsupported();
            envelope = new Envelope(bytes, key, agile);
            return plain;
        }
        catch (OpenMcdf.FileFormatException ex) { throw new InvalidDataException(Invalid().Message, ex); }
    }

    private static int Padded(int length) => (length + 15) & ~15;

    private static byte[] PasswordHash(string? password, byte[] salt, HashAlgorithmName algorithm, int iterations, FileReadBudget budget)
    {
        if (password is null) throw new WorkbookPasswordException(false);
        using var hash = IncrementalHash.CreateHash(algorithm);
        hash.AppendData(salt);
        var encoded = Encoding.Unicode.GetBytes(password);
        hash.AppendData(encoded);
        CryptographicOperations.ZeroMemory(encoded);
        var digest = hash.GetHashAndReset();
        Span<byte> counter = stackalloc byte[4];
        for (var i = 0; i < iterations; i++)
        {
            if ((i & 1023) == 0) budget.Check();
            BinaryPrimitives.WriteInt32LittleEndian(counter, i);
            hash.AppendData(counter);
            hash.AppendData(digest);
            hash.GetHashAndReset(digest);
        }
        return digest;
    }

    private static byte[] DecryptStandard(byte[] header, Stream package, int length, string? password, FileReadBudget budget, out byte[] packageKey)
    {
        if (header.Length < 44) throw Invalid();
        uint Field(int offset) => BinaryPrimitives.ReadUInt32LittleEndian(header.AsSpan(offset));
        var headerSize = Field(8);
        if (headerSize < 32 || headerSize > header.Length - 12 - 72) throw Invalid();
        var keyBytes = Field(20) switch { 0x660e => 16, 0x660f => 24, 0x6610 => 32, _ => throw Unsupported() };
        if (Field(4) != 0x24 || Field(12) != Field(4) || Field(24) != 0x8004 || Field(28) != keyBytes * 8) throw Unsupported();
        var verifier = 12 + (int)headerSize;
        if (Field(verifier) != 16 || Field(verifier + 36) != 20) throw Invalid();

        using var aes = Aes.Create();
        var digest = PasswordHash(password, header[(verifier + 4)..(verifier + 20)], HashAlgorithmName.SHA1, 50_000, budget);
        var final = SHA1.HashData([.. digest, 0, 0, 0, 0]);
        byte[] Expand(byte pad)
        {
            var block = new byte[64];
            Array.Fill(block, pad);
            for (var i = 0; i < final.Length; i++) block[i] ^= final[i];
            return SHA1.HashData(block);
        }
        byte[] expanded = [.. Expand(0x36), .. Expand(0x5c)];
        aes.SetKey(expanded.AsSpan(0, keyBytes));
        CryptographicOperations.ZeroMemory(expanded);
        CryptographicOperations.ZeroMemory(final);
        CryptographicOperations.ZeroMemory(digest);
        var challenge = aes.DecryptEcb(header.AsSpan(verifier + 20, 16), PaddingMode.None);
        var expectedHash = aes.DecryptEcb(header.AsSpan(verifier + 40, 32), PaddingMode.None);
        if (!CryptographicOperations.FixedTimeEquals(SHA1.HashData(challenge), expectedHash.AsSpan(0, 20)))
            throw new WorkbookPasswordException(true);

        packageKey = aes.Key;
        return ReadPayload(package, length, aes, null, budget);
    }

    private static byte[] ReadPayload(Stream package, int length, Aes aes, AgileParameters? agile, FileReadBudget budget)
    {
        var result = new byte[length];
        Span<byte> cipher = stackalloc byte[4096];
        Span<byte> plain = stackalloc byte[4096];
        Span<byte> segment = stackalloc byte[4];
        package.Position = 8;
        for (var offset = 0; offset < length; offset += 4096)
        {
            budget.Check();
            var count = Math.Min(4096, length - offset);
            var block = cipher[..Padded(count)];
            package.ReadExactly(block);
            if (agile is null) aes.DecryptEcb(block, plain, PaddingMode.None);
            else
            {
                BinaryPrimitives.WriteInt32LittleEndian(segment, offset / 4096);
                aes.DecryptCbc(block, agile.Iv(segment), plain, PaddingMode.None);
            }
            plain[..count].CopyTo(result.AsSpan(offset));
        }
        return result;
    }
}
