using System.Buffers.Binary;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text;
using System.Xml.Linq;
using OpenMcdf;
using QuickExcel.Core;
using QuickExcel.Domain;

namespace QuickExcel.Storage;

internal static partial class XlsxEncryption
{
    // Key ownership follows the opened snapshot, never a filename or an on-disk setting.
    internal static readonly ConditionalWeakTable<WorkbookFileState, Envelope> Envelopes = new();
    internal static Envelope For(WorkbookFileState source) => Envelopes.TryGetValue(source, out var envelope) ? envelope
        : throw new InvalidOperationException(MessageText.Get("缺少工作簿加密密钥，请重新打开原文件。"));

    internal sealed class Envelope
    {
        private readonly byte[] _container, _key;
        private readonly bool _agile;

        internal Envelope(byte[] source, byte[] key, bool agile)
        {
            _key = key;
            _agile = agile;
            // Retain the original DataSpaces, password/certificate key encryptors and
            // producer streams, but no old package sectors in subsequent saves.
            using var stream = new MemoryStream();
            stream.Write(source);
            stream.Position = 0;
            using (var root = RootStorage.Open(stream, StorageModeFlags.LeaveOpen))
            {
                root.Delete("EncryptedPackage");
                root.Flush(consolidate: true);
            }
            _container = stream.ToArray();
        }

        internal byte[] Encrypt(byte[] plain, CancellationToken cancellation)
        {
            using var output = new PackageIO.LimitedMemoryStream();
            output.Write(_container);
            output.Position = 0;
            // Closing each CFB stream commits its directory entry before the root is flushed.
            using (var root = RootStorage.Open(output, StorageModeFlags.LeaveOpen))
                WriteStreams(root, plain, cancellation);
            return output.ToArray();
        }

        private void WriteStreams(RootStorage root, byte[] plain, CancellationToken cancellation)
        {
            using var aes = Aes.Create();
            aes.SetKey(_key);
            using var info = root.OpenStream("EncryptionInfo");
            XDocument? descriptor = null;
            AgileParameters? data = null;
            if (_agile)
            {
                var header = new byte[checked((int)info.Length)];
                info.ReadExactly(header);
                descriptor = PackageIO.Xml(header[8..], new(cancellation));
                var element = descriptor.Root!.Element(Encryption + "keyData")!;
                data = AgileParameters.Read(element);
                data = data with { Salt = RandomNumberGenerator.GetBytes(data.Salt.Length) };
                element.SetAttributeValue("saltValue", Convert.ToBase64String(data.Salt));
            }

            using var package = root.CreateStream("EncryptedPackage");
            Span<byte> size = stackalloc byte[8];
            BinaryPrimitives.WriteInt64LittleEndian(size, plain.Length);
            package.Write(size);
            var hmacKey = data is null ? [] : RandomNumberGenerator.GetBytes(data.HashBytes);
            using var hmac = data is null ? null : IncrementalHash.CreateHMAC(data.Hash, hmacKey);
            hmac?.AppendData(size);
            Span<byte> input = stackalloc byte[4096];
            Span<byte> cipher = stackalloc byte[4096];
            Span<byte> segment = stackalloc byte[4];
            for (var offset = 0; offset < plain.Length; offset += input.Length)
            {
                cancellation.ThrowIfCancellationRequested();
                var count = Math.Min(input.Length, plain.Length - offset);
                var block = input[..Padded(count)];
                plain.AsSpan(offset, count).CopyTo(block);
                block[count..].Clear();
                if (data is null) aes.EncryptEcb(block, cipher, PaddingMode.None);
                else
                {
                    BinaryPrimitives.WriteInt32LittleEndian(segment, offset / input.Length);
                    aes.EncryptCbc(block, data.Iv(segment), cipher, PaddingMode.None);
                }
                package.Write(cipher[..block.Length]);
                hmac?.AppendData(cipher[..block.Length]);
            }
            if (data is not null)
            {
                var integrity = descriptor!.Root!.Element(Encryption + "dataIntegrity");
                if (integrity is null)
                {
                    integrity = new XElement(Encryption + "dataIntegrity");
                    descriptor.Root.Element(Encryption + "keyData")!.AddAfterSelf(integrity);
                }
                string Wrap(byte[] value, ReadOnlySpan<byte> blockKey) => Convert.ToBase64String(
                    aes.EncryptCbc(value, data.Iv(blockKey), PaddingMode.Zeros));
                integrity.SetAttributeValue("encryptedHmacKey", Wrap(hmacKey, [0x5f, 0xb2, 0xad, 0x01, 0x0c, 0xb9, 0xe1, 0xf6]));
                integrity.SetAttributeValue("encryptedHmacValue", Wrap(hmac!.GetHashAndReset(), [0xa0, 0x67, 0x7f, 0x02, 0xb2, 0x2c, 0x84, 0x33]));
                CryptographicOperations.ZeroMemory(hmacKey);
                info.Position = 8;
                info.Write(Encoding.UTF8.GetBytes(descriptor.ToString(SaveOptions.DisableFormatting)));
                info.SetLength(info.Position);
            }
        }

        internal void Verify(string path, WorkbookFileState saved, CancellationToken cancellation)
        {
            var budget = new FileReadBudget(cancellation);
            using var root = RootStorage.OpenRead(path);
            using var info = root.OpenStream("EncryptionInfo");
            if (info.Length is < 8 or > 256 * 1024) throw Invalid();
            var header = new byte[(int)info.Length];
            info.ReadExactly(header);
            using var package = root.OpenStream("EncryptedPackage");
            Span<byte> size = stackalloc byte[8];
            package.ReadExactly(size);
            var length = saved.OriginalWorkbook.Length;
            if (BinaryPrimitives.ReadInt64LittleEndian(size) != length || package.Length != 8 + Padded(length)) throw Invalid();
            using var aes = Aes.Create();
            aes.SetKey(_key);
            AgileParameters? data = null;
            if (_agile)
            {
                var xml = PackageIO.Xml(header[8..], budget).Root!;
                data = AgileParameters.Read(xml.Element(Encryption + "keyData")!);
                VerifyIntegrity(xml.Element(Encryption + "dataIntegrity")!, data, aes, package, budget);
            }
            if (!ReadPayload(package, length, aes, data, budget).AsSpan().SequenceEqual(saved.OriginalWorkbook.AsSpan())) throw Invalid();
        }
    }
}
