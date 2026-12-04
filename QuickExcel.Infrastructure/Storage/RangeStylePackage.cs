using System.Collections.Immutable;
using QuickExcel.Domain;

namespace QuickExcel.Storage;

/// <summary>Hashed XLSQ part. Each section contains a stable sheet ID, count and packed rectangles.
/// Coordinates and XF indexes are zero-based. Integers use little-endian byte order.</summary>
internal static class RangeStylePackage
{
    internal const string Feature = "worksheet-range-styles";
    internal const string Part = "state/range-styles.bin";
    private const int RecordBytes = 14;

    internal static bool Present(WorkbookSnapshot snapshot) => snapshot.Sheets.Any(s => !s.Data.RangeStyles.IsEmpty);

    internal static byte[] Write(WorkbookSnapshot snapshot, CancellationToken cancellation)
    {
        using var bytes = new MemoryStream();
        using var writer = new BinaryWriter(bytes);
        foreach (var sheet in snapshot.Sheets.Where(s => !s.Data.RangeStyles.IsEmpty))
        {
            writer.Write(sheet.Id.Value.ToByteArray());
            writer.Write(sheet.Data.RangeStyles.Length);
            foreach (var (r, style) in sheet.Data.RangeStyles)
            {
                cancellation.ThrowIfCancellationRequested();
                writer.Write(r.Top); writer.Write(r.Bottom);
                writer.Write(checked((ushort)r.Left)); writer.Write(checked((ushort)r.Right));
                writer.Write(checked((ushort)style));
            }
        }
        return bytes.ToArray();
    }

    internal static Dictionary<string, WorksheetSnapshot> Read(byte[] bytes, IReadOnlyDictionary<Guid, string> parts, FileReadBudget budget)
    {
        if (parts.Count > WorkbookLimits.MaxSheets) throw new InvalidDataException("工作表数量超过限制。");
        var sheets = new Dictionary<string, WorksheetSnapshot>(StringComparer.Ordinal);
        using var stream = new MemoryStream(bytes, writable: false);
        using var reader = new BinaryReader(stream);
        do
        {
            if (stream.Length - stream.Position < 20) throw new InvalidDataException("区域样式表头不完整。");
            var id = new Guid(reader.ReadBytes(16));
            if (!parts.TryGetValue(id, out var path) || sheets.ContainsKey(path))
                throw new InvalidDataException("区域样式的工作表身份不存在或重复。");
            var count = reader.ReadInt32();
            if (count is < 1 or > WorkbookLimits.MaxRangeStyles || RecordBytes * count > stream.Length - stream.Position)
                throw new InvalidDataException("区域样式数量无效。");
            budget.Parse(192L * count);
            var styles = ImmutableArray.CreateBuilder<RangeStyle>(count);
            for (var i = 0; i < count; i++)
            {
                budget.Check();
                var top = reader.ReadInt32(); var bottom = reader.ReadInt32();
                var left = reader.ReadUInt16(); var right = reader.ReadUInt16(); var style = reader.ReadUInt16();
                styles.Add(new(new(top, left, bottom, right), style));
            }
            // WorksheetSnapshot validates bounds and disjointness before publishing the index.
            sheets.Add(path, new(new SheetId(id), "Formats", data: new() { RangeStyles = styles.MoveToImmutable() }));
        } while (stream.Position < stream.Length);
        return sheets;
    }
}
