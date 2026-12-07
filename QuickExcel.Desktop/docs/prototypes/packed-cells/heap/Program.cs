using System.Text.Json;
using Microsoft.Diagnostics.Runtime;

if (args.Length != 2 || !int.TryParse(args[0], out var pid) || pid <= 0)
{
    Console.Error.WriteLine("Usage: Heap.exe PID OUTPUT.json");
    return 2;
}

using var target = DataTarget.CreateSnapshotAndAttach(pid);
var clr = target.ClrVersions.Single();
if (!OperatingSystem.IsWindows() || target.DataReader.PointerSize != 8)
    throw new PlatformNotSupportedException("This prototype measures Windows x64 with eight-byte object alignment.");
var dac = Path.Combine(Path.GetDirectoryName(clr.ModuleInfo.FileName)!, "mscordaccore.dll");
using var runtime = clr.CreateRuntime(dac);
if (!runtime.Heap.CanWalkHeap) throw new InvalidDataException("The captured heap cannot be walked.");

const string ownerName = "QuickExcel.Prototypes.PackedCells.ProbeRoots";
var ownerType = runtime.EnumerateModules().Select(module => module.GetTypeByName(ownerName)).OfType<ClrType>().Single();
var rootField = ownerType.GetStaticFieldByName("Inspectable") ?? throw new MissingFieldException(ownerName, "Inspectable");
var owner = rootField.ReadObject(ownerType.Module.AppDomain);
if (!owner.IsValid || owner.Type?.MethodTable != ownerType.MethodTable)
    throw new InvalidDataException("ProbeRoots.Inspectable must point to the live ProbeRoots instance.");
var current = owner.ReadObjectField("Current");
var history = owner.ReadObjectField("History");
if (!current.IsValid || !history.IsValid) throw new InvalidDataException("Current and History must be initialized.");

var seen = new HashSet<ulong>();
var currentTypes = Measure(current, seen);
var historyTypes = Measure(history, seen);
var totalTypes = new Dictionary<string, Totals>(currentTypes, StringComparer.Ordinal);
foreach (var (name, stats) in historyTypes)
    totalTypes[name] = totalTypes.GetValueOrDefault(name) + stats;

var report = new
{
    pid,
    clrVersion = clr.Version.ToString(),
    pointerSize = target.DataReader.PointerSize,
    currentType = current.Type!.Name,
    historyCount = history.ReadField<int>("_size"),
    current = Summarize(currentTypes),
    historyAdditional = Summarize(historyTypes),
    total = Summarize(totalTypes)
};
File.WriteAllText(args[1], JsonSerializer.Serialize(report, new JsonSerializerOptions { WriteIndented = true }));
return 0;

// Current is visited first. The second pass charges the list, its entire backing array,
// and only the objects reached from the historical sheets that Current did not already reach.
static Dictionary<string, Totals> Measure(ClrObject root, HashSet<ulong> seen)
{
    var byType = new Dictionary<string, Totals>(StringComparer.Ordinal);
    var typeNames = new Dictionary<ulong, string>();
    var pending = new Stack<ClrObject>();
    if (seen.Add(root.Address)) pending.Push(root);
    while (pending.TryPop(out var obj))
    {
        if (!obj.IsValid || obj.IsFree || obj.Type is not { } type)
            throw new InvalidDataException($"Invalid object at 0x{obj.Address:x}.");
        if (!typeNames.TryGetValue(type.MethodTable, out var name))
            typeNames.Add(type.MethodTable, name = type.Name ?? throw new InvalidDataException($"Type at 0x{type.MethodTable:x} has no name."));
        var bytes = checked((long)obj.Size);
        byType[name] = byType.GetValueOrDefault(name) + new Totals(1, bytes, (bytes + 7) & ~7L);
        foreach (var child in obj.EnumerateReferences(carefully: false, considerDependantHandles: true))
            if (!child.IsNull && seen.Add(child.Address)) pending.Push(child);
    }
    return byType;
}

static object Summarize(Dictionary<string, Totals> byType)
{
    var sum = byType.Values.Aggregate(default(Totals), (a, b) => a + b);
    var topTypes = byType.OrderByDescending(item => item.Value.Bytes).ThenBy(item => item.Key, StringComparer.Ordinal)
        .Take(30).Select(item => new {
            type = item.Key, objectCount = item.Value.Count, bytes = item.Value.Bytes, alignedBytes = item.Value.AlignedBytes
        }).ToArray();
    return new { objectCount = sum.Count, bytes = sum.Bytes, alignedBytes = sum.AlignedBytes, topTypes };
}

internal readonly record struct Totals(long Count, long Bytes, long AlignedBytes)
{
    public static Totals operator +(Totals a, Totals b) =>
        new(a.Count + b.Count, a.Bytes + b.Bytes, a.AlignedBytes + b.AlignedBytes);
}
