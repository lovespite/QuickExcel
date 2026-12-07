using System.Diagnostics;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text.Json;
using QuickExcel.Domain;
using QuickExcel.Storage;

namespace QuickExcel.Prototypes.PackedCells;

internal static class Program
{
    private const int EditBatches = 32;
    private const int ScrollPasses = 8;
    private static readonly JsonSerializerOptions Json = new(JsonSerializerDefaults.Web) { WriteIndented = true };

    public static int Main(string[] args)
    {
        CultureInfo.DefaultThreadCurrentCulture = CultureInfo.InvariantCulture;
        if (args is ["verify" or "verify-followup", var file, var output])
        {
            var book = new TypedWorkbookStorage().Open(file);
            var sheet = book.Sheets.Single(s => s.Name == "问题明细");
            var workload = Workload.From(book, sheet);
            Write(output, args[0] == "verify" ? Verification.Run(sheet, workload) : RowVerification.Run(sheet, workload));
            return 0;
        }
        if (args.Length != 4 || args[0] is not ("bench" or "heap" or "bench-followup" or "heap-followup"))
            throw new ArgumentException("Expected verify FILE OUT, bench FILE BACKEND OUT, or heap FILE BACKEND open|history (also with -followup).");
        var followup = args[0].EndsWith("-followup", StringComparison.Ordinal);
        if (followup ? args[2] is not ("dictionary" or "block256" or "page64" or "page32")
                     : args[2] is not ("baseline" or "packed"))
            throw new ArgumentException("Unknown storage backend for this experiment.");
        var (roots, work) = Load(args[1], args[2]);
        if (args[0] is "heap" or "heap-followup")
        {
            if (args[3] == "history") Apply(roots, work.Dispersed);
            else if (args[3] != "open") throw new ArgumentException("Unknown heap phase.");
            ProbeRoots.Inspectable = roots;
            Collect();
            Console.WriteLine("READY");
            Console.Out.Flush();
            Console.ReadLine();
            return 0;
        }
        Collect();
        Write(args[3], followup ? BenchmarkRowReads(args[2], roots, work) : Benchmark(args[2], roots, work));
        return 0;
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static (ProbeRoots, Workload) Load(string file, string backend)
    {
        var book = new TypedWorkbookStorage().Open(file);
        var sheet = book.Sheets.Single(s => s.Name == "问题明细");
        var work = Workload.From(book, sheet);
        IPrototypeSheet store = backend switch
        {
            "baseline" or "dictionary" => new DictionarySheet(sheet.Cells),
            "packed" or "block256" => PackedSheet.From(sheet),
            "page64" => PackedSheet.From(sheet, 64),
            "page32" => PackedSheet.From(sheet, 32),
            _ => throw new ArgumentException("Unknown storage backend.", nameof(backend))
        };
        return (new ProbeRoots(store), work);
    }

    private static void Write(string path, object value) => File.WriteAllText(path, JsonSerializer.Serialize(value, Json));

    private static void Collect()
    {
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
        GC.WaitForPendingFinalizers();
        GC.Collect(2, GCCollectionMode.Forced, blocking: true, compacting: true);
    }

    internal static double NumberFor(int step) => 1_000_000 + step + 0.25;

    internal static void Apply(ProbeRoots roots, CellPosition[] edits)
    {
        for (int i = 0; i < edits.Length; i++) roots.Edit(edits[i], NumberFor(i));
    }

    private static long RestoreAndRead(ProbeRoots roots, CellPosition[] edits)
    {
        long checksum = 0;
        for (int i = edits.Length - 1; i >= 0; i--)
        {
            roots.Undo();
            var p = edits[i];
            var previous = roots.Current.Read(p.Row, p.Column);
            checksum = unchecked(checksum * 31 + BitConverter.DoubleToInt64Bits(previous.Value.NumberValue));
        }
        return checksum;
    }

    private static object Benchmark(string backend, ProbeRoots roots, Workload work)
    {
        // Exercise each timed code path, reserve history capacity, then release the warm-up versions.
        work.Scroll(roots.Current, false);
        work.Scroll(roots.Current, true);
        WarmEdits(roots, work);
        Collect();

        var metrics = new Dictionary<string, Measurement>();
        var scrollRead = new Measurement();
        var scrollFormatted = new Measurement();
        for (int pass = 0; pass < ScrollPasses; pass++)
        for (int stage = 0; stage < 2; stage++)
        {
            bool format = stage == pass % 2;
            var start = Counter.Start();
            long checksum = work.Scroll(roots.Current, format);
            var measurement = start.Stop(work.FrameCount, checksum);
            if (format) scrollFormatted += measurement;
            else scrollRead += measurement;
        }
        metrics.Add("scrollRead", scrollRead);
        metrics.Add("scrollFormatted", scrollFormatted);
        MeasureEdits(roots, work, metrics, includeUndoOnly: true);
        return new { backend, runtime = RuntimeInformation.FrameworkDescription, work.FrameCount, work.ReadsPerFrame,
            editBatches = EditBatches, scrollPasses = ScrollPasses, metrics };
    }

    private static object BenchmarkRowReads(string backend, ProbeRoots roots, Workload work)
    {
        var sheet = (IRowReadableSheet)roots.Current;
        string[] modes = ["cellRead", "rowRead", "cellFormatted", "rowFormatted"];
        long Scan(int mode) => mode switch
        {
            0 => work.Scroll(sheet, false),
            1 => work.ScrollRow(sheet, false),
            2 => work.Scroll(sheet, true),
            3 => work.ScrollRow(sheet, true),
            _ => throw new ArgumentOutOfRangeException(nameof(mode))
        };
        for (int mode = 0; mode < modes.Length; mode++) Scan(mode);
        WarmEdits(roots, work);
        Collect();

        var metrics = new Dictionary<string, Measurement>();
        var totals = new Measurement[modes.Length];
        var gen0Counts = new int[modes.Length];
        // Balance each mode's position and its predecessor across four orders, twice.
        int[] firstOrder = [0, 1, 3, 2];
        for (int pass = 0; pass < ScrollPasses; pass++)
        foreach (var offset in firstOrder)
        {
            int mode = (offset + pass) % modes.Length;
            int collections = GC.CollectionCount(0);
            var start = Counter.Start();
            long checksum = Scan(mode);
            totals[mode] += start.Stop(work.FrameCount, checksum);
            gen0Counts[mode] += GC.CollectionCount(0) - collections;
        }
        var scrollGen0Collections = new Dictionary<string, int>();
        for (int i = 0; i < modes.Length; i++)
        {
            metrics.Add(modes[i], totals[i]);
            scrollGen0Collections.Add(modes[i], gen0Counts[i]);
        }
        MeasureEdits(roots, work, metrics, includeUndoOnly: false);
        return new { backend, runtime = RuntimeInformation.FrameworkDescription, work.FrameCount, work.ReadsPerFrame,
            editBatches = EditBatches, scrollPasses = ScrollPasses, metrics, scrollGen0Collections };
    }

    private static void WarmEdits(ProbeRoots roots, Workload work)
    {
        foreach (var edits in new[] { work.Local, work.Dispersed })
        {
            Apply(roots, edits);
            RestoreAndRead(roots, edits);
        }
    }

    private static void MeasureEdits(ProbeRoots roots, Workload work, Dictionary<string, Measurement> metrics, bool includeUndoOnly)
    {
        foreach (var (name, edits) in new[] { ("local", work.Local), ("dispersed", work.Dispersed) })
        {
            Collect();
            var edit = new Measurement();
            var undoOnly = new Measurement();
            var undoRead = new Measurement();
            for (int batch = 0; batch < EditBatches; batch++)
            {
                var start = Counter.Start();
                Apply(roots, edits);
                edit += start.Stop(edits.Length, 0);
                start = Counter.Start();
                var checksum = RestoreAndRead(roots, edits);
                undoRead += start.Stop(edits.Length, checksum);
                if (!includeUndoOnly) continue;
                Apply(roots, edits);
                start = Counter.Start();
                for (int i = 0; i < edits.Length; i++) roots.Undo();
                undoOnly += start.Stop(edits.Length, 0);
                if (roots.History.Count != 0) throw new InvalidDataException("Undo left live history entries.");
            }
            metrics.Add(name + "Edit", edit);
            if (includeUndoOnly) metrics.Add(name + "Undo", undoOnly);
            metrics.Add(name + "UndoRead", undoRead);
        }
    }

    private readonly record struct Counter(long Ticks, long Allocated)
    {
        public static Counter Start() => new(Stopwatch.GetTimestamp(), GC.GetAllocatedBytesForCurrentThread());
        public Measurement Stop(int operations, long checksum)
        {
            var elapsed = Stopwatch.GetTimestamp() - Ticks;
            return new Measurement(operations, elapsed * (1e9 / Stopwatch.Frequency),
                GC.GetAllocatedBytesForCurrentThread() - Allocated, checksum);
        }
    }

    private readonly record struct Measurement(int Operations, double Nanoseconds, long AllocatedBytes, long Checksum)
    {
        public static Measurement operator +(Measurement a, Measurement b) => new(a.Operations + b.Operations,
            a.Nanoseconds + b.Nanoseconds, a.AllocatedBytes + b.AllocatedBytes, unchecked(a.Checksum + b.Checksum));
    }
}
