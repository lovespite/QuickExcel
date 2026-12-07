"""Compare four cell stores and their cell/row access paths on Windows x64."""

import argparse
import ctypes
from datetime import datetime, timezone
import json
import math
import os
from pathlib import Path
import shutil
from statistics import median
import sys
import tempfile
import uuid

sys.dont_write_bytecode = True  # Keep generated files out of the prototype source directory.
import run as common


BACKENDS = ("dictionary", "block256", "page64", "page32")
READS = ("cellRead", "rowRead", "cellFormatted", "rowFormatted")
EDITS = ("localEdit", "localUndoRead", "dispersedEdit", "dispersedUndoRead")
# In each four-round block every backend occupies every slot once and follows
# every other backend once. Reverse the sequences for the second block.
FORWARD = [tuple(BACKENDS[(start + i) % 4] for i in (0, 1, 3, 2)) for start in range(4)]
SCHEDULE = FORWARD + [tuple(reversed(row)) for row in FORWARD]


def summarize(report):
    verify = report["verify"]
    if verify["comparison"] != "passed" or any(verify[k] != common.HISTORY_COUNT for k in ("localSteps", "dispersedSteps")):
        raise ValueError("Expected successful equivalence checks and two 256-edit traces")
    source = report["input"]
    if len({source["sha256Before"], source["sha256After"], source["copySha256After"]}) != 1:
        raise ValueError("Workbook fingerprints differ")
    groups = {backend: {} for backend in BACKENDS}
    signatures = {}
    for sample in report["samples"]:
        backend, round_number = sample["backend"], sample["round"]
        if (backend not in groups or type(round_number) is not int or not 1 <= round_number <= len(SCHEDULE)
                or round_number in groups[backend]):
            raise ValueError(f"Unexpected or duplicate {backend} sample in round {round_number}")
        if sample["orderInRound"] != SCHEDULE[round_number - 1].index(backend) + 1:
            raise ValueError(f"Incorrect position for {backend} in round {round_number}")
        if (sample["frameCount"] != verify["frameCount"] or sample["readsPerFrame"] != verify["readsPerFrame"]
                or sample["scrollPasses"] != 8 or sample["editBatches"] != 32):
            raise ValueError(f"Workload differs for {backend} in round {round_number}")
        metrics = sample["metrics"]
        if set(metrics) != set(READS + EDITS):
            raise ValueError(f"Unexpected metrics for {backend} in round {round_number}")
        for name, metric in metrics.items():
            n, checksum = metric["operations"], metric["checksum"]
            elapsed, allocated = metric["nanoseconds"], metric["allocatedBytes"]
            expected = (sample["frameCount"] * sample["scrollPasses"] if name in READS
                        else common.HISTORY_COUNT * sample["editBatches"])
            if (type(n) is not int or n <= 0 or n != expected or type(checksum) is not int
                    or not math.isfinite(elapsed) or elapsed < 0 or type(allocated) is not int or allocated < 0):
                raise ValueError(f"Invalid counters: {backend}, round {round_number}, {name}")
            if signatures.setdefault(name, (n, checksum)) != (n, checksum):
                raise ValueError(f"Operation count or checksum changed: {backend}, round {round_number}, {name}")
        for cell, row in (("cellRead", "rowRead"), ("cellFormatted", "rowFormatted")):
            if metrics[cell]["checksum"] != metrics[row]["checksum"]:
                raise ValueError(f"Cell and row access disagree: {backend}, round {round_number}, {row}")
        groups[backend][round_number] = metrics

    for backend, rounds in groups.items():
        if len(rounds) != len(SCHEDULE):
            raise ValueError(f"Expected {len(SCHEDULE)} independent processes for {backend}")
        for stage, expected in (("open", 0), ("history", common.HISTORY_COUNT)):
            heap = report["heaps"][backend][stage]
            if heap["historyCount"] != expected:
                raise ValueError(f"Wrong history length: {backend}, {stage}")
            for key in ("objectCount", "bytes", "alignedBytes"):
                if heap["current"][key] + heap["historyAdditional"][key] != heap["total"][key]:
                    raise ValueError(f"Heap total mismatch: {backend}, {stage}, {key}")

    print("Reachable managed objects / aligned MiB")
    print(f"{'Backend':<12} {'Open current':>22} {'Edited current':>22} {'History additional':>22} {'Edited + history':>22}")
    for backend in BACKENDS:
        opened, edited = report["heaps"][backend]["open"], report["heaps"][backend]["history"]
        graphs = (opened["current"], edited["current"], edited["historyAdditional"], edited["total"])
        cells = [f"{g['objectCount']:,} / {g['alignedBytes'] / 2**20:.3f}" for g in graphs]
        print(f"{backend:<12}" + "".join(f" {cell:>22}" for cell in cells))
    print(f"Medians of {len(SCHEDULE)} processes, microseconds / bytes per viewport frame or per cell edit/undo")
    print(f"{'Metric':<18}" + "".join(f" {b:>23}" for b in BACKENDS))
    for name in READS + EDITS:
        cells = []
        for rounds in groups.values():
            measurements = [m[name] for m in rounds.values()]
            us = median(m["nanoseconds"] / m["operations"] for m in measurements) / 1000
            b = median(m["allocatedBytes"] / m["operations"] for m in measurements)
            cells.append(f"{us:.3f} / {b:.3f}")
        print(f"{name:<18}" + "".join(f" {cell:>23}" for cell in cells))


def measure(dotnet, work):
    started = common.utc()
    env = {**os.environ, "DOTNET_TieredCompilation": "0"}
    info = common.environment(dotnet, env)
    build = work / "build"
    for project in (common.HERE / "PackedCells.csproj", common.HERE / "heap" / "Heap.csproj"):
        common.run([dotnet, "build", project, "-c", "Release", "--artifacts-path", build, "-v", "minimal"], env)
    bench = build / "bin" / "PackedCells" / "release" / "PackedCells.dll"
    heap = build / "bin" / "Heap" / "release" / "Heap.dll"
    source = common.REPO / "examples" / "demo.xlsx"
    fingerprint = common.sha256(source)
    workbook = work / source.name
    shutil.copyfile(source, workbook)
    if common.sha256(workbook) != fingerprint:
        raise ValueError("The measurement copy differs from the source workbook")

    verified = work / "verify.json"
    common.run([dotnet, bench, "verify-followup", workbook, verified], env)
    verify = common.read_object(verified)
    samples = []
    for round_number, sequence in enumerate(SCHEDULE, 1):
        for position, backend in enumerate(sequence, 1):
            print(f"Timing round {round_number}/{len(SCHEDULE)}, position {position}: {backend}", flush=True)
            output = work / f"timing-{round_number}-{backend}.json"
            common.run([dotnet, bench, "bench-followup", workbook, backend, output], env)
            sample = common.read_object(output)
            if sample["backend"] != backend:
                raise ValueError(f"Unexpected backend in {output}")
            samples.append({**sample, "round": round_number, "orderInRound": position})

    heaps = {}
    for backend in BACKENDS:
        heaps[backend] = {}
        for stage in ("open", "history"):
            print(f"Heap snapshot: {backend}, {stage}", flush=True)
            heaps[backend][stage] = common.capture(dotnet, bench, heap, workbook, backend, stage, work, env,
                                                    command_name="heap-followup")
    return {
        "startedUtc": started, "completedUtc": common.utc(), "environment": info,
        "input": {"path": str(source), "bytes": source.stat().st_size, "sha256Before": fingerprint,
                  "sha256After": common.sha256(source), "copySha256After": common.sha256(workbook)},
        "verify": verify, "samples": samples, "heaps": heaps,
    }


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    pinned = common.ARTIFACTS / "tools" / "dotnet-10.0.404" / "dotnet.exe"
    parser.add_argument("--dotnet", default=str(pinned) if pinned.is_file() else "dotnet")
    parser.add_argument("--summarize", type=Path, help="validate and summarize an existing follow-up report")
    parser.add_argument("--output", type=Path, help="aggregate JSON file; defaults to a fresh file under artifacts/analysis")
    parser.add_argument("--work", type=Path, default=common.ARTIFACTS, help="temporary run parent under repository artifacts")
    args = parser.parse_args()
    if args.summarize:
        summarize(common.read_object(args.summarize))
        return
    if sys.platform != "win32" or ctypes.sizeof(ctypes.c_void_p) != 8:
        parser.error("the heap measurement requires 64-bit Python on Windows")
    host = shutil.which(args.dotnet)
    if not host:
        parser.error(f"dotnet host not found: {args.dotnet}")
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    name = f"packed-cells-followup-{stamp}-{uuid.uuid4().hex[:8]}.json"
    output = (args.output or common.ARTIFACTS / "analysis" / name).resolve()
    if output.suffix.lower() != ".json" or output == (common.HERE / "results.json").resolve():
        parser.error("choose a JSON output path separate from the original results.json")
    if output.exists() and output.is_relative_to(common.REPO / "QuickExcel.Desktop" / "docs"):
        parser.error("choose a new output file to preserve existing documented evidence")
    parent = args.work.resolve()
    if not parent.is_relative_to(common.ARTIFACTS.resolve()):
        parser.error("--work must be inside this repository's artifacts directory")
    parent.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(dir=parent, prefix="packed-cells-followup-"))
    try:
        report = measure(Path(host).resolve(), work)
        summarize(report)
        output.parent.mkdir(parents=True, exist_ok=True)
        temporary = output.with_name(output.name + "." + uuid.uuid4().hex + ".tmp")
        try:
            with temporary.open("x", encoding="utf-8") as f:
                json.dump(report, f, indent=2, ensure_ascii=False, allow_nan=False)
                f.write("\n")
            os.replace(temporary, output)
        finally:
            temporary.unlink(missing_ok=True)
    except (Exception, KeyboardInterrupt):
        print(f"Run files retained at {work}", file=sys.stderr, flush=True)
        raise
    shutil.rmtree(work)
    print(output)


if __name__ == "__main__":
    main()
