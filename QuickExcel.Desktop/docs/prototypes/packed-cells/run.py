"""Run the packed-cell prototype comparison on Windows x64 with .NET 10."""

import argparse
import ctypes
from datetime import datetime, timezone
import hashlib
import json
import math
import os
from pathlib import Path
import platform
import shutil
from statistics import median
import subprocess
import sys
import tempfile
import threading
import time
import uuid


HERE = Path(__file__).resolve().parent
REPO = Path(__file__).resolve().parents[4]
ARTIFACTS = REPO / "artifacts"
PAIR_COUNT = 7
HISTORY_COUNT = 256
METRICS = ("scrollRead", "scrollFormatted", "localEdit", "localUndo", "localUndoRead",
           "dispersedEdit", "dispersedUndo", "dispersedUndoRead")
READY_TIMEOUT = 120
RUN_TIMEOUT = 300


def utc():
    return datetime.now(timezone.utc).isoformat()


def sha256(path):
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def read_object(path):
    with path.open(encoding="utf-8-sig") as stream:
        value = json.load(stream)
    if not isinstance(value, dict):
        raise ValueError(f"Expected a JSON object in {path}")
    return value


def summarize(report):
    verify = report["verify"]
    if verify["comparison"] != "passed":
        raise ValueError("Cell and undo verification did not pass")
    signatures = {}
    groups = {"baseline": {}, "packed": {}}
    for sample in report["samples"]:
        backend, pair = sample["backend"], sample["pair"]
        if backend not in groups or pair not in range(1, PAIR_COUNT + 1) or pair in groups[backend]:
            raise ValueError(f"Unexpected or duplicate sample: {backend}, pair {pair}")
        first = "baseline" if pair % 2 else "packed"
        if sample["orderInPair"] != (1 if backend == first else 2) or set(sample["metrics"]) != set(METRICS):
            raise ValueError(f"Incorrect process order or measurement phases: {backend}, pair {pair}")
        groups[backend][pair] = sample["metrics"]
        for name, metric in sample["metrics"].items():
            n, checksum = metric["operations"], metric["checksum"]
            expected = (verify["frameCount"] * sample["scrollPasses"] if name.startswith("scroll")
                        else HISTORY_COUNT * sample["editBatches"])
            elapsed, allocated = metric["nanoseconds"], metric["allocatedBytes"]
            if (type(n) is not int or n <= 0 or n != expected or type(checksum) is not int or
                    not math.isfinite(elapsed) or elapsed < 0 or type(allocated) is not int or allocated < 0):
                raise ValueError(f"Invalid counters: {backend}, pair {pair}, {name}")
            if signatures.setdefault(name, (n, checksum)) != (n, checksum):
                raise ValueError(f"Operation count or checksum differs: {backend}, pair {pair}, {name}")
    for backend, pairs in groups.items():
        if len(pairs) != PAIR_COUNT:
            raise ValueError(f"Expected {PAIR_COUNT} timing samples for {backend}")
        for stage, count in (("open", 0), ("history", HISTORY_COUNT)):
            heap = report["heaps"][backend][stage]
            if heap["historyCount"] != count:
                raise ValueError(f"Expected {count} historical sheets: {backend}, {stage}")
            for field in ("objectCount", "bytes", "alignedBytes"):
                if heap["current"][field] + heap["historyAdditional"][field] != heap["total"][field]:
                    raise ValueError(f"Inconsistent heap total: {backend}, {stage}, {field}")

    print("Reachable managed objects / aligned MiB")
    print(f"{'Backend':<9} {'Open current':>22} {'Edited current':>22} {'History additional':>22} {'Edited + history':>22}")
    for backend in groups:
        opened, edited = report["heaps"][backend]["open"], report["heaps"][backend]["history"]
        graphs = (opened["current"], edited["current"], edited["historyAdditional"], edited["total"])
        cells = [f"{graph['objectCount']:,} / {graph['alignedBytes'] / 2**20:.2f}" for graph in graphs]
        print(f"{backend:<9}" + "".join(f" {cell:>22}" for cell in cells))
    print(f"Median across {PAIR_COUNT} processes per backend; scroll per frame, edit and undo per cell")
    print(f"{'Phase':<20} {'Baseline us/op':>15} {'Packed us/op':>15} {'Baseline B/op':>15} {'Packed B/op':>15}")
    for name in METRICS:
        values = [median(row[name][counter] / row[name]["operations"] for row in pairs.values()) / scale
                  for counter, scale in (("nanoseconds", 1000), ("allocatedBytes", 1)) for pairs in groups.values()]
        print(f"{name:<20}" + "".join(f" {value:15.3f}" for value in values))


def environment(dotnet, env):
    def version(*args):
        command = subprocess.run([dotnet, *args], cwd=REPO, env=env, check=True,
                                 stdout=subprocess.PIPE, timeout=30)
        return command.stdout.decode("utf-8", errors="replace").strip()

    # MEMORYSTATUSEX uses two DWORDs followed by seven DWORDLONGs.
    status = (ctypes.c_uint64 * 8)()
    status[0] = ctypes.sizeof(status)
    if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):
        raise ctypes.WinError()
    return {
        "os": platform.platform(),
        "machine": platform.machine(),
        "processor": platform.processor(),
        "logicalProcessors": os.cpu_count(),
        "physicalMemoryBytes": status[1],
        "python": platform.python_version(),
        "dotnetExecutable": str(dotnet),
        "dotnetSdk": version("--version"),
        "dotnetRuntimes": version("--list-runtimes").splitlines(),
        "configuration": "Release",
        "DOTNET_TieredCompilation": env["DOTNET_TieredCompilation"],
    }


def run(command, env, timeout=RUN_TIMEOUT):
    # Inherit stdout and stderr so build errors and benchmark diagnostics stay visible.
    subprocess.run(command, cwd=REPO, env=env, check=True, timeout=timeout)


def capture(dotnet, bench, heap, workbook, backend, stage, work, env, command_name="heap"):
    label = f"heap-{backend}-{stage}"
    output = work / (label + ".json")
    log_path = work / (label + ".log")
    with log_path.open("wb") as log:
        child = subprocess.Popen([dotnet, bench, command_name, workbook, backend, stage],
                                 cwd=REPO, env=env, stdin=subprocess.PIPE, stdout=subprocess.PIPE)
        ready = threading.Event()
        finished = threading.Event()

        def drain_stdout():
            try:
                for line in child.stdout:
                    log.write(line)
                    log.flush()
                    if line.strip() == b"READY":
                        ready.set()
            finally:
                finished.set()

        reader = threading.Thread(target=drain_stdout, daemon=True)
        reader.start()
        try:
            deadline = time.monotonic() + READY_TIMEOUT
            while not ready.wait(0.1):
                if finished.is_set() or child.poll() is not None:
                    raise RuntimeError(f"{label} exited before READY; see {log_path}")
                if time.monotonic() >= deadline:
                    raise TimeoutError(f"{label} timed out waiting for READY; see {log_path}")
            run([dotnet, heap, str(child.pid), output], env)
            child.stdin.write(b"\n")
            child.stdin.flush()
            if child.wait(timeout=30) != 0:
                raise RuntimeError(f"{label} exited with {child.returncode}; see {log_path}")
        finally:
            if child.poll() is None:
                child.kill()
                child.wait(timeout=15)
            child.stdin.close()
            reader.join(timeout=5)
            child.stdout.close()
    result = read_object(output)
    if result["pid"] != child.pid or result["historyCount"] != (0 if stage == "open" else HISTORY_COUNT):
        raise ValueError(f"Unexpected process identity or history count in {output}")
    return result


def measure(dotnet, source, output, work):
    started = utc()
    env = os.environ.copy()
    env["DOTNET_TieredCompilation"] = "0"
    info = environment(dotnet, env)
    original_hash = sha256(source)
    workbook = work / "demo.xlsx"
    shutil.copyfile(source, workbook)
    if sha256(workbook) != original_hash:
        raise ValueError("The measurement copy differs from its source")

    build = work / "build"
    for project in (HERE / "PackedCells.csproj", HERE / "heap" / "Heap.csproj"):
        run([dotnet, "build", project, "-c", "Release", "--artifacts-path", build, "-v", "minimal"], env)
    bench = build / "bin" / "PackedCells" / "release" / "PackedCells.dll"
    heap = build / "bin" / "Heap" / "release" / "Heap.dll"
    for assembly in (bench, heap):
        if not assembly.is_file():
            raise FileNotFoundError(assembly)

    verified = work / "verify.json"
    run([dotnet, bench, "verify", workbook, verified], env)
    verify = read_object(verified)
    samples = []
    for pair in range(1, PAIR_COUNT + 1):
        order = ("baseline", "packed") if pair % 2 else ("packed", "baseline")
        for position, backend in enumerate(order, 1):
            print(f"Timing pair {pair}/{PAIR_COUNT}, {backend}", flush=True)
            timing = work / f"timing-{pair}-{backend}.json"
            run([dotnet, bench, "bench", workbook, backend, timing], env)
            sample = read_object(timing)
            if sample.get("backend") != backend or "metrics" not in sample:
                raise ValueError(f"Timing output lacks matching backend or metrics: {timing}")
            samples.append({**sample, "pair": pair, "orderInPair": position})

    heaps = {}
    for backend in ("baseline", "packed"):
        heaps[backend] = {}
        for stage in ("open", "history"):
            print(f"Heap snapshot: {backend}, {stage}", flush=True)
            heaps[backend][stage] = capture(dotnet, bench, heap, workbook, backend, stage, work, env)

    copy_hash = sha256(workbook)
    final_hash = sha256(source)
    if original_hash != final_hash or original_hash != copy_hash:
        raise ValueError("The source or the measurement copy changed during the run")
    report = {
        "startedUtc": started, "completedUtc": utc(), "environment": info,
        "input": {
            "path": str(source), "bytes": source.stat().st_size,
            "sha256Before": original_hash, "sha256After": final_hash, "copySha256After": copy_hash,
        },
        "verify": verify, "samples": samples, "heaps": heaps,
    }
    summarize(report)
    output.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.NamedTemporaryFile(dir=output.parent, prefix=output.name + ".", suffix=".tmp",
                                     mode="w", encoding="utf-8", delete=False) as temp:
        temporary = Path(temp.name)
        try:
            json.dump(report, temp, indent=2, ensure_ascii=False, allow_nan=False)
            temp.write("\n")
        except Exception:
            temp.close()
            temporary.unlink(missing_ok=True)
            raise
    try:
        os.replace(temporary, output)
    finally:
        temporary.unlink(missing_ok=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    pinned = ARTIFACTS / "tools" / "dotnet-10.0.404" / "dotnet.exe"
    parser.add_argument("--dotnet", default=str(pinned) if pinned.is_file() else "dotnet",
                        help="dotnet host with the .NET 10 SDK")
    parser.add_argument("--output", type=Path, help="aggregate JSON file (default: unique file under artifacts/analysis)")
    parser.add_argument("--summarize", type=Path, help="validate and summarize an existing aggregate JSON without rerunning")
    parser.add_argument("--work", type=Path, default=ARTIFACTS,
                        help="parent for a new temporary build and run directory inside repository artifacts")
    args = parser.parse_args()
    if args.summarize:
        summarize(read_object(args.summarize))
        return
    if sys.platform != "win32" or ctypes.sizeof(ctypes.c_void_p) != 8:
        parser.error("the heap measurement requires 64-bit Windows and Python")
    executable = shutil.which(args.dotnet)
    if executable is None:
        parser.error(f"dotnet host not found: {args.dotnet}")
    stamp = datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%SZ")
    output = (args.output or ARTIFACTS / "analysis" / f"packed-cells-{stamp}-{uuid.uuid4().hex[:8]}.json").resolve()
    if output.suffix.lower() != ".json":
        parser.error("--output must name a .json file")
    if output.exists() and output.is_relative_to(REPO / "QuickExcel.Desktop" / "docs"):
        parser.error("choose a new output file to preserve the checked-in measurement evidence")
    parent = args.work.resolve()
    if not parent.is_relative_to(ARTIFACTS.resolve()):
        parser.error("--work must be inside this repository's artifacts directory")
    parent.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(dir=parent, prefix="packed-cells-run-"))
    try:
        measure(Path(executable).resolve(), REPO / "examples" / "demo.xlsx", output, work)
    except (Exception, KeyboardInterrupt):
        print(f"Run files retained at {work}", file=sys.stderr, flush=True)
        raise
    shutil.rmtree(work)
    print(output)


if __name__ == "__main__":
    main()
