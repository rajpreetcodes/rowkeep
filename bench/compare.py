"""Windows. Benchmark only generated data in a new Excel instance."""
import argparse
import csv
import hashlib
import json
import platform
import statistics
import subprocess
import tempfile
import time
from pathlib import Path

import psutil
import win32com.client
import win32process


ROOT = Path(__file__).resolve().parents[1]
EXE = ROOT / "target/release/rowkeep.exe"


def digest(path):
    with path.open("rb") as file:
        return hashlib.file_digest(file, "sha256").hexdigest()


def generate(source, expected, rows, distinct):
    with source.open("w", encoding="utf-8-sig", newline="") as src, \
            expected.open("w", encoding="utf-8-sig", newline="") as dst:
        data, answer = csv.writer(src), csv.writer(dst)
        for writer in (data, answer):
            writer.writerow(["SKU", "Item", "Location", "Batch"])
        for i in range(rows):
            key = f"Part-{i % distinct:07d}"
            if i >= distinct:
                key = key.upper()
            record = [key, f'Brush, size "{i % 100}"', f"Bin-{i % 43}", f"Lot-{i}"]
            data.writerow(record)
            if i < distinct:
                answer.writerow(record)


def excel(source, target):
    known = set(psutil.pids())
    app = win32com.client.DispatchEx("Excel.Application")
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    if pid in known:
        raise RuntimeError("Excel did not provide a separate process")
    try:
        app.DisplayAlerts = False
        app.AutomationSecurity = 3
        app.ScreenUpdating = False
        process = psutil.Process(pid)
        binary = Path(process.exe())
        start = time.perf_counter_ns()
        book = app.Workbooks.Open(str(source), UpdateLinks=0, ReadOnly=True, Format=2)
        try:
            book.Worksheets(1).UsedRange.RemoveDuplicates(1, 1)
            book.SaveAs(str(target), FileFormat=62, AddToMru=False)
        finally:
            book.Close(False)
        elapsed = time.perf_counter_ns() - start
        return dict(ns=elapsed, peak_bytes=process.memory_info().peak_wset,
                    exe_bytes=binary.stat().st_size, build=str(app.Build))
    finally:
        app.Quit()


def rust(source, target):
    start = time.perf_counter_ns()
    with subprocess.Popen([EXE, source, target, "SKU"], stdout=subprocess.DEVNULL) as proc:
        code = proc.wait(timeout=120)
        elapsed = time.perf_counter_ns() - start
        if code:
            raise RuntimeError(f"Rowkeep exited with {code}")
        peak = win32process.GetProcessMemoryInfo(proc._handle)["PeakWorkingSetSize"]
    return dict(ns=elapsed, peak_bytes=peak, exe_bytes=EXE.stat().st_size)


def compare(root, rows, distinct, runs):
    source, expected = root / "input.csv", root / "expected.csv"
    generate(source, expected, rows, distinct)
    sha = digest(expected)
    result = dict(data_rows=rows, kept=distinct, source_bytes=source.stat().st_size,
                  input_sha256=digest(source), output_sha256=sha, excel=[], rust=[])
    for iteration in range(runs + 1):
        order = (excel, rust) if iteration % 2 == 0 else (rust, excel)
        for tool in order:
            dest = root / f"{tool.__name__}-{iteration}.csv"
            stats = tool(source, dest)
            if not stats["peak_bytes"] or digest(dest) != sha:
                raise RuntimeError(f"Missing memory data or incorrect output from {tool.__name__}")
            dest.unlink()
            if iteration:
                result[tool.__name__].append(stats)
        print(rows, distinct, "round", iteration, "verified", flush=True)
    for metric in ("ns", "peak_bytes"):
        a, b = (statistics.median(s[metric] for s in result[name]) for name in ("excel", "rust"))
        print(metric, a, b, "ratio", round(a / b, 2), flush=True)
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--runs", type=int, default=5)
    parser.add_argument("--output", type=Path, default=ROOT / "target/results.json")
    args = parser.parse_args()
    if args.runs < 1 or args.output.exists():
        parser.error("use positive runs and a new results file")
    report = dict(platform=platform.platform(), cpu=platform.processor(),
                  rust_sha256=digest(EXE), cases=[])
    with tempfile.TemporaryDirectory(dir=ROOT / "target") as folder:
        for rows, count in [(10_000, 5_000), (100_000, 90_000), (500_000, 100_000)]:
            report["cases"].append(compare(Path(folder), rows, count, args.runs))
    with args.output.open("x") as file:
        json.dump(report, file, indent=2)
        file.write("\n")
