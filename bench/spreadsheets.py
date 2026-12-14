"""Reproduce the Excel/Rowkeep comparison on synthetic data only, Windows."""
import argparse
import csv
import json
import platform
import statistics
import subprocess
import tempfile
import time
from collections import defaultdict
from pathlib import Path

import openpyxl
import psutil
import win32com.client
import win32process
import xlsxwriter

from compare import EXE, ROOT, digest, generate

HEADER = ("SKU", "Region", "Amount", "Batch")
KEYS = 1000


def csv_file(path, header, rows):
    with path.open("w", encoding="utf-8-sig", newline="") as stream:
        out = csv.writer(stream)
        out.writerow(header)
        out.writerows(rows)


def fixtures(root, n):
    rows = [(f"SKU-{i % KEYS:04}", f"Zone-{i // 100 % 10:02}",
             i * 7919 % n + 1, f"Lot-{i}") for i in range(n)]
    prices = [(f"SKU-{i:04}", i + 10) for i in range(KEYS)]
    for name, header, data in [("sales", HEADER, rows), ("prices", ("SKU", "Price"), prices)]:
        csv_file(root / f"{name}.csv", header, data)
        with xlsxwriter.Workbook(root / f"{name}.xlsx") as book:
            sheet = book.add_worksheet(name)
            sheet.write_row(0, 0, header)
            for i, row in enumerate(data, 1):
                sheet.write_row(i, 0, row)
    sums = defaultdict(int)
    for _, zone, amount, _ in rows:
        sums[zone] += amount
    csv_file(root / "pivot.csv", ("Region", "Sum of Amount"), sorted(sums.items()))
    csv_file(root / "sort.csv", HEADER, sorted(rows, key=lambda r: r[2]))
    csv_file(root / "filter.csv", HEADER, (r for r in rows if r[1] == "Zone-03"))
    csv_file(root / "dedup.csv", HEADER, rows[:KEYS])
    csv_file(root / "vlookup.csv", (*HEADER, "Price"),
             ((*row, i % KEYS + 10) for i, row in enumerate(rows)))


def run_excel(app, op, src, dest, lookup, n):
    books = []
    try:
        begin = time.perf_counter_ns()
        book = app.Workbooks.Open(str(src), UpdateLinks=0, ReadOnly=True)
        books.append(book)
        sheet = book.Worksheets(1)
        result = sheet
        if op == "dedup":
            sheet.UsedRange.RemoveDuplicates(1, 1)
        elif op == "sort":
            sheet.Range(f"A2:D{n+1}").Sort(sheet.Range("C2"), 1)
        elif op == "filter":
            sheet.UsedRange.AutoFilter(2, "Zone-03")
            result = book.Worksheets.Add()
            sheet.UsedRange.SpecialCells(12).Copy(result.Range("A1"))
        elif op == "vlookup":
            ref = app.Workbooks.Open(str(lookup), UpdateLinks=0, ReadOnly=True)
            books.append(ref)
            sheet.Range("E1").Value = "Price"
            sheet.Range(f"E2:E{n+1}").FormulaR1C1 = (
                f"=VLOOKUP(RC1,'[{ref.Name}]prices'!R2C1:R{KEYS+1}C2,2,FALSE)")
            book.Activate()
        elif op == "pivot":
            result = book.Worksheets.Add()
            cache = book.PivotCaches().Create(1, f"'sales'!R1C1:R{n+1}C4")
            pivot = cache.CreatePivotTable(result.Range("A1"), "Totals")
            pivot.PivotFields("Region").Orientation = 1
            pivot.AddDataField(pivot.PivotFields("Amount"), "Sum of Amount", -4157)
            pivot.RowGrand = False
            pivot.ColumnGrand = False
            pivot.RowAxisLayout(1)
        result.Activate()
        book.SaveAs(str(dest), FileFormat=51 if dest.suffix == ".xlsx" else 62, AddToMru=False)
    finally:
        for workbook in reversed(books):
            workbook.Close(False)
    return time.perf_counter_ns() - begin


def run_rust(op, src, dest, lookup):
    params = {"dedup": ["SKU"], "convert": [], "sort": ["Amount", "asc", "number"],
              "filter": ["Region", "eq", "Zone-03"], "pivot": ["Region", "Amount", "sum"],
              "vlookup": ["SKU", lookup, "SKU", "Price"]}
    command = [EXE, op, src, dest, *params[op]]
    start = time.perf_counter_ns()
    with subprocess.Popen(command, stdout=subprocess.DEVNULL) as proc:
        code = proc.wait(timeout=120)
        elapsed = time.perf_counter_ns() - start
        if code:
            raise subprocess.CalledProcessError(code, command)
        peak = win32process.GetProcessMemoryInfo(proc._handle)["PeakWorkingSetSize"]
    return elapsed, peak


def verify(dest, expected):
    if dest.suffix == ".xlsx":
        book = openpyxl.load_workbook(dest, read_only=True, data_only=True)
        try:
            with dest.with_suffix(".check").open("w", encoding="utf-8-sig", newline="") as f:
                output = csv.writer(f)
                for i, row in enumerate(book.active.values):
                    if i and not isinstance(row[2], (int, float)):
                        raise ValueError("Amount column lost numeric type")
                    output.writerow(row)
        finally:
            book.close()
        dest = dest.with_suffix(".check")
    if digest(dest) != digest(expected):
        with dest.open("rb") as a, expected.open("rb") as b:
            for i, (x, y) in enumerate(zip(a, b)):
                if x != y:
                    raise ValueError(f"{dest.name} line {i+1}: {x[:150]!r} vs {y[:150]!r}")
        raise ValueError(f"output length mismatch for {dest.name}")


def case(root, app, op, src, out_ext, expected, n, runs):
    lookup = root / ("prices" + src.suffix)
    case_id = f"{op} {src.suffix} to {out_ext} {n}"
    item = dict(case=case_id, input_sha256=digest(src), expected_csv_sha256=digest(expected),
                excel_ns=[], rust_ns=[], rust_peak_bytes=[])
    if op == "vlookup":
        item["lookup_sha256"] = digest(lookup)
    for iteration in range(runs+1):
        for tool in (["excel","rust"] if iteration%2 == 0 else ["rust","excel"]):
            dest = root / (tool + out_ext)
            if tool == "excel":
                elapsed = run_excel(app, op, src, dest, lookup, n)
            else:
                elapsed, peak = run_rust(op, src, dest, lookup)
                if iteration:
                    item["rust_peak_bytes"].append(peak)
            verify(dest, expected)
            dest.unlink()
            if iteration:
                item[tool+"_ns"].append(elapsed)
    a,b = (statistics.median(item[k+"_ns"]) for k in ("excel","rust"))
    print(case_id, round(a/1e6,2), round(b/1e6,2), round(a/b,2), flush=True)
    return item


def benchmark(root, n, runs, legacy):
    fixtures(root, n)
    known = set(psutil.pids())
    app = win32com.client.DispatchEx("Excel.Application")
    pid = win32process.GetWindowThreadProcessId(app.Hwnd)[1]
    if pid in known:
        raise RuntimeError("Excel did not provide a separate process")
    try:
        app.DisplayAlerts = False
        app.AutomationSecurity = 3
        app.ScreenUpdating = False
        report = dict(excel_build=str(app.Build), platform=platform.platform(),
                      cpu=platform.processor(), rust_sha256=digest(EXE),
                      rust_bytes=EXE.stat().st_size, runs=runs, cases=[])
        for ext in (".csv", ".xlsx"):
            source = root / ("sales" + ext)
            for op in ("dedup","sort","filter","vlookup","pivot"):
                report["cases"].append(case(root, app, op, source, ".csv", root / (op+".csv"), n, runs))
        source = root / "sales.xlsx"
        report["cases"].append(case(root, app, "convert", source, ".xlsx", root/"sales.csv", n, runs))
        if legacy:
            for count, keys in [(10000,5000), (100000,90000), (500000,100000)]:
                source, expected = root/"legacy.csv", root/"legacy-out.csv"
                generate(source, expected, count, keys)
                report["cases"].append(case(root, app, "dedup", source, ".csv", expected, count, runs))
        return report
    finally:
        app.Quit()


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--rows", type=int, default=100_000)
    parser.add_argument("--runs", type=int, default=5)
    parser.add_argument("--legacy", action="store_true")
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    if not KEYS <= args.rows <= 500_000 or not 1 <= args.runs <= 100 or args.output.exists():
        parser.error("choose 1000 to 500000 rows, 1 to 100 runs and a new output file")
    with tempfile.TemporaryDirectory(dir=ROOT/"target") as folder:
        result = benchmark(Path(folder), args.rows, args.runs, args.legacy)
    with args.output.open("x") as stream:
        json.dump(result, stream, indent=2)
        stream.write("\n")
