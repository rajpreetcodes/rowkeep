"""Compare worker counts on identical XLSX files without launching Excel."""
import argparse
import json
import os
import tempfile
from pathlib import Path
from statistics import median

import spreadsheets as bench


def compare(folder, runs, variants, operations):
    bench.fixtures(folder, 100_000)
    source = folder / "sales.xlsx"
    result = {"input_sha256": bench.digest(source), "runs": runs, "variants": {}, "cases": {}}
    for name, (exe, workers) in variants.items():
        result["variants"][name] = {"sha256": bench.digest(exe), "threads": workers}
    for op in operations:
        target = folder / "result.csv"
        expected = folder / (op + ".csv")
        samples = {k: [] for k in variants}
        order = list(variants)
        for i in range(runs + 1):
            for name in order:
                bench.EXE, workers = variants[name]
                os.environ["ROWKEEP_XLSX_THREADS"] = str(workers)
                elapsed, peak = bench.run_rust(op, source, target, folder / "prices.xlsx")
                bench.verify(target, expected)
                target.unlink()
                if i:
                    samples[name].append({"ns": elapsed, "peak_bytes": peak})
            order = order[1:] + order[:1]
        result["cases"][op] = samples
        print(op, {key: round(median(row["ns"] for row in values)/1e6, 2)
                   for key, values in samples.items()}, flush=True)
    return result


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--output", type=Path, required=True)
    parser.add_argument("--runs", type=int, default=5)
    parser.add_argument("--baseline", type=Path)
    args = parser.parse_args()
    if not 1 <= args.runs <= 100 or args.output.exists():
        parser.error("choose 1 to 100 runs and a new output path")
    variants = {"original": (args.baseline or bench.EXE, 0)}
    variants.update({str(n): (bench.EXE, n) for n in (1, 2, 4, 6, 8)})
    with tempfile.TemporaryDirectory(dir=bench.ROOT / "target") as folder:
        result = compare(Path(folder), args.runs, variants, ("dedup", "sort", "filter", "vlookup", "pivot"))
    with args.output.open("x") as f:
        json.dump(result, f, indent=2)
        f.write("\n")
