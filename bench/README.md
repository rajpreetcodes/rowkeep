# Rowkeep benchmarks

Run all commands from the [repository root](../README.md). The Python scripts generate synthetic inputs locally.

## Excel comparison with the parallel reader, December 14, 2026

**7 of 14 workloads reached 20×.** Rowkeep was faster in 70 of 70 timed pairs. The five main CSV cases all cleared 20×. XLSX VLOOKUP also cleared the target. The XLSX round trip took the longest in Rowkeep.

Five timed runs per tool per case on a Ryzen 5 4600H, Windows 11, Excel build 20625 and Rust 1.100.1. Speedup is the ratio of unrounded medians. The release binary is 2,974,720 bytes. [Raw Excel comparison](windows-2026-12-14-parallel.json) · [Previous spreadsheet build](windows-2026-12-14-spreadsheets.json)

| Operation | Format | Rows | Excel ms | Rowkeep ms | Speedup | Rowkeep peak MiB |
| --- | --- | ---: | ---: | ---: | ---: | ---: |
| Deduplicate | CSV to CSV | 100,000 | 974.53 | 27.98 | **34.83×** | 5.20 |
| Numeric sort | CSV to CSV | 100,000 | 1,191.62 | 46.60 | **25.57×** | 14.00 |
| Filter | CSV to CSV | 100,000 | 1,001.43 | 21.37 | **46.87×** | 5.17 |
| VLOOKUP | CSV to CSV | 100,000 | 1,880.85 | 29.64 | **63.45×** | 5.30 |
| Pivot sum | CSV to CSV | 100,000 | 954.58 | 34.13 | **27.97×** | 5.27 |
| Deduplicate | XLSX to CSV | 100,000 | 868.73 | 48.45 | 17.93× | 21.79 |
| Numeric sort | XLSX to CSV | 100,000 | 1,069.68 | 68.80 | 15.55× | 21.79 |
| Filter | XLSX to CSV | 100,000 | 881.78 | 47.19 | 18.68× | 22.16 |
| VLOOKUP | XLSX to CSV | 100,000 | 1,536.48 | 59.16 | **25.97×** | 22.01 |
| Pivot sum | XLSX to CSV | 100,000 | 843.99 | 61.46 | 13.73× | 21.87 |
| Round trip | XLSX to XLSX | 100,000 | 987.16 | 330.64 | 2.99× | 21.90 |
| Inventory, 5,000 kept | CSV to CSV | 10,000 | 261.54 | 15.21 | 17.20× | 5.35 |
| Inventory, 90,000 kept | CSV to CSV | 100,000 | 1,187.38 | 80.73 | 14.71× | 11.45 |
| Inventory, 100,000 kept | CSV to CSV | 500,000 | 5,764.92 | 169.01 | **34.11×** | 11.45 |

## Benchmark method for spreadsheet operations

[The spreadsheet harness](spreadsheets.py) uses desktop Excel via COM on Windows. Excel is open before timing starts. Each timed run opens the same input file as Rowkeep, performs the operation, saves the result and closes the workbook. Rowkeep starts a fresh CLI process on each run. Timing excludes fixture generation and verification. One warmup per tool and case is discarded, then the order alternates across five timed pairs.

The main fixture has 100,000 sales rows, 1,000 distinct SKUs and ten regions. Each operation runs from CSV and XLSX to a UTF-8 CSV. Excel uses Remove Duplicates, numeric range sort, AutoFilter with a copy of visible rows, exact VLOOKUP against 1,000 prices, or a native PivotTable summing amounts by region. Each CSV must match an independently generated answer by SHA-256. For the XLSX round trip, the harness reopens each workbook with openpyxl, checks the amount column is numeric and compares the exported cell values. XLSX package bytes can differ.

Three additional cases reuse the original CSV fixtures below. Results depend on data distribution, hardware and application versions. The new suite records Rowkeep's process peak working set. A reused Excel process has a cumulative high-water mark, so the new suite does not claim per-operation memory savings.

To reproduce, use Windows with Excel, Python 3.11 or later, and the Python packages `pywin32`, `psutil`, `openpyxl` and `xlsxwriter`. Choose a fresh output path.

```powershell
cargo build --release --locked
python bench/spreadsheets.py --runs 5 --legacy --output target/my-spreadsheet-results.json
```

## Worker comparison

The following medians in milliseconds include process startup, reading a 100,000-row XLSX file, performing the operation and saving CSV. The [reader harness](reader.py) rotates execution order and checks every output against an independently generated CSV. The previous binary matches the SHA-256 in the first spreadsheet benchmark. The last column includes all changes since that build, including the CSV sort optimization. [Raw worker timings](threads-2026-12-14.json)

| Operation | Previous | 1 worker | 2 | 4 | 6 | 8 | Previous / 6 |
| --- | ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| Deduplication | 351.68 | 71.33 | 49.94 | 49.67 | 48.00 | 47.58 | 7.33× |
| Numeric sort | 401.42 | 91.96 | 71.09 | 70.45 | 68.68 | 69.79 | 5.84× |
| Filter | 343.21 | 70.43 | 50.59 | 47.70 | 47.31 | 47.29 | 7.25× |
| VLOOKUP | 386.98 | 82.52 | 63.15 | 59.92 | 64.79 | 58.77 | 5.97× |
| Pivot sum | 469.71 | 91.02 | 73.45 | 71.76 | 67.46 | 68.22 | 6.96× |

For a local comparison with the current build's Calamine path, run the command below. To measure a saved older release instead, add `--baseline PATH_TO_EXE`.

```powershell
python bench/reader.py --runs 5 --output target/my-worker-results.json
```

## Original CSV baseline

These earlier figures describe the CSV-only version before spreadsheet support.

On 500,000 input rows, Rowkeep kept 100,000 rows in **185 ms**. Excel took **6.66 seconds**. Both produced byte-identical CSVs in every measured run.

| Input rows | Kept | Excel | Rowkeep | Speedup | Peak MiB, Excel / Rowkeep | Lower peak |
| ---: | ---: | ---: | ---: | ---: | ---: | ---: |
| 10,000 | 5,000 | 335.41 ms | 18.48 ms | 18.15× | 150.73 / 5.30 | 96.5% |
| 100,000 | 90,000 | 1,343.45 ms | 68.76 ms | 19.54× | 168.87 / 11.30 | 93.3% |
| 500,000 | 100,000 | 6,655.86 ms | 184.97 ms | 35.98× | 238.64 / 11.30 | 95.3% |

[Raw measurements](windows-2026-12-14.json) contain five timed runs per tool per case. Values above are medians on a Ryzen 5 4600H running Windows 11 with Excel build 20625 and Rust 1.100.1. Speedup divides the Excel median by the Rowkeep median before rounding. The largest fixture has more duplicates than the others, so these results reflect both the input size and the fraction of rows written. They apply to this CSV workflow only.

The original CSV-only executable was 248,832 bytes (243 KiB).

### How the original comparison works

[The Windows harness](compare.py) generates four columns of synthetic inventory data. A repeated SKU changes case and has a different lot number. The generator writes the expected first occurrences separately. Each tool must match that file's SHA-256 digest, including order, quoting and line endings.

Each Excel run gets a separate hidden instance. Timing starts **after** Excel launches and covers opening the CSV, running native `RemoveDuplicates`, saving a UTF-8 CSV and closing the workbook. Rowkeep timing includes starting a new process and waiting for it to exit. The harness alternates order and discards one warmup per tool per case. Peak working set includes the whole process, including Excel's application overhead. It excludes the Python harness.

To run the original fixtures against the current build, use Windows with desktop Excel and a Python environment with `pywin32` and `psutil`.

```powershell
python bench/compare.py --runs 5 --output target/my-results.json
```
