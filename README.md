# Rowkeep

A Rust command-line tool for CSV and XLSX files. Remove duplicate rows, sort, filter, look up values across files, and build pivot summaries without installing Excel.

On a 100,000-row sales table, an exact VLOOKUP took **29.64 ms from CSV** and **59.16 ms from XLSX**. Both runs wrote a CSV. The corresponding Excel runs took 1.88 s and 1.54 s. [See all 14 benchmarks and how to reproduce them](bench/README.md).

## Quick start

Install [Rust](https://rustup.rs/) and run the following in PowerShell. The repository includes [sample inventory](examples/inventory.csv) and [sales data](examples/sales.csv).

```powershell
git clone https://github.com/rajpreetcodes/rowkeep.git
cd rowkeep
cargo build --release --locked
.\target\release\rowkeep.exe examples\inventory.csv target\unique.csv SKU
Get-Content target\unique.csv
```

The example keeps the first `p-12` from Mumbai and drops the later `P-12` from Delhi. It reads four rows and keeps three. Pick a new output filename for each run. Rowkeep writes a temporary file beside the destination and refuses to overwrite an existing file.

## Spreadsheet commands

These examples run from the same directory. Each command chooses the file format from the extension. The first command creates the workbook used by the following examples.

```powershell
$rk = ".\target\release\rowkeep.exe"
& $rk convert examples/sales.csv target/sales.xlsx
& $rk dedup target/sales.xlsx target/first.xlsx SKU
& $rk sort target/sales.xlsx target/sorted.csv Units desc number
& $rk filter target/sales.xlsx target/west.csv Region eq West
& $rk vlookup target/sales.xlsx target/products.xlsx SKU examples/inventory.csv SKU Product
& $rk pivot target/sales.xlsx target/summary.xlsx Region Units sum Month
```

The pivot produces the following table. In the lookup, `P-99` has no match and gets the text `#N/A`.

| Region | Feb | Jan |
| --- | ---: | ---: |
| South | 2 | 13 |
| West | 8 | 7 |

### Command reference

`rowkeep [--sheet NAME] COMMAND INPUT OUTPUT [arguments]`

| Command | Arguments after the input and output paths | Behavior |
| --- | --- | --- |
| `convert` | none | Export one table as CSV or XLSX. |
| `dedup` | `COLUMN` | Keep the first matching row. The original three-argument form still works. |
| `sort` | `COLUMN [asc\|desc] [auto\|text\|number]` | Stable order, blank cells last. Defaults to ascending and numeric if all nonblank cells are finite numbers. Use text for identifiers. |
| `filter` | `COLUMN OP VALUE` | Text supports `eq`, `ne`, `contains`. Numeric `lt`, `le`, `gt`, `ge` skip blanks and reject invalid numbers. |
| `vlookup` | `KEY FILE LOOKUP_KEY RETURN_COLUMN [LOOKUP_SHEET]` | Append the first exact match from another table. The return column name must be new. Approximate matching and wildcards are unsupported. |
| `pivot` | `ROW VALUE AGGREGATE [COLUMN]` | Group by row and optionally a second axis. Use `sum`, `count`, `avg`, `min` or `max`. Blank values are ignored. Count includes nonblank text. Absent combinations are blank. |

Use `--sheet "Sheet Name"` before the command to select an input worksheet. The default is the first sheet. A second sheet in the same workbook can be used for lookup by repeating the filename and providing the final sheet name.

## Data and limits

Rowkeep reads header-led tables starting in row 1. It skips completely empty worksheet rows and rejects data beyond the header width. Output is a new single-sheet workbook with values only. Formula results depend on saved caches. Rowkeep does not calculate formulas or preserve worksheet formatting, extra sheets, charts or macros. Pivot results are static summaries without interactive Excel controls.

XLSX numbers and booleans keep their types when written to XLSX. Date cells use their underlying serial numbers. CSV fields become literal text in XLSX, including leading zeroes and strings starting with `=`. Numeric sorting and aggregates use finite 64-bit floating point. Comparisons use the text representation of keys, with ASCII case folding. CSV output preserves formula-like strings, so import untrusted CSV as text.

Each input is limited to 128 MiB and 1,048,575 data rows. Tables support up to 16,384 columns. XLSX archives have limits of 4,096 parts and 256 MiB of declared expanded data. Worksheet input, buffered sorts, lookup tables and pivot output are capped at five million data cells each. CSV processing streams rows except when a sort or lookup index needs them in memory.

### Key matching and CSV parsing

- Use the exact column heading. Missing and repeated key headings are errors.
- ASCII letters match regardless of case. Other characters, spaces and leading zeroes are preserved. Empty keys match one another. The first matching row wins, in input order.
- Input is comma-delimited UTF-8 with a header and a consistent number of fields. Quoted commas, escaped quotes and embedded newlines are supported. Output uses UTF-8 with a BOM and CRLF record separators.
- Completely blank lines are skipped by the CSV parser. It accepts some malformed quoting, so use a separate validator if strict validation matters.

## Benchmarks

Median end-to-end speedups over desktop Excel for the 100,000-row sales fixture on Windows 11. Each operation saved a UTF-8 CSV. Excel was already open and each Rowkeep run started a new process.

| Operation | CSV input | XLSX input |
| --- | ---: | ---: |
| Remove duplicates | 34.83× | 17.93× |
| Sort by amount | 25.57× | 15.55× |
| Filter by region | 46.87× | 18.68× |
| Exact VLOOKUP | 63.45× | 25.97× |
| Pivot sum | 27.97× | 13.73× |

The separate XLSX-to-XLSX round trip took **331 ms** in Rowkeep and **987 ms** in Excel (2.99×). Across all 14 cases, including three inventory datasets, seven reached the 20× target. Results vary with file layout, hardware and the number of output rows.

[Benchmark method and full results](bench/README.md) · [Raw measurements](bench/windows-2026-12-14-parallel.json) · [Worker comparison](bench/threads-2026-12-14.json)

## Parallel XLSX reader

The [parallel reader](src/parallel.rs) resolves the selected worksheet through the workbook's relationships. It decompresses the shared strings and worksheet concurrently, splits the worksheet at complete row boundaries and gives each worker a slice of XML. Each worker borrows the same read-only string table. Rowkeep joins the results in source order before applying the command, preserving the first match and the order of ties.

The optimized reader handles rectangular, unstyled tables with shared strings, numeric values and booleans. Its limits are 64 KiB to 32 MiB for the input file, 64 MiB for the worksheet XML and 16 MiB for shared strings. Small files, sparse sheets, inline strings, styled cells, formulas and other unsupported layouts use the general Calamine reader. A failed fast-path attempt never publishes a partial result.

By default Rowkeep uses up to six workers, with fewer on small worksheets or machines with fewer available processors. Set `ROWKEEP_XLSX_THREADS` to a number from 1 through 8 to tune it, or 0 to force Calamine. CSV sorting now serializes each row once and sorts its byte offsets. Workbook output uses ZIP compression level 3.

## Development

In [the table reader](src/table.rs), the CSV loop reuses one `StringRecord`. The key borrowed from it only lasts until that buffer is reused. The [deduplication code](src/operations.rs) gives the hash set an owned lowercase copy of each distinct key, so previously seen keys remain valid while the rows stream past.

```powershell
cargo fmt --check
cargo check --locked
cargo clippy --locked --all-targets -- -D warnings
cargo test --locked
cargo test --locked --release
```

[Archive Lab](https://github.com/rajpreetcodes/archive-lab) compares Rust archive operations with 7-Zip.
