use calamine::{Data, Reader, Xlsx, open_workbook};
use rust_xlsxwriter::Workbook;
use std::{fs, path::Path, process::Command};
use tempfile::tempdir;

fn cli(dir: &Path, args: &[&str], ok: bool) {
    let result = Command::new(env!("CARGO_BIN_EXE_rowkeep"))
        .args(args)
        .current_dir(dir)
        .output()
        .unwrap();
    assert_eq!(
        result.status.code(),
        Some(if ok { 0 } else { 1 }),
        "{args:?}: {}",
        String::from_utf8_lossy(&result.stderr)
    );
}

fn csv(dir: &Path, args: &[&str], expected: &str) {
    cli(dir, args, true);
    let output = dir.join("out.csv");
    assert_eq!(
        fs::read_to_string(&output).unwrap(),
        format!("\u{feff}{}", expected.replace('\n', "\r\n"))
    );
    fs::remove_file(output).unwrap();
}

#[test]
fn stable_sort_and_filters() {
    let dir = tempdir().unwrap();
    let d = dir.path();
    fs::write(d.join("in.csv"), "ID,N\nb,2\na,10\nC,2\nd,\n").unwrap();
    csv(
        d,
        &["sort", "in.csv", "out.csv", "N"],
        "ID,N\nb,2\nC,2\na,10\nd,\n",
    );
    csv(
        d,
        &["sort", "in.csv", "out.csv", "N", "desc", "number"],
        "ID,N\na,10\nb,2\nC,2\nd,\n",
    );
    csv(
        d,
        &["sort", "in.csv", "out.csv", "ID", "desc", "text"],
        "ID,N\nd,\nC,2\nb,2\na,10\n",
    );
    for (op, rows) in [
        ("ge", "b,2\na,10\nC,2\n"),
        ("gt", "a,10\n"),
        ("le", "b,2\nC,2\n"),
        ("lt", ""),
        ("eq", "b,2\nC,2\n"),
        ("ne", "a,10\nd,\n"),
    ] {
        csv(
            d,
            &["filter", "in.csv", "out.csv", "N", op, "2"],
            &format!("ID,N\n{rows}"),
        );
    }
    csv(
        d,
        &["filter", "in.csv", "out.csv", "ID", "contains", "c"],
        "ID,N\nC,2\n",
    );
}

#[test]
fn sorted_csv_preserves_quotes_multiline_fields_and_blank_ties() {
    let dir = tempdir().unwrap();
    let d = dir.path();
    fs::write(
        d.join("rows.csv"),
        "key,note\n,first\nx,\"some, text\"\n,second\nA,\"two\r\nlines\"\n",
    )
    .unwrap();
    csv(
        d,
        &["sort", "rows.csv", "out.csv", "key"],
        "key,note\nA,\"two\nlines\"\nx,\"some, text\"\n,first\n,second\n",
    );
    fs::write(d.join("out.csv"), "original").unwrap();
    cli(d, &["sort", "rows.csv", "out.csv", "key"], false);
    assert_eq!(fs::read(d.join("out.csv")).unwrap(), b"original");
}

#[test]
fn first_lookup_match_and_missing_key() {
    let dir = tempdir().unwrap();
    let d = dir.path();
    fs::write(d.join("in.csv"), "SKU\np1\nX\nP1\n").unwrap();
    fs::write(d.join("map.csv"), "ID,Label\nP1,\"one, first\"\np1,later\n").unwrap();
    cli(d, &["convert", "map.csv", "map.xlsx"], true);
    csv(
        d,
        &[
            "vlookup", "in.csv", "out.csv", "SKU", "map.xlsx", "ID", "Label",
        ],
        "SKU,Label\np1,\"one, first\"\nX,#N/A\nP1,\"one, first\"\n",
    );
}

#[test]
fn pivot_aggregates_and_sparse_cross_tab() {
    let dir = tempdir().unwrap();
    let d = dir.path();
    fs::write(
        d.join("in.csv"),
        "Team,Day,Value\nB,Wed,3\nA,Mon,1\na,Mon,5\nA,Wed,\n",
    )
    .unwrap();
    for (op, label, a, b) in [
        ("sum", "Sum", 6, 3),
        ("avg", "Average", 3, 3),
        ("count", "Count", 2, 1),
        ("min", "Min", 1, 3),
        ("max", "Max", 5, 3),
    ] {
        csv(
            d,
            &["pivot", "in.csv", "out.csv", "Team", "Value", op],
            &format!("Team,{label} of Value\nA,{a}\nB,{b}\n"),
        );
    }
    csv(
        d,
        &["pivot", "in.csv", "out.csv", "Team", "Value", "sum", "Day"],
        "Team,Mon,Wed\nA,6,0\nB,,3\n",
    );
}

#[test]
fn named_sheet_typed_values_and_literal_formulas() {
    let dir = tempdir().unwrap();
    let d = dir.path();
    let mut book = Workbook::new();
    book.add_worksheet().write_string(0, 0, "ignore").unwrap();
    let sheet = book.add_worksheet();
    sheet.set_name("Prices").unwrap();
    sheet.write_row(0, 0, ["ID", "Amount", "Flag"]).unwrap();
    sheet.write_string(1, 0, "=1+2").unwrap();
    sheet.write_number(1, 1, 1.25).unwrap();
    sheet.write_boolean(1, 2, true).unwrap();
    sheet.write_string(2, 0, "001").unwrap();
    sheet.write_string(3, 0, "001").unwrap();
    sheet.write_number(3, 1, 99).unwrap();
    book.save(d.join("in.xlsx")).unwrap();
    cli(
        d,
        &["--sheet", "Prices", "dedup", "in.xlsx", "out.xlsx", "ID"],
        true,
    );
    let mut read: Xlsx<_> = open_workbook(d.join("out.xlsx")).unwrap();
    let range = read.worksheet_range_at(0).unwrap().unwrap();
    assert_eq!(range.get_size(), (3, 3));
    assert_eq!(range.get((1, 0)), Some(&Data::String("=1+2".into())));
    assert_eq!(range.get((1, 1)), Some(&Data::Float(1.25)));
    assert_eq!(range.get((1, 2)), Some(&Data::Bool(true)));
    assert_eq!(range.get((2, 0)), Some(&Data::String("001".into())));
    csv(
        d,
        &["convert", "out.xlsx", "out.csv"],
        "ID,Amount,Flag\n=1+2,1.25,TRUE\n001,,\n",
    );
}

#[test]
fn typed_sort_keeps_cells_aligned_and_missing_sheet_fails() {
    let dir = tempdir().unwrap();
    let d = dir.path();
    let mut book = Workbook::new();
    let sheet = book.add_worksheet();
    sheet.write_row(0, 0, ["Name", "Rank", "Active"]).unwrap();
    sheet.write_string(1, 0, "second").unwrap();
    sheet.write_number(1, 1, 12).unwrap();
    sheet.write_boolean(1, 2, false).unwrap();
    sheet.write_string(2, 0, "first").unwrap();
    sheet.write_number(2, 1, 3).unwrap();
    sheet.write_boolean(2, 2, true).unwrap();
    book.save(d.join("in.xlsx")).unwrap();
    cli(
        d,
        &["--sheet", "Missing", "convert", "in.xlsx", "out.xlsx"],
        false,
    );
    assert!(!d.join("out.xlsx").exists());
    cli(d, &["sort", "in.xlsx", "out.xlsx", "Rank"], true);
    let mut read: Xlsx<_> = open_workbook(d.join("out.xlsx")).unwrap();
    let range = read.worksheet_range_at(0).unwrap().unwrap();
    assert_eq!(range.get((1, 0)), Some(&Data::String("first".into())));
    assert_eq!(range.get((1, 1)), Some(&Data::Float(3.0)));
    assert_eq!(range.get((1, 2)), Some(&Data::Bool(true)));
    assert_eq!(range.get((2, 2)), Some(&Data::Bool(false)));
}

#[test]
fn streamed_lookup_preserves_quoted_text_and_first_match() {
    let dir = tempdir().unwrap();
    let d = dir.path();
    fs::write(d.join("data.csv"), "ID\n01\n1\nX\n").unwrap();
    fs::write(d.join("map.csv"), "ID,Label\n01,one\n01,later\n1,\"a,b\"\n").unwrap();
    csv(
        d,
        &[
            "vlookup", "data.csv", "out.csv", "ID", "map.csv", "ID", "Label",
        ],
        "ID,Label\n01,one\n1,\"a,b\"\nX,#N/A\n",
    );
}

#[test]
fn reject_bad_input_and_preserve_destinations() {
    let dir = tempdir().unwrap();
    let d = dir.path();
    fs::write(d.join("bad.xlsx"), b"PK\x03\x04").unwrap();
    fs::write(d.join("in.csv"), "key,n\na,NaN\n").unwrap();
    for args in [
        &["convert", "bad.xlsx", "out.csv"][..],
        &["pivot", "in.csv", "out.csv", "key", "n", "sum"],
        &["filter", "in.csv", "out.csv", "n", "gt", "1"],
        &["sort", "in.csv", "out.csv", "n", "asc", "number"],
        &["vlookup", "in.csv", "out.csv", "key", "in.csv", "key", "n"],
        &["filter", "in.csv", "out.csv", "missing", "eq", "a"],
        &["--sheet", "X", "convert", "in.csv", "out.csv"],
    ] {
        cli(d, args, false);
        assert!(!d.join("out.csv").exists());
    }
    cli(d, &["convert", "in.csv", "bad.xlsx"], false);
    assert_eq!(fs::read(d.join("bad.xlsx")).unwrap(), b"PK\x03\x04");
}
