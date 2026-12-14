use std::{fs, process::Command};

fn run(input: impl AsRef<[u8]>, key: &str, existing: bool) -> (bool, Option<Vec<u8>>) {
    let input = input.as_ref();
    let dir = tempfile::tempdir().unwrap();
    let src = dir.path().join("source.csv");
    let dest = dir.path().join("résultat.csv");
    fs::write(&src, input).unwrap();
    if existing {
        fs::write(&dest, "original").unwrap();
    }
    let output = Command::new(env!("CARGO_BIN_EXE_rowkeep"))
        .arg(&src)
        .arg(&dest)
        .arg(key)
        .output()
        .unwrap();
    assert_eq!(fs::read(src).unwrap(), input);
    if !output.status.success() {
        assert_eq!(output.status.code(), Some(1));
        assert!(!output.stderr.is_empty());
    }
    (output.status.success(), fs::read(dest).ok())
}

#[test]
fn invalid_utf8_cannot_span_fields() {
    for data in [b"ID,x\n\xc3,\xa9\n".as_slice(), b"ID,\xc3,\xa9\n"] {
        assert_eq!(run(data, "ID", false), (false, None));
    }
}

#[test]
fn first_row_wins_in_original_order() {
    let input =
        "\u{feff}note,ID\n\"café, first\",B\n\"two\nlines\",a\nlater,b\nblank,\nagain,\nlast,A\n";
    let expected = "\u{feff}note,ID\r\n\"café, first\",B\r\n\"two\nlines\",a\r\nblank,\r\n";
    assert_eq!(
        run(input, "ID", false),
        (true, Some(expected.as_bytes().to_vec()))
    );
}

#[test]
fn errors_leave_no_partial_output() {
    for input in ["", "X,Y\n", "ID,ID\n", "ID,Y\na,1\nb\n"] {
        assert_eq!(run(input, "ID", false), (false, None));
    }
}

#[test]
fn never_overwrite() {
    assert_eq!(
        run("ID\na\n", "ID", true),
        (false, Some(b"original".to_vec()))
    );
}
