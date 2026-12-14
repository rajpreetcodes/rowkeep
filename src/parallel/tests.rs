use super::*;
use rust_xlsxwriter::Workbook;

#[test]
fn splits_a_named_worksheet_and_keeps_types_and_order() {
    let mut book = Workbook::new();
    book.add_worksheet()
        .write_string(0, 0, "other sheet")
        .unwrap();
    let sheet = book.add_worksheet();
    sheet.set_name("A & B").unwrap();
    sheet
        .write_row(0, 0, ["Name", "Rank", "Fraction", "Flag"])
        .unwrap();
    for i in 1..=12000 {
        sheet
            .write_string(i, 0, format!("München & <{i}>"))
            .unwrap();
        sheet.write_number(i, 1, i).unwrap();
        sheet.write_number(i, 2, -0.125).unwrap();
        sheet.write_boolean(i, 3, i % 2 == 1).unwrap();
    }
    let mut file = tempfile::tempfile().unwrap();
    book.save_to_writer(&mut file).unwrap();
    for workers in [1, 2, 4, 8] {
        let (header, packed) =
            read_with_workers(&mut file, Some("A & B"), workers).expect("expected fast reader");
        assert_eq!(header, vec!["Name", "Rank", "Fraction", "Flag"]);
        assert_eq!(packed.parts.len(), workers);
        let mut pos = 0;
        let total = packed
            .visit(|row| {
                pos += 1;
                assert_eq!(row.field(0), format!("München & <{pos}>"));
                assert_eq!(row.field(1), pos.to_string());
                assert_eq!(row.field(2), "-0.125");
                assert_eq!(row.field(3), if pos % 2 == 1 { "TRUE" } else { "FALSE" });
                assert!(matches!(row.kind(1), Kind::Number));
                assert!(matches!(row.kind(3), Kind::Boolean));
                Ok(())
            })
            .unwrap();
        assert_eq!(total, 12000);
    }
    assert!(read_with_workers(&mut file, Some("missing"), 4).is_none());
    assert!(read_with_workers(&mut file, None, 0).is_none());
}

#[test]
fn unsupported_shapes_fall_back_before_output() {
    let strings = shared(r#"<sst count="1"><si><t>Title</t></si></sst>"#).unwrap();
    let xml = r#"<worksheet xmlns="x"><sheetData><row r="1"><c r="A1" t="s"><v>0</v></c></row><row r="2"><c r="A2"><v>42</v></c></row></sheetData></worksheet>"#;
    assert!(parse(xml, &strings, 2).is_some());
    for bad in [
        xml.replace("A2", "B2"),
        xml.replace("A2", "A3"),
        xml.replace("A2\"", "A2\" s=\"1\""),
        xml.replace(">0<", ">100<"),
        xml.replace("42", "NaN"),
        xml.replace("<v>42", "<f>40+2</f><v>42"),
        xml.replace("</worksheet>", ""),
        xml.replace("r=\"2\"", "r=\"1\""),
    ] {
        assert!(parse(&bad, &strings, 2).is_none());
    }
    assert!(shared(r#"<sst count="1"><si><r><t>rich</t></r></si></sst>"#).is_none());
}
