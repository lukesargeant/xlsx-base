//! Importing .xlsx files. Fixtures are made by tests/fixtures/make_fixtures.py.

use std::collections::HashMap;

use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::value::Value;
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::{import, Imported};

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/{name}", env!("CARGO_MANIFEST_DIR"))).expect("fixture")
}

fn inputs(imp: &Imported) -> HashMap<String, String> {
    imp.sheets[0]
        .cells
        .iter()
        .map(|(r, c, input)| (format!("{}{}", xlsx_base_engine::parse::col_name(*c), r + 1), input.clone()))
        .collect()
}

fn load(imp: &Imported) -> Workbook {
    imp.load()
}

fn same(a: &Value, b: &Value) -> bool {
    match (a, b) {
        (Value::Number(x), Value::Number(y)) => (x - y).abs() <= 1e-9 * x.abs().max(1.0),
        _ => a == b,
    }
}

#[test]
fn reads_sheet_names_in_order() {
    let imp = import(&fixture("excel_style.xlsx")).unwrap();
    let names: Vec<&str> = imp.sheets.iter().map(|s| s.name.as_str()).collect();
    assert_eq!(names, vec!["Budget", "Notes"]);
}

#[test]
fn reads_every_kind_of_cell() {
    let imp = import(&fixture("excel_style.xlsx")).unwrap();
    let got = inputs(&imp);
    let expect = [
        ("A1", "Item"),
        ("B2", "120"),
        ("D2", "=B2*C2"),
        // Shared formulas expand with references shifted, as Excel shows them.
        ("D3", "=B3*C3"),
        ("D4", "=B4*C4"),
        ("B5", "=SUM(B2:B4)"),
        ("A6", "TRUE"),
        ("B6", "#N/A"),
        ("C6", "=1/0"),
        // Rich text runs joined; the phonetic guide left out.
        ("A7", "Hello world"),
        ("A8", "Inline & escaped"),
        // Text that looks like a number stays text.
        ("A9", "'007"),
        ("B9", "  padded"),
        ("A10", "=A1&\"!\""),
        // Newer functions lose their _xlfn. prefix.
        ("B10", "=CONCAT(\"a\",\"b\")"),
        ("A11", "0.1"),
        ("B11", "0.001"),
        // Cells written without positions follow on from the previous one.
        ("A12", "1"),
        ("C12", "=A12+B12"),
        ("C14", "=IF(B2>100,\"big\",\"small\")"),
    ];
    for (cell, input) in expect {
        assert_eq!(got.get(cell).map(String::as_str), Some(input), "{cell}");
    }
    assert!(!got.contains_key("C5"), "a style-only cell is not content");
}

#[test]
fn recalculated_values_match_the_files() {
    let imp = import(&fixture("excel_style.xlsx")).unwrap();
    let wb = load(&imp);
    assert!(!imp.sheets[0].cached.is_empty());
    for (r, c, saved) in &imp.sheets[0].cached {
        let ours = wb.value(0, *r, *c);
        assert!(same(&ours, saved), "{}{}: ours {ours:?}, file {saved:?}", xlsx_base_engine::parse::col_name(*c), r + 1);
    }
}

#[test]
fn number_formats_come_from_the_styles() {
    let imp = import(&fixture("excel_style.xlsx")).unwrap();
    let fmts: HashMap<String, String> = imp.sheets[0]
        .formats
        .iter()
        .map(|(r, c, code)| (format!("{}{}", xlsx_base_engine::parse::col_name(*c), r + 1), code.clone()))
        .collect();
    assert_eq!(fmts.get("B2").map(String::as_str), Some("#,##0.00"));
    assert_eq!(fmts.get("E2").map(String::as_str), Some("m/d/yyyy"));
    assert_eq!(fmts.get("F2").map(String::as_str), Some("0.00%"));
    assert_eq!(fmts.get("G2").map(String::as_str), Some("#,##0.00;[Red]\\(#,##0.00\\)"));
    // A formatted cell with no content keeps its format.
    assert_eq!(fmts.get("C5").map(String::as_str), Some("#,##0.00"));
    assert!(!fmts.contains_key("A1"), "General isn't listed");

    let wb = load(&imp);
    let shows = |a1: &str| {
        let r = xlsx_base_engine::parse::parse_ref(a1).unwrap();
        wb.display(0, r.row, r.col)
    };
    assert_eq!(shows("B2").text, "120.00");
    assert_eq!(shows("E2").text, "11/17/2026");
    assert_eq!(shows("F2").text, "12.50%");
    assert_eq!(shows("G2").text, "(1,234.50)");
    assert_eq!(shows("G2").color, Some("red"));
    assert_eq!(shows("H2").text, "Due 20 Nov");
}

#[test]
fn twenty_thousand_rows() {
    let imp = import(&fixture("rows_20k.xlsx")).unwrap();
    assert_eq!(imp.sheets[0].cells.len(), 80_000);
    let wb = load(&imp);
    for (r, c, saved) in &imp.sheets[0].cached {
        assert!(same(&wb.value(0, *r, *c), saved));
    }
    // Column D is a running total of C, written without cached values.
    let total: f64 = (0..20_000).map(|r| wb.value(0, r, 2).to_number().unwrap()).sum();
    assert!(same(&wb.value(0, 19_999, 3), &Value::Number(total)));
}

#[test]
fn rejects_files_that_are_not_spreadsheets() {
    assert!(import(b"hello").unwrap_err().contains("not a zip"));
    assert!(import(&[]).is_err());
    // A real zip, but not an Office package: just the fixture script, zipped by hand.
    let mut zip = Vec::new();
    let name = b"readme.txt";
    let body = b"hi";
    // Local header, data, central directory, end record (stored, no compression).
    zip.extend_from_slice(&[0x50, 0x4b, 0x03, 0x04, 20, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
    zip.extend_from_slice(&[0, 0, 0, 0]); // crc (unchecked)
    zip.extend_from_slice(&(body.len() as u32).to_le_bytes());
    zip.extend_from_slice(&(body.len() as u32).to_le_bytes());
    zip.extend_from_slice(&(name.len() as u16).to_le_bytes());
    zip.extend_from_slice(&[0, 0]);
    zip.extend_from_slice(name);
    zip.extend_from_slice(body);
    let cd = zip.len() as u32;
    zip.extend_from_slice(&[0x50, 0x4b, 0x01, 0x02, 20, 0, 20, 0, 0, 0, 0, 0, 0, 0, 0, 0]);
    zip.extend_from_slice(&[0, 0, 0, 0]);
    zip.extend_from_slice(&(body.len() as u32).to_le_bytes());
    zip.extend_from_slice(&(body.len() as u32).to_le_bytes());
    zip.extend_from_slice(&(name.len() as u16).to_le_bytes());
    zip.extend_from_slice(&[0; 12]); // extra, comment, disk, attrs
    zip.extend_from_slice(&0u32.to_le_bytes()); // local header offset
    zip.extend_from_slice(name);
    let cd_len = zip.len() as u32 - cd;
    zip.extend_from_slice(&[0x50, 0x4b, 0x05, 0x06, 0, 0, 0, 0, 1, 0, 1, 0]);
    zip.extend_from_slice(&cd_len.to_le_bytes());
    zip.extend_from_slice(&cd.to_le_bytes());
    zip.extend_from_slice(&[0, 0]);
    let err = import(&zip).unwrap_err();
    assert!(err.contains("missing part"), "{err}");
}

#[test]
fn the_files_default_font_is_read() {
    let bytes = std::fs::read(format!("{}/tests/fixtures/excel_style.xlsx", env!("CARGO_MANIFEST_DIR"))).unwrap();
    assert_eq!(xlsx_base_engine::xlsx::default_font(&bytes), Some(("Calibri".to_string(), 11.0)));
    assert_eq!(xlsx_base_engine::xlsx::default_font(b"not a zip"), None);
}

/// `excel_style.xlsx` with its shared strings and first sheet replaced.
fn with_strings_and_sheet(strings: &str, sheet_data: &str) -> Vec<u8> {
    use xlsx_base_engine::zip::{Zip, ZipWriter};
    let orig = fixture("excel_style.xlsx");
    let z = Zip::open(&orig).unwrap();
    let ns = r#"xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main""#;
    let mut w = ZipWriter::new();
    for name in &z.order {
        let bytes = match name.as_str() {
            "xl/sharedStrings.xml" => format!(r#"<sst {ns}>{strings}</sst>"#).into_bytes(),
            "xl/worksheets/sheet1.xml" => format!(r#"<worksheet {ns}><sheetData>{sheet_data}</sheetData></worksheet>"#).into_bytes(),
            _ => z.read(name).unwrap(),
        };
        w.add(name, &bytes);
    }
    w.finish()
}

#[test]
fn refuses_text_longer_than_a_cell_can_hold() {
    let long = "x".repeat(32_768);
    let file = with_strings_and_sheet(&format!("<si><t>{long}</t></si>"), r#"<row r="1"><c r="A1" t="s"><v>0</v></c></row>"#);
    let err = import(&file).unwrap_err();
    assert!(err.contains("longer than"), "{err}");
}

#[test]
fn refuses_a_small_file_that_asks_for_too_much_text() {
    // One full-length string, used by enough cells to need more than 256 MB.
    let full = "x".repeat(32_767);
    let rows: String = (1..=8_200).map(|r| format!(r#"<row r="{r}"><c r="A{r}" t="s"><v>0</v></c></row>"#)).collect();
    let file = with_strings_and_sheet(&format!("<si><t>{full}</t></si>"), &rows);
    assert!(file.len() < 1 << 20);
    let err = import(&file).unwrap_err();
    assert!(err.contains("MB of text"), "{err}");
}
