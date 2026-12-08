//! Built-in number formats 14 and 22 are "the system's short date" in Excel,
//! and typed dates follow its order. The browser tells the engine the
//! viewer's pattern; each test thread starts with Excel's US default.

use xlsx_base_engine::numfmt::{date_order, date_serial, set_short_date, short_date, DateOrder};
use xlsx_base_engine::parse::parse_ref;
use xlsx_base_engine::value::Value;
use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;
use xlsx_base_engine::zip::Zip;

fn at(a1: &str) -> (u32, u32) {
    let r = parse_ref(a1).unwrap();
    (r.row, r.col)
}

/// Type into a cell (as a person would, so a date sets the format).
fn typed(wb: &mut Workbook, a1: &str, input: &str) {
    let (r, c) = at(a1);
    wb.set_typed(0, &[(r, c, input.to_string())], true);
}

fn shows(wb: &Workbook, a1: &str) -> String {
    let (r, c) = at(a1);
    wb.display(0, r, c).text
}

fn value(wb: &Workbook, a1: &str) -> Value {
    let (r, c) = at(a1);
    wb.value(0, r, c)
}

fn format(wb: &Workbook, a1: &str) -> String {
    let (r, c) = at(a1);
    wb.format_code(0, r, c).to_string()
}

/// Save to the directory in XLSX_BASE_EXPORT_DIR, if set, for checks in Excel.
fn keep(name: &str, bytes: &[u8]) {
    if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
        std::fs::create_dir_all(&dir).unwrap();
        std::fs::write(format!("{dir}/{name}.xlsx"), bytes).unwrap();
    }
}

fn excel_style() -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/excel_style.xlsx", env!("CARGO_MANIFEST_DIR"))).expect("fixture")
}

const NOV_17: f64 = 46343.0;

#[test]
fn the_us_order_by_default() {
    assert_eq!(short_date(), "m/d/yyyy");
    assert_eq!(date_order(), DateOrder::Mdy);
    let mut wb = Workbook::new();
    typed(&mut wb, "A1", "11/17/2026");
    typed(&mut wb, "A2", "17/11/2026");
    typed(&mut wb, "A3", "3/2/2026");
    assert_eq!(value(&wb, "A1"), Value::Number(NOV_17));
    assert_eq!(format(&wb, "A1"), "m/d/yyyy");
    assert_eq!(shows(&wb, "A1"), "11/17/2026");
    assert_eq!(value(&wb, "A2"), Value::Text("17/11/2026".into()));
    assert_eq!(value(&wb, "A3"), Value::Number(date_serial(2026, 3, 2)));
}

#[test]
fn a_uk_short_date_shows_and_reads_day_first() {
    assert!(set_short_date("dd/mm/yyyy"));
    assert_eq!(date_order(), DateOrder::Dmy);
    let mut wb = Workbook::new();
    typed(&mut wb, "A1", "17/11/2026");
    typed(&mut wb, "A2", "3/2/2026");
    typed(&mut wb, "A3", "11/17/2026");
    typed(&mut wb, "A4", "17/11/2026 14:30");
    typed(&mut wb, "A5", "2026-11-17");
    typed(&mut wb, "A6", "17/11/26");
    assert_eq!(value(&wb, "A1"), Value::Number(NOV_17));
    // Stored as built-in 14 (its US spelling), shown the UK way.
    assert_eq!(format(&wb, "A1"), "m/d/yyyy");
    assert_eq!(shows(&wb, "A1"), "17/11/2026");
    assert_eq!(value(&wb, "A2"), Value::Number(date_serial(2026, 2, 3)));
    assert_eq!(shows(&wb, "A2"), "03/02/2026");
    assert_eq!(value(&wb, "A3"), Value::Text("11/17/2026".into()));
    assert_eq!(format(&wb, "A4"), "m/d/yyyy h:mm");
    assert_eq!(shows(&wb, "A4"), "17/11/2026 14:30");
    // ISO dates read the same anywhere, and keep their own format.
    assert_eq!(value(&wb, "A5"), Value::Number(NOV_17));
    assert_eq!(shows(&wb, "A5"), "2026-11-17");
    assert_eq!(value(&wb, "A6"), Value::Number(NOV_17));

    // Text turned into a number reads the local order too, as in Excel.
    typed(&mut wb, "B1", "=\"17/11/2026\"+0");
    assert_eq!(value(&wb, "B1"), Value::Number(NOV_17));
    // A format written into a formula means exactly what it says.
    typed(&mut wb, "B2", "=TEXT(A1,\"m/d/yyyy\")");
    assert_eq!(value(&wb, "B2"), Value::Text("11/17/2026".into()));
    // A custom date format isn't the system's either.
    wb.set_formats(0, &[(0, 2, "d/m/yy".into())]);
    wb.set(0, &[(0, 2, NOV_17.to_string())]);
    assert_eq!(shows(&wb, "C1"), "17/11/26");
}

#[test]
fn a_year_first_short_date() {
    assert!(set_short_date("yyyy/m/d"));
    assert_eq!(date_order(), DateOrder::Ymd);
    let mut wb = Workbook::new();
    typed(&mut wb, "A1", "2026/11/17");
    typed(&mut wb, "A2", "11/17/2026");
    assert_eq!(value(&wb, "A1"), Value::Number(NOV_17));
    assert_eq!(shows(&wb, "A1"), "2026/11/17");
    assert_eq!(value(&wb, "A2"), Value::Text("11/17/2026".into()));
}

#[test]
fn a_four_digit_year_first_reads_anywhere() {
    let mut wb = Workbook::new();
    typed(&mut wb, "A1", "2026/11/17");
    assert_eq!(value(&wb, "A1"), Value::Number(NOV_17));
    assert_eq!(shows(&wb, "A1"), "11/17/2026");
}

#[test]
fn quoted_separators_work() {
    // How the browser spells de-DE's short date.
    assert!(set_short_date("d\".\"m\".\"yyyy"));
    assert_eq!(date_order(), DateOrder::Dmy);
    let mut wb = Workbook::new();
    typed(&mut wb, "A1", "17/11/2026");
    assert_eq!(shows(&wb, "A1"), "17.11.2026");
}

#[test]
fn anything_but_a_date_code_is_refused() {
    for code in ["General", "0.00", "dd/mm", "mm/yyyy", "h:mm", "dd/mm/yyyy h:mm", "d/m/y;@", ""] {
        assert!(!set_short_date(code), "{code}");
    }
    assert_eq!(short_date(), "m/d/yyyy");
}

#[test]
fn a_files_built_in_short_date_shows_in_the_viewers_order() {
    let wb = import(&excel_style()).unwrap().load();
    // E2 is 46343 in numFmtId 14.
    assert_eq!(shows(&wb, "E2"), "11/17/2026");
    assert!(set_short_date("dd/mm/yyyy"));
    assert_eq!(shows(&wb, "E2"), "17/11/2026");
}

#[test]
fn export_writes_the_built_in_ids_not_the_local_pattern() {
    assert!(set_short_date("dd/mm/yyyy"));
    let orig = excel_style();
    let mut wb = import(&orig).unwrap().load();
    assert_eq!(export(Some(&orig), &wb).unwrap(), orig);
    typed(&mut wb, "J2", "17/11/2026");
    typed(&mut wb, "J3", "17/11/2026 14:30");
    let out = export(Some(&orig), &wb).unwrap();
    keep("locale_dates_typed", &out);
    let styles = String::from_utf8(Zip::open(&out).unwrap().read("xl/styles.xml").unwrap()).unwrap();
    assert!(styles.contains(r#"<xf numFmtId="22""#), "{styles}");
    assert!(!styles.contains("dd/mm"), "{styles}");
    // No new custom formats: 14 was already there, 22 is built in.
    assert!(styles.contains(r#"<numFmts count="2">"#), "{styles}");
    let back = import(&out).unwrap().load();
    assert_eq!(format(&back, "J2"), "m/d/yyyy");
    assert_eq!(format(&back, "J3"), "m/d/yyyy h:mm");
    assert_eq!(shows(&back, "J2"), "17/11/2026");
    assert_eq!(value(&back, "J2"), Value::Number(NOV_17));

    // A new workbook too.
    let mut wb = Workbook::new();
    typed(&mut wb, "A1", "17/11/2026");
    let out = export(None, &wb).unwrap();
    keep("locale_new_workbook", &out);
    let styles = String::from_utf8(Zip::open(&out).unwrap().read("xl/styles.xml").unwrap()).unwrap();
    assert!(styles.contains(r#"numFmtId="14""#) && !styles.contains("dd/mm"), "{styles}");
}
