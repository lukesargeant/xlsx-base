//! Formulas xlsx-base can't calculate yet (a function it lacks) show the result
//! the file saved for them, until a cell they read changes. Defined names
//! calculate (E1 uses one).

use xlsx_base_engine::parse::{parse_ref, Axis, StructEdit};
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::{export, restore_saved};
use xlsx_base_engine::zip::Zip;

const PRICES: u32 = 0;
const SUMMARY: u32 = 1;

/// Save to the directory in XLSX_BASE_EXPORT_DIR, if set, for checks in Excel.
fn keep(name: &str, bytes: &[u8]) {
    if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
        std::fs::create_dir_all(&dir).unwrap();
        std::fs::write(format!("{dir}/{name}.xlsx"), bytes).unwrap();
    }
}

fn fixture() -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/unsupported.xlsx", env!("CARGO_MANIFEST_DIR"))).expect("fixture")
}

fn open() -> Workbook {
    import(&fixture()).unwrap().load()
}

fn at(a1: &str) -> (u32, u32) {
    let r = parse_ref(a1).unwrap();
    (r.row, r.col)
}

fn shows(wb: &Workbook, sheet: u32, a1: &str) -> String {
    let (r, c) = at(a1);
    wb.display(sheet, r, c).text
}

fn note(wb: &Workbook, sheet: u32, a1: &str) -> Option<String> {
    let (r, c) = at(a1);
    wb.note(sheet, r, c)
}

fn set(wb: &mut Workbook, a1: &str, input: &str) {
    let (r, c) = at(a1);
    wb.set(PRICES, &[(r, c, input.to_string())]);
}

fn sheet_xml(bytes: &[u8], n: u32) -> String {
    String::from_utf8(Zip::open(bytes).unwrap().read(&format!("xl/worksheets/sheet{n}.xml")).unwrap()).unwrap()
}

/// What the browser does on a reload: the saved inputs go into a fresh
/// workbook, then the opened file is handed back.
fn reload(wb: &Workbook) -> Workbook {
    let names: Vec<String> = wb.sheets().iter().map(|s| s.name.clone()).collect();
    let mut fresh = Workbook::with_sheets(&names);
    for s in wb.sheets() {
        let cells: Vec<(u32, u32, String)> =
            wb.inputs().filter(|(k, _)| k.0 == s.id).map(|(k, i)| (k.1, k.2, i.to_string())).collect();
        fresh.set(s.id, &cells);
    }
    fresh.set_structure_log(wb.structure_log().to_vec());
    restore_saved(&fixture(), &mut fresh).unwrap();
    fresh
}

#[test]
fn the_function_used_really_is_missing() {
    // If SUMX2PY2 lands, pick another function for this fixture.
    assert!(!xlsx_base_engine::eval::is_function("SUMX2PY2"));
    assert!(xlsx_base_engine::eval::is_function("SUMPRODUCT"));
    assert!(xlsx_base_engine::eval::is_function("SUM"));
    assert!(xlsx_base_engine::eval::is_function("XLOOKUP"));
    assert!(xlsx_base_engine::eval::is_function("INDEX"));
    let mut wb = Workbook::new();
    wb.set(0, &[(0, 0, "=SUMX2PY2(1,2)".into())]);
    assert_eq!(wb.display(0, 0, 0).text, "#NAME?");
}

#[test]
fn formulas_xlsx_base_cant_calculate_show_the_files_result() {
    let wb = open();
    assert_eq!(shows(&wb, PRICES, "C1"), "54");
    assert_eq!(shows(&wb, PRICES, "D1"), "40");
    // A defined name (Rate = Prices!$A$1), which xlsx-base calculates.
    assert_eq!(shows(&wb, PRICES, "E1"), "20");
    // xlsx-base alone would make this 0 (IFERROR catches the #NAME?).
    assert_eq!(shows(&wb, PRICES, "F1"), "68");
    // Formulas xlsx-base can calculate work from the saved result, on any sheet.
    assert_eq!(shows(&wb, PRICES, "C2"), "108");
    assert_eq!(shows(&wb, SUMMARY, "A1"), "55");

    let n = note(&wb, PRICES, "C1").unwrap();
    assert!(n.contains("SUMX2PY2") && n.contains("saved in the file"), "{n}");
    assert_eq!(note(&wb, PRICES, "E1"), None);
    assert_eq!(note(&wb, PRICES, "C2"), None);
    assert_eq!(note(&wb, PRICES, "A1"), None);
}

#[test]
fn a_changed_input_makes_the_saved_result_stale() {
    let mut wb = open();
    set(&mut wb, "B1", "30");
    assert_eq!(shows(&wb, PRICES, "C1"), "#NAME?");
    assert_eq!(shows(&wb, PRICES, "C2"), "#NAME?");
    assert_eq!(shows(&wb, SUMMARY, "A1"), "#NAME?");
    // As Excel does with a function it doesn't know, IFERROR catches #NAME?.
    assert_eq!(shows(&wb, PRICES, "F1"), "0");
    // D1 doesn't read B1, so its saved result still holds.
    assert_eq!(shows(&wb, PRICES, "D1"), "40");
    let n = note(&wb, PRICES, "C1").unwrap();
    assert!(n.contains("out of date"), "{n}");

    // Putting the value back doesn't bring the saved result back: Excel would
    // recalculate, and xlsx-base can't.
    set(&mut wb, "B1", "3");
    assert_eq!(shows(&wb, PRICES, "C1"), "#NAME?");
}

#[test]
fn a_change_through_another_formula_makes_it_stale_too() {
    let mut wb = open();
    set(&mut wb, "A2", "=A1*3");
    assert_eq!(shows(&wb, PRICES, "C1"), "#NAME?");
    assert_eq!(shows(&wb, PRICES, "D1"), "#NAME?");
}

#[test]
fn retyping_the_same_value_keeps_it() {
    let mut wb = open();
    set(&mut wb, "A1", "2");
    set(&mut wb, "B2", "5");
    assert_eq!(shows(&wb, PRICES, "C1"), "54");
    assert_eq!(shows(&wb, PRICES, "E1"), "20");
}

#[test]
fn retyping_the_formula_drops_the_saved_result() {
    let mut wb = open();
    set(&mut wb, "C1", "=SUMX2PY2(A1:A2,B1:B2)");
    assert_eq!(shows(&wb, PRICES, "C1"), "#NAME?");
    assert_eq!(note(&wb, PRICES, "C1").unwrap(), "xlsx-base doesn't have SUMX2PY2 yet");
    assert_eq!(shows(&wb, PRICES, "C2"), "#NAME?");
}

#[test]
fn moving_cells_keeps_saved_results_until_what_they_read_changes() {
    let mut wb = open();
    wb.insert_rows(PRICES, 0, 1).unwrap();
    assert_eq!(shows(&wb, PRICES, "C2"), "54");
    assert_eq!(shows(&wb, PRICES, "C3"), "108");
    wb.insert_cols(PRICES, 0, 2).unwrap();
    assert_eq!(shows(&wb, PRICES, "E2"), "54");
    assert_eq!(shows(&wb, SUMMARY, "A1"), "55");
    wb.delete_cols(PRICES, 0, 2).unwrap();
    wb.delete_rows(PRICES, 0, 1).unwrap();
    assert_eq!(shows(&wb, PRICES, "C1"), "54");

    // A row inserted inside A1:A2 grows the range; Excel would recalculate.
    wb.insert_rows(PRICES, 1, 1).unwrap();
    assert_eq!(shows(&wb, PRICES, "C1"), "#NAME?");
    assert_eq!(shows(&wb, PRICES, "C3"), "#NAME?");
    assert!(note(&wb, PRICES, "C1").unwrap().contains("out of date"));
    // E1 reads A1, which only stayed put.
    assert_eq!(shows(&wb, PRICES, "E1"), "20");

    // Deleting a cell a formula reads does the same.
    let mut wb = open();
    wb.delete_rows(PRICES, 1, 1).unwrap();
    assert_eq!(shows(&wb, PRICES, "C1"), "#NAME?");
    assert_eq!(shows(&wb, PRICES, "E1"), "20");
}

#[test]
fn renaming_a_sheet_keeps_saved_results() {
    let mut wb = open();
    wb.rename_sheet(PRICES, "Costs").unwrap();
    assert_eq!(shows(&wb, SUMMARY, "A1"), "55");
    assert_eq!(shows(&wb, PRICES, "C1"), "54");
}

#[test]
fn export_keeps_the_files_result_for_stale_formulas() {
    let orig = fixture();
    let wb = open();
    assert_eq!(export(Some(&orig), &wb).unwrap(), orig);

    let mut wb = open();
    set(&mut wb, "B1", "30");
    let out = export(Some(&orig), &wb).unwrap();
    keep("saved_results_stale", &out);
    // xlsx-base can't work out the new result, so the file keeps Excel's (it
    // recalculates on opening) rather than #NAME?.
    let xml = sheet_xml(&out, 1);
    assert!(xml.contains("<f>SUMX2PY2(A1:A2,B1:B2)</f><v>54</v>"), "{xml}");
    assert!(xml.contains("<v>30</v>"), "{xml}");
    assert!(!xml.contains("#NAME?"), "{xml}");
}

#[test]
fn a_reload_brings_saved_results_back_unless_their_inputs_were_edited() {
    let wb = reload(&open());
    assert_eq!(shows(&wb, PRICES, "C1"), "54");
    assert_eq!(shows(&wb, PRICES, "C2"), "108");
    assert_eq!(shows(&wb, SUMMARY, "A1"), "55");

    let mut edited = open();
    set(&mut edited, "B1", "30");
    let wb = reload(&edited);
    assert_eq!(shows(&wb, PRICES, "C1"), "#NAME?");
    assert_eq!(shows(&wb, SUMMARY, "A1"), "#NAME?");
    assert_eq!(shows(&wb, PRICES, "D1"), "40");
    assert!(note(&wb, PRICES, "C1").unwrap().contains("out of date"));

    // Cells moved since opening are matched to the file through the structure log.
    let mut moved = open();
    moved.restructure(StructEdit { sheet: PRICES, axis: Axis::Rows, at: 0, count: 2, insert: true }).unwrap();
    let wb = reload(&moved);
    assert_eq!(shows(&wb, PRICES, "C3"), "54");
    assert_eq!(shows(&wb, PRICES, "C4"), "108");

    // A deleted row a formula read leaves it out of date after a reload too.
    let mut deleted = open();
    deleted.delete_rows(PRICES, 1, 1).unwrap();
    let wb = reload(&deleted);
    assert_eq!(shows(&wb, PRICES, "C1"), "#NAME?");
    assert_eq!(shows(&wb, PRICES, "E1"), "20");
}
