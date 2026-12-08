//! Conditional formats: import of every kind, evaluation, moves, and export
//! that keeps unchanged files byte-identical and re-imports what it wrote.

use xlsx_base_engine::cf::{rules_from_json, rules_to_json, Kind};
use xlsx_base_engine::ops::Json;
use xlsx_base_engine::parse::{Axis, StructEdit};
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;

fn fixture() -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/conditional.xlsx", env!("CARGO_MANIFEST_DIR"))).unwrap()
}

fn open(b: &[u8]) -> Workbook {
    import(b).unwrap().load()
}

/// Save to the directory in XLSX_BASE_EXPORT_DIR, if set, for checks in Excel.
fn keep(name: &str, bytes: &[u8]) {
    if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
        std::fs::create_dir_all(&dir).unwrap();
        std::fs::write(format!("{dir}/cond_{name}.xlsx"), bytes).unwrap();
    }
}

fn look(wb: &Workbook, r: u32, c: u32) -> String {
    wb.cond_looks(0, (r, c, r, c), Some(46348.0)).first().map(|(_, l)| l.to_json()).unwrap_or_default()
}

#[test]
fn every_kind_is_read_in_priority_order() {
    let wb = open(&fixture());
    let rules = wb.cond_formats(0);
    assert_eq!(rules.len(), 22);
    assert!(matches!(rules[0].kind, Kind::CellIs { .. }) && rules[0].stop);
    assert!(matches!(rules[17].kind, Kind::DataBar(_)) && rules[17].x14);
    assert!(matches!(&rules[21].kind, Kind::IconSet(s) if s.set == "3Stars") && rules[21].x14);
    assert!(rules.iter().all(|r| !matches!(r.kind, Kind::Other { .. })));
    // JSON round trip.
    let json = rules_to_json(rules);
    assert_eq!(rules_from_json(&Json::parse(&json).unwrap()).unwrap(), rules);
}

#[test]
fn cells_look_as_excel_shows_them() {
    let wb = open(&fixture());
    // A7 = 7: the stop-if-true rule wins (bold accent 1), > 5 doesn't apply.
    assert!(look(&wb, 6, 0).contains("\"b\":1") && look(&wb, 6, 0).contains("#4472C4") && !look(&wb, 6, 0).contains("FFC7CE"));
    assert!(look(&wb, 7, 0).contains("#FFC7CE")); // 8 > 5
    assert!(look(&wb, 2, 0).contains("#FFEB9C")); // 3 between 2 and 3
    assert_eq!(look(&wb, 0, 0), "");
    // Duplicates and uniques in C.
    assert!(look(&wb, 1, 2).contains("#FFC7CE") && look(&wb, 0, 2).contains("#C6EFCE"));
    // Top 3 of D are 80, 90, 100.
    assert!(look(&wb, 7, 3).contains("#C6EFCE") && !look(&wb, 6, 3).contains("#C6EFCE"));
    // Errors and blanks in E.
    assert!(look(&wb, 1, 4).contains("#FFC7CE") && look(&wb, 0, 4).contains("#FFEB9C"));
    // Dates: F3 is today, F2 last month (as of 2026-11-22).
    assert!(look(&wb, 2, 5).contains("#FFC7CE"));
    assert!(look(&wb, 1, 5).contains("#C6EFCE") && look(&wb, 0, 5).is_empty());
    // Data bar with a negative bar and an axis; colour scale fill; icons.
    let g1 = look(&wb, 0, 6);
    assert!(g1.contains("\"neg\":true") && g1.contains("\"axis\":0.5556"), "{g1}");
    assert!(look(&wb, 9, 6).contains("#63BE7B"));
    assert!(look(&wb, 0, 7).contains("[\"3Arrows\",0]") && look(&wb, 9, 7).contains("[\"3Arrows\",2]"));
    // Number format from a dxf: B5 "date" has no "i".
    assert!(look(&wb, 4, 1).contains("\"nf\":\"0.0\\\"!\\\"\""));
}

#[test]
fn stats_follow_edits() {
    let mut wb = open(&fixture());
    assert!(look(&wb, 7, 3).contains("#C6EFCE"));
    wb.set(0, &[(0, 3, "1000".into())]);
    // D1 is now the top; 80 drops out of the top 3.
    assert!(look(&wb, 0, 3).contains("#C6EFCE") && !look(&wb, 7, 3).contains("#C6EFCE"));
}

#[test]
fn unchanged_file_exports_byte_identical() {
    let src = fixture();
    let wb = open(&src);
    assert_eq!(export(Some(&src), &wb).unwrap(), src);
}

#[test]
fn edited_rules_are_written_and_read_back() {
    let src = fixture();
    let mut wb = open(&src);
    let mut rules = wb.cond_formats(0).to_vec();
    rules.remove(21); // the Excel 2010 star icons
    let extra = r##"[{"sqref":"K1:K5","type":"cellIs","op":"lessThan","f":["3"],"fmt":{"fill":"#123456","b":1}},
        {"sqref":"L1:L5","type":"dataBar","cfvo":[{"t":"autoMin"},{"t":"autoMax"}],"color":"#63C384","minLength":0,"maxLength":100,"x14":true,"negColor":"#FF0000"}]"##;
    rules.extend(rules_from_json(&Json::parse(extra).unwrap()).unwrap());
    wb.set_cond_formats(0, rules.clone());
    let out = export(Some(&src), &wb).unwrap();
    keep("edited", &out);
    let back = open(&out);
    assert_eq!(back.cond_formats(0), wb.cond_formats(0));
    // Exporting the re-import again changes nothing.
    assert_eq!(export(Some(&out), &back).unwrap(), out);
}

#[test]
fn rules_move_with_inserted_rows() {
    let src = fixture();
    let mut wb = open(&src);
    wb.restructure(StructEdit { sheet: 0, axis: Axis::Rows, at: 0, count: 2, insert: true }).unwrap();
    let i = &wb.cond_formats(0)[20];
    assert_eq!(i.ranges, vec![(2, 8, 11, 8)]);
    assert_eq!(i.formulas, vec!["$A3>8".to_string()]);
    let out = export(Some(&src), &wb).unwrap();
    keep("rows_inserted", &out);
    assert_eq!(open(&out).cond_formats(0), wb.cond_formats(0));
}

#[test]
fn new_workbook_with_rules_exports() {
    let mut wb = Workbook::new();
    wb.set(0, &[(0, 0, "5".into())]);
    let r = r##"[{"sqref":"A1:A3","type":"top10","rank":1,"fmt":{"fill":"#FFC7CE"}}]"##;
    wb.set_cond_formats(0, rules_from_json(&Json::parse(r).unwrap()).unwrap());
    let out = export(None, &wb).unwrap();
    keep("new_workbook", &out);
    assert_eq!(open(&out).cond_formats(0), wb.cond_formats(0));
}

#[test]
fn validation_and_conditional_formats_share_the_extension_list() {
    let src = std::fs::read(format!("{}/tests/fixtures/validation.xlsx", env!("CARGO_MANIFEST_DIR"))).unwrap();
    let mut wb = open(&src);
    let x14_rules = |wb: &Workbook| wb.validations(0).iter().filter(|r| r.ext).count();
    let had = x14_rules(&wb);
    assert!(had > 0);
    // A new data bar brings its own Excel 2010 entry into the same extLst.
    let bar = r##"[{"sqref":"E2:E10","type":"dataBar","cfvo":[{"t":"autoMin"},{"t":"autoMax"}],"color":"#638EC6","minLength":0,"maxLength":100,"x14":true}]"##;
    wb.set_cond_formats(0, rules_from_json(&Json::parse(bar).unwrap()).unwrap());
    let out = export(Some(&src), &wb).unwrap();
    keep("with_validation", &out);
    let back = open(&out);
    assert_eq!(back.cond_formats(0), wb.cond_formats(0));
    assert_eq!(back.validations(0), wb.validations(0));
    assert_eq!(x14_rules(&back), had);
    // And clearing the rules again leaves the validation's extension alone.
    let mut again = open(&out);
    again.set_cond_formats(0, Vec::new());
    let out2 = export(Some(&out), &again).unwrap();
    let back2 = open(&out2);
    assert!(back2.cond_formats(0).is_empty());
    assert_eq!(back2.validations(0), wb.validations(0));
}

#[test]
fn a_validation_edit_keeps_excel_2010_conditional_formats() {
    let vsrc = std::fs::read(format!("{}/tests/fixtures/validation.xlsx", env!("CARGO_MANIFEST_DIR"))).unwrap();
    let mut rule = open(&vsrc).validations(0).iter().find(|r| r.ext).unwrap().clone();
    rule.sqref = vec![(0, 10, 4, 10)];
    let src = fixture();
    let mut wb = open(&src);
    let rules = wb.cond_formats(0).to_vec();
    wb.set_validations(0, vec![rule]);
    let out = export(Some(&src), &wb).unwrap();
    let back = open(&out);
    assert_eq!(back.cond_formats(0), rules.as_slice());
    // New validation rules go in the main element (validation.rs's choice), so only the rule itself is compared.
    assert_eq!(back.validations(0).len(), 1);
    assert_eq!(back.validations(0)[0].formula1, wb.validations(0)[0].formula1);
}
