//! Data validation: reading every kind of rule, checking entries as Excel
//! does, listing dropdown items, following inserts, deletes and renames, and
//! writing rules back with everything unchanged left as it was.

use std::collections::BTreeMap;

use xlsx_base_engine::ops::{Json, Op};
use xlsx_base_engine::parse::{parse_ref, Axis, StructEdit};
use xlsx_base_engine::validation::{entry_from_formula, formula_from_entry, rule_from_json, rule_json, Rule, DEFAULT_MESSAGE};
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;
use xlsx_base_engine::zip::Zip;

fn fixture() -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/validation.xlsx", env!("CARGO_MANIFEST_DIR"))).expect("fixture")
}

fn open(bytes: &[u8]) -> Workbook {
    import(bytes).unwrap().load()
}

fn at(a1: &str) -> (u32, u32) {
    let r = parse_ref(a1).unwrap();
    (r.row, r.col)
}

fn rule<'a>(wb: &'a Workbook, a1: &str) -> &'a Rule {
    let (r, c) = at(a1);
    wb.validation_at(0, r, c).unwrap_or_else(|| panic!("no rule at {a1}"))
}

/// None if `input` may go into the cell, else the alert's style.
fn check(wb: &Workbook, a1: &str, input: &str) -> Option<String> {
    let (r, c) = at(a1);
    wb.check_entry(0, r, c, input).map(|a| a.style)
}

fn items(wb: &Workbook, a1: &str) -> Vec<String> {
    let (r, c) = at(a1);
    let rule = wb.validation_at(0, r, c).unwrap().clone();
    wb.list_items(0, &rule, (r, c)).into_iter().map(|(_, t)| t).collect()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let z = Zip::open(bytes).unwrap();
    z.order.iter().map(|n| (n.clone(), z.read(n).unwrap())).collect()
}

fn part(bytes: &[u8], name: &str) -> String {
    String::from_utf8(parts(bytes).remove(name).unwrap_or_default()).unwrap()
}

fn changed_parts(before: &[u8], after: &[u8]) -> Vec<String> {
    let (a, b) = (parts(before), parts(after));
    let mut names: Vec<String> = a.keys().chain(b.keys()).cloned().collect();
    names.sort();
    names.dedup();
    names.into_iter().filter(|n| a.get(n) != b.get(n)).collect()
}

/// Export, keep the file for an Excel check if XLSX_BASE_EXPORT_DIR is set, and
/// check every sheet's rules and the names read back as the workbook has them.
fn round_trip(wb: &Workbook, source: Option<&[u8]>, name: &str) -> Vec<u8> {
    let out = export(source, wb).unwrap();
    if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
        std::fs::create_dir_all(&dir).unwrap();
        std::fs::write(format!("{dir}/validation_{name}.xlsx"), &out).unwrap();
    }
    let back = open(&out);
    // Excel 2010's extension comes after the main element, so its rules read back last.
    let sorted = |rules: &[Rule]| {
        let mut v = rules.to_vec();
        v.sort_by_key(|r| r.ext);
        v
    };
    for (pos, s) in wb.sheets().iter().enumerate() {
        assert_eq!(sorted(back.validations(pos as u32)), sorted(wb.validations(s.id)), "{name}: rules on {}", s.name);
    }
    assert_eq!(back.defined_names().len(), wb.defined_names().len(), "{name}: names");
    out
}

// ---- Reading ---------------------------------------------------------------------

#[test]
fn every_kind_of_rule_is_read() {
    let wb = open(&fixture());
    let kinds: Vec<&str> = wb.validations(0).iter().map(|r| r.kind.as_str()).collect();
    assert_eq!(kinds, ["list", "list", "list", "whole", "decimal", "date", "time", "textLength", "custom", "none", "list"]);
    let b = rule(&wb, "B5");
    assert_eq!(b.formula1, "\"Red,Green,Blue\"");
    assert_eq!((b.prompt_title.as_str(), b.prompt.as_str()), ("Colour", "Pick a colour\nfrom the list"));
    assert!(b.allow_blank && b.show_input && b.show_error && b.dropdown && !b.ext);
    // showDropDown="1" hides the arrow.
    assert!(!rule(&wb, "C2").dropdown);
    let d = rule(&wb, "D2");
    assert_eq!((d.error_style.as_str(), d.error_title.as_str(), d.formula1.as_str()), ("warning", "Not a fruit", "Fruits"));
    assert_eq!(rule(&wb, "E2").error_style, "information");
    assert_eq!((rule(&wb, "F2").operator.as_str(), rule(&wb, "F2").allow_blank), ("greaterThan", false));
    assert_eq!((rule(&wb, "G2").formula1.as_str(), rule(&wb, "G2").formula2.as_str()), ("46023", "46387"));
    assert_eq!(rule(&wb, "L2").extra, r#" imeMode="off""#);
    let m = rule(&wb, "M10");
    assert!(m.ext, "the cross-sheet list comes from the extension list");
    assert_eq!(m.formula1, "Lists!$B$1:$B$3");
    assert_eq!(m.sqref, vec![(1, 12, 9, 12)]);
    let names: Vec<(&str, Option<u32>)> = wb.defined_names().iter().map(|n| (n.name.as_str(), n.sheet)).collect();
    assert_eq!(names, [("Fruits", None), ("Sizes", Some(0))]);
    assert!(wb.validation_at(0, 0, 1).is_none(), "B1 is outside B2:B10");
    assert!(wb.validations(1).is_empty());
}

#[test]
fn dropdowns_list_typed_items_ranges_names_and_other_sheets() {
    let wb = open(&fixture());
    assert_eq!(items(&wb, "B2"), ["Red", "Green", "Blue"]);
    assert_eq!(items(&wb, "C4"), ["S", "M", "L"], "a name scoped to this sheet");
    assert_eq!(items(&wb, "D2"), ["Apple", "Banana", "Cherry", "Damson"], "a workbook name on another sheet");
    assert_eq!(items(&wb, "M2"), ["10", "20", "30"], "a range on another sheet");
    let (r, c) = at("B2");
    assert_eq!(wb.dropdown_at(0, r, c).unwrap().len(), 3);
    let (r, c) = at("C2");
    assert!(wb.dropdown_at(0, r, c).is_none(), "the arrow is hidden");
    let (r, c) = at("E2");
    assert!(wb.dropdown_at(0, r, c).is_none(), "not a list");
    let (r, c) = at("B2");
    assert_eq!(wb.prompt_at(0, r, c), Some(("Colour", "Pick a colour\nfrom the list")));
    let (r, c) = at("D2");
    assert_eq!(wb.prompt_at(0, r, c), None, "no input message");
}

#[test]
fn typed_lists_follow_excels_quoting_and_spacing() {
    let mut wb = Workbook::new();
    let list = |f: &str| Rule { sqref: vec![(0, 0, 0, 0)], kind: "list".into(), formula1: f.into(), show_error: true, ..Rule::default() };
    wb.set_validations(0, vec![list(r#""Yes, No,  Maybe""#)]);
    let r = wb.validations(0)[0].clone();
    let texts: Vec<String> = wb.list_items(0, &r, (0, 0)).into_iter().map(|(_, t)| t).collect();
    assert_eq!(texts, ["Yes", "No", "Maybe"], "spaces after commas go");
    wb.set_validations(0, vec![list(r#""Say ""hi"",1,2""#)]);
    let r = wb.validations(0)[0].clone();
    let texts: Vec<String> = wb.list_items(0, &r, (0, 0)).into_iter().map(|(_, t)| t).collect();
    assert_eq!(texts, ["Say \"hi\"", "1", "2"]);
    assert!(wb.check_entry(0, 0, 0, "2").is_none(), "numbers match a typed list's numbers");
    assert!(wb.check_entry(0, 0, 0, "2.0").is_none());
    assert!(wb.check_entry(0, 0, 0, "3").is_some());
}

// ---- Checking --------------------------------------------------------------------

#[test]
fn entries_are_checked_as_excel_checks_them() {
    let wb = open(&fixture());
    let stop = Some("stop".to_string());
    // Lists: case doesn't matter; blanks pass when blanks are ignored.
    assert_eq!(check(&wb, "B2", "green"), None);
    assert_eq!(check(&wb, "B2", "Purple"), stop);
    assert_eq!(check(&wb, "B2", ""), None);
    assert_eq!(check(&wb, "C2", "M"), None, "a hidden arrow still validates");
    assert_eq!(check(&wb, "D2", "Kiwi"), Some("warning".into()));
    assert_eq!(check(&wb, "D2", "cherry"), None);
    assert_eq!(check(&wb, "M2", "20"), None, "numbers match by value");
    assert_eq!(check(&wb, "M2", "25"), stop);
    // Whole numbers between 1 and 10.
    assert_eq!(check(&wb, "E2", "7"), None);
    assert_eq!(check(&wb, "E2", "7.5"), Some("information".into()));
    assert_eq!(check(&wb, "E2", "11"), Some("information".into()));
    assert_eq!(check(&wb, "E2", "seven"), Some("information".into()));
    assert_eq!(check(&wb, "E2", "=3+4"), None, "a formula is checked by its result");
    // Decimals over 0.5, and blanks not ignored.
    assert_eq!(check(&wb, "F2", "0.75"), None);
    assert_eq!(check(&wb, "F2", "50%"), stop, "typed entries are read as Excel reads them");
    assert_eq!(check(&wb, "F2", "0.25"), stop);
    assert_eq!(check(&wb, "F2", ""), stop);
    // Dates in 2026, typed any way Excel reads a date.
    assert_eq!(check(&wb, "G2", "3/15/2026"), None);
    assert_eq!(check(&wb, "G2", "2026-03-15"), None);
    assert_eq!(check(&wb, "G2", "3/15/2027"), stop);
    assert_eq!(check(&wb, "G2", "soon"), stop);
    // Times before noon.
    assert_eq!(check(&wb, "I2", "9:30"), None);
    assert_eq!(check(&wb, "I2", "1:30 PM"), stop);
    // At most five characters; a number counts its digits.
    assert_eq!(check(&wb, "J2", "short"), None);
    assert_eq!(check(&wb, "J2", "longer"), stop);
    assert_eq!(check(&wb, "J2", "123456"), stop);
    // Custom: MOD(K2,2)=0 is written for K2 and means the same in every cell.
    assert_eq!(check(&wb, "K2", "4"), None);
    assert_eq!(check(&wb, "K7", "4"), None);
    assert_eq!(check(&wb, "K7", "5"), stop);
    // Prompt-only rules and cells without rules take anything.
    assert_eq!(check(&wb, "L2", "anything"), None);
    assert_eq!(check(&wb, "A2", "anything"), None);
}

#[test]
fn alerts_carry_the_rules_text_or_excels() {
    let wb = open(&fixture());
    let (r, c) = at("D2");
    let a = wb.check_entry(0, r, c, "Kiwi").unwrap();
    assert_eq!((a.title.as_str(), a.message.as_str()), ("Not a fruit", "Choose a fruit from the Lists sheet."));
    let (r, c) = at("E2");
    let a = wb.check_entry(0, r, c, "99").unwrap();
    assert_eq!((a.title.as_str(), a.message.as_str()), ("", DEFAULT_MESSAGE));
}

#[test]
fn a_rule_without_error_alerts_accepts_anything() {
    let mut wb = Workbook::new();
    let r = Rule { sqref: vec![(0, 0, 9, 0)], kind: "whole".into(), formula1: "1".into(), formula2: "5".into(), ..Rule::default() };
    wb.set_validations(0, vec![r.clone()]);
    assert!(wb.check_entry(0, 3, 0, "99").is_none());
    wb.set_validations(0, vec![Rule { show_error: true, ..r }]);
    assert!(wb.check_entry(0, 3, 0, "99").is_some());
}

#[test]
fn custom_formulas_see_the_entry_and_their_neighbours() {
    let mut wb = Workbook::new();
    wb.set(0, &[(0, 0, "10".into()), (1, 0, "20".into())]);
    // B1:B2 must be at most column A on the same row.
    let r = Rule { sqref: vec![(0, 1, 1, 1)], kind: "custom".into(), formula1: "B1<=$A1".into(), show_error: true, ..Rule::default() };
    wb.set_validations(0, vec![r]);
    assert!(wb.check_entry(0, 0, 1, "10").is_none());
    assert!(wb.check_entry(0, 0, 1, "11").is_some());
    assert!(wb.check_entry(0, 1, 1, "15").is_none(), "row 2 compares with A2");
}

#[test]
fn bounds_can_be_formulas_written_for_the_first_cell() {
    let mut wb = Workbook::new();
    wb.set(0, &[(0, 0, "5".into()), (1, 0, "50".into())]);
    // B1:B2 at most the value beside them: A1 written for B1, so B2 reads A2.
    let r = Rule {
        sqref: vec![(0, 1, 1, 1)],
        kind: "decimal".into(),
        operator: "lessThanOrEqual".into(),
        formula1: "A1".into(),
        show_error: true,
        ..Rule::default()
    };
    wb.set_validations(0, vec![r]);
    assert!(wb.check_entry(0, 0, 1, "6").is_some());
    assert!(wb.check_entry(0, 1, 1, "6").is_none());
}

#[test]
fn invalid_cells_are_found_for_circling() {
    let wb = open(&fixture());
    // B3 says Purple and E3 holds 50; B2 and E2 are fine, empty cells aren't circled.
    assert_eq!(wb.invalid_cells(0, (0, 0, 20, 20)), vec![at("B3"), at("E3")]);
    assert_eq!(wb.invalid_cells(0, (0, 0, 1, 20)), vec![], "only the area asked about");
}

// ---- Export ------------------------------------------------------------------------

#[test]
fn an_unedited_file_exports_unchanged() {
    let orig = fixture();
    let wb = open(&orig);
    assert_eq!(export(Some(&orig), &wb).unwrap(), orig);
}

#[test]
fn editing_one_rule_rewrites_only_it() {
    let orig = fixture();
    let mut wb = open(&orig);
    let mut rules = wb.validations(0).to_vec();
    rules[3].formula2 = "20".into(); // whole numbers up to 20 now
    rules[3].error = "1 to 20 & no more".into();
    wb.set_validations(0, rules);
    let out = round_trip(&wb, Some(&orig), "edited_rule");
    assert_eq!(changed_parts(&orig, &out), ["xl/worksheets/sheet1.xml"]);
    let before = part(&orig, "xl/worksheets/sheet1.xml");
    let after = part(&out, "xl/worksheets/sheet1.xml");
    // Every other rule keeps its XML, the extension list included.
    for keep in [
        r#"<dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" promptTitle="Colour" prompt="Pick a colour&#10;from the list" sqref="B2:B10"><formula1>"Red,Green,Blue"</formula1></dataValidation>"#,
        r#"<dataValidation imeMode="off" allowBlank="1" showInputMessage="1" promptTitle="Notes" prompt="Anything goes" sqref="L2:L10"/>"#,
    ] {
        assert!(before.contains(keep) && after.contains(keep), "{keep}");
    }
    let ext_at = |s: &str| s[s.find("<extLst>").unwrap()..].to_string();
    assert_eq!(ext_at(&before), ext_at(&after));
    assert!(after.contains(
        r#"<dataValidation type="whole" errorStyle="information" allowBlank="1" showErrorMessage="1" error="1 to 20 &amp; no more" sqref="E2:E10"><formula1>1</formula1><formula2>20</formula2></dataValidation>"#
    ));
    assert!(after.contains(r#"<dataValidations count="10">"#));
    assert_eq!(check(&open(&out), "E2", "15"), None);
}

#[test]
fn rules_can_be_added_and_all_cleared() {
    let orig = fixture();
    let mut wb = open(&orig);
    let mut rules = wb.validations(0).to_vec();
    rules.push(Rule {
        sqref: vec![(0, 20, 4, 20), (8, 21, 8, 21)],
        kind: "list".into(),
        formula1: "Lists!$A$1:$A$2".into(),
        show_error: true,
        error_style: "warning".into(),
        prompt: "Tabs\tand \"quotes\" <here>".into(),
        show_input: true,
        ..Rule::default()
    });
    wb.set_validations(0, rules);
    let out = round_trip(&wb, Some(&orig), "added_rule");
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains(r#"<dataValidations count="11">"#));
    // New rules go in the main element, even naming another sheet (Excel 2010 and later read them there).
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains(r#"sqref="U1:U5 V9"><formula1>Lists!$A$1:$A$2</formula1>"#));

    wb.set_validations(0, Vec::new());
    let out = round_trip(&wb, Some(&orig), "cleared");
    let xml = part(&out, "xl/worksheets/sheet1.xml");
    assert!(!xml.contains("dataValidation"), "{xml}");
    assert!(!xml.contains("extLst"), "the extension list held only validations");
    assert!(xml.contains("<pageMargins"));
}

#[test]
fn rules_on_a_sheet_without_any_go_where_the_schema_says() {
    let orig = fixture();
    let mut wb = open(&orig);
    wb.set_validations(1, vec![Rule { sqref: vec![(0, 2, 0, 2)], kind: "textLength".into(), operator: "equal".into(), formula1: "3".into(), show_error: true, ..Rule::default() }]);
    let out = round_trip(&wb, Some(&orig), "second_sheet");
    assert_eq!(changed_parts(&orig, &out), ["xl/worksheets/sheet2.xml"]);
    assert!(part(&out, "xl/worksheets/sheet2.xml").contains(
        r#"</sheetData><dataValidations count="1"><dataValidation type="textLength" operator="equal" showErrorMessage="1" sqref="C1"><formula1>3</formula1></dataValidation></dataValidations><pageMargins"#
    ));
}

#[test]
fn a_new_workbooks_rules_are_written() {
    let mut wb = Workbook::new();
    wb.set(0, &[(0, 0, "Pick".into())]);
    wb.set_validations(0, vec![Rule { sqref: vec![(1, 0, 5, 0)], kind: "list".into(), formula1: "\"a,b\"".into(), show_error: true, dropdown: false, ..Rule::default() }]);
    let out = round_trip(&wb, None, "new_workbook");
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains(r#"showDropDown="1""#), "the hidden arrow is written inverted");
    // A new workbook whose only content is a rule still gets it.
    let mut wb = Workbook::new();
    wb.set_validations(0, vec![Rule { sqref: vec![(0, 0, 0, 0)], kind: "whole".into(), formula1: "1".into(), formula2: "2".into(), ..Rule::default() }]);
    round_trip(&wb, None, "rule_only");
}

// ---- Rows, columns and sheets ------------------------------------------------------

#[test]
fn rules_move_with_inserted_and_deleted_rows_and_columns() {
    let orig = fixture();
    let mut wb = open(&orig);
    wb.insert_rows(0, 0, 2).unwrap();
    assert_eq!(rule(&wb, "B4").sqref, vec![(3, 1, 11, 1)]);
    assert_eq!(rule(&wb, "K4").formula1, "MOD(K4,2)=0", "formulas move with their cells");
    assert_eq!(check(&wb, "K9", "3"), Some("stop".into()));
    assert_eq!(items(&wb, "C4"), ["S", "M", "L"], "the sheet-scoped name moved too");
    assert_eq!(wb.defined_names()[1].formula, "Entry!$H$3:$H$5");
    // Deleting all of a rule's cells removes it.
    wb.delete_cols(0, 4, 1).unwrap(); // column E
    assert_eq!(wb.validations(0).len(), 10);
    assert!(wb.validations(0).iter().all(|r| r.kind != "whole"));
    assert_eq!(rule(&wb, "E4").kind, "decimal", "F moved to E");
    round_trip(&wb, Some(&orig), "rows_and_columns");
}

#[test]
fn lists_follow_their_cells_on_another_sheet() {
    let orig = fixture();
    let mut wb = open(&orig);
    wb.insert_rows(1, 0, 1).unwrap(); // a row above Lists' items
    assert_eq!(rule(&wb, "M2").formula1, "Lists!$B$2:$B$4");
    assert_eq!(wb.defined_names()[0].formula, "Lists!$A$2:$A$5");
    assert_eq!(items(&wb, "M2"), ["10", "20", "30"]);
    assert_eq!(items(&wb, "D2"), ["Apple", "Banana", "Cherry", "Damson"]);
    let out = round_trip(&wb, Some(&orig), "other_sheet_insert");
    // The x14 rule is rewritten where it was.
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains("<xm:f>Lists!$B$2:$B$4</xm:f></x14:formula1><xm:sqref>M2:M10</xm:sqref>"));
}

#[test]
fn renaming_and_deleting_a_sheet_rewrites_lists_naming_it() {
    let orig = fixture();
    let mut wb = open(&orig);
    wb.rename_sheet(1, "Choices").unwrap();
    assert_eq!(rule(&wb, "M2").formula1, "Choices!$B$1:$B$3");
    assert_eq!(wb.defined_names()[0].formula, "Choices!$A$1:$A$4");
    assert_eq!(items(&wb, "M2"), ["10", "20", "30"]);
    round_trip(&wb, Some(&orig), "renamed_sheet");
    wb.delete_sheet(1).unwrap();
    assert_eq!(rule(&wb, "M2").formula1, "#REF!");
    assert!(items(&wb, "M2").is_empty());
    assert_eq!(check(&wb, "M2", "10"), Some("stop".into()));
}

// ---- The dialog's boxes, and JSON ----------------------------------------------------

#[test]
fn the_dialogs_entries_become_formulas_and_back() {
    assert_eq!(formula_from_entry("list", "Red, Green").unwrap(), r#""Red, Green""#);
    assert_eq!(formula_from_entry("list", "=$A$1:$A$5").unwrap(), "$A$1:$A$5");
    assert_eq!(formula_from_entry("list", r#"say "hi""#).unwrap(), r#""say ""hi""""#);
    assert_eq!(formula_from_entry("whole", " 10 ").unwrap(), "10");
    assert_eq!(formula_from_entry("decimal", "2.5").unwrap(), "2.5");
    assert_eq!(formula_from_entry("date", "1/1/2026").unwrap(), "46023");
    assert_eq!(formula_from_entry("time", "12:00").unwrap(), "0.5");
    assert!(formula_from_entry("whole", "ten").is_err());
    assert!(formula_from_entry("date", "someday").is_err());
    assert_eq!(formula_from_entry("custom", "=ISNUMBER(A1)").unwrap(), "ISNUMBER(A1)");
    assert_eq!(entry_from_formula("list", r#""Red,Green""#), "Red,Green");
    assert_eq!(entry_from_formula("list", "Fruits"), "=Fruits");
    assert_eq!(entry_from_formula("list", r#""say ""hi""""#), r#"say "hi""#);
    assert_eq!(entry_from_formula("whole", "10"), "10");
    assert_eq!(entry_from_formula("whole", "$A$1*2"), "=$A$1*2");
    assert_eq!(entry_from_formula("time", "0.5"), "12:00:00");
    assert_eq!(entry_from_formula("date", "DATE(2026,1,1)"), "=DATE(2026,1,1)");
}

#[test]
fn rules_round_trip_through_json() {
    let wb = open(&fixture());
    for r in wb.validations(0) {
        let json = rule_json(r);
        assert_eq!(&rule_from_json(&Json::parse(&json).unwrap()).unwrap(), r, "{json}");
    }
    let minimal = rule_from_json(&Json::parse(r#"{"sqref":"A1:A3","type":"list","formula1":"\"x\""}"#).unwrap()).unwrap();
    assert!(minimal.dropdown && !minimal.show_error && minimal.error_style == "stop");
    for bad in [r#"{"type":"list"}"#, r#"{"sqref":"A1","type":"colour"}"#, r#"{"sqref":"nowhere","type":"list"}"#, r#"{"sqref":"A1","type":"list","errorStyle":"panic"}"#] {
        assert!(rule_from_json(&Json::parse(bad).unwrap()).is_err(), "{bad}");
    }
}

#[test]
fn a_snapshot_carries_rules_and_names() {
    let wb = open(&fixture());
    let ops = xlsx_base_engine::ops::snapshot(&wb);
    assert!(ops.iter().any(|o| matches!(o, Op::RestoreNames { names } if names.len() == 2)));
    let mut copy = Workbook::new();
    for op in &ops {
        copy.apply(&Op::from_json(&op.to_json()).unwrap()).unwrap();
    }
    assert_eq!(copy.validations(0), wb.validations(0));
    assert_eq!(copy.defined_names(), wb.defined_names());
    assert_eq!(items(&copy, "D2"), ["Apple", "Banana", "Cherry", "Damson"]);
}

#[test]
fn an_insert_settles_the_rules_it_moved() {
    let mut wb = open(&fixture());
    let (ops, _) = wb.apply_settled(&Op::Restructure(StructEdit { sheet: 1, axis: Axis::Rows, at: 0, count: 1, insert: true })).unwrap();
    // The list on Entry naming Lists moved, so its sheet's rules are stated.
    assert!(ops.iter().any(|o| matches!(o, Op::SetValidations { sheet: 0, .. })), "{ops:?}");
}
