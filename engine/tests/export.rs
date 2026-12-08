//! Exporting .xlsx: what's unchanged stays byte-identical; what changed reads back as it is now.

use std::collections::{BTreeMap, HashMap};

use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::parse::{col_name, parse_ref, shift_formula};
use xlsx_base_engine::value::Value;
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;
use xlsx_base_engine::zip::Zip;

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/{name}", env!("CARGO_MANIFEST_DIR"))).expect("fixture")
}

fn open(bytes: &[u8]) -> Workbook {
    import(bytes).unwrap().load()
}

fn at(a1: &str) -> (u32, u32) {
    let r = parse_ref(a1).unwrap();
    (r.row, r.col)
}

/// Set a cell on the first sheet.
fn set(wb: &mut Workbook, a1: &str, input: &str) {
    set_on(wb, 0, a1, input);
}

fn set_on(wb: &mut Workbook, sheet: u32, a1: &str, input: &str) {
    let (r, c) = at(a1);
    wb.set(sheet, &[(r, c, input.to_string())]);
}

/// Every part, decompressed, by name.
fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let z = Zip::open(bytes).unwrap();
    z.order.iter().map(|n| (n.clone(), z.read(n).unwrap())).collect()
}

fn changed_parts(before: &[u8], after: &[u8]) -> Vec<String> {
    let (a, b) = (parts(before), parts(after));
    let mut names: Vec<String> = a.keys().chain(b.keys()).cloned().collect();
    names.sort();
    names.dedup();
    names.into_iter().filter(|n| a.get(n) != b.get(n)).collect()
}

fn part(bytes: &[u8], name: &str) -> String {
    String::from_utf8(parts(bytes).remove(name).unwrap_or_default()).unwrap()
}

/// Reading the export back gives the workbook's sheets (same names, same
/// order), contents, formats and formula results. Sheet ids may differ, so
/// sheets are matched by position. With XLSX_BASE_EXPORT_DIR set, also saves the
/// file there for outside checks.
fn assert_reads_back(wb: &Workbook, exported: &[u8]) {
    if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
        let name = std::thread::current().name().unwrap_or("export").replace("::", "_");
        std::fs::write(format!("{dir}/{name}.xlsx"), exported).unwrap();
    }
    let imp = import(exported).unwrap();
    let names: Vec<&str> = imp.sheets.iter().map(|s| s.name.as_str()).collect();
    let want: Vec<&str> = wb.sheets().iter().map(|s| s.name.as_str()).collect();
    assert_eq!(names, want, "sheet names and order");
    let back = imp.load();
    for (pos, info) in wb.sheets().iter().enumerate() {
        let (id, sheet) = (info.id, &imp.sheets[pos]);
        let here = |r: u32, c: u32| format!("{}!{}{}", info.name, col_name(c), r + 1);
        // Formulas come back as written; typed entries as the same value (a file
        // stores 12.5% as 0.125 with a % format, not as what was typed).
        let got: HashMap<(u32, u32), String> = sheet.cells.iter().map(|(r, c, i)| ((*r, *c), i.clone())).collect();
        let mine: Vec<((u32, u32, u32), &str)> = wb.inputs().filter(|(k, _)| k.0 == id).collect();
        for ((_, r, c), input) in &mine {
            if input.starts_with('=') {
                assert_eq!(got.get(&(*r, *c)).map(|f| shift_formula(f, 0, 0)), Some(input.to_string()), "{}", here(*r, *c));
            } else {
                assert_eq!(back.value(pos as u32, *r, *c), wb.value(id, *r, *c), "{}", here(*r, *c));
            }
        }
        assert_eq!(got.len(), mine.len(), "same number of cells on {}", info.name);
        let got_f: HashMap<(u32, u32), String> = sheet.formats.iter().map(|(r, c, f)| ((*r, *c), f.clone())).collect();
        let want_f: HashMap<(u32, u32), String> =
            wb.formatted_cells().filter(|(k, _)| k.0 == id).map(|(k, f)| ((k.1, k.2), f.to_string())).collect();
        assert_eq!(got_f, want_f, "formats on {}", info.name);
        // Saved formula results are ours.
        for (r, c, saved) in &sheet.cached {
            let ours = wb.value(id, *r, *c);
            let same = match (&ours, saved) {
                (Value::Number(x), Value::Number(y)) => (x - y).abs() < 1e-9,
                _ => ours == *saved,
            };
            assert!(same, "{}: saved {saved:?}, ours {ours:?}", here(*r, *c));
        }
    }
}

#[test]
fn exporting_an_unedited_file_returns_it_unchanged() {
    let orig = fixture("excel_style.xlsx");
    let wb = open(&orig);
    assert_eq!(export(Some(&orig), &wb).unwrap(), orig);
}

#[test]
fn editing_a_value_rewrites_only_what_depends_on_it() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    set(&mut wb, "B3", "30");
    let out = export(Some(&orig), &wb).unwrap();
    // Notes reads Budget!B5, so its saved result is rewritten too.
    assert_eq!(changed_parts(&orig, &out), vec!["xl/workbook.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"]);
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    // Untouched cells keep their exact original XML, shared-string references included.
    assert!(sheet.contains(r#"<c r="A1" t="s"><v>0</v></c>"#));
    assert!(sheet.contains(r#"<c r="D4"><f t="shared" si="0"/><v>35</v></c>"#), "{sheet}");
    // The edited cell, and the formulas whose results changed, are new.
    assert!(sheet.contains(r#"<c r="B3"><v>30</v></c>"#));
    assert!(sheet.contains(r#"<c r="D3"><f>B3*C3</f><v>60</v></c>"#));
    assert!(part(&out, "xl/workbook.xml").contains(r#"fullCalcOnLoad="1""#));
    assert_reads_back(&wb, &out);
}

/// `bytes` with some parts changed by `f(name, content)`.
fn with_parts(bytes: &[u8], f: impl Fn(&str, Vec<u8>) -> Vec<u8>) -> Vec<u8> {
    let z = Zip::open(bytes).unwrap();
    let mut w = xlsx_base_engine::zip::ZipWriter::new();
    for name in &z.order {
        w.add(name, &f(name, z.read(name).unwrap()));
    }
    w.finish()
}

/// `excel_style.xlsx` with D4's saved result changed from 35 to 36, as if Excel
/// had calculated something xlsx-base doesn't.
fn with_disagreeing_result() -> Vec<u8> {
    with_parts(&fixture("excel_style.xlsx"), |name, bytes| {
        if name != "xl/worksheets/sheet1.xml" {
            return bytes;
        }
        let xml = String::from_utf8(bytes).unwrap();
        let from = r#"<c r="D4"><f t="shared" si="0"/><v>35</v></c>"#;
        assert!(xml.contains(from));
        xml.replace(from, r#"<c r="D4"><f t="shared" si="0"/><v>36</v></c>"#).into_bytes()
    })
}

#[test]
fn a_saved_result_nothing_edited_reaches_stays_as_saved() {
    let orig = with_disagreeing_result();
    let mut wb = open(&orig);
    assert_eq!(export(Some(&orig), &wb).unwrap(), orig);
    // An edit D4 doesn't read leaves D4's saved result alone.
    set(&mut wb, "A10", "note");
    let out = export(Some(&orig), &wb).unwrap();
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains(r#"<c r="D4"><f t="shared" si="0"/><v>36</v></c>"#));
    // An edit it does read rewrites it with xlsx-base's result.
    set(&mut wb, "B4", "8");
    let out = export(Some(&orig), &wb).unwrap();
    assert!(!part(&out, "xl/worksheets/sheet1.xml").contains("<v>36</v>"));
    assert_reads_back(&wb, &out);
}

#[test]
fn editing_a_shared_formulas_first_cell_spells_out_the_rest() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    set(&mut wb, "D2", "=B2*C2*2");
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(!sheet.contains(r#"si="0""#), "no cell may point at the old shared formula");
    assert_reads_back(&wb, &out);
}

#[test]
fn changing_a_format_adds_a_style_and_leaves_the_others() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    let (r, c) = at("F2");
    wb.set_formats(0, &[(r, c, "0.0%".into()), (0, 9, "0.000".into())]);
    let out = export(Some(&orig), &wb).unwrap();
    assert_eq!(changed_parts(&orig, &out), vec!["xl/styles.xml", "xl/worksheets/sheet1.xml"]);
    let before = part(&orig, "xl/styles.xml");
    let after = part(&out, "xl/styles.xml");
    // Existing styles are untouched; new ones are appended after them.
    let xfs = |s: &str| s[s.find("<cellXfs").unwrap()..s.find("</cellXfs>").unwrap()].to_string();
    let old_body = xfs(&before);
    let old_body = &old_body[old_body.find('>').unwrap()..];
    assert!(xfs(&after).contains(old_body));
    assert!(after.contains(r#"<cellXfs count="8">"#), "{after}");
    // Neither is a built-in format, so both get new ids after the file's own (164, 165).
    for code in ["0.0%", "0.000"] {
        let needle = format!(r#"formatCode="{code}"/>"#);
        let at = after.find(&needle).unwrap_or_else(|| panic!("{code} missing"));
        let id: u32 = after[..at].rsplit("numFmtId=\"").next().unwrap().split('"').next().unwrap().parse().unwrap();
        assert!(id >= 166, "{code} got {id}");
    }
    assert!(after.contains(r#"<numFmt numFmtId="164""#), "custom formats kept");
    assert_reads_back(&wb, &out);
}

#[test]
fn adding_a_formula_drops_the_calculation_chain() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    set(&mut wb, "J1", "=A11*2");
    let out = export(Some(&orig), &wb).unwrap();
    let names = parts(&out);
    assert!(!names.contains_key("xl/calcChain.xml"));
    assert!(!part(&out, "xl/_rels/workbook.xml.rels").contains("calcChain"));
    assert!(!part(&out, "[Content_Types].xml").contains("calcChain"));
    assert_reads_back(&wb, &out);
}

#[test]
fn clearing_cells_removes_them() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    set(&mut wb, "A7", "");
    set(&mut wb, "C14", "");
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(!sheet.contains(r#"r="A7""#) && !sheet.contains(r#"r="C14""#));
    assert_reads_back(&wb, &out);
}

#[test]
fn a_new_workbook_round_trips() {
    let mut wb = Workbook::new();
    let cells = [
        ("A1", "Plain text"),
        ("A2", "42"),
        ("A3", "TRUE"),
        ("A4", "#N/A"),
        ("A5", "'007"),
        ("A6", "<b> & \"quotes\""),
        ("A7", "  leading spaces"),
        ("B1", "=CONCAT(A1,\"!\")"),
        ("B2", "=A2*2"),
        ("B3", "=NOT(A3)"),
        ("B4", "=1/0"),
        ("B5", "=IF(A2>40,\"big\",\"small\")"),
    ];
    let entries: Vec<(u32, u32, String)> = cells
        .iter()
        .map(|(a1, i)| {
            let (r, c) = at(a1);
            (r, c, i.to_string())
        })
        .collect();
    wb.set_typed(0, &entries, true);
    wb.set_typed(0, &[(7, 0, "12.5%".into()), (8, 0, "11/17/2026".into()), (9, 0, "$1,234.50".into())], true);
    let out = export(None, &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains("_xlfn.CONCAT("), "new functions get Excel's prefix");
    assert!(sheet.contains(r#"<dimension ref="A1:B10"/>"#), "{sheet}");
    assert_reads_back(&wb, &out);
}

#[test]
fn formatting_a_file_without_styles_adds_a_styles_part() {
    let orig = fixture("rows_20k.xlsx");
    let mut wb = open(&orig);
    wb.set_formats(0, &[(0, 0, "0.00".into())]);
    let out = export(Some(&orig), &wb).unwrap();
    assert!(parts(&out).contains_key("xl/styles.xml"));
    assert!(part(&out, "xl/_rels/workbook.xml.rels").contains("/styles"));
    assert!(part(&out, "[Content_Types].xml").contains("/xl/styles.xml"));
    let imp = import(&out).unwrap();
    assert!(imp.sheets[0].formats.contains(&(0, 0, "0.00".to_string())));
}

// ---- Sheets ----------------------------------------------------------------

#[test]
fn cross_sheet_formulas_import_and_follow_edits() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    assert_eq!(wb.value(1, 0, 1), Value::Number(359.0));
    set(&mut wb, "B3", "30");
    assert_eq!(wb.value(1, 0, 1), Value::Number(370.0));
    let out = export(Some(&orig), &wb).unwrap();
    // The other sheet's saved result was out of date, so it's rewritten too.
    assert_eq!(changed_parts(&orig, &out), vec!["xl/workbook.xml", "xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"]);
    assert_reads_back(&wb, &out);
}

#[test]
fn renaming_a_sheet_touches_only_the_workbook_and_its_readers() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    wb.rename_sheet(0, "Costs").unwrap();
    let out = export(Some(&orig), &wb).unwrap();
    assert_eq!(changed_parts(&orig, &out), vec!["xl/workbook.xml", "xl/worksheets/sheet2.xml"]);
    let wbx = part(&out, "xl/workbook.xml");
    assert!(wbx.contains(r#"<sheet name="Costs" sheetId="1" r:id="rId1"/>"#), "{wbx}");
    assert!(wbx.contains(r#"<definedName name="Rate">Costs!$F$2</definedName>"#), "{wbx}");
    assert!(part(&out, "xl/worksheets/sheet2.xml").contains("<f>Costs!B5*2</f>"));
    assert_reads_back(&wb, &out);
}

#[test]
fn adding_a_sheet_adds_its_part_and_entries() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    let id = wb.add_sheet("Summary").unwrap();
    set_on(&mut wb, id, "A1", "=Budget!D5");
    set_on(&mut wb, id, "A2", "Total spend");
    let out = export(Some(&orig), &wb).unwrap();
    assert!(part(&out, "xl/worksheets/sheet3.xml").contains("<f>Budget!D5</f><v>204</v>"));
    assert!(part(&out, "xl/_rels/workbook.xml.rels").contains(r#"Target="worksheets/sheet3.xml""#));
    assert!(part(&out, "[Content_Types].xml").contains(r#"PartName="/xl/worksheets/sheet3.xml""#));
    let rels = part(&out, "xl/_rels/workbook.xml.rels");
    let rel = rels.split("<Relationship ").find(|r| r.contains(r#"Target="worksheets/sheet3.xml""#)).unwrap();
    let id = rel.split('"').nth(1).unwrap();
    assert!(part(&out, "xl/workbook.xml").contains(&format!(r#"<sheet name="Summary" sheetId="3" r:id="{id}"/>"#)));
    assert!(!parts(&out).contains_key("xl/calcChain.xml"));
    assert_reads_back(&wb, &out);
}

#[test]
fn deleting_a_sheet_removes_it_and_renumbers_what_pointed_at_it() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    wb.delete_sheet(0).unwrap();
    let out = export(Some(&orig), &wb).unwrap();
    let names = parts(&out);
    assert!(!names.contains_key("xl/worksheets/sheet1.xml"));
    assert!(!part(&out, "xl/_rels/workbook.xml.rels").contains(r#"Id="rId1""#));
    assert!(!part(&out, "[Content_Types].xml").contains("/xl/worksheets/sheet1.xml"));
    let wbx = part(&out, "xl/workbook.xml");
    // Notes is now first: its print area and the active tab follow it.
    assert!(wbx.contains(r#"localSheetId="0""#), "{wbx}");
    assert!(wbx.contains(r#"activeTab="0""#), "{wbx}");
    assert!(wbx.contains(r#"<definedName name="Rate">#REF!</definedName>"#), "{wbx}");
    assert!(part(&out, "xl/worksheets/sheet2.xml").contains("<f>#REF!*2</f>"));
    assert_reads_back(&wb, &out);

    let mut wb = open(&orig);
    wb.delete_sheet(1).unwrap();
    let out = export(Some(&orig), &wb).unwrap();
    let wbx = part(&out, "xl/workbook.xml");
    assert!(!wbx.contains("Print_Area"), "a name scoped to the deleted sheet goes with it");
    assert!(wbx.contains(r#"activeTab="0""#));
    assert_reads_back(&wb, &out);
}

#[test]
fn reordering_sheets_reorders_the_workbook() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    wb.move_sheet(1, 0).unwrap();
    let out = export(Some(&orig), &wb).unwrap();
    let wbx = part(&out, "xl/workbook.xml");
    assert!(wbx.find(r#"name="Notes""#) < wbx.find(r#"name="Budget""#));
    assert!(wbx.contains(r#"localSheetId="0""#) && wbx.contains(r#"activeTab="0""#), "{wbx}");
    assert!(changed_parts(&orig, &out).iter().all(|p| !p.starts_with("xl/worksheets/")), "sheet parts untouched");
    assert_reads_back(&wb, &out);
}

#[test]
fn a_new_workbook_with_several_sheets_round_trips() {
    let mut wb = Workbook::new();
    let data = wb.add_sheet("Raw data").unwrap();
    set_on(&mut wb, data, "A1", "40");
    set_on(&mut wb, data, "A2", "2");
    set(&mut wb, "A1", "='Raw data'!A1+'Raw data'!A2");
    wb.rename_sheet(0, "Summary").unwrap();
    let out = export(None, &wb).unwrap();
    assert_reads_back(&wb, &out);
}

// ---- Inserting and deleting rows and columns ---------------------------

#[test]
fn inserting_a_row_moves_cells_and_everything_that_names_them() {
    let orig = fixture("layout.xlsx");
    let mut wb = open(&orig);
    wb.insert_rows(0, 1, 1).unwrap(); // before row 2
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    // Rows above stay as they were; rows below keep their XML at their new address.
    assert!(sheet.contains(r#"<row r="1" spans="1:4" ht="30" customHeight="1"><c r="A1" t="inlineStr">"#), "{sheet}");
    assert!(sheet.contains(r#"<row r="3" spans="1:4"><c r="A3"><v>10</v></c><c r="B3"><v>20</v></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="C3"><f>A3+B3</f><v>30</v></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<row r="5" spans="1:4" ht="20" customHeight="1"><c r="A5"><f>SUM(A3:A4)</f>"#), "{sheet}");
    // The new row is empty, with the height of the row above, as in Excel.
    assert!(sheet.contains(r#"<row r="2" ht="30" customHeight="1"></row>"#), "{sheet}");
    // Everything outside the cells that names them moves too.
    for want in [
        r#"<dimension ref="A1:D7"/>"#,
        r#"<selection activeCell="B5" sqref="B5:C6"/>"#,
        r#"<mergeCell ref="A1:D1"/><mergeCell ref="A7:B7"/>"#,
        r#"<conditionalFormatting sqref="C3:C4"><cfRule type="expression" priority="1"><formula>B3&gt;$D$7</formula>"#,
        r#"sqref="A3:A4"><formula1>0</formula1><formula2>$D$7*100</formula2>"#,
        r#"<hyperlink ref="A6" location="Plan!A1" display="link"/>"#,
        r#"<cols><col min="1" max="1" width="20" customWidth="1"/><col min="3" max="4" width="12" customWidth="1"/></cols>"#,
    ] {
        assert!(sheet.contains(want), "missing {want} in {sheet}");
    }
    // The other sheet's formulas follow, and so do defined names.
    let refs = part(&out, "xl/worksheets/sheet2.xml");
    assert!(refs.contains("<f>Plan!C4</f>") && refs.contains("<f>SUM(Plan!A3:A4)</f>"), "{refs}");
    let book = part(&out, "xl/workbook.xml");
    assert!(book.contains(">Plan!$A$1:$D$7<") && book.contains(">Plan!$C$3:$C$4<"), "{book}");
    assert!(book.contains(r#"fullCalcOnLoad="1""#));
    // Cell positions changed, so Excel's calculation order cache goes.
    assert!(!parts(&out).contains_key("xl/calcChain.xml"));
    assert!(!part(&out, "[Content_Types].xml").contains("calcChain"));
    assert_reads_back(&wb, &out);
}

#[test]
fn deleting_a_column_shrinks_and_breaks_what_named_it() {
    let orig = fixture("layout.xlsx");
    let mut wb = open(&orig);
    wb.delete_cols(0, 1, 1).unwrap(); // column B
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    for want in [
        r#"<c r="A2"><v>10</v></c>"#,
        r#"<f>A2+#REF!</f>"#,
        r#"<c r="C6"><v>5</v></c>"#,
        r#"<cols><col min="1" max="1" width="20" customWidth="1"/><col min="2" max="3" width="12" customWidth="1"/></cols>"#,
        r#"<mergeCells count="1"><mergeCell ref="A1:C1"/></mergeCells>"#,
        r#"<conditionalFormatting sqref="B2:B3"><cfRule type="expression" priority="1"><formula>#REF!&gt;$C$6</formula>"#,
        r#"<selection activeCell="B4" sqref="B4:B5"/>"#,
    ] {
        assert!(sheet.contains(want), "missing {want} in {sheet}");
    }
    assert!(!sheet.contains("spans="), "column hints are dropped once columns move");
    assert!(!sheet.contains("SUM(B2:B3)"), "the deleted column's cells are gone");
    assert_reads_back(&wb, &out);
}

#[test]
fn deleting_rows_removes_what_lay_entirely_inside_them() {
    let orig = fixture("layout.xlsx");
    let mut wb = open(&orig);
    wb.delete_rows(0, 1, 2).unwrap(); // rows 2 and 3
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<c r="A2" t="e"><f>SUM(#REF!)</f><v>#REF!</v></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<mergeCell ref="A1:D1"/><mergeCell ref="A4:B4"/>"#), "{sheet}");
    assert!(!sheet.contains("conditionalFormatting"), "its cells were all deleted");
    assert!(!sheet.contains("dataValidation"), "the container goes with its last item");
    assert!(sheet.contains(r#"<hyperlink ref="A3""#));
    let refs = part(&out, "xl/worksheets/sheet2.xml");
    assert!(refs.contains("<f>#REF!</f>") && refs.contains("<f>SUM(#REF!)</f>"), "{refs}");
    let book = part(&out, "xl/workbook.xml");
    assert!(book.contains(">Plan!$A$1:$D$4<") && book.contains(">#REF!<"), "{book}");
    assert_reads_back(&wb, &out);
}

#[test]
fn shared_formulas_that_move_are_spelled_out() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    wb.insert_rows(0, 2, 1).unwrap(); // inside the D2:D4 group
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(!sheet.contains(r#"t="shared""#), "{sheet}");
    assert!(sheet.contains("<f>B2*C2</f>") && sheet.contains("<f>B4*C4</f>") && sheet.contains("<f>B5*C5</f>"), "{sheet}");
    assert!(sheet.contains("<f>SUM(B2:B5)</f>"));
    // A renamed sheet's defined names still follow.
    assert!(part(&out, "xl/workbook.xml").contains(">Budget!$F$2<"));
    assert_reads_back(&wb, &out);
}

#[test]
fn edits_after_an_insert_compare_with_the_moved_cells() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    wb.insert_cols(0, 0, 1).unwrap();
    set(&mut wb, "A1", "new");
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    // B1 was A1: unchanged content keeps its shared-string XML at its new address.
    assert!(sheet.contains(r#"<c r="B1" t="s"><v>0</v></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="A1" t="inlineStr"><is><t xml:space="preserve">new</t></is></c>"#), "{sheet}");
    assert!(sheet.contains(r#"<c r="C2" s="1"><v>120</v></c>"#), "styles stay with their cells");
    // Notes!B1 read Budget!B5, which is now C5.
    assert!(part(&out, "xl/worksheets/sheet2.xml").contains("<f>Budget!C5*2</f>"));
    assert_reads_back(&wb, &out);
}

// ---- Column widths ---------------------------------------------------------

#[test]
fn column_widths_import_and_unchanged_widths_export_untouched() {
    let orig = fixture("layout.xlsx");
    let wb = open(&orig);
    assert_eq!(wb.col_width_runs(0), vec![(0, 0, 20.0), (2, 3, 12.0)]);
    assert_eq!(export(Some(&orig), &wb).unwrap(), orig);
}

#[test]
fn resizing_a_column_rewrites_only_the_cols_element() {
    let orig = fixture("layout.xlsx");
    let mut wb = open(&orig);
    wb.set_col_widths(0, &[(2, Some(15.5))]);
    let out = export(Some(&orig), &wb).unwrap();
    assert_eq!(changed_parts(&orig, &out), vec!["xl/worksheets/sheet1.xml"]);
    let (before, after) = (part(&orig, "xl/worksheets/sheet1.xml"), part(&out, "xl/worksheets/sheet1.xml"));
    let cols = r#"<cols><col min="1" max="1" width="20" customWidth="1"/><col min="3" max="3" width="15.5" customWidth="1"/><col min="4" max="4" width="12" customWidth="1"/></cols>"#;
    assert!(after.contains(cols), "{after}");
    // Everything else is byte for byte what it was.
    let strip = |s: &str| {
        let (a, rest) = s.split_once("<cols>").unwrap();
        format!("{a}{}", rest.split_once("</cols>").unwrap().1)
    };
    assert_eq!(strip(&before), strip(&after));
    assert_eq!(open(&out).col_width_runs(0), wb.col_width_runs(0));
    assert_reads_back(&wb, &out);
}

#[test]
fn an_inserted_column_takes_its_left_neighbours_width_in_the_file() {
    let orig = fixture("layout.xlsx");
    let mut wb = open(&orig);
    wb.insert_cols(0, 1, 1).unwrap();
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<cols><col min="1" max="2" width="20" customWidth="1"/><col min="4" max="5" width="12" customWidth="1"/></cols>"#), "{sheet}");
    assert_reads_back(&wb, &out);
}

#[test]
fn widths_in_a_new_workbook_add_a_cols_element() {
    let mut wb = Workbook::new();
    set(&mut wb, "A1", "wide");
    wb.set_col_widths(0, &[(0, Some(30.0)), (1, Some(30.0)), (5, Some(4.0))]);
    let out = export(None, &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<cols><col min="1" max="2" width="30" customWidth="1"/><col min="6" max="6" width="4" customWidth="1"/></cols><sheetData>"#), "{sheet}");
    assert_eq!(open(&out).col_width_runs(0), wb.col_width_runs(0));
    assert_reads_back(&wb, &out);
}

#[test]
fn clearing_every_width_removes_the_cols_element() {
    let orig = fixture("layout.xlsx");
    let mut wb = open(&orig);
    wb.set_col_widths(0, &[(0, None), (2, None), (3, None)]);
    let out = export(Some(&orig), &wb).unwrap();
    assert!(!part(&out, "xl/worksheets/sheet1.xml").contains("<cols"));
}

// ---- Row heights and hidden rows and columns -------------------------------

use xlsx_base_engine::parse::Axis;

#[test]
fn row_heights_import() {
    let wb = open(&fixture("layout.xlsx"));
    assert_eq!(wb.size_runs(0, Axis::Rows), vec![(0, 0, 30.0), (3, 3, 20.0)]);
    assert_eq!(wb.default_size(0, Axis::Rows), 15.0);
}

#[test]
fn hiding_a_column_rewrites_only_the_cols_element() {
    let orig = fixture("layout.xlsx");
    let mut wb = open(&orig);
    wb.set_hidden(0, Axis::Cols, &[(1, true), (3, true)]);
    let out = export(Some(&orig), &wb).unwrap();
    assert_eq!(changed_parts(&orig, &out), vec!["xl/worksheets/sheet1.xml"]);
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    let cols = r#"<cols><col min="1" max="1" width="20" customWidth="1"/><col min="2" max="2" hidden="1"/><col min="3" max="3" width="12" customWidth="1"/><col min="4" max="4" width="12" customWidth="1" hidden="1"/></cols>"#;
    assert!(sheet.contains(cols), "{sheet}");
    let back = open(&out);
    assert_eq!(back.hidden_lines(0, Axis::Cols), vec![1, 3]);
    assert_eq!(back.col_width_runs(0), wb.col_width_runs(0));
    assert_reads_back(&wb, &out);
    // Showing them again gives back the original element.
    wb.set_hidden(0, Axis::Cols, &[(1, false), (3, false)]);
    assert_eq!(export(Some(&orig), &wb).unwrap(), orig);
}

#[test]
fn row_heights_and_hidden_rows_are_written_on_their_row_tags() {
    let orig = fixture("layout.xlsx");
    let mut wb = open(&orig);
    wb.set_sizes(0, Axis::Rows, &[(0, None), (1, Some(25.5)), (9, Some(40.0))]);
    wb.set_hidden(0, Axis::Rows, &[(4, true)]);
    let out = export(Some(&orig), &wb).unwrap();
    assert_eq!(changed_parts(&orig, &out), vec!["xl/worksheets/sheet1.xml"]);
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    for want in [
        r#"<row r="1" spans="1:4"><c r="A1" t="inlineStr">"#,
        r#"<row r="2" spans="1:4" ht="25.5" customHeight="1"><c r="A2"><v>10</v></c>"#,
        r#"<row r="4" spans="1:4" ht="20" customHeight="1">"#,
        r#"<row r="5" spans="1:4" hidden="1"><c r="A5" t="inlineStr">"#,
        r#"<row r="10" ht="40" customHeight="1"></row>"#,
    ] {
        assert!(sheet.contains(want), "missing {want} in {sheet}");
    }
    let back = open(&out);
    assert_eq!(back.size_runs(0, Axis::Rows), vec![(1, 1, 25.5), (3, 3, 20.0), (9, 9, 40.0)]);
    assert_eq!(back.hidden_lines(0, Axis::Rows), vec![4]);
    assert_reads_back(&wb, &out);
}

#[test]
fn an_inserted_row_takes_the_height_of_the_row_above_in_the_file() {
    let orig = fixture("layout.xlsx");
    let mut wb = open(&orig);
    wb.insert_rows(0, 1, 1).unwrap();
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"</row><row r="2" ht="30" customHeight="1"></row><row r="3" spans="1:4">"#), "{sheet}");
    assert!(sheet.contains(r#"<row r="5" spans="1:4" ht="20" customHeight="1">"#), "the moved row keeps its height");
    assert_eq!(open(&out).size_runs(0, Axis::Rows), wb.size_runs(0, Axis::Rows));
    assert_reads_back(&wb, &out);
}

/// Rows inserted below formatted cells take their formatting, as Excel's Insert
/// does, and the file reuses the existing styles for them (no new ones).
#[test]
fn inserted_rows_carry_the_formatting_of_the_row_above_into_the_file() {
    let orig = fixture("excel_style.xlsx");
    let mut wb = open(&orig);
    let before: Vec<String> = [1, 4, 5, 6, 7].iter().map(|&c| wb.format_code(0, 1, c).to_string()).collect();
    wb.restructure(xlsx_base_engine::parse::StructEdit { sheet: 0, axis: xlsx_base_engine::parse::Axis::Rows, at: 2, count: 1, insert: true }).unwrap();
    let out = export(Some(&orig), &wb).unwrap();
    assert_reads_back(&wb, &out);
    let back = import(&out).unwrap().load();
    let copied: Vec<String> = [1, 4, 5, 6, 7].iter().map(|&c| back.format_code(0, 2, c).to_string()).collect();
    assert_eq!(copied, before);
    assert!(before.iter().any(|f| f != "General"), "the fixture's row 2 has number formats: {before:?}");
    // The new row's cells point at row 2's styles: B3 at s="1", E3..H3 at s="2".."5".
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    for (cell, s) in [("B3", 1), ("E3", 2), ("F3", 3), ("G3", 4), ("H3", 5)] {
        assert!(sheet.contains(&format!(r#"<c r="{cell}" s="{s}"/>"#)), "{cell}: {sheet}");
    }
    assert_eq!(part(&out, "xl/styles.xml"), part(&orig, "xl/styles.xml"), "no new styles");
}

/// Edit A10 and C2's format in `orig`, export, and check it reads back.
fn edit_and_read_back(orig: &[u8]) -> Vec<u8> {
    let mut wb = open(orig);
    set(&mut wb, "A10", "edited");
    let (r, c) = at("C2");
    wb.set_formats(0, &[(r, c, "0.0%".into())]);
    let out = export(Some(orig), &wb).unwrap();
    assert_reads_back(&wb, &out);
    out
}

#[test]
fn parts_with_a_byte_order_mark_take_edits() {
    // The XML reader reports positions after the mark; edits spliced by position must still land.
    let orig = with_parts(&fixture("excel_style.xlsx"), |name, bytes| {
        if name.ends_with(".xml") { [&[0xEF, 0xBB, 0xBF][..], &bytes].concat() } else { bytes }
    });
    assert_eq!(export(Some(&orig), &open(&orig)).unwrap(), orig);
    edit_and_read_back(&orig);
}

#[test]
fn a_dimension_with_a_closing_tag_is_replaced_whole() {
    let orig = with_parts(&fixture("excel_style.xlsx"), |name, bytes| {
        if name != "xl/worksheets/sheet1.xml" {
            return bytes;
        }
        let xml = String::from_utf8(bytes).unwrap();
        let at = xml.find("<sheetData").unwrap();
        format!(r#"{}<dimension ref="A1:G6"></dimension>{}"#, &xml[..at], &xml[at..]).into_bytes()
    });
    let out = edit_and_read_back(&orig);
    assert!(!part(&out, "xl/worksheets/sheet1.xml").contains("</dimension>"));
}

#[test]
fn a_styles_part_without_cell_formats_is_replaced_when_formatting() {
    let empty = r#"<?xml version="1.0" encoding="UTF-8"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>"#;
    let orig = with_parts(&fixture("excel_style.xlsx"), |name, bytes| if name == "xl/styles.xml" { empty.as_bytes().to_vec() } else { bytes });
    let out = edit_and_read_back(&orig);
    assert!(part(&out, "xl/styles.xml").contains("<cellXfs"));
}

#[test]
fn a_workbook_counting_days_from_1904_keeps_its_dates() {
    let src = with_parts(&fixture("excel_style.xlsx"), |name, bytes| {
        if name != "xl/workbook.xml" {
            return bytes;
        }
        String::from_utf8(bytes).unwrap().replace("<bookViews>", r#"<workbookPr date1904="1"/><bookViews>"#).into_bytes()
    });
    let imp = import(&src).unwrap();
    assert!(imp.date1904);
    let mut wb = imp.load();
    assert!(wb.date1904());
    assert_eq!(export(Some(&src), &wb).unwrap(), src);
    // A date typed into it is stored as the 1904 serial, and reads back as the same date.
    wb.set(1, &[(5, 0, "=DATE(2024,3,15)".to_string())]);
    assert_eq!(wb.value(1, 5, 0), Value::Number(43904.0));
    let back = import(&export(Some(&src), &wb).unwrap()).unwrap().load();
    assert_eq!(back.value(1, 5, 0), Value::Number(43904.0));
    assert!(!xlsx_base_engine::xlsx::date1904_of(&fixture("excel_style.xlsx")));
    wb.set_date1904(false);
}

#[test]
fn a_formula_xlsx_base_cannot_read_shows_the_files_result() {
    // A reference into another workbook, then the union operator.
    let src = with_parts(&fixture("excel_style.xlsx"), |name, bytes| {
        if name != "xl/worksheets/sheet1.xml" {
            return bytes;
        }
        let xml = String::from_utf8(bytes).unwrap();
        let from = r#"<c r="D4"><f t="shared" si="0"/><v>35</v></c>"#;
        assert!(xml.contains(from));
        xml.replace(from, r#"<c r="D4"><f>'[Other.xlsx]Data'!A1+SUM((B2,B3))</f><v>36</v></c>"#).into_bytes()
    });
    let wb = import(&src).unwrap().load();
    assert_eq!(wb.value(0, 3, 3), Value::Number(36.0));
    assert_eq!(wb.note(0, 3, 3).unwrap(), "xlsx-base can't read this formula yet, so this shows the result saved in the file");
    assert_eq!(export(Some(&src), &wb).unwrap(), src);
}
