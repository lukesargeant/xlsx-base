//! Merged cells and frozen panes: read from files, kept per sheet, moved by
//! row and column inserts and deletes, and written back only when they change.

use std::collections::BTreeMap;

use xlsx_base_engine::parse::{Axis, StructEdit};
use xlsx_base_engine::workbook::{normalize_merges, Workbook};
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;
use xlsx_base_engine::zip::{Zip, ZipWriter};

/// A copy of a package with one part replaced.
fn with_part(bytes: &[u8], name: &str, body: &str) -> Vec<u8> {
    let z = Zip::open(bytes).unwrap();
    let mut w = ZipWriter::new();
    for n in &z.order {
        if n == name {
            w.add(n, body.as_bytes());
        } else {
            w.copy(&z, n).unwrap();
        }
    }
    w.finish()
}

fn notes_sheet(views: &str) -> String {
    format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">{views}<sheetFormatPr defaultRowHeight="15"/><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData></worksheet>"#
    )
}

fn fixture(name: &str) -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/{name}", env!("CARGO_MANIFEST_DIR"))).expect("fixture")
}

fn open(bytes: &[u8]) -> Workbook {
    import(bytes).unwrap().load()
}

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

/// Save to the directory in XLSX_BASE_EXPORT_DIR, if set, for checks in Excel.
fn keep(name: &str, bytes: &[u8]) {
    if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
        std::fs::create_dir_all(&dir).unwrap();
        std::fs::write(format!("{dir}/views_{name}.xlsx"), bytes).unwrap();
    }
}

// ---- Import --------------------------------------------------------------

#[test]
fn import_reads_merges_and_frozen_panes() {
    let imp = import(&fixture("views.xlsx")).unwrap();
    assert_eq!(imp.sheets[0].merges, vec![(0, 0, 0, 3), (2, 1, 3, 2), (5, 0, 5, 3)]);
    assert_eq!(imp.sheets[0].frozen, Some((2, 1)));
    assert_eq!(imp.sheets[1].merges, vec![]);
    assert_eq!(imp.sheets[1].frozen, Some((1, 0)));
    let wb = imp.load();
    assert_eq!(wb.merges(0), &[(0, 0, 0, 3), (2, 1, 3, 2), (5, 0, 5, 3)]);
    assert_eq!(wb.frozen(0), (2, 1));
    assert_eq!(wb.frozen(1), (1, 0));
    assert_eq!(wb.merge_at(0, 3, 2), Some((2, 1, 3, 2)));
    assert_eq!(wb.merge_at(0, 4, 2), None);
    // A value in a covered cell is kept, as Excel keeps it (it just isn't shown).
    assert_eq!(wb.input(0, 3, 2), "covered");
}

#[test]
fn only_frozen_panes_count_and_only_in_the_first_view() {
    let frozen = |views: &str| {
        let file = with_part(&fixture("views.xlsx"), "xl/worksheets/sheet2.xml", &notes_sheet(&format!("<sheetViews>{views}</sheetViews>")));
        import(&file).unwrap().sheets[1].frozen
    };
    // A split pane measures in twips and isn't frozen.
    assert_eq!(frozen(r#"<sheetView workbookViewId="0"><pane xSplit="2400" ySplit="1600" state="split"/></sheetView>"#), None);
    assert_eq!(frozen(r#"<sheetView workbookViewId="0"><pane xSplit="3" topLeftCell="D1" state="frozenSplit"/></sheetView>"#), Some((0, 3)));
    assert_eq!(frozen(r#"<sheetView workbookViewId="0"/><sheetView workbookViewId="1"><pane ySplit="1" state="frozen"/></sheetView>"#), None);
}

#[test]
fn merges_are_normalized_as_excel_would_accept_them() {
    // Corners in order, single cells dropped, the first of two overlapping merges kept.
    assert_eq!(normalize_merges(&[(3, 3, 1, 1), (5, 5, 5, 5), (2, 2, 6, 2), (8, 0, 9, 0)]), vec![(1, 1, 3, 3), (8, 0, 9, 0)]);
}

// ---- The workbook ----------------------------------------------------------

#[test]
fn merging_replaces_overlapped_merges_and_unmerging_removes_them() {
    let mut wb = Workbook::new();
    wb.merge(0, (0, 0, 1, 1)).unwrap();
    wb.merge(0, (5, 0, 5, 3)).unwrap();
    assert!(wb.merge(0, (2, 2, 2, 2)).is_err(), "one cell isn't a merge");
    // Merging an area that takes in A1:B2 replaces it.
    wb.merge(0, (0, 0, 2, 2)).unwrap();
    assert_eq!(wb.merges(0), &[(0, 0, 2, 2), (5, 0, 5, 3)]);
    assert_eq!(wb.unmerge(0, (5, 2, 5, 2)), 1);
    assert_eq!(wb.merges(0), &[(0, 0, 2, 2)]);
    assert_eq!(wb.unmerge(0, (9, 9, 9, 9)), 0);
}

#[test]
fn merges_move_grow_and_shrink_with_inserts_and_deletes() {
    let mut wb = Workbook::new();
    wb.set_merges(0, &[(1, 1, 2, 2), (5, 0, 5, 3), (8, 0, 9, 0)]);
    wb.insert_rows(0, 2, 1).unwrap(); // inside B2:C3: it grows
    assert_eq!(wb.merges(0), &[(1, 1, 3, 2), (6, 0, 6, 3), (9, 0, 10, 0)]);
    wb.delete_rows(0, 9, 1).unwrap(); // A10:A11 shrinks to one cell: no merge
    assert_eq!(wb.merges(0), &[(1, 1, 3, 2), (6, 0, 6, 3)]);
    wb.insert_cols(0, 0, 2).unwrap();
    assert_eq!(wb.merges(0), &[(1, 3, 3, 4), (6, 2, 6, 5)]);
    wb.delete_cols(0, 3, 2).unwrap(); // the whole of D2:E4
    assert_eq!(wb.merges(0), &[(6, 2, 6, 3)]);
    // Other sheets' merges stay where they are.
    let id = wb.add_sheet("Two").unwrap();
    wb.set_merges(id, &[(0, 0, 0, 1)]);
    wb.insert_rows(0, 0, 3).unwrap();
    assert_eq!(wb.merges(id), &[(0, 0, 0, 1)]);
    wb.delete_sheet(id).unwrap();
    assert_eq!(wb.merges(id), &[]);
}

#[test]
fn the_freeze_line_stays_with_its_cells() {
    let mut wb = Workbook::new();
    wb.set_frozen(0, 2, 1);
    wb.insert_rows(0, 2, 3).unwrap(); // at the line: below it
    assert_eq!(wb.frozen(0), (2, 1));
    wb.insert_rows(0, 0, 1).unwrap(); // above it: frozen too
    assert_eq!(wb.frozen(0), (3, 1));
    wb.delete_rows(0, 1, 5).unwrap(); // two frozen rows and three below
    assert_eq!(wb.frozen(0), (1, 1));
    wb.delete_cols(0, 0, 1).unwrap(); // the frozen column
    assert_eq!(wb.frozen(0), (1, 0));
    wb.delete_rows(0, 0, 1).unwrap();
    assert_eq!(wb.frozen(0), (0, 0));
}

// ---- Export ------------------------------------------------------------------

#[test]
fn an_unedited_file_with_merges_and_panes_exports_unchanged() {
    let orig = fixture("views.xlsx");
    let wb = open(&orig);
    assert_eq!(export(Some(&orig), &wb).unwrap(), orig);
}

#[test]
fn editing_a_cell_leaves_merges_and_pane_untouched() {
    let orig = fixture("views.xlsx");
    let mut wb = open(&orig);
    wb.set(0, &[(4, 1, "6".into())]);
    let out = export(Some(&orig), &wb).unwrap();
    let before = part(&orig, "xl/worksheets/sheet1.xml");
    let after = part(&out, "xl/worksheets/sheet1.xml");
    let views = |s: &str| s[s.find("<sheetViews>").unwrap()..s.find("</sheetViews>").unwrap()].to_string();
    let merges = |s: &str| s[s.find("<mergeCells").unwrap()..s.find("</mergeCells>").unwrap()].to_string();
    assert_eq!(views(&before), views(&after));
    assert_eq!(merges(&before), merges(&after));
}

#[test]
fn a_new_merge_rewrites_only_the_merge_list() {
    let orig = fixture("views.xlsx");
    let mut wb = open(&orig);
    wb.merge(0, (4, 1, 4, 2)).unwrap(); // B5:C5
    let out = export(Some(&orig), &wb).unwrap();
    keep("merge_added", &out);
    assert_eq!(changed_parts(&orig, &out), vec!["xl/worksheets/sheet1.xml"]);
    let before = part(&orig, "xl/worksheets/sheet1.xml");
    let after = part(&out, "xl/worksheets/sheet1.xml");
    let want = r#"<mergeCells count="4"><mergeCell ref="A1:D1"/><mergeCell ref="B3:C4"/><mergeCell ref="B5:C5"/><mergeCell ref="A6:D6"/></mergeCells>"#;
    assert!(after.contains(want), "{after}");
    let old = &before[before.find("<mergeCells").unwrap()..before.find("</mergeCells>").unwrap() + "</mergeCells>".len()];
    assert_eq!(after.replace(want, ""), before.replace(old, ""), "nothing else in the sheet changes");
    assert_eq!(open(&out).merges(0), wb.merges(0));
}

#[test]
fn unmerging_everything_removes_the_element_and_merging_adds_it_in_schema_order() {
    let orig = fixture("views.xlsx");
    let mut wb = open(&orig);
    wb.set_merges(0, &[]);
    wb.merge(1, (1, 0, 2, 0)).unwrap(); // A2:A3 on Notes, which had none
    let out = export(Some(&orig), &wb).unwrap();
    keep("merges_swapped", &out);
    let report = part(&out, "xl/worksheets/sheet1.xml");
    assert!(!report.contains("mergeCell"), "{report}");
    let notes = part(&out, "xl/worksheets/sheet2.xml");
    assert!(notes.contains(r#"</sheetData><mergeCells count="1"><mergeCell ref="A2:A3"/></mergeCells><pageMargins"#), "{notes}");
    let back = open(&out);
    assert_eq!(back.merges(0), &[]);
    assert_eq!(back.merges(1), &[(1, 0, 2, 0)]);
}

#[test]
fn changing_the_freeze_rewrites_the_pane_and_keeps_one_selection() {
    let orig = fixture("views.xlsx");
    let mut wb = open(&orig);
    wb.set_frozen(0, 1, 0); // top row only
    let out = export(Some(&orig), &wb).unwrap();
    keep("freeze_changed", &out);
    assert_eq!(changed_parts(&orig, &out), vec!["xl/worksheets/sheet1.xml"]);
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(
        sheet.contains(
            r#"<sheetView tabSelected="1" workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="C5" sqref="C5"/></sheetView>"#
        ),
        "{sheet}"
    );
    assert_eq!(open(&out).frozen(0), (1, 0));
}

#[test]
fn unfreezing_removes_the_pane_and_freezing_adds_one() {
    let orig = fixture("views.xlsx");
    let mut wb = open(&orig);
    wb.set_frozen(0, 0, 0);
    wb.set_frozen(1, 0, 2);
    let out = export(Some(&orig), &wb).unwrap();
    keep("freeze_swapped", &out);
    let report = part(&out, "xl/worksheets/sheet1.xml");
    assert!(report.contains(r#"<sheetView tabSelected="1" workbookViewId="0"><selection activeCell="C5" sqref="C5"/></sheetView>"#), "{report}");
    let notes = part(&out, "xl/worksheets/sheet2.xml");
    assert!(
        notes.contains(r#"<pane xSplit="2" topLeftCell="C1" activePane="topRight" state="frozen"/><selection pane="topRight" activeCell="A2" sqref="A2"/>"#),
        "{notes}"
    );
    let back = open(&out);
    assert_eq!((back.frozen(0), back.frozen(1)), ((0, 0), (0, 2)));
}

#[test]
fn a_new_workbook_writes_its_merges_and_pane() {
    let mut wb = Workbook::new();
    wb.set(0, &[(0, 0, "Title".into())]);
    wb.merge(0, (0, 0, 0, 4)).unwrap();
    wb.set_frozen(0, 1, 0);
    let id = wb.add_sheet("Plain").unwrap();
    wb.set_frozen(id, 0, 1);
    let out = export(None, &wb).unwrap();
    keep("new_workbook", &out);
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView>"#), "{sheet}");
    assert!(sheet.contains(r#"<mergeCells count="1"><mergeCell ref="A1:E1"/></mergeCells><pageMargins"#), "{sheet}");
    let back = open(&out);
    assert_eq!(back.merges(0), &[(0, 0, 0, 4)]);
    assert_eq!((back.frozen(0), back.frozen(1)), ((1, 0), (0, 1)));
}

#[test]
fn a_sheet_with_no_views_gets_one_for_its_pane() {
    let orig = with_part(&fixture("views.xlsx"), "xl/worksheets/sheet2.xml", &notes_sheet(""));
    let mut wb = open(&orig);
    assert_eq!(wb.frozen(1), (0, 0));
    wb.set_frozen(1, 3, 0);
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet2.xml");
    assert!(
        sheet.contains(r#"<sheetViews><sheetView workbookViewId="0"><pane ySplit="3" topLeftCell="A4" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><sheetFormatPr"#),
        "{sheet}"
    );
    assert_eq!(open(&out).frozen(1), (3, 0));
}

#[test]
fn inserts_and_deletes_move_merges_and_the_freeze_line_in_the_file() {
    let orig = fixture("views.xlsx");
    let mut wb = open(&orig);
    wb.insert_rows(0, 0, 1).unwrap(); // above the frozen rows and every merge
    wb.restructure(StructEdit { sheet: 0, axis: Axis::Cols, at: 2, count: 1, insert: false }).unwrap(); // column C
    let out = export(Some(&orig), &wb).unwrap();
    keep("restructured", &out);
    let sheet = part(&out, "xl/worksheets/sheet1.xml");
    assert!(sheet.contains(r#"<mergeCells count="3"><mergeCell ref="A2:C2"/><mergeCell ref="B4:B5"/><mergeCell ref="A7:C7"/></mergeCells>"#), "{sheet}");
    assert!(sheet.contains(r#"<pane xSplit="1" ySplit="3" topLeftCell="B4" activePane="bottomRight" state="frozen"/>"#), "{sheet}");
    let back = open(&out);
    assert_eq!(back.merges(0), wb.merges(0));
    assert_eq!(back.frozen(0), (3, 1));
}

#[test]
fn the_status_bar_sums_a_selection_in_its_first_numbers_format() {
    let mut wb = Workbook::new();
    wb.set_typed(0, &[(0, 0, "Fuel".into()), (1, 0, "$180.00".into()), (2, 0, "96".into()), (3, 0, "=A2/4".into())], true);
    // Text counts, numbers sum; the format is the first number's (currency).
    assert_eq!(wb.selection_stats(0, 0, 0, 3, 0), r#"{"count":4,"numbers":3,"sum":"$321.00","average":"$107.00","min":"$45.00","max":"$180.00"}"#);
    // Empty cells don't count; a whole column reads the same.
    assert_eq!(wb.selection_stats(0, 0, 0, 1_048_575, 0), wb.selection_stats(0, 0, 0, 3, 0));
    assert_eq!(wb.selection_stats(0, 5, 5, 9, 9), r#"{"count":0,"numbers":0}"#);
    // An error in the selection hides the sums, as in Excel.
    wb.set_typed(0, &[(4, 0, "=1/0".into())], true);
    assert_eq!(wb.selection_stats(0, 0, 0, 4, 0), r#"{"count":5,"numbers":3}"#);
}

#[test]
fn sort_order_follows_excel() {
    let mut wb = Workbook::new();
    let col: Vec<(u32, u32, String)> = ["pear", "10", "", "Apple", "TRUE", "=1/0", "2", "apple", "FALSE"]
        .iter()
        .enumerate()
        .map(|(i, v)| (i as u32, 0, v.to_string()))
        .collect();
    wb.set_typed(0, &col, true);
    // Numbers, text ignoring case (stable: Apple before apple), FALSE, TRUE, errors, then blanks.
    assert_eq!(wb.sort_order(0, 0, 8, 0, false), vec![6, 1, 3, 7, 0, 8, 4, 5, 2]);
    // Descending reverses all but the blanks, which stay last.
    assert_eq!(wb.sort_order(0, 0, 8, 0, true), vec![5, 4, 8, 0, 3, 7, 1, 6, 2]);
}
