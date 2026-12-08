//! AutoFilter (`filter.rs`): which rows a filter hides, SUBTOTAL leaving
//! them out, moving with inserts and deletes, operations, and the file.

use xlsx_base_engine::filter::{AutoFilter, FilterColumn};
use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::ops::{rebase, Op};
use xlsx_base_engine::parse::{Axis, StructEdit};
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;
use xlsx_base_engine::zip::Zip;

/// Region, Fruit, Sales in A1:C6, headings in row 1.
fn book() -> Workbook {
    let mut wb = Workbook::new();
    let rows = [["Region", "Fruit", "Sales"], ["East", "Apples", "10"], ["West", "Pears", "20"], ["East", "Pears", "30"], ["North", "", "40"], ["west", "Apples", "50"]];
    let cells: Vec<(u32, u32, String)> = rows.iter().enumerate().flat_map(|(r, row)| row.iter().enumerate().map(move |(c, v)| (r as u32, c as u32, v.to_string()))).collect();
    wb.set(0, &cells);
    wb.set(0, &[(7, 2, "=SUBTOTAL(9,C2:C6)".into()), (8, 2, "=SUBTOTAL(109,C2:C6)".into())]);
    wb
}

fn values(v: &[&str]) -> Option<Vec<String>> {
    Some(v.iter().map(|s| s.to_string()).collect())
}

fn filter(wb: &mut Workbook, columns: Vec<FilterColumn>) -> AutoFilter {
    let area = (0, 0, 5, 2);
    let rows = wb.rows_filtered(0, area, &columns);
    let f = AutoFilter { area, columns, rows };
    wb.set_auto_filter(0, Some(f.clone()));
    f
}

#[test]
fn a_filter_hides_rows_whose_value_isnt_kept() {
    let mut wb = book();
    // The dropdown lists each value once (ignoring case), in sort order, and says there are blanks.
    wb.set_auto_filter(0, Some(AutoFilter { area: (0, 0, 5, 2), columns: vec![], rows: vec![] }));
    assert_eq!(wb.filter_values(0, 0), Some((vec!["East".into(), "North".into(), "West".into()], false)));
    assert_eq!(wb.filter_values(0, 1), Some((vec!["Apples".into(), "Pears".into()], true)));

    // Keep East and West (any case): North's row goes.
    let f = filter(&mut wb, vec![FilterColumn { col: 0, values: values(&["East", "West"]), blanks: false, xml: None }]);
    assert_eq!(f.rows, vec![4]);
    assert!(wb.is_hidden(0, Axis::Rows, 4));
    // SUBTOTAL leaves filtered rows out whichever way it's asked.
    assert_eq!(wb.value(0, 7, 2).display(), "110");
    assert_eq!(wb.value(0, 8, 2).display(), "110");

    // Two columns: both must keep the row. Blanks count only when kept.
    let f = filter(&mut wb, vec![
        FilterColumn { col: 0, values: values(&["East", "North"]), blanks: false, xml: None },
        FilterColumn { col: 1, values: values(&["Pears"]), blanks: true, xml: None },
    ]);
    assert_eq!(f.rows, vec![1, 2, 5]);
    assert!(!wb.is_hidden(0, Axis::Rows, 4), "the new filter shows what the old one hid");
    assert_eq!(wb.value(0, 7, 2).display(), "70");

    // Removing the filter shows every row again.
    wb.set_auto_filter(0, None);
    assert!((1..=5).all(|r| !wb.is_hidden(0, Axis::Rows, r)));
    assert_eq!(wb.value(0, 7, 2).display(), "150");
}

#[test]
fn rows_hidden_by_hand_still_count_for_subtotal_9_but_not_109() {
    let mut wb = book();
    wb.apply(&Op::SetHidden { sheet: 0, axis: Axis::Rows, lines: vec![(2, true)] }).unwrap();
    assert_eq!(wb.value(0, 7, 2).display(), "150");
    assert_eq!(wb.value(0, 8, 2).display(), "130");
}

#[test]
fn a_filter_moves_with_inserts_and_deletes() {
    let mut wb = book();
    filter(&mut wb, vec![FilterColumn { col: 2, values: values(&["10", "20"]), blanks: false, xml: None }]);
    wb.restructure(StructEdit { sheet: 0, axis: Axis::Rows, at: 2, count: 1, insert: true }).unwrap();
    let f = wb.auto_filter(0).unwrap();
    assert_eq!(f.area, (0, 0, 6, 2));
    assert_eq!(f.rows, vec![4, 5, 6]);
    // Deleting a column before the filtered one renumbers it.
    wb.restructure(StructEdit { sheet: 0, axis: Axis::Cols, at: 0, count: 1, insert: false }).unwrap();
    let f = wb.auto_filter(0).unwrap();
    assert_eq!((f.area, f.columns[0].col), ((0, 0, 6, 1), 1));
    // Deleting the filtered column takes its filter.
    wb.restructure(StructEdit { sheet: 0, axis: Axis::Cols, at: 1, count: 1, insert: false }).unwrap();
    assert!(wb.auto_filter(0).unwrap().columns.is_empty());
}

#[test]
fn set_filter_operations_round_trip_and_follow_inserts() {
    let f = AutoFilter { area: (0, 0, 5, 2), columns: vec![FilterColumn { col: 1, values: values(&["Pears", "a \"quoted\" one"]), blanks: true, xml: None }], rows: vec![1, 5] };
    let op = Op::SetFilter { sheet: 0, filter: Some(f.clone()) };
    let back = Op::from_json(&op.to_json()).unwrap();
    assert_eq!(back, op);
    let none = Op::SetFilter { sheet: 0, filter: None };
    assert_eq!(Op::from_json(&none.to_json()).unwrap(), none);
    // Someone else's row inserted above moves the filter and its rows.
    let ins = Op::Restructure(StructEdit { sheet: 0, axis: Axis::Rows, at: 0, count: 2, insert: true });
    let (moved, _) = rebase(&[op], &[ins], &|_| None).unwrap();
    assert_eq!(moved, vec![Op::SetFilter { sheet: 0, filter: Some(AutoFilter { area: (2, 0, 7, 2), rows: vec![3, 7], ..f }) }]);
}

#[test]
fn a_filter_is_written_to_the_file_and_read_back() {
    let mut wb = book();
    let custom = r#"<filterColumn colId="2"><customFilters><customFilter operator="greaterThan" val="15"/></customFilters></filterColumn>"#;
    let rows = vec![1];
    wb.set_auto_filter(0, Some(AutoFilter {
        area: (0, 0, 5, 2),
        columns: vec![
            FilterColumn { col: 0, values: values(&["East", "West", "North"]), blanks: false, xml: None },
            FilterColumn { col: 2, values: None, blanks: false, xml: Some(custom.into()) },
        ],
        rows,
    }));
    let out = export(None, &wb).unwrap();
    let sheet = String::from_utf8(Zip::open(&out).unwrap().read("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(
        sheet.contains(r#"<autoFilter ref="A1:C6"><filterColumn colId="0"><filters><filter val="East"/><filter val="West"/><filter val="North"/></filters></filterColumn><filterColumn colId="2"><customFilters>"#),
        "{sheet}"
    );
    assert!(sheet.contains(r#"<row r="2" hidden="1""#) || sheet.contains(r#"r="2" hidden="1""#), "{sheet}");
    let back = import(&out).unwrap().load();
    assert_eq!(back.auto_filter(0), wb.auto_filter(0));
    // Unedited, the file comes back as it was.
    assert_eq!(export(Some(&out), &back).unwrap(), out);
    // Removed, the element goes.
    let mut gone = import(&out).unwrap().load();
    gone.set_auto_filter(0, None);
    let sheet = String::from_utf8(Zip::open(&export(Some(&out), &gone).unwrap()).unwrap().read("xl/worksheets/sheet1.xml").unwrap()).unwrap();
    assert!(!sheet.contains("autoFilter"), "{sheet}");
}
