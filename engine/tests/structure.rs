//! Inserting and deleting rows and columns: cells move, formulas follow, and
//! references to deleted cells become #REF!, as in Excel.

use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::parse::{adjust_area_list, adjust_refs, Axis, StructEdit};
use xlsx_base_engine::value::{ErrorKind, Value};
use xlsx_base_engine::workbook::Workbook;

fn rows(at: u32, count: u32, insert: bool) -> StructEdit {
    StructEdit { sheet: 0, axis: Axis::Rows, at, count, insert }
}

fn cols(at: u32, count: u32, insert: bool) -> StructEdit {
    StructEdit { sheet: 0, axis: Axis::Cols, at, count, insert }
}

/// Adjust a formula on sheet 0 of a book with sheets "Sheet1" (0) and "Data" (1).
fn adj(f: &str, e: StructEdit) -> String {
    adjust_refs(f, 0, &|n: &str| match n.to_ascii_lowercase().as_str() {
        "sheet1" => Some(0),
        "data" | "q1 sales" => Some(1),
        _ => None,
    }, &e)
}

fn set(wb: &mut Workbook, cells: &[(&str, &str)]) {
    let entries: Vec<(u32, u32, String)> = cells
        .iter()
        .map(|(a, v)| {
            let r = xlsx_base_engine::parse::parse_ref(a).unwrap();
            (r.row, r.col, v.to_string())
        })
        .collect();
    wb.set(0, &entries);
}

fn at(wb: &Workbook, a: &str) -> (String, Value) {
    let r = xlsx_base_engine::parse::parse_ref(a).unwrap();
    (wb.input(0, r.row, r.col), wb.value(0, r.row, r.col))
}

#[test]
fn inserting_rows_moves_references_at_or_below() {
    // Row 3 is index 2: A3 and below move down two.
    let e = rows(2, 2, true);
    assert_eq!(adj("=A1+A2+A3+A10", e), "=A1+A2+A5+A12");
    assert_eq!(adj("=$A$3+A$3+$A3", e), "=$A$5+A$5+$A5", "anchors don't stop structural moves");
    assert_eq!(adj("=sum(a1:a5)", e), "=sum(a1:A7)", "untouched text stays as written");
    assert_eq!(adj("=SUM(A3:A5)", e), "=SUM(A5:A7)", "inserting at a range's first row moves it");
    assert_eq!(adj("=SUM(A1:A2)", e), "=SUM(A1:A2)", "inserting just past a range leaves it");
    assert_eq!(adj("=SUM(B5:A1)", e), "=SUM(B7:A1)", "corners keep their order");
    assert_eq!(adj("=\"A3\"&A3", e), "=\"A3\"&A5", "text is never touched");
    assert_eq!(adj("=SUM(A1:A1048576)", e), "=SUM(A1:A1048576)", "a whole column stays whole");
}

#[test]
fn deleting_rows_shrinks_ranges_and_breaks_references_into_them() {
    // Delete rows 3 and 4 (indexes 2, 3).
    let e = rows(2, 2, false);
    assert_eq!(adj("=A1+A5", e), "=A1+A3");
    assert_eq!(adj("=A3", e), "=#REF!");
    assert_eq!(adj("=A2+A4*2", e), "=A2+#REF!*2");
    assert_eq!(adj("=SUM(A1:A10)", e), "=SUM(A1:A8)");
    assert_eq!(adj("=SUM(A3:A10)", e), "=SUM(A3:A8)", "a range losing its top starts at the gap");
    assert_eq!(adj("=SUM(A1:A3)", e), "=SUM(A1:A2)", "a range losing its bottom ends above the gap");
    assert_eq!(adj("=SUM(A3:B4)", e), "=SUM(#REF!)", "a range entirely deleted");
}

#[test]
fn columns_work_the_same_way() {
    assert_eq!(adj("=B1+A1+C2", cols(1, 1, true)), "=C1+A1+D2");
    assert_eq!(adj("=SUM(A1:D1)", cols(1, 2, false)), "=SUM(A1:B1)");
    assert_eq!(adj("=B1", cols(1, 1, false)), "=#REF!");
}

#[test]
fn only_references_to_the_edited_sheet_move() {
    let e = StructEdit { sheet: 1, axis: Axis::Rows, at: 0, count: 1, insert: true };
    assert_eq!(adj("=A1+Data!A1+'Q1 Sales'!B2:C3", e), "=A1+Data!A2+'Q1 Sales'!B3:C4");
    let gone = StructEdit { insert: false, ..e };
    assert_eq!(adj("=Data!A1+1", gone), "=#REF!+1", "the sheet prefix goes with the reference");
    assert_eq!(adj("=Nowhere!A1", e), "=Nowhere!A1");
}

#[test]
fn area_lists_follow_too() {
    let e = rows(2, 2, false);
    assert_eq!(adjust_area_list("A1 A5:B9 C3", &e).as_deref(), Some("A1 A3:B7"));
    assert_eq!(adjust_area_list("A3:B4", &e), None);
    assert_eq!(adjust_area_list("B2:C6", &rows(0, 1, true)).as_deref(), Some("B3:C7"));
}

#[test]
fn workbook_moves_cells_formats_and_formulas() {
    let mut wb = Workbook::new();
    set(&mut wb, &[("A1", "1"), ("A2", "2"), ("A3", "3"), ("B1", "=SUM(A1:A3)"), ("B2", "=A3*10")]);
    wb.set_formats(0, &[(2, 0, "0.00".into())]);
    wb.insert_rows(0, 1, 1).unwrap();
    assert_eq!(at(&wb, "A2"), (String::new(), Value::Empty));
    assert_eq!(at(&wb, "A4"), ("3".into(), Value::Number(3.0)));
    assert_eq!(wb.format_code(0, 3, 0), "0.00", "the format moved with its cell");
    assert_eq!(wb.format_code(0, 2, 0), "General");
    assert_eq!(at(&wb, "B1"), ("=SUM(A1:A4)".into(), Value::Number(6.0)));
    assert_eq!(at(&wb, "B3"), ("=A4*10".into(), Value::Number(30.0)));

    // Typing into the new row feeds the widened range.
    set(&mut wb, &[("A2", "100")]);
    assert_eq!(at(&wb, "B1").1, Value::Number(106.0));

    let changes = wb.delete_rows(0, 3, 1).unwrap(); // the row holding 3
    assert_eq!(at(&wb, "B1"), ("=SUM(A1:A3)".into(), Value::Number(103.0)));
    assert_eq!(at(&wb, "B3"), ("=#REF!*10".into(), Value::Error(ErrorKind::Ref)));
    assert!(changes.iter().any(|(k, v)| *k == (0, 3, 0) && *v == Value::Empty), "the vacated cell is reported");
    assert_eq!(wb.structure_log().len(), 2);
}

#[test]
fn formulas_on_other_sheets_follow() {
    let mut wb = Workbook::with_sheets(&["Sheet1".into(), "Data".into()]);
    wb.set(1, &[(0, 0, "5".into()), (1, 0, "7".into())]);
    wb.set(0, &[(0, 0, "=Data!A2".into()), (0, 1, "=A1".into())]);
    wb.insert_cols(1, 0, 3).unwrap();
    assert_eq!(wb.input(0, 0, 0), "=Data!D2");
    assert_eq!(wb.input(0, 0, 1), "=A1", "Sheet1's own references don't move");
    assert_eq!(wb.value(0, 0, 0), Value::Number(7.0));
    wb.delete_rows(1, 1, 1).unwrap();
    assert_eq!(wb.input(0, 0, 0), "=#REF!");
    assert_eq!(wb.value(0, 0, 1), Value::Error(ErrorKind::Ref));
}

#[test]
fn inserting_refuses_to_push_content_off_the_sheet() {
    let mut wb = Workbook::new();
    wb.set(0, &[(1_048_575, 0, "edge".into())]);
    assert!(wb.insert_rows(0, 0, 1).is_err());
    assert_eq!(wb.input(0, 1_048_575, 0), "edge");
    assert!(wb.delete_rows(0, 1_048_576, 1).is_err(), "outside the sheet");
    assert!(wb.insert_cols(0, 0, 1).is_ok(), "columns have room");
}

#[test]
fn column_widths_move_with_columns() {
    let mut wb = Workbook::new();
    wb.set_col_widths(0, &[(0, Some(20.0)), (2, Some(12.0))]);
    wb.insert_cols(0, 1, 2).unwrap();
    // Inserted columns take the width of the column to their left, as in Excel.
    assert_eq!(wb.col_width_runs(0), vec![(0, 2, 20.0), (4, 4, 12.0)]);
    wb.delete_cols(0, 0, 4).unwrap();
    assert_eq!(wb.col_width_runs(0), vec![(0, 0, 12.0)]);
    wb.insert_rows(0, 0, 3).unwrap();
    assert_eq!(wb.col_width_runs(0), vec![(0, 0, 12.0)], "rows don't touch widths");
    assert_eq!(wb.default_col_width(0), Workbook::DEFAULT_COL_WIDTH);
}

#[test]
fn widths_and_pixels_convert_as_excel_does() {
    use xlsx_base_engine::xlsx::{px_for_width, width_for_px};
    assert_eq!(px_for_width(Workbook::DEFAULT_COL_WIDTH), 64.0, "Excel's 8.43 characters");
    assert_eq!(width_for_px(64.0), Workbook::DEFAULT_COL_WIDTH);
    for px in [5.0, 20.0, 64.0, 100.0, 333.0] {
        assert_eq!(px_for_width(width_for_px(px)), px, "{px} px round-trips");
    }
}

#[test]
fn row_heights_and_hidden_lines_move_with_their_rows_and_columns() {
    let mut wb = Workbook::new();
    wb.set_sizes(0, Axis::Rows, &[(0, Some(30.0)), (4, Some(12.0))]);
    wb.set_hidden(0, Axis::Rows, &[(2, true)]);
    wb.set_hidden(0, Axis::Cols, &[(1, true)]);
    wb.insert_rows(0, 1, 2).unwrap();
    // Inserted rows take the height of the row above, and aren't hidden.
    assert_eq!(wb.size_runs(0, Axis::Rows), vec![(0, 2, 30.0), (6, 6, 12.0)]);
    assert_eq!(wb.hidden_lines(0, Axis::Rows), vec![4]);
    wb.delete_rows(0, 4, 1).unwrap();
    assert!(wb.hidden_lines(0, Axis::Rows).is_empty(), "the hidden row was deleted");
    wb.insert_cols(0, 0, 1).unwrap();
    assert_eq!(wb.hidden_lines(0, Axis::Cols), vec![2]);
    assert_eq!(wb.default_size(0, Axis::Rows), Workbook::DEFAULT_ROW_HEIGHT);
}

// ---- Formatting of inserted lines ---------------------------------------------

fn style(json: &str) -> xlsx_base_engine::style::Style {
    xlsx_base_engine::style::Style::from_json(json).unwrap()
}

/// Excel's Insert formats new rows like the row above ("Format Same As
/// Above"), cell by cell: number formats, fonts, fills, borders, alignment.
#[test]
fn inserted_rows_take_the_formatting_of_the_row_above() {
    let mut wb = Workbook::new();
    set(&mut wb, &[("A2", "Fuel"), ("B2", "180"), ("A3", "Campsite"), ("B3", "96")]);
    wb.set_formats(0, &[(1, 1, "$#,##0.00".into()), (2, 1, "0%".into())]);
    wb.set_styles(0, &[(1, 0, style(r#"{"b":1}"#)), (1, 1, style(r##"{"fill":"#FFC000"}"##))]);
    wb.restructure(rows(2, 2, true)).unwrap();
    for r in [2, 3] {
        assert_eq!(wb.format_code(0, r, 1), "$#,##0.00", "row {}", r + 1);
        assert_eq!(wb.style(0, r, 0).to_json(), r#"{"b":1}"#);
        assert_eq!(wb.style(0, r, 1).to_json(), r##"{"fill":"#FFC000"}"##);
        // Only formatting: the new cells are empty.
        assert_eq!(at(&wb, &format!("A{}", r + 1)).0, "");
    }
    // The row that moved down keeps its own.
    assert_eq!(wb.format_code(0, 4, 1), "0%");
    assert_eq!(wb.input(0, 4, 0), "Campsite");
    // A value typed into the new row shows in the copied format.
    set(&mut wb, &[("B3", "30")]);
    assert_eq!(wb.display(0, 2, 1).text, "$30.00");
}

#[test]
fn inserting_at_the_top_or_left_edge_copies_the_line_after() {
    let mut wb = Workbook::new();
    wb.set_formats(0, &[(0, 0, "0.00".into())]);
    wb.restructure(rows(0, 1, true)).unwrap();
    assert_eq!(wb.format_code(0, 0, 0), "0.00", "from the row below, now row 2");
    assert_eq!(wb.format_code(0, 1, 0), "0.00");
    let mut wb = Workbook::new();
    wb.set_styles(0, &[(4, 0, style(r#"{"i":1}"#))]);
    wb.restructure(cols(0, 2, true)).unwrap();
    assert_eq!(wb.style(0, 4, 0).to_json(), r#"{"i":1}"#, "from the column to the right");
    assert_eq!(wb.style(0, 4, 1).to_json(), r#"{"i":1}"#);
    assert_eq!(wb.style(0, 4, 2).to_json(), r#"{"i":1}"#, "which moved to C");
}

#[test]
fn inserted_columns_take_the_formatting_of_the_column_to_the_left() {
    let mut wb = Workbook::new();
    wb.set_formats(0, &[(3, 1, "0%".into())]);
    wb.set_styles(0, &[(0, 1, style(r#"{"u":1}"#))]);
    wb.restructure(cols(2, 1, true)).unwrap();
    assert_eq!(wb.format_code(0, 3, 2), "0%");
    assert_eq!(wb.style(0, 0, 2).to_json(), r#"{"u":1}"#);
    // Deletes copy nothing.
    let mut wb = Workbook::new();
    wb.set_formats(0, &[(0, 0, "0%".into())]);
    wb.restructure(rows(1, 1, false)).unwrap();
    assert_eq!(wb.format_code(0, 1, 0), "General");
}
