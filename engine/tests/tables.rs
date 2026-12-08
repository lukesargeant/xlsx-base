//! Tables and notes beside a sheet follow its inserted and deleted rows and
//! columns on export (`sheet_parts.rs`), so Excel opens the file without a
//! repair. Fixture: `tables.xlsx` (a table A1:C4 with a filter and a sort,
//! notes on B3 and E6).

use xlsx_base_engine::parse::{Axis, StructEdit};
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;
use xlsx_base_engine::zip::Zip;

fn fixture() -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/tables.xlsx", env!("CARGO_MANIFEST_DIR"))).expect("fixture")
}

/// Save to XLSX_BASE_EXPORT_DIR, if set, for checks in Excel.
fn keep(name: &str, bytes: &[u8]) {
    if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
        std::fs::create_dir_all(&dir).unwrap();
        std::fs::write(format!("{dir}/{name}.xlsx"), bytes).unwrap();
    }
}

fn part(bytes: &[u8], path: &str) -> Option<String> {
    Zip::open(bytes).unwrap().read(path).ok().map(|b| String::from_utf8(b).unwrap())
}

fn edited(edit: impl FnOnce(&mut Workbook)) -> Vec<u8> {
    let orig = fixture();
    let mut wb = import(&orig).unwrap().load();
    edit(&mut wb);
    let out = export(Some(&orig), &wb).unwrap();
    // Whatever was written reads back.
    import(&out).unwrap();
    out
}

fn edit(sheet: u32, axis: Axis, at: u32, count: u32, insert: bool) -> StructEdit {
    StructEdit { sheet, axis, at, count, insert }
}

#[test]
fn an_unedited_file_with_a_table_and_notes_is_returned_as_it_was() {
    let orig = fixture();
    assert_eq!(export(Some(&orig), &import(&orig).unwrap().load()).unwrap(), orig);
}

#[test]
fn a_row_inserted_in_a_table_grows_it_and_moves_the_notes_below() {
    let out = edited(|wb| {
        wb.restructure(edit(0, Axis::Rows, 2, 1, true)).unwrap();
    });
    keep("tables_row_inserted", &out);
    let table = part(&out, "xl/tables/table1.xml").unwrap();
    assert!(table.contains(r#"ref="A1:C5""#), "{table}");
    assert!(table.contains(r#"<autoFilter ref="A1:C5">"#), "{table}");
    assert!(table.contains(r#"<sortState ref="A2:C5"><sortCondition ref="C2:C5"/>"#), "{table}");
    let comments = part(&out, "xl/comments1.xml").unwrap();
    assert!(comments.contains(r#"<comment ref="B4""#) && comments.contains(r#"<comment ref="E7""#), "{comments}");
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml").unwrap();
    assert!(vml.contains("<x:Anchor>2, 15, 1, 10, 4, 15, 6, 4</x:Anchor>"), "{vml}");
    assert!(vml.contains("<x:Row>3</x:Row><x:Column>1</x:Column>"), "{vml}");
    assert!(vml.contains("<x:Row>6</x:Row><x:Column>4</x:Column>"), "{vml}");
}

#[test]
fn a_column_deleted_from_a_table_leaves_its_list_and_takes_its_notes() {
    let out = edited(|wb| {
        wb.restructure(edit(0, Axis::Cols, 1, 1, false)).unwrap();
    });
    keep("tables_col_deleted", &out);
    let table = part(&out, "xl/tables/table1.xml").unwrap();
    assert!(table.contains(r#"ref="A1:B4""#), "{table}");
    assert!(table.contains(r#"<tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="3" name="Price"/></tableColumns>"#), "{table}");
    // The filter on Price (the third column) is now on the second.
    assert!(table.contains(r#"<filterColumn colId="1">"#), "{table}");
    let comments = part(&out, "xl/comments1.xml").unwrap();
    assert!(!comments.contains("Check stock"), "{comments}");
    assert!(comments.contains(r#"<comment ref="D6""#), "{comments}");
    let vml = part(&out, "xl/drawings/vmlDrawing1.vml").unwrap();
    assert!(!vml.contains("_x0000_s1025"), "{vml}");
    assert!(vml.contains("<x:Row>5</x:Row><x:Column>3</x:Column>"), "{vml}");
}

#[test]
fn a_column_inserted_inside_a_table_joins_it_named_after_its_heading() {
    let out = edited(|wb| {
        wb.restructure(edit(0, Axis::Cols, 1, 2, true)).unwrap();
        wb.set(0, &[(0, 1, "Colour".into())]);
    });
    keep("tables_cols_inserted", &out);
    let table = part(&out, "xl/tables/table1.xml").unwrap();
    assert!(table.contains(r#"ref="A1:E4""#), "{table}");
    assert!(
        table.contains(r#"<tableColumns count="5"><tableColumn id="1" name="Item"/><tableColumn id="4" name="Colour"/><tableColumn id="5" name="Column1"/><tableColumn id="2" name="Qty"/>"#),
        "{table}"
    );
    assert!(table.contains(r#"<filterColumn colId="4">"#), "{table}");
    // Excel refuses a table whose heading cell doesn't say its column's name: the blank one is filled in.
    let sheet = part(&out, "xl/worksheets/sheet1.xml").unwrap();
    assert!(sheet.contains(r#"t="inlineStr"><is><t>Column1</t></is></c><c r="D1""#), "{sheet}");
    // An insert at the table's left edge only moves it.
    let out = edited(|wb| {
        wb.restructure(edit(0, Axis::Cols, 0, 1, true)).unwrap();
    });
    let table = part(&out, "xl/tables/table1.xml").unwrap();
    assert!(table.contains(r#"ref="B1:D4""#) && table.contains(r#"<tableColumns count="3">"#), "{table}");
}

#[test]
fn deleting_a_tables_rows_deletes_the_table() {
    let out = edited(|wb| {
        wb.restructure(edit(0, Axis::Rows, 0, 4, false)).unwrap();
    });
    keep("tables_deleted", &out);
    assert!(part(&out, "xl/tables/table1.xml").is_none());
    let sheet = part(&out, "xl/worksheets/sheet1.xml").unwrap();
    assert!(!sheet.contains("tablePart"), "{sheet}");
    let rels = part(&out, "xl/worksheets/_rels/sheet1.xml.rels").unwrap();
    assert!(!rels.contains("table1.xml"), "{rels}");
    let types = part(&out, "[Content_Types].xml").unwrap();
    assert!(!types.contains("table1.xml"), "{types}");
    // The note on E6 moved up to E2.
    assert!(part(&out, "xl/comments1.xml").unwrap().contains(r#"<comment ref="E2""#));
}

// ---- Structured references (`structured.rs`) ----------------------------------

fn shows(wb: &Workbook, a1: &str) -> String {
    let r = xlsx_base_engine::parse::parse_ref(a1).unwrap();
    wb.display(0, r.row, r.col).text
}

fn put(wb: &mut Workbook, a1: &str, input: &str) {
    let r = xlsx_base_engine::parse::parse_ref(a1).unwrap();
    wb.set(0, &[(r.row, r.col, input.to_string())]);
}

#[test]
fn structured_references_calculate() {
    // Sales is A1:C4: Item, Qty, Price over Tent 2 50, Lamp 3 20, Stove 1 80.
    let mut wb = import(&fixture()).unwrap().load();
    for (a1, f, want) in [
        ("G1", "=SUM(Sales[Qty])", "6"),
        ("G2", "=SUM(Sales[[Qty]:[Price]])", "156"),
        ("G3", "=Sales[[#Headers],[Price]]", "Price"),
        ("G4", "=ROWS(Sales[#All])", "4"),
        ("G5", "=ROWS(Sales[[#Data],[Item]])", "3"),
        ("G6", "=SUM(Sales)", "156"),
        ("G7", "=INDEX(Sales[Item],MATCH(80,Sales[Price],0))", "Stove"),
        ("G8", "=Sales[Nope]", "#REF!"),
        // In the table's rows (here just beside it), Sales[@Qty] is this row's.
        ("D3", "=Sales[@Qty]*Sales[@Price]", "60"),
        ("D6", "=Sales[@Qty]", "#REF!"),
        ("D2", "=Sales[@Price]", "50"),
        ("D4", "=Sales[[#This Row],[Qty]]", "1"),
    ] {
        put(&mut wb, a1, f);
        assert_eq!(shows(&wb, a1), want, "{f}");
    }
    // Editing the data recalculates them.
    put(&mut wb, "B2", "20");
    assert_eq!(shows(&wb, "G1"), "24");
}

#[test]
fn structured_references_follow_inserts_and_break_on_deleted_columns() {
    let mut wb = import(&fixture()).unwrap().load();
    put(&mut wb, "G1", "=SUM(Sales[Qty])");
    put(&mut wb, "G2", "=SUM(Sales[Price])");
    // A row inserted inside the table joins it.
    wb.restructure(edit(0, Axis::Rows, 2, 1, true)).unwrap();
    put(&mut wb, "B3", "10");
    assert_eq!(shows(&wb, "G1"), "16");
    // Deleting the Qty column breaks references to it, as in Excel; Price still works.
    wb.restructure(edit(0, Axis::Cols, 1, 1, false)).unwrap();
    assert_eq!(wb.input(0, 0, 5), "=SUM(#REF!)");
    assert_eq!(shows(&wb, "F1"), "#REF!");
    assert_eq!(shows(&wb, "F2"), "150");
}

#[test]
fn structured_references_are_written_as_excel_stores_them() {
    let orig = fixture();
    let mut wb = import(&orig).unwrap().load();
    put(&mut wb, "D2", "=Sales[@Qty]*2");
    put(&mut wb, "G1", "=SUM(Sales[Qty])");
    // A row inserted moves cells, so the sheet is rewritten: formulas must stay formulas.
    wb.restructure(edit(0, Axis::Rows, 5, 1, true)).unwrap();
    let out = export(Some(&orig), &wb).unwrap();
    let sheet = part(&out, "xl/worksheets/sheet1.xml").unwrap();
    assert!(sheet.contains("<f>Sales[[#This Row],[Qty]]*2</f>"), "{sheet}");
    assert!(sheet.contains("<f>SUM(Sales[Qty])</f>"), "{sheet}");
    let back = import(&out).unwrap().load();
    assert_eq!(shows(&back, "D2"), "4");
    assert_eq!(shows(&back, "G1"), "6");
}

#[test]
fn rows_hidden_by_a_tables_filter_are_left_out_of_subtotals() {
    use xlsx_base_engine::eval::Sheet;
    let mut wb = import(&fixture()).unwrap().load();
    // The table filters on Price; the row it hides (Lamp, 3) counts as filtered.
    wb.set_hidden(0, Axis::Rows, &[(2, true)]);
    wb.set(
        0,
        &[
            (7, 0, "=SUBTOTAL(9,Sales[Qty])".to_string()),
            (8, 0, "=SUBTOTAL(109,Sales[[ Qty ]])".to_string()),
            (9, 0, "=SUM(Sales[Qty])".to_string()),
        ],
    );
    let shown: Vec<String> = (7..10).map(|r| wb.value(0, r, 0).display()).collect();
    assert_eq!(shown, ["3", "3", "6"]);
    // Outside the table, a hidden row is only hidden: SUBTOTAL 9 counts it.
    wb.set(0, &[(11, 1, "5".to_string()), (12, 0, "=SUBTOTAL(9,B12)".to_string())]);
    wb.set_hidden(0, Axis::Rows, &[(11, true)]);
    wb.refresh_volatile();
    assert_eq!(wb.value(0, 12, 0).display(), "5");
}
