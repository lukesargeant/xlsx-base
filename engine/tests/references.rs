//! References beyond single cells and ranges, as files from Excel use them:
//! whole columns and rows, array constants, 3-D references across sheets,
//! and implicit intersection (a range where one value is wanted).

use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::parse::{adjust_refs, parse_ref, shift_formula, Axis, StructEdit};
use xlsx_base_engine::workbook::Workbook;

fn set(wb: &mut Workbook, sheet: u32, cells: &[(&str, &str)]) {
    let entries: Vec<(u32, u32, String)> = cells
        .iter()
        .map(|(a1, input)| {
            let r = parse_ref(a1).expect("cell name");
            (r.row, r.col, input.to_string())
        })
        .collect();
    wb.set(sheet, &entries);
}

fn shows(wb: &Workbook, sheet: u32, a1: &str) -> String {
    let r = parse_ref(a1).unwrap();
    wb.value(sheet, r.row, r.col).display()
}

#[test]
fn whole_columns_and_rows_read_every_cell_in_them() {
    let mut wb = Workbook::new();
    set(&mut wb, 0, &[("A1", "1"), ("A2", "2"), ("A900", "3"), ("D5", "k"), ("E5", "found"), ("B7", "10"), ("C7", "20")]);
    set(
        &mut wb,
        0,
        &[
            ("G1", "=SUM(A:A)"),
            ("G2", "=SUM($A:$A)*2"),
            ("G3", "=VLOOKUP(\"k\",$D:$E,2,FALSE)"),
            ("G4", "=SUM(7:7)"),
            ("G5", "=ROWS(A:A)"),
            ("G6", "=COLUMNS(1:1)"),
            ("G9", "=COUNTA(B:C)"),
            ("G8", "=MATCH(3,A:A,0)"),
        ],
    );
    for (cell, want) in [("G1", "6"), ("G2", "12"), ("G3", "found"), ("G4", "30"), ("G5", "1048576"), ("G6", "16384"), ("G9", "2"), ("G8", "900")] {
        assert_eq!(shows(&wb, 0, cell), want, "{cell}");
    }
    // A cell added later, far down, is read too.
    set(&mut wb, 0, &[("A50000", "100")]);
    assert_eq!(shows(&wb, 0, "G1"), "106");
}

#[test]
fn whole_columns_move_like_ranges() {
    assert_eq!(shift_formula("=SUM(A:B)+SUM($C:$C)+SUM(2:3)", 4, 1), "=SUM(B:C)+SUM($C:$C)+SUM(6:7)");
    let cols = StructEdit { sheet: 0, axis: Axis::Cols, at: 0, count: 1, insert: true };
    assert_eq!(adjust_refs("=SUM(A:B)", 0, &|_| None, &cols), "=SUM(B:C)");
    // Inserting rows leaves a whole column whole.
    let rows = StructEdit { sheet: 0, axis: Axis::Rows, at: 0, count: 3, insert: true };
    assert_eq!(adjust_refs("=SUM(A:B)+SUM(1:2)", 0, &|_| None, &rows), "=SUM(A:B)+SUM(4:5)");
    let gone = StructEdit { sheet: 0, axis: Axis::Cols, at: 0, count: 2, insert: false };
    assert_eq!(adjust_refs("=SUM(A:B)", 0, &|_| None, &gone), "=SUM(#REF!)");
}

#[test]
fn array_constants() {
    let mut wb = Workbook::new();
    set(&mut wb, 0, &[("A1", "2"), ("B1", "3"), ("C1", "4"), ("A3", "red"), ("B3", "blue"), ("C3", "red")]);
    set(
        &mut wb,
        0,
        &[
            ("E1", "=SUM(A1:C1*{1,2,3})"),
            ("E2", "={7,8;9,10}"),
            ("E3", "=SUM(COUNTIF(A3:C3,{\"red\",\"blue\"}))"),
            ("E4", "=SUM(COUNTIFS(A3:C3,{\"red\";\"green\"}))"),
            ("E5", "=INDEX({1,2;3,4},2,1)"),
            ("E6", "=SUM({1,-2.5,TRUE,\"x\"})"),
            ("E7", "={1,2;3}"),
        ],
    );
    for (cell, want) in [("E1", "20"), ("E2", "7"), ("E3", "3"), ("E4", "2"), ("E5", "3"), ("E6", "-1.5"), ("E7", "#ERROR!")] {
        assert_eq!(shows(&wb, 0, cell), want, "{cell}");
    }
}

#[test]
fn three_d_references_span_the_sheets_between() {
    let mut wb = Workbook::new();
    for name in ["Jan", "Feb", "Mar", "Notes"] {
        wb.add_sheet(name).unwrap();
    }
    for (sheet, n) in [(1, "1"), (2, "2"), (3, "4"), (4, "100")] {
        set(&mut wb, sheet, &[("B2", n)]);
    }
    set(&mut wb, 0, &[("A1", "=SUM(Jan:Mar!B2)"), ("A2", "=AVERAGE(Mar:Jan!B2:B3)"), ("A3", "=COUNT('Feb:Notes'!B2)"), ("A4", "=SUM(Jan:Nope!B2)")]);
    for (cell, want) in [("A1", "7"), ("A2", "2.333333333"), ("A3", "3"), ("A4", "#REF!")] {
        assert_eq!(shows(&wb, 0, cell), want, "{cell}");
    }
    set(&mut wb, 2, &[("B2", "20")]);
    assert_eq!(shows(&wb, 0, "A1"), "25");
}

#[test]
fn a_range_where_one_value_is_wanted_meets_the_formulas_row_or_column() {
    let mut wb = Workbook::new();
    set(&mut wb, 0, &[("A1", "1"), ("A2", "2"), ("A3", "3"), ("C5", "10"), ("D5", "20")]);
    set(
        &mut wb,
        0,
        &[
            ("B2", "=A1:A3*10"),
            ("B9", "=A1:A3"),
            ("D1", "=C5:D5&\"!\""),
            ("F3", "=A:A+1"),
            ("D3", "=SUM(A1:A3)"),
        ],
    );
    for (cell, want) in [("B2", "20"), ("B9", "#VALUE!"), ("D1", "20!"), ("F3", "4"), ("D3", "6")] {
        assert_eq!(shows(&wb, 0, cell), want, "{cell}");
    }
}
