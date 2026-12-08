use crate::format::format_general;
use crate::parse::shift_formula;
use crate::value::Value;
use crate::workbook::Workbook;

fn book(cells: &[(&str, &str)]) -> Workbook {
    let mut wb = Workbook::new();
    let entries: Vec<(u32, u32, String)> = cells
        .iter()
        .map(|(a1, input)| {
            let r = crate::parse::parse_ref(a1).expect("cell name");
            (r.row, r.col, input.to_string())
        })
        .collect();
    wb.set(0, &entries);
    wb
}

fn shows(wb: &Workbook, a1: &str) -> String {
    use crate::eval::Sheet;
    let r = crate::parse::parse_ref(a1).unwrap();
    wb.value(0, r.row, r.col).display()
}

fn calc(formula: &str) -> String {
    shows(&book(&[("A1", formula)]), "A1")
}

#[test]
fn excel_precedence_quirks() {
    assert_eq!(calc("=-2^2"), "4");
    assert_eq!(calc("=2^3^2"), "64");
    assert_eq!(calc("=1+2*3"), "7");
    assert_eq!(calc("=(1+2)*3"), "9");
    assert_eq!(calc("=50%*10"), "5");
    assert_eq!(calc("=1&2+3"), "15");
    assert_eq!(calc("=1+1=2"), "TRUE");
}

#[test]
fn general_number_format() {
    assert_eq!(format_general(1.0 / 3.0), "0.333333333");
    assert_eq!(format_general(2.0 / 3.0), "0.666666667");
    assert_eq!(format_general(0.1 + 0.2), "0.3");
    assert_eq!(format_general(123456789012.0), "1.23457E+11");
    assert_eq!(format_general(12345678901.0), "12345678901");
    assert_eq!(format_general(0.00001), "0.00001");
    assert_eq!(format_general(0.000012345678), "1.23457E-05");
    assert_eq!(format_general(-1.5), "-1.5");
    assert_eq!(format_general(1e-10), "1E-10");
}

#[test]
fn errors() {
    assert_eq!(calc("=1/0"), "#DIV/0!");
    assert_eq!(calc("=\"a\"+1"), "#VALUE!");
    assert_eq!(calc("=NOPE(1)"), "#NAME?");
    assert_eq!(calc("=1+"), "#ERROR!");
    assert_eq!(calc("=SQRT(-1)"), "#NUM!");
    assert_eq!(calc("=IFERROR(1/0, \"none\")"), "none");
}

#[test]
fn references_update_downstream() {
    let mut wb = book(&[("A1", "2"), ("A2", "=A1*10"), ("A3", "=A2+A1"), ("B1", "=SUM(A1:A3)")]);
    assert_eq!(shows(&wb, "A3"), "22");
    assert_eq!(shows(&wb, "B1"), "44");
    let changed = wb.set(0, &[(0, 0, "3".into())]);
    assert_eq!(shows(&wb, "A3"), "33");
    assert_eq!(shows(&wb, "B1"), "66");
    assert_eq!(changed.len(), 4);
}

#[test]
fn empty_cells_and_text_in_ranges() {
    let wb = book(&[("A1", "5"), ("A2", "hello"), ("A3", "'7"), ("B1", "=SUM(A1:A4)"), ("B2", "=C9"), ("B3", "=COUNTA(A1:A4)")]);
    assert_eq!(shows(&wb, "B1"), "5");
    assert_eq!(shows(&wb, "B2"), "0");
    assert_eq!(shows(&wb, "B3"), "3");
    assert_eq!(calc("=SUM(\"3\", TRUE)"), "4");
}

#[test]
fn cycles_are_reported() {
    let mut wb = book(&[("A1", "=B1"), ("B1", "=A1+1"), ("C1", "=A1*2")]);
    assert_eq!(shows(&wb, "A1"), "#CIRC!");
    assert_eq!(shows(&wb, "B1"), "#CIRC!");
    assert_eq!(shows(&wb, "C1"), "#CIRC!");
    wb.set(0, &[(0, 0, "5".into())]);
    assert_eq!(shows(&wb, "B1"), "6");
    assert_eq!(shows(&wb, "C1"), "10");
}

#[test]
fn text_and_logic() {
    assert_eq!(calc("=UPPER(\"abc\")&LEN(\"four\")"), "ABC4");
    assert_eq!(calc("=MID(\"spreadsheet\", 7, 5)"), "sheet");
    assert_eq!(calc("=TRIM(\"  a   b \")"), "a b");
    assert_eq!(calc("=IF(AND(1, TRUE), \"y\", \"n\")"), "y");
    assert_eq!(calc("=\"Apple\"=\"apple\""), "TRUE");
    assert_eq!(calc("=ROUND(2.675, 2)"), "2.68");
    assert_eq!(calc("=ROUND(-2.5, 0)"), "-3");
    assert_eq!(calc("=MOD(-3, 2)"), "1");
}

#[test]
fn conditional_aggregates_and_lookup() {
    let wb = book(&[
        ("A1", "apple"), ("B1", "3"),
        ("A2", "banana"), ("B2", "5"),
        ("A3", "apricot"), ("B3", "8"),
        ("C1", "=COUNTIF(A1:A3, \"ap*\")"),
        ("C2", "=SUMIF(A1:A3, \"ap*\", B1:B3)"),
        ("C3", "=COUNTIF(B1:B3, \">4\")"),
        ("C4", "=VLOOKUP(\"banana\", A1:B3, 2, FALSE)"),
        ("C5", "=VLOOKUP(\"cherry\", A1:B3, 2, FALSE)"),
        ("C6", "=AVERAGEIF(B1:B3, \">=5\")"),
    ]);
    assert_eq!(shows(&wb, "C1"), "2");
    assert_eq!(shows(&wb, "C2"), "11");
    assert_eq!(shows(&wb, "C3"), "2");
    assert_eq!(shows(&wb, "C4"), "5");
    assert_eq!(shows(&wb, "C5"), "#N/A");
    assert_eq!(shows(&wb, "C6"), "6.5");
}

#[test]
fn approximate_vlookup() {
    let wb = book(&[
        ("A1", "0"), ("B1", "F"),
        ("A2", "50"), ("B2", "C"),
        ("A3", "70"), ("B3", "B"),
        ("A4", "90"), ("B4", "A"),
        ("C1", "=VLOOKUP(75, A1:B4, 2)"),
    ]);
    assert_eq!(shows(&wb, "C1"), "B");
}

#[test]
fn copying_formulas_shifts_relative_references() {
    assert_eq!(shift_formula("=A1+$B$1+C$2+$D3", 2, 1), "=B3+$B$1+D$2+$D5");
    assert_eq!(shift_formula("=SUM(A1:A3)", 1, 0), "=SUM(A2:A4)");
    assert_eq!(shift_formula("=A1", -1, 0), "=#REF!");
    assert_eq!(shift_formula("=sum(a1)", 0, 0), "=SUM(A1)");
    assert_eq!(shift_formula("=\"A1\"&A1", 1, 0), "=\"A1\"&A2");
    assert_eq!(shift_formula("plain", 3, 3), "plain");
}

#[test]
fn inputs_are_normalized_and_typed() {
    let wb = book(&[("A1", "=sum(b1:b2)"), ("A2", "true"), ("A3", "12%"), ("A4", "#N/A")]);
    assert_eq!(wb.input(0, 0, 0), "=SUM(B1:B2)");
    use crate::eval::Sheet;
    assert_eq!(wb.value(0, 1, 0), Value::Bool(true));
    assert_eq!(wb.value(0, 2, 0), Value::Number(0.12));
    assert_eq!(shows(&wb, "A4"), "#N/A");
}

// ---- Scale ----------------------------------------------------------------

/// A1 = 1, A2 = A1+1, ... An = A(n-1)+1, all set in one batch.
fn chain(n: u32) -> Workbook {
    let mut wb = Workbook::new();
    let mut entries = vec![(0, 0, "1".to_string())];
    for r in 1..n {
        entries.push((r, 0, format!("=A{}+1", r)));
    }
    wb.set(0, &entries);
    wb
}

#[test]
fn long_chains_do_not_overflow_the_stack() {
    use crate::eval::Sheet;
    let n = 50_000;
    let mut wb = chain(n);
    assert_eq!(wb.value(0, n - 1, 0), Value::Number(n as f64));
    wb.set(0, &[(0, 0, "10".into())]);
    assert_eq!(wb.value(0, n - 1, 0), Value::Number((n + 9) as f64));
}

#[test]
fn only_ranges_covering_the_edit_recalculate() {
    let mut wb = book(&[("A1", "1"), ("A2", "2"), ("B1", "=SUM(A1:A2)"), ("C1", "=SUM(A5:A9)")]);
    let changed: Vec<(u32, u32, u32)> = wb.set(0, &[(1, 0, "5".into())]).into_iter().map(|(k, _)| k).collect();
    assert_eq!(changed, vec![(0, 0, 1), (0, 1, 0)]); // B1 and A2, not C1
    assert_eq!(shows(&wb, "B1"), "6");
    let changed: Vec<(u32, u32, u32)> = wb.set(0, &[(6, 0, "4".into())]).into_iter().map(|(k, _)| k).collect();
    assert_eq!(changed, vec![(0, 0, 2), (0, 6, 0)]); // C1 and A7
    assert_eq!(shows(&wb, "C1"), "4");
}

#[test]
fn wide_ranges_track_edits() {
    let mut wb = book(&[("A1", "=SUM(B2:ZZ3)")]);
    wb.set(0, &[(2, 600, "7".into())]); // WC3
    assert_eq!(shows(&wb, "A1"), "7");
}

#[test]
fn removing_a_formula_stops_it_listening() {
    let mut wb = book(&[("A1", "1"), ("B1", "=SUM(A1:A3)"), ("C1", "=A1")]);
    wb.set(0, &[(0, 1, "".into()), (0, 2, "".into())]);
    let changed = wb.set(0, &[(0, 0, "2".into())]);
    assert_eq!(changed.len(), 1);
}

#[test]
fn self_reference_and_cycle_downstream() {
    let wb = book(&[("A1", "=A1+1")]);
    assert_eq!(shows(&wb, "A1"), "#CIRC!");
    // Cells reading a cycle still evaluate, so IFERROR can catch it.
    let wb = book(&[("A1", "=B1"), ("B1", "=A1"), ("C1", "=IFERROR(A1, 0)"), ("D1", "=C1+1")]);
    assert_eq!(shows(&wb, "C1"), "0");
    assert_eq!(shows(&wb, "D1"), "1");
}

#[test]
fn two_cycles_one_feeding_the_other() {
    let wb = book(&[("A1", "=B1"), ("B1", "=A1"), ("C1", "=A1+D1"), ("D1", "=C1"), ("E1", "=5")]);
    for cell in ["A1", "B1", "C1", "D1"] {
        assert_eq!(shows(&wb, cell), "#CIRC!", "{cell}");
    }
    assert_eq!(shows(&wb, "E1"), "5");
}

#[test]
fn absurd_nesting_is_rejected_not_crashed() {
    let deep = format!("={}1{}", "(".repeat(5_000), ")".repeat(5_000));
    assert_eq!(calc(&deep), "#ERROR!");
    assert_eq!(calc(&format!("={}1{}", "(".repeat(50), ")".repeat(50))), "1");
}

// ---- Typed entries -----------------------------------------------------------

#[test]
fn typed_entries_pick_up_excels_formats() {
    use crate::value::literal_with_format as lit;
    let num = |s: &str| match lit(s) {
        (Value::Number(n), f) => (n, f),
        other => panic!("{s}: {other:?}"),
    };
    assert_eq!(num("12%"), (0.12, Some("0%")));
    assert_eq!(num("12.5%"), (0.125, Some("0.00%")));
    assert_eq!(num("$1,234.50"), (1234.5, Some("$#,##0.00")));
    assert_eq!(num("-$5"), (-5.0, Some("$#,##0")));
    assert_eq!(num("1,234"), (1234.0, Some("#,##0")));
    assert_eq!(num("1,234.5"), (1234.5, Some("#,##0.00")));
    assert_eq!(num("42"), (42.0, None));
    assert_eq!(num("2026-11-17"), (46343.0, Some("yyyy-mm-dd")));
    assert_eq!(num("11/17/2026"), (46343.0, Some("m/d/yyyy")));
    assert_eq!(num("11/17/26"), (46343.0, Some("m/d/yyyy")));
    assert_eq!(num("14:30"), (14.5 / 24.0, Some("h:mm")));
    assert_eq!(num("2:30 PM"), (14.5 / 24.0, Some("h:mm AM/PM")));
    assert_eq!(num("12:00 AM"), (0.0, Some("h:mm AM/PM")));
    assert_eq!(num("11/17/2026 14:30"), (46343.0 + 14.5 / 24.0, Some("m/d/yyyy h:mm")));
    // Not numbers: they stay text.
    for s in ["1,23", "12,34,567", "2/30/2026", "13/1/2026", "25:00", "$", "1-2-3", "inf", "nan"] {
        assert!(matches!(lit(s).0, Value::Text(_)), "{s} should be text");
    }
}

#[test]
fn formatted_text_still_works_in_formulas() {
    assert_eq!(calc("=\"$1,000\"+1"), "1001");
    assert_eq!(calc("=\"2026-11-17\"+1"), "46344");
}

#[test]
fn formats_display_and_survive_clearing() {
    let mut wb = Workbook::new();
    wb.set(0, &[(0, 0, "1234.5".into())]);
    wb.set_formats(0, &[(0, 0, "#,##0.00".into())]);
    assert_eq!(wb.display(0, 0, 0).text, "1,234.50");
    wb.set(0, &[(0, 0, "".into())]);
    assert_eq!(wb.format_code(0, 0, 0), "#,##0.00", "clearing contents keeps the format");
    wb.set(0, &[(0, 0, "7".into())]);
    assert_eq!(wb.display(0, 0, 0).text, "7.00");
    wb.set_formats(0, &[(0, 0, "General".into())]);
    assert_eq!(wb.display(0, 0, 0).text, "7");
}

#[test]
fn typing_infers_formats_only_into_general_cells() {
    let mut wb = Workbook::new();
    wb.set_typed(0, &[(0, 0, "12.5%".into()), (1, 0, "11/17/2026".into()), (2, 0, "$40".into())], true);
    assert_eq!(wb.display(0, 0, 0).text, "12.50%");
    assert_eq!(wb.display(0, 1, 0).text, "11/17/2026");
    assert_eq!(wb.display(0, 2, 0).text, "$40");
    // A formula takes the format of the first cell it reads...
    wb.set_typed(0, &[(1, 1, "=A2+7".into()), (2, 1, "=SUM(A3:A3)*2".into())], true);
    assert_eq!(wb.display(0, 1, 1).text, "11/24/2026");
    assert_eq!(wb.display(0, 2, 1).text, "$80");
    // ...unless it counts things.
    wb.set_typed(0, &[(3, 1, "=COUNT(A2:A3)".into())], true);
    assert_eq!(wb.display(0, 3, 1).text, "2");
    // An existing format wins over what's typed.
    wb.set_formats(0, &[(4, 0, "0.0".into())]);
    wb.set_typed(0, &[(4, 0, "50%".into())], true);
    assert_eq!(wb.display(0, 4, 0).text, "0.5");
    // Without inference (imports, undo), nothing changes format.
    wb.set_typed(0, &[(5, 0, "75%".into())], false);
    assert_eq!(wb.display(0, 5, 0).text, "0.75");
}

// ---- Sheets ----------------------------------------------------------------

fn at(a1: &str) -> (u32, u32) {
    let r = crate::parse::parse_ref(a1).unwrap();
    (r.row, r.col)
}

fn put(wb: &mut Workbook, sheet: u32, a1: &str, input: &str) {
    let (r, c) = at(a1);
    wb.set(sheet, &[(r, c, input.into())]);
}

fn show(wb: &Workbook, sheet: u32, a1: &str) -> String {
    use crate::eval::Sheet;
    let (r, c) = at(a1);
    wb.value(sheet, r, c).display()
}

#[test]
fn formulas_read_other_sheets() {
    let mut wb = Workbook::new();
    let data = wb.add_sheet("Data").unwrap();
    let q1 = wb.add_sheet("Q1 Sales").unwrap();
    put(&mut wb, data, "A1", "5");
    put(&mut wb, data, "A2", "7");
    put(&mut wb, q1, "B2", "100");
    put(&mut wb, 0, "A1", "=Data!A1*2");
    put(&mut wb, 0, "A2", "=SUM(Data!A1:A2)");
    put(&mut wb, 0, "A3", "='Q1 Sales'!B2+data!A1");
    put(&mut wb, 0, "A4", "=Nowhere!A1");
    // Unqualified references stay on the formula's own sheet.
    put(&mut wb, data, "B1", "=A1+A2");
    assert_eq!(show(&wb, 0, "A1"), "10");
    assert_eq!(show(&wb, 0, "A2"), "12");
    assert_eq!(show(&wb, 0, "A3"), "105");
    assert_eq!(show(&wb, 0, "A4"), "#REF!");
    assert_eq!(show(&wb, data, "B1"), "12");
    // Editing one sheet recalculates readers on the others.
    let (r, c) = at("A1");
    let changed: Vec<(u32, u32, u32)> = wb.set(data, &[(r, c, "6".into())]).into_iter().map(|(k, _)| k).collect();
    assert!(changed.contains(&(0, 0, 0)) && changed.contains(&(0, 1, 0)) && changed.contains(&(data, 0, 1)));
    assert_eq!(show(&wb, 0, "A2"), "13");
}

#[test]
fn cycles_across_sheets_are_reported() {
    let mut wb = Workbook::new();
    let other = wb.add_sheet("Other").unwrap();
    put(&mut wb, 0, "A1", "=Other!A1");
    put(&mut wb, other, "A1", "=Sheet1!A1+1");
    assert_eq!(show(&wb, 0, "A1"), "#CIRC!");
    assert_eq!(show(&wb, other, "A1"), "#CIRC!");
}

#[test]
fn sheet_names_follow_excels_rules() {
    let mut wb = Workbook::new();
    assert!(wb.add_sheet("sheet1").is_err(), "names are case-insensitive");
    assert!(wb.add_sheet("").is_err());
    assert!(wb.add_sheet("a/b").is_err());
    assert!(wb.add_sheet(&"x".repeat(32)).is_err());
    assert!(wb.add_sheet("'quoted").is_err());
    assert!(wb.add_sheet("History").is_err());
    assert_eq!(wb.unused_sheet_name(), "Sheet2");
    let id = wb.add_sheet("Sheet2").unwrap();
    assert!(wb.rename_sheet(id, "SHEET1").is_err());
    assert!(wb.rename_sheet(id, "sheet2").is_ok(), "changing only case is fine");
}

#[test]
fn renaming_a_sheet_rewrites_formulas_that_name_it() {
    let mut wb = Workbook::new();
    let data = wb.add_sheet("Data").unwrap();
    put(&mut wb, data, "A1", "5");
    put(&mut wb, 0, "A1", "=Data!A1*2+SUM(DATA!A1:A3)");
    put(&mut wb, 0, "A2", "=\"Data!A1\"&A1");
    let changed = wb.rename_sheet(data, "Q1 Data").unwrap();
    assert!(changed.iter().any(|(k, _)| *k == (0, 0, 0)), "the rewritten formula is reported");
    assert_eq!(wb.input(0, 0, 0), "='Q1 Data'!A1*2+SUM('Q1 Data'!A1:A3)");
    assert_eq!(wb.input(0, 1, 0), "=\"Data!A1\"&A1", "text inside strings is left alone");
    assert_eq!(show(&wb, 0, "A1"), "15");
    put(&mut wb, data, "A1", "1");
    assert_eq!(show(&wb, 0, "A1"), "3", "still linked after the rename");
}

#[test]
fn deleting_a_sheet_turns_references_into_ref_errors() {
    let mut wb = Workbook::new();
    let data = wb.add_sheet("Data").unwrap();
    put(&mut wb, data, "A1", "5");
    put(&mut wb, 0, "A1", "=Data!A1*2");
    put(&mut wb, 0, "A2", "=IFERROR(SUM(Data!A1:B2),0)+1");
    wb.delete_sheet(data).unwrap();
    assert_eq!(wb.input(0, 0, 0), "=#REF!*2");
    assert_eq!(show(&wb, 0, "A1"), "#REF!");
    assert_eq!(wb.input(0, 1, 0), "=IFERROR(SUM(#REF!),0)+1");
    assert_eq!(show(&wb, 0, "A2"), "1");
    assert!(wb.inputs().all(|(k, _)| k.0 != data), "its cells are gone");
    assert!(wb.delete_sheet(0).is_err(), "the last sheet stays");
    // A new sheet with the old name doesn't revive the references.
    let again = wb.add_sheet("Data").unwrap();
    assert_ne!(again, data, "ids aren't reused");
    assert_eq!(show(&wb, 0, "A1"), "#REF!");
}

#[test]
fn sheet_prefixes_survive_copying_and_quoting() {
    use crate::parse::{quote_sheet_name, rewrite_sheet_refs};
    assert_eq!(shift_formula("=Data!A1+'Q1 Sales'!$B$2", 1, 1), "=Data!B2+'Q1 Sales'!$B$2");
    assert_eq!(quote_sheet_name("Data"), "Data");
    assert_eq!(quote_sheet_name("Q1 Sales"), "'Q1 Sales'");
    assert_eq!(quote_sheet_name("A1"), "'A1'");
    assert_eq!(quote_sheet_name("2024"), "'2024'");
    assert_eq!(quote_sheet_name("Bob's"), "'Bob''s'");
    assert_eq!(rewrite_sheet_refs("='Bob''s'!A1", "Bob's", Some("Alice")), "=Alice!A1");
    assert_eq!(rewrite_sheet_refs("=SUM(Old!A1:Old!B2)", "old", None), "=SUM(#REF!)");
}

/// Conditional formats and validations write one formula for the range's
/// top-left cell and mean it relative to every cell in the range.
#[test]
fn formulas_evaluate_relative_to_another_cell() {
    let mut wb = book(&[("A1", "5"), ("A2", "20"), ("B1", "10"), ("B2", "10"), ("C1", "hello")]);
    let data = wb.add_sheet("Data").unwrap();
    wb.set(data, &[(0, 0, "7".to_string())]);
    let anchor = (0, 0); // written for A1
    assert_eq!(wb.eval_at(0, anchor, (0, 0), "=A1>B1"), Value::Bool(false));
    assert_eq!(wb.eval_at(0, anchor, (1, 0), "=A1>B1"), Value::Bool(true), "moves to A2>B2");
    // `$` parts stay put; the `=` is optional, as validation formulas are stored without it.
    assert_eq!(wb.eval_at(0, anchor, (1, 0), "A1>$B$1"), Value::Bool(true));
    assert_eq!(wb.eval_at(0, anchor, (0, 2), "ISTEXT(A1)"), Value::Bool(true), "C1");
    assert_eq!(wb.eval_at(0, anchor, (0, 0), "SUM($A$1:$B$2)"), Value::Number(45.0));
    assert_eq!(wb.eval_at(0, anchor, (0, 0), "Data!A1*2"), Value::Number(14.0));
    // Nothing at the cell stays empty rather than becoming 0.
    assert_eq!(wb.eval_at(0, anchor, (5, 5), "A1"), Value::Empty);
    // Moving a relative reference off the sheet is #REF!, not a panic.
    assert!(matches!(wb.eval_at(0, (3, 3), (0, 0), "A1"), Value::Error(_)));
}

/// The WebAssembly calls the grid and the co-editing session use for operations.
#[test]
fn operations_through_the_webassembly_interface() {
    use crate::ffi::{apply_ops, out_len, out_ptr, rebase_ops, reset, snapshot_ops};
    fn out() -> String {
        unsafe { String::from_utf8(std::slice::from_raw_parts(out_ptr(), out_len() as usize).to_vec()).unwrap() }
    }
    fn call(f: unsafe extern "C" fn(*const u8, usize) -> u32, s: &str) -> (u32, String) {
        let ok = unsafe { f(s.as_ptr(), s.len()) };
        (ok, out())
    }
    reset();
    // A typed percentage, settled: the inferred format is sent ahead of the text.
    let typed = r#"[{"v":1,"op":"set_cells","sheet":0,"cells":[[0,0,"12%"],[0,1,"=A1*2"]],"infer":true}]"#;
    let ok = unsafe { apply_ops(typed.as_ptr(), typed.len(), 1) };
    let res = out();
    assert_eq!(ok, 1, "{res}");
    assert!(res.contains(r#""op":"set_formats""#) && res.contains(r#""infer":false"#), "{res}");
    assert!(res.contains(r#"[0,0,1,"24%","n",""]"#), "B1 shows 24%: {res}");
    // Someone else's insert above our pending edit moves it down.
    let (ok, res) = call(
        rebase_ops,
        r#"{"mine":[{"v":1,"op":"set_cells","sheet":0,"cells":[[3,0,"x"]],"infer":false}],"theirs":[{"v":1,"op":"insert","sheet":0,"axis":"rows","at":0,"count":2}]}"#,
    );
    assert_eq!(ok, 1, "{res}");
    assert!(res.contains("[[5,0,\"x\"]]"), "{res}");
    // A snapshot rebuilds the workbook.
    let snap = { snapshot_ops(); out() };
    assert!(snap.starts_with(r#"[{"v":1,"op":"restore_sheets""#), "{snap}");
    reset();
    let ok = unsafe { apply_ops(snap.as_ptr(), snap.len(), 0) };
    assert_eq!(ok, 1, "{}", out());
    snapshot_ops();
    assert_eq!(out(), snap, "the same workbook again");
    // Bad input is refused with a message.
    let (ok, res) = call(rebase_ops, r#"{"mine":[]}"#);
    assert_eq!((ok, res.contains("theirs")), (0, true));
}

/// The server mode of `apply_ops`: formulas an insert or delete rewrote that
/// the batch didn't set itself come back as a follow-up for everyone.
#[test]
fn the_server_follows_up_formulas_the_sender_could_not_settle() {
    use crate::ffi::{apply_ops, out_len, out_ptr, reset};
    fn run(json: &str, settle: u32) -> String {
        let ok = unsafe { apply_ops(json.as_ptr(), json.len(), settle) };
        let out = unsafe { String::from_utf8(std::slice::from_raw_parts(out_ptr(), out_len() as usize).to_vec()).unwrap() };
        assert_eq!(ok, 1, "{out}");
        out
    }
    reset();
    // Someone else's formula, already on the server.
    run(r#"[{"v":1,"op":"set_cells","sheet":0,"cells":[[5,2,"=SUM(D1:F8)"],[0,0,"=A9"]],"infer":false}]"#, 2);
    // A delete whose sender knew only A1's formula (it settled A1, not C6).
    let out = run(
        r#"[{"v":1,"op":"delete","sheet":0,"axis":"cols","at":3,"count":2},{"v":1,"op":"set_cells","sheet":0,"cells":[[0,0,"=A9"]],"infer":false}]"#,
        2,
    );
    assert!(out.ends_with(r#""followup":[{"v":1,"op":"set_cells","sheet":0,"cells":[[5,2,"=SUM(D1:D8)"]],"infer":false}]}"#), "{out}");
    // Nothing rewritten, nothing to follow up; clients' modes never report one.
    let out = run(r#"[{"v":1,"op":"insert","sheet":0,"axis":"rows","at":20,"count":1}]"#, 2);
    assert!(out.ends_with(r#""followup":[]}"#), "{out}");
    let out = run(r#"[{"v":1,"op":"delete","sheet":0,"axis":"cols","at":0,"count":1}]"#, 0);
    assert!(out.ends_with(r#""followup":[]}"#), "{out}");
}
