//! Operations: replaying them gives the same workbook as making the changes
//! directly, they survive JSON, and rebasing concurrent edits converges.

use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::ops::{list_to_json, rebase, snapshot, Json, Op, VERSION};
use xlsx_base_engine::parse::{Axis, StructEdit};
use xlsx_base_engine::validation::{rules_json, Name, Rule};
use xlsx_base_engine::workbook::{Key, SheetInfo, Workbook};

/// Everything a person could see or export: sheets, inputs, formats, values
/// as shown, sizes, hidden lines, default sizes, styles, merges and frozen
/// panes. (Not the structure log,
/// which `log_map` compares by what it does.)
fn state(wb: &Workbook) -> String {
    let mut out = format!("sheets {:?}\n", wb.sheets());
    let mut keys: Vec<Key> = wb.inputs().map(|(k, _)| k).chain(wb.formatted_cells().map(|(k, _)| k)).collect();
    keys.sort_unstable();
    keys.dedup();
    for (s, r, c) in keys {
        let shown = wb.display(s, r, c);
        out += &format!("{s}:{r}:{c} {:?} [{}] {:?} -> {:?}\n", wb.input(s, r, c), wb.format_code(s, r, c), wb.value(s, r, c), shown.text);
    }
    let mut styles: Vec<(Key, String)> = wb.styled_cells().map(|(k, st)| (k, st.to_json())).collect();
    styles.sort();
    for (k, st) in styles {
        out += &format!("style {k:?} {st}\n");
    }
    for s in wb.sheets() {
        out += &format!("{} merges {:?} frozen {:?}\n", s.id, wb.merges(s.id), wb.frozen(s.id));
        out += &format!("{} cond {}\n", s.id, xlsx_base_engine::cf::rules_to_json(wb.cond_formats(s.id)));
        for axis in [Axis::Rows, Axis::Cols] {
            out += &format!(
                "{} {axis:?} default {} sizes {:?} hidden {:?}\n",
                s.id,
                wb.default_size(s.id, axis),
                wb.size_runs(s.id, axis),
                wb.hidden_lines(s.id, axis)
            );
        }
        out += &format!("{} validations {}\n", s.id, rules_json(wb.validations(s.id)));
    }
    out
}

/// Where the structure log sends the first lines of each sheet: two logs that
/// list different steps but move the file's cells the same way are equal here.
fn log_map(wb: &Workbook) -> Vec<(u32, Axis, u32, Option<u32>)> {
    let mut out = Vec::new();
    for s in wb.sheets() {
        for axis in [Axis::Rows, Axis::Cols] {
            for i in 0..30 {
                let to = wb.structure_log().iter().filter(|e| e.sheet == s.id && e.axis == axis).try_fold(i, |i, e| e.map_index(i));
                out.push((s.id, axis, i, to));
            }
        }
    }
    out
}

fn cells(items: &[(u32, u32, &str)]) -> Vec<(u32, u32, String)> {
    items.iter().map(|(r, c, s)| (*r, *c, s.to_string())).collect()
}

fn build(ops: &[Op]) -> Workbook {
    let mut wb = Workbook::new();
    for op in ops {
        wb.apply(op).unwrap_or_else(|e| panic!("{op:?}: {e}"));
    }
    wb
}

fn rows(sheet: u32, at: u32, count: u32, insert: bool) -> Op {
    Op::Restructure(StructEdit { sheet, axis: Axis::Rows, at, count, insert })
}

fn cols(sheet: u32, at: u32, count: u32, insert: bool) -> Op {
    Op::Restructure(StructEdit { sheet, axis: Axis::Cols, at, count, insert })
}

// ---- Replay ------------------------------------------------------------------

/// The same session twice: once through the workbook's methods, as the grid
/// calls them today, and once as recorded operations.
#[test]
fn replaying_operations_matches_making_the_changes_directly() {
    let mut direct = Workbook::new();
    let mut ops: Vec<Op> = Vec::new();
    let mut replayed = Workbook::new();
    // `direct_changes` is None where the direct method reports nothing (formats, sizes).
    // The editor settles each operation (as the grid does before sending it);
    // what goes on the wire, and what a newcomer replays, is the settled list.
    let mut step = |direct_changes: Option<Vec<(Key, xlsx_base_engine::value::Value)>>, op: Op, ops: &mut Vec<Op>| {
        let (settled, replay_changes) = replayed.apply_settled(&op).unwrap_or_else(|e| panic!("{op:?}: {e}"));
        if let Some(d) = direct_changes {
            assert_eq!(d, replay_changes, "{op:?} reports the same changed cells");
        }
        ops.extend(settled);
    };

    let typed = cells(&[(0, 0, "12%"), (1, 0, "$5"), (2, 0, "=A1*A2"), (3, 0, "17/11/2026")]);
    step(Some(direct.set_typed(0, &typed, true)), Op::SetCells { sheet: 0, cells: typed.clone(), infer: true }, &mut ops);
    let fmts = cells(&[(0, 1, "0.00"), (2, 0, "General")]);
    direct.set_formats(0, &fmts);
    step(None, Op::SetFormats { sheet: 0, cells: fmts }, &mut ops);

    let id = direct.add_sheet("Data").unwrap();
    step(None, Op::AddSheet { id, name: "Data".into() }, &mut ops);
    let data = cells(&[(0, 0, "10"), (1, 0, "=Sheet1!A3*2")]);
    step(Some(direct.set(id, &data)), Op::SetCells { sheet: id, cells: data, infer: false }, &mut ops);
    let reader = cells(&[(5, 0, "=Data!A1+Data!A2"), (6, 0, "=SUM(A1:A3)")]);
    step(Some(direct.set(0, &reader)), Op::SetCells { sheet: 0, cells: reader, infer: false }, &mut ops);
    step(Some(direct.rename_sheet(id, "Q1 Sales").unwrap()), Op::RenameSheet { id, from: "Data".into(), name: "Q1 Sales".into() }, &mut ops);
    step(Some(direct.insert_rows(0, 1, 2).unwrap()), rows(0, 1, 2, true), &mut ops);
    let heights = vec![(0, Some(30.0)), (4, Some(12.75)), (5, None)];
    direct.set_sizes(0, Axis::Rows, &heights);
    step(None, Op::SetSizes { sheet: 0, axis: Axis::Rows, sizes: heights }, &mut ops);
    let widths = vec![(1, Some(20.140625))];
    direct.set_sizes(0, Axis::Cols, &widths);
    step(None, Op::SetSizes { sheet: 0, axis: Axis::Cols, sizes: widths }, &mut ops);
    direct.set_hidden(0, Axis::Cols, &[(3, true), (4, true)]);
    step(None, Op::SetHidden { sheet: 0, axis: Axis::Cols, lines: vec![(3, true), (4, true)] }, &mut ops);
    direct.set_hidden(0, Axis::Cols, &[(4, false)]);
    step(None, Op::SetHidden { sheet: 0, axis: Axis::Cols, lines: vec![(4, false)] }, &mut ops);
    direct.set_default_size(id, Axis::Rows, 18.0);
    step(None, Op::SetDefaultSize { sheet: id, axis: Axis::Rows, size: 18.0 }, &mut ops);
    step(Some(direct.insert_cols(0, 1, 1).unwrap()), cols(0, 1, 1, true), &mut ops);
    step(Some(direct.delete_rows(0, 0, 1).unwrap()), rows(0, 0, 1, false), &mut ops);
    step(Some(direct.delete_cols(id, 0, 1).unwrap()), cols(id, 0, 1, false), &mut ops);
    let spare = direct.add_sheet("Spare").unwrap();
    step(None, Op::AddSheet { id: spare, name: "Spare".into() }, &mut ops);
    direct.move_sheet(spare, 0).unwrap();
    step(None, Op::MoveSheet { id: spare, to: 0 }, &mut ops);
    step(Some(direct.delete_sheet(id).unwrap()), Op::DeleteSheet { id, name: "Q1 Sales".into() }, &mut ops);

    assert_eq!(state(&direct), state(&replayed));
    assert_eq!(direct.structure_log(), replayed.structure_log());

    // And again from the JSON, on a fresh workbook: what a newcomer replaying the log would do.
    let wire = list_to_json(&ops);
    let fresh = build(&Op::list_from_json(&wire).unwrap());
    assert_eq!(state(&direct), state(&fresh));
    assert_eq!(direct.structure_log(), fresh.structure_log());
    assert!(state(&fresh).contains("#REF!"), "the deleted sheet's readers say #REF!: {}", state(&fresh));
}

#[test]
fn a_snapshot_rebuilds_the_workbook() {
    let mut wb = Workbook::new();
    wb.set_typed(0, &cells(&[(0, 0, "12%"), (1, 0, "=A1*2"), (2, 2, "hello \"you\"")]), true);
    let data = wb.add_sheet("Q1 Sales").unwrap();
    wb.set(data, &cells(&[(0, 0, "=Sheet1!A2+1")]));
    wb.set(0, &cells(&[(4, 0, "='Q1 Sales'!A1")]));
    wb.insert_rows(0, 1, 1).unwrap();
    wb.set_sizes(0, Axis::Cols, &[(0, Some(30.0)), (1, Some(30.0)), (5, Some(2.5))]);
    wb.set_hidden(data, Axis::Rows, &[(7, true)]);
    wb.set_default_size(data, Axis::Cols, 12.0);
    wb.apply(&Op::SetStyles { sheet: 0, cells: cells(&[(0, 0, r##"{"b":1,"color":"#C00000"}"##)]) }).unwrap();
    wb.merge(data, (2, 0, 3, 4)).unwrap();
    wb.set_frozen(0, 1, 2);
    wb.set_structure_log(vec![StructEdit { sheet: 0, axis: Axis::Rows, at: 1, count: 1, insert: true }]);

    let snap = snapshot(&wb);
    assert!(matches!(snap[0], Op::RestoreSheets { .. }));
    let json = list_to_json(&snap);
    // Restoring over a workbook with other content replaces it.
    let mut other = build(&[Op::SetCells { sheet: 0, cells: cells(&[(9, 9, "stale")]), infer: false }]);
    for op in Op::list_from_json(&json).unwrap() {
        other.apply(&op).unwrap();
    }
    assert_eq!(state(&wb), state(&other));
    assert_eq!(wb.structure_log(), other.structure_log());
}

#[test]
fn settled_operations_carry_inferred_formats_explicitly() {
    let mut wb = Workbook::new();
    wb.set_formats(0, &cells(&[(0, 1, "$#,##0.00")]));
    let op = Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "12%"), (1, 0, "plain"), (0, 2, "=B1")]), infer: true };
    let (settled, _) = wb.apply_settled(&op).unwrap();
    assert_eq!(
        settled,
        vec![
            Op::SetFormats { sheet: 0, cells: cells(&[(0, 0, "0%"), (0, 2, "$#,##0.00")]) },
            Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "12%"), (1, 0, "plain"), (0, 2, "=B1")]), infer: false },
        ]
    );
    let mut again = build(&[Op::SetFormats { sheet: 0, cells: cells(&[(0, 1, "$#,##0.00")]) }]);
    for op in &settled {
        again.apply(op).unwrap();
    }
    assert_eq!(state(&wb), state(&again));
    // An insert says what size and formats its new lines took (here, row 1's).
    wb.set_sizes(0, Axis::Rows, &[(0, Some(30.0))]);
    let (settled, _) = wb.apply_settled(&rows(0, 1, 2, true)).unwrap();
    assert_eq!(
        settled,
        vec![
            rows(0, 1, 2, true),
            Op::SetSizes { sheet: 0, axis: Axis::Rows, sizes: vec![(1, Some(30.0)), (2, Some(30.0))] },
            Op::SetFormats { sheet: 0, cells: cells(&[(1, 0, "0%"), (1, 1, "$#,##0.00"), (1, 2, "$#,##0.00"), (2, 0, "0%"), (2, 1, "$#,##0.00"), (2, 2, "$#,##0.00")]) },
        ]
    );
    // Applied as someone else's (settled) operation, the insert itself copies nothing.
    let mut other = Workbook::new();
    other.set_formats(0, &cells(&[(0, 0, "0%")]));
    other.apply(&rows(0, 1, 1, true)).unwrap();
    assert_eq!(other.format_code(0, 1, 0), "General");
    // Anything else settles to itself.
    let plain = Op::SetCells { sheet: 0, cells: cells(&[(5, 5, "1")]), infer: false };
    assert_eq!(wb.apply_settled(&plain).unwrap().0, vec![plain]);
}

#[test]
fn apply_refuses_operations_that_dont_fit_the_workbook() {
    let mut wb = Workbook::new();
    let on_missing = Op::SetCells { sheet: 7, cells: cells(&[(0, 0, "1")]), infer: false };
    assert!(wb.apply(&on_missing).is_err());
    assert!(wb.apply(&Op::AddSheet { id: 5, name: "Far".into() }).is_err(), "ids are allocated in order");
    assert_eq!(wb.sheets().len(), 1, "a refused add leaves no sheet behind");
    assert!(wb.apply(&Op::AddSheet { id: 0, name: "Again".into() }).is_err(), "id taken");
    let stale = Op::RenameSheet { id: 0, from: "Old".into(), name: "New".into() };
    assert!(wb.apply(&stale).is_err(), "a rename names the sheet as it is");
    assert!(wb.apply(&Op::DeleteSheet { id: 0, name: "Sheet1".into() }).is_err(), "the last sheet stays");
    assert!(wb.apply(&rows(0, 0, 0, true)).is_err());
    assert!(wb.apply(&Op::SetDefaultSize { sheet: 0, axis: Axis::Rows, size: -1.0 }).is_err());
}

// ---- JSON --------------------------------------------------------------------

/// Conditional formats from their JSON.
fn cond(sheet: u32, json: &str) -> Op {
    Op::SetCondFormats { sheet, rules: xlsx_base_engine::cf::rules_from_json(&xlsx_base_engine::ops::Json::parse(json).unwrap()).unwrap() }
}

fn every_op() -> Vec<Op> {
    vec![
        Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "=SUM(A1:B2)"), (3, 16383, ""), (1, 1, "say \"hi\"\n\ttab\\ é 😀 \u{1}")]), infer: true },
        Op::SetCells { sheet: 2, cells: Vec::new(), infer: false },
        Op::SetFormats { sheet: 1, cells: cells(&[(2, 3, "$#,##0.00;[Red]-$#,##0.00"), (0, 0, "")]) },
        Op::AddSheet { id: 4, name: "Q1 Sales".into() },
        Op::RenameSheet { id: 4, from: "Q1 Sales".into(), name: "It's \"Q2\"".into() },
        Op::DeleteSheet { id: 4, name: "It's \"Q2\"".into() },
        Op::MoveSheet { id: 1, to: 0 },
        rows(0, 5, 2, true),
        rows(0, 1_048_575, 1, false),
        cols(3, 0, 16384, false),
        cols(3, 2, 1, true),
        Op::SetSizes { sheet: 0, axis: Axis::Cols, sizes: vec![(0, Some(9.140625)), (1, None), (2, Some(0.0)), (3, Some(1e-7)), (4, Some(255.0))] },
        Op::SetSizes { sheet: 0, axis: Axis::Rows, sizes: vec![(1_048_575, Some(409.5))] },
        Op::SetHidden { sheet: 1, axis: Axis::Rows, lines: vec![(3, true), (4, false)] },
        Op::SetDefaultSize { sheet: 1, axis: Axis::Cols, size: 12.5 },
        Op::SetStyles { sheet: 0, cells: cells(&[(1, 2, r##"{"b":1,"fill":"#FFC000"}"##), (0, 0, "")]) },
        Op::Merge { sheet: 0, area: (0, 0, 1, 3) },
        Op::Unmerge { sheet: 0, areas: vec![(0, 0, 1, 3), (5, 5, 9, 5)] },
        Op::SetMerges { sheet: 0, merges: vec![(0, 0, 1, 3)] },
        Op::SetMerges { sheet: 2, merges: Vec::new() },
        Op::SetFrozen { sheet: 1, rows: 1, cols: 0 },
        cond(0, r##"[{"sqref":"A1:A10 C3","type":"cellIs","op":"between","f":["1","$B$2"],"fmt":{"fill":"#FFC7CE","b":0},"stop":true}]"##),
        cond(1, "[]"),
        Op::RestoreSheets { sheets: vec![SheetInfo { id: 0, name: "Sheet1".into() }, SheetInfo { id: 3, name: "Data".into() }], next: Some(5) },
        Op::RestoreSheets { sheets: vec![SheetInfo { id: 0, name: "Sheet1".into() }], next: None },
        Op::RestoreLog {
            log: vec![
                StructEdit { sheet: 0, axis: Axis::Rows, at: 4, count: 2, insert: true },
                StructEdit { sheet: 3, axis: Axis::Cols, at: 0, count: 1, insert: false },
            ],
        },
        Op::RestoreLog { log: Vec::new() },
        Op::SetValidations { sheet: 1, rules: vec![list_rule((0, 1, 9, 1), "\"Red, \"\"Big\"\"\"")] },
        Op::SetValidations { sheet: 0, rules: Vec::new() },
        Op::RestoreNames { names: vec![Name { name: "Fruits".into(), sheet: None, formula: "Data!$A$1:$A$3".into() }, Name { name: "Mine".into(), sheet: Some(2), formula: "$B$1".into() }] },
    ]
}

/// A dropdown on `area` listing `formula1`.
fn list_rule(area: (u32, u32, u32, u32), formula1: &str) -> Rule {
    Rule { sqref: vec![area], kind: "list".into(), formula1: formula1.into(), show_error: true, ..Rule::default() }
}

#[test]
fn every_operation_round_trips_through_json() {
    for op in every_op() {
        let json = op.to_json();
        assert!(json.starts_with(&format!("{{\"v\":{VERSION},\"op\":\"")), "{json}");
        assert!(Json::parse(&json).is_ok(), "valid JSON: {json}");
        assert_eq!(Op::from_json(&json).unwrap(), op, "{json}");
    }
    let all = every_op();
    assert_eq!(Op::list_from_json(&list_to_json(&all)).unwrap(), all);
}

#[test]
fn json_shapes_are_as_documented() {
    let samples = [
        (Op::SetCells { sheet: 0, cells: cells(&[(1, 2, "=A1")]), infer: false }, r#"{"v":1,"op":"set_cells","sheet":0,"cells":[[1,2,"=A1"]],"infer":false}"#),
        (rows(0, 4, 2, true), r#"{"v":1,"op":"insert","sheet":0,"axis":"rows","at":4,"count":2}"#),
        (
            Op::SetSizes { sheet: 0, axis: Axis::Cols, sizes: vec![(2, Some(20.5)), (3, None)] },
            r#"{"v":1,"op":"set_sizes","sheet":0,"axis":"cols","sizes":[[2,20.5],[3,null]]}"#,
        ),
        (
            Op::RestoreLog { log: vec![StructEdit { sheet: 0, axis: Axis::Rows, at: 4, count: 2, insert: true }] },
            r#"{"v":1,"op":"restore_log","log":[[0,"rows","insert",4,2]]}"#,
        ),
    ];
    for (op, json) in samples {
        assert_eq!(op.to_json(), json);
    }
}

#[test]
fn reading_accepts_any_key_order_spacing_and_extra_fields() {
    let text = " {\n \"cells\" : [ [ 0 , 0 , \"x\" ] ] , \"sheet\":0, \"note\": {\"by\": [1, 2.5e3, null]}, \"op\":\"set_cells\", \"v\":1.0 } ";
    assert_eq!(Op::from_json(text).unwrap(), Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "x")]), infer: false });
    let escaped = r#"{"v":1,"op":"add_sheet","id":1,"name":"caf\u00e9 \ud83d\ude00 \/ \"q\""}"#;
    assert_eq!(Op::from_json(escaped).unwrap(), Op::AddSheet { id: 1, name: "café 😀 / \"q\"".into() });
}

#[test]
fn unknown_versions_are_rejected() {
    for text in [
        r#"{"v":2,"op":"move_sheet","id":0,"to":1}"#,
        r#"{"v":0,"op":"move_sheet","id":0,"to":1}"#,
        r#"{"v":1.5,"op":"move_sheet","id":0,"to":1}"#,
        r#"{"v":"1","op":"move_sheet","id":0,"to":1}"#,
        r#"{"op":"move_sheet","id":0,"to":1}"#,
    ] {
        let err = Op::from_json(text).unwrap_err();
        assert!(err.contains("version") || err.contains("\"v\""), "{text}: {err}");
    }
    assert!(Op::list_from_json(r#"[{"v":1,"op":"move_sheet","id":0,"to":1},{"v":9,"op":"move_sheet","id":0,"to":1}]"#).is_err());
}

#[test]
fn malformed_operations_are_rejected() {
    for text in [
        r#"{"v":1,"op":"paint","sheet":0}"#,
        r#"{"v":1,"sheet":0}"#,
        r#"{"v":1,"op":"set_cells","sheet":0}"#,
        r#"{"v":1,"op":"set_cells","sheet":-1,"cells":[]}"#,
        r#"{"v":1,"op":"set_cells","sheet":0.5,"cells":[]}"#,
        r#"{"v":1,"op":"set_cells","sheet":4294967296,"cells":[]}"#,
        r#"{"v":1,"op":"set_cells","sheet":0,"cells":[[0,0]]}"#,
        r#"{"v":1,"op":"set_cells","sheet":0,"cells":[[0,0,5]]}"#,
        r#"{"v":1,"op":"set_cells","sheet":0,"cells":[],"infer":"yes"}"#,
        r#"{"v":1,"op":"insert","sheet":0,"axis":"diagonal","at":0,"count":1}"#,
        r#"{"v":1,"op":"set_hidden","sheet":0,"axis":"rows","lines":[[0,1]]}"#,
        r#"{"v":1,"op":"set_sizes","sheet":0,"axis":"rows","sizes":[[0,"big"]]}"#,
        r#"{"v":1,"op":"restore_log","log":[[0,"rows","move",0,1]]}"#,
        r#"[{"v":1,"op":"move_sheet","id":0,"to":1}]"#,
    ] {
        assert!(Op::from_json(text).is_err(), "{text}");
    }
}

#[test]
fn the_json_reader_rejects_what_json_does() {
    for text in [
        "", "{", "[1,]", "{\"a\":1,}", "01", "1.", ".5", "-", "1e", "+1", "NaN", "1e400", "'x'", "\"\\x\"", "\"a\nb\"",
        "\"\\ud83d\"", "\"\\ude00\"", "\"\\u12\"", "\"\\u+123\"", "tru", "nul", "[1] 2", "{1:2}",
    ] {
        assert!(Json::parse(text).is_err(), "{text:?} should be rejected");
    }
    assert!(Json::parse(&"[".repeat(65).to_string()).is_err(), "nesting is bounded");
    let deep = format!("{}{}", "[".repeat(60), "]".repeat(60));
    assert!(Json::parse(&deep).is_ok());
    assert_eq!(Json::parse(" -0.25e+2 ").unwrap(), Json::Num(-25.0));
    assert_eq!(Json::parse("\"\"").unwrap(), Json::Str(String::new()));
}

// ---- Concurrent edits ----------------------------------------------------------

/// Two sheets with values, formulas reading across rows and sheets, formats
/// and a height on row 3, so every kind of edit has something to move.
fn base() -> Vec<Op> {
    vec![
        Op::AddSheet { id: 1, name: "Data".into() },
        Op::SetCells {
            sheet: 1,
            cells: cells(&[(0, 0, "1"), (1, 0, "2"), (2, 0, "3"), (3, 0, "4"), (4, 0, "5"), (5, 0, "6"), (2, 1, "=A3*10")]),
            infer: false,
        },
        Op::SetCells {
            sheet: 0,
            cells: cells(&[
                (0, 0, "10"),
                (1, 0, "20"),
                (2, 0, "30"),
                (3, 0, "40"),
                (4, 0, "50"),
                (6, 0, "=SUM(A1:A5)"),
                (7, 0, "=A3+Data!A4"),
                (2, 2, "=A4&\"!\""),
                (7, 3, "=SUM(Data!A1:A6)"),
            ]),
            infer: false,
        },
        Op::SetFormats { sheet: 0, cells: cells(&[(2, 0, "0.00"), (6, 0, "$#,##0")]) },
        Op::SetSizes { sheet: 0, axis: Axis::Rows, sizes: vec![(2, Some(25.0)), (4, Some(30.0))] },
        Op::SetHidden { sheet: 0, axis: Axis::Cols, lines: vec![(5, true)] },
        Op::SetStyles { sheet: 0, cells: cells(&[(2, 0, r#"{"b":1}"#), (4, 0, r#"{"i":1}"#)]) },
        Op::Merge { sheet: 0, area: (2, 2, 3, 3) },
        Op::Merge { sheet: 0, area: (10, 0, 10, 2) },
        Op::SetFrozen { sheet: 0, rows: 3, cols: 1 },
        Op::SetFilter { sheet: 0, filter: Some(filter_on((0, 0, 8, 1), vec![2, 4])) },
        // A dropdown on B2:B5 listing Data's first column, and a bound on A3:A5 read from A1.
        Op::SetValidations {
            sheet: 0,
            rules: vec![
                list_rule((1, 1, 4, 1), "Data!$A$2:$A$4"),
                Rule { sqref: vec![(2, 0, 4, 0)], kind: "whole".into(), operator: "lessThan".into(), formula1: "$A$1*C3".into(), ..Rule::default() },
            ],
        },
        cond(0, r##"[{"sqref":"A1:A5","type":"expression","f":["A1>Data!$A$3"],"fmt":{"fill":"#FFC7CE"}},{"sqref":"A1:A8","type":"colorScale","cfvo":[{"t":"min"},{"t":"max"}],"colors":["#F8696B","#63BE7B"]}]"##),
    ]
}

/// A filter keeping some values of its first column, hiding `rows`.
fn filter_on(area: (u32, u32, u32, u32), rows: Vec<u32>) -> xlsx_base_engine::filter::AutoFilter {
    let col = xlsx_base_engine::filter::FilterColumn { col: 0, values: Some(vec!["33".into(), "new".into()]), blanks: true, xml: None };
    xlsx_base_engine::filter::AutoFilter { area, columns: vec![col], rows }
}

/// Edits a client may make before the server has confirmed them.
fn local_edits() -> Vec<Vec<Op>> {
    let c = |sheet, items: &[(u32, u32, &str)]| Op::SetCells { sheet, cells: cells(items), infer: false };
    vec![
        vec![c(0, &[(2, 0, "33")])],
        vec![c(0, &[(3, 0, "=A3*2"), (9, 0, "=SUM(A1:A8)")])],
        vec![c(0, &[(8, 1, "=Data!A3+Data!A5")])],
        vec![c(1, &[(3, 0, "400"), (6, 0, "=A3")])],
        vec![Op::SetFormats { sheet: 0, cells: cells(&[(2, 0, "0%"), (3, 0, "0.0")]) }],
        vec![rows(0, 3, 2, true)],
        vec![rows(0, 2, 1, true)],
        vec![rows(0, 1, 3, false)],
        vec![rows(0, 0, 6, false)],
        vec![rows(0, 5, 1, true)],
        vec![rows(0, 1, 1, true)],
        vec![rows(0, 4, 3, false)],
        vec![rows(0, 1, 1, false)],
        vec![rows(1, 2, 1, false)],
        vec![cols(0, 0, 1, true)],
        vec![cols(0, 2, 1, false)],
        vec![Op::SetSizes { sheet: 0, axis: Axis::Rows, sizes: vec![(2, Some(40.0)), (3, None)] }],
        vec![Op::SetHidden { sheet: 0, axis: Axis::Rows, lines: vec![(3, true), (4, true)] }],
        vec![Op::SetDefaultSize { sheet: 0, axis: Axis::Rows, size: 16.0 }],
        vec![Op::SetStyles { sheet: 0, cells: cells(&[(2, 0, r#"{"u":1}"#), (3, 0, r#"{"b":1}"#), (4, 0, "")]) }],
        vec![Op::Merge { sheet: 0, area: (3, 2, 4, 3) }],
        vec![Op::Merge { sheet: 0, area: (0, 0, 5, 0) }],
        vec![Op::Merge { sheet: 1, area: (0, 0, 0, 1) }],
        vec![Op::Unmerge { sheet: 0, areas: vec![(2, 2, 3, 3)] }],
        vec![Op::Unmerge { sheet: 0, areas: vec![(2, 2, 3, 3), (10, 0, 10, 2)] }, Op::Merge { sheet: 0, area: (2, 1, 2, 2) }],
        vec![Op::SetFrozen { sheet: 0, rows: 0, cols: 0 }],
        vec![Op::SetFrozen { sheet: 0, rows: 5, cols: 0 }],
        vec![Op::SetFilter { sheet: 0, filter: None }],
        vec![Op::SetFilter { sheet: 0, filter: Some(filter_on((1, 0, 9, 2), vec![3, 6, 7])) }],
        vec![Op::SetValidations { sheet: 0, rules: vec![list_rule((3, 2, 6, 3), "\"a,b\""), list_rule((0, 4, 0, 4), "$A$1:$A$3")] }],
        vec![Op::SetValidations { sheet: 0, rules: Vec::new() }],
        vec![Op::SetValidations { sheet: 1, rules: vec![list_rule((0, 1, 5, 1), "Sheet1!$A$2:$A$4")] }],
        vec![cond(0, r##"[{"sqref":"A2:A6","type":"top10","rank":2,"fmt":{"b":1}}]"##)],
        vec![cond(0, "[]")],
        vec![cond(1, r##"[{"sqref":"A1:A6","type":"cellIs","op":"greaterThan","f":["Sheet1!$A$2"],"fmt":{"color":"#9C0006"}}]"##)],
        // Several at once, each made after the one before.
        vec![rows(0, 3, 1, true), c(0, &[(3, 0, "new"), (4, 0, "=A4+A5")]), rows(0, 0, 1, false)],
        vec![rows(0, 2, 2, false), rows(0, 2, 1, true), c(0, &[(2, 0, "=SUM(A1:A4)")])],
        vec![cols(0, 0, 2, true), rows(1, 0, 1, true), c(1, &[(0, 0, "=Sheet1!C3")])],
    ]
}

/// What the server may order first: anything a client may do, plus sheet operations.
fn server_edits() -> Vec<Vec<Op>> {
    let mut out = local_edits();
    out.extend([
        vec![Op::RenameSheet { id: 1, from: "Data".into(), name: "Q1 Sales".into() }],
        vec![Op::DeleteSheet { id: 1, name: "Data".into() }],
        vec![Op::MoveSheet { id: 1, to: 0 }],
        vec![Op::AddSheet { id: 2, name: "Extra".into() }],
        vec![Op::RenameSheet { id: 1, from: "Data".into(), name: "Q1".into() }, rows(1, 0, 2, true)],
    ]);
    out
}

/// The server applies `theirs` then `mine` rebased; the client already applied
/// `mine` and applies `theirs` rebased. Both must end up the same.
fn converges(mine: &[Op], theirs: &[Op]) {
    // Each side sends its edits settled, as made against the shared base.
    let settle = |ops: &[Op]| {
        let mut wb = build(&base());
        ops.iter().flat_map(|op| wb.apply_settled(op).unwrap_or_else(|e| panic!("{op:?}: {e}")).0).collect::<Vec<Op>>()
    };
    let (mine, theirs) = (&settle(mine)[..], &settle(theirs)[..]);
    let mut server = build(&base());
    for op in theirs {
        server.apply(op).unwrap();
    }
    let (mine2, theirs2) = rebase(mine, theirs, &|n| server.sheet_id(n)).unwrap_or_else(|e| panic!("{mine:?} over {theirs:?}: {e}"));
    for op in &mine2 {
        server.apply(op).unwrap_or_else(|e| panic!("server: {op:?} ({mine:?} over {theirs:?}): {e}"));
    }
    let mut client = build(&base());
    for op in mine.iter().chain(&theirs2) {
        client.apply(op).unwrap_or_else(|e| panic!("client: {op:?} ({theirs:?} over {mine:?}): {e}"));
    }
    assert_eq!(state(&server), state(&client), "mine {mine:?}\ntheirs {theirs:?}\nmine' {mine2:?}\ntheirs' {theirs2:?}");
    assert_eq!(log_map(&server), log_map(&client), "logs: mine {mine:?} theirs {theirs:?}");
}

#[test]
fn concurrent_edits_converge_whichever_order_they_land() {
    for theirs in server_edits() {
        for mine in local_edits() {
            converges(&mine, &theirs);
        }
    }
}

#[test]
fn two_people_typing_in_one_cell_the_later_wins() {
    let mine = vec![Op::SetCells { sheet: 0, cells: cells(&[(2, 0, "mine"), (2, 1, "only mine")]), infer: false }];
    let theirs = vec![Op::SetCells { sheet: 0, cells: cells(&[(2, 0, "theirs")]), infer: false }];
    let (mine2, theirs2) = rebase(&mine, &theirs, &|_| None).unwrap();
    assert_eq!(mine2, mine, "the server orders mine last, so it stands");
    assert_eq!(theirs2, Vec::<Op>::new(), "the client, holding mine, skips the cell mine overwrites");
}

#[test]
fn an_edit_below_an_insert_follows_its_cell() {
    let mine = vec![Op::SetCells { sheet: 0, cells: cells(&[(5, 0, "=A3+A9"), (0, 0, "top")]), infer: false }];
    let theirs = vec![rows(0, 2, 3, true)];
    let (mine2, theirs2) = rebase(&mine, &theirs, &|_| None).unwrap();
    assert_eq!(mine2, vec![Op::SetCells { sheet: 0, cells: cells(&[(8, 0, "=A6+A12"), (0, 0, "top")]), infer: false }]);
    assert_eq!(theirs2, theirs);
    // An edit in rows someone deleted goes with them, and references into them break.
    let (mine3, _) = rebase(&mine, &[rows(0, 4, 2, false)], &|_| None).unwrap();
    assert_eq!(mine3, vec![Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "top")]), infer: false }]);
    let (mine4, _) = rebase(&[Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "=A5")]), infer: false }], &[rows(0, 4, 2, false)], &|_| None).unwrap();
    assert_eq!(mine4, vec![Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "=#REF!")]), infer: false }]);
}

#[test]
fn a_formula_typed_during_a_rename_uses_the_new_name() {
    let mine = vec![Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "=Data!A1+data!B2")]), infer: false }];
    let theirs = vec![Op::RenameSheet { id: 1, from: "Data".into(), name: "Q1 Sales".into() }];
    let (mine2, _) = rebase(&mine, &theirs, &|_| None).unwrap();
    assert_eq!(mine2, vec![Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "='Q1 Sales'!A1+'Q1 Sales'!B2")]), infer: false }]);
}

#[test]
fn edits_on_a_deleted_sheet_are_dropped() {
    let mine = vec![
        Op::SetCells { sheet: 1, cells: cells(&[(0, 0, "lost")]), infer: false },
        rows(1, 0, 1, true),
        Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "=Data!A1*2")]), infer: false },
    ];
    let theirs = vec![Op::DeleteSheet { id: 1, name: "Data".into() }];
    let (mine2, theirs2) = rebase(&mine, &theirs, &|_| None).unwrap();
    assert_eq!(mine2, vec![Op::SetCells { sheet: 0, cells: cells(&[(0, 0, "=#REF!*2")]), infer: false }]);
    assert_eq!(theirs2, theirs, "the delete still applies on the client");
}

#[test]
fn a_delete_takes_rows_inserted_inside_it_at_the_same_moment() {
    // Rows 3-6 deleted while two rows went in before row 5: ordered after the
    // insert, the delete takes the new rows too (3-8).
    let (mine2, theirs2) = rebase(&[rows(0, 2, 4, false)], &[rows(0, 4, 2, true)], &|_| None).unwrap();
    assert_eq!(mine2, vec![rows(0, 2, 6, false)]);
    assert_eq!(theirs2, Vec::<Op>::new(), "the insert, ordered after the delete, goes");
    // Inserting at either edge of the deleted rows isn't inside them: it stays.
    let (_, before) = rebase(&[rows(0, 2, 4, false)], &[rows(0, 2, 1, true)], &|_| None).unwrap();
    assert_eq!(before, vec![rows(0, 2, 1, true)]);
    let (_, after) = rebase(&[rows(0, 2, 4, false)], &[rows(0, 6, 1, true)], &|_| None).unwrap();
    assert_eq!(after, vec![rows(0, 2, 1, true)]);
    // What someone typed in the new rows goes with them, on every copy.
    let typed = vec![rows(0, 4, 1, true), Op::SetCells { sheet: 0, cells: cells(&[(4, 0, "new")]), infer: false }];
    let (_, theirs3) = rebase(&[rows(0, 2, 4, false)], &typed, &|_| None).unwrap();
    assert_eq!(theirs3, Vec::<Op>::new());
}

#[test]
fn sheet_clashes_resolve_on_the_server() {
    let wb = build(&[Op::AddSheet { id: 1, name: "Sheet2".into() }]);
    let resolve = |n: &str| wb.sheet_id(n);
    // Two people add a sheet at once: the later gets the next id and a free name.
    let (mine, _) = rebase(&[Op::AddSheet { id: 1, name: "Sheet2".into() }], &[Op::AddSheet { id: 1, name: "Sheet2".into() }], &resolve).unwrap();
    assert_eq!(mine, vec![Op::AddSheet { id: 2, name: "Sheet2 (2)".into() }]);
    // Two renames of one sheet: the later wins, renaming from the earlier's name.
    let a = Op::RenameSheet { id: 1, from: "Sheet2".into(), name: "A".into() };
    let b = Op::RenameSheet { id: 1, from: "Sheet2".into(), name: "B".into() };
    assert_eq!(rebase(&[b], std::slice::from_ref(&a), &resolve).unwrap().0, vec![Op::RenameSheet { id: 1, from: "A".into(), name: "B".into() }]);
    // Two sheets renamed to one name: the later rename is refused.
    let other = Op::RenameSheet { id: 0, from: "Sheet1".into(), name: "a".into() };
    assert_eq!(rebase(&[other], &[a], &resolve).unwrap().0, Vec::<Op>::new());
    // Only cell, format, line and row/column edits are applied before the server answers.
    assert!(Op::SetCells { sheet: 0, cells: Vec::new(), infer: false }.optimistic());
    assert!(rows(0, 0, 1, true).optimistic());
    assert!(!Op::AddSheet { id: 2, name: "x".into() }.optimistic());
    assert!(!Op::MoveSheet { id: 0, to: 1 }.optimistic());
}

#[test]
fn a_restore_cant_be_rebased_over() {
    let restore = Op::RestoreSheets { sheets: vec![SheetInfo { id: 0, name: "Sheet1".into() }], next: None };
    assert!(rebase(&[rows(0, 0, 1, true)], &[restore], &|_| None).is_err());
}

#[test]
fn of_two_overlapping_merges_the_later_stands() {
    let mine = vec![Op::Merge { sheet: 0, area: (0, 0, 1, 1) }];
    let theirs = vec![Op::Merge { sheet: 0, area: (1, 1, 2, 2) }];
    let (mine2, theirs2) = rebase(&mine, &theirs, &|_| None).unwrap();
    assert_eq!(mine2, mine, "ordered last on the server, mine replaces theirs");
    assert_eq!(theirs2, Vec::<Op>::new(), "the client, holding mine, doesn't apply theirs over it");
    // Merges that don't overlap both stand.
    let (_, theirs3) = rebase(&mine, &[Op::Merge { sheet: 0, area: (5, 5, 6, 6) }], &|_| None).unwrap();
    assert_eq!(theirs3.len(), 1);
}

#[test]
fn a_merge_made_during_someone_elses_insert_survives() {
    let mut wb = build(&base());
    let (insert, _) = wb.apply_settled(&rows(0, 0, 1, true)).unwrap();
    assert!(insert.iter().any(|op| matches!(op, Op::SetMerges { .. })), "{insert:?}");
    let mine = vec![Op::Merge { sheet: 0, area: (20, 0, 21, 1) }];
    let (mine2, theirs2) = rebase(&mine, &insert, &|_| None).unwrap();
    assert_eq!(mine2, vec![Op::Merge { sheet: 0, area: (21, 0, 22, 1) }], "moved down a row");
    // The settled list the client applies after its own merge keeps that merge.
    let mut client = build(&base());
    for op in mine.iter().chain(&theirs2) {
        client.apply(op).unwrap();
    }
    assert!(client.merges(0).contains(&(21, 0, 22, 1)), "{:?}", client.merges(0));
}

#[test]
fn a_restored_workbook_never_reuses_a_deleted_sheets_id() {
    let mut wb = Workbook::new();
    let data = wb.add_sheet("Data").unwrap();
    wb.delete_sheet(data).unwrap();
    let mut copy = Workbook::new();
    for op in snapshot(&wb) {
        copy.apply(&op).unwrap();
    }
    assert_eq!(copy.add_sheet("New").unwrap(), data + 1, "id {data} belonged to the deleted sheet");
}

/// Found by the multiplayer fuzz tests (web/src/sync.test.ts, seed 93,
/// shrunk). Three people: one types `=SUM(B1:E1)`, one inserts a column at
/// E, one deletes D:E, none having seen the others. When a delete kept the
/// lines inserted inside it, the server's order widened the range over the
/// new column (B1:D1) while the deleter's copy had already shrunk it past
/// that point (B1:C1). A delete now takes those lines too, so both say B1:C1.
#[test]
fn an_insert_inside_a_concurrent_delete_widens_ranges_the_same_on_every_copy() {
    let formula = Op::SetCells { sheet: 0, cells: cells(&[(5, 0, "=SUM(B1:E1)")]), infer: false };
    let (insert, delete) = (cols(0, 4, 1, true), cols(0, 3, 2, false));
    let lookup = Workbook::new();
    let names = |n: &str| lookup.sheet_id(n);
    let mut server = Workbook::new();
    server.apply(&formula).unwrap();
    server.apply(&insert).unwrap();
    let (delete2, _) = rebase(std::slice::from_ref(&delete), &[formula.clone(), insert.clone()], &names).unwrap();
    for op in &delete2 {
        server.apply(op).unwrap();
    }
    let mut client = Workbook::new();
    client.apply(&delete).unwrap();
    let (mine, formula2) = rebase(std::slice::from_ref(&delete), std::slice::from_ref(&formula), &names).unwrap();
    for op in &formula2 {
        client.apply(op).unwrap();
    }
    let (_, insert2) = rebase(&mine, std::slice::from_ref(&insert), &names).unwrap();
    for op in &insert2 {
        client.apply(op).unwrap();
    }
    assert_eq!(client.input(0, 5, 0), server.input(0, 5, 0));
}

/// Three people's edits, each made without seeing the others: the server
/// orders `a`, then `b` (rebased over `a`), then `mine`; the client holding
/// `mine` applies it first, then `a` and `b` as they arrive, each rebased
/// over what it still holds. Pairs are covered above; some cases need three.
fn converges3(mine: &[Op], a: &[Op], b: &[Op]) {
    let settle = |ops: &[Op]| {
        let mut wb = build(&base());
        ops.iter().flat_map(|op| wb.apply_settled(op).unwrap_or_else(|e| panic!("{op:?}: {e}")).0).collect::<Vec<Op>>()
    };
    let (mine, a, b) = (settle(mine), settle(a), settle(b));
    let mut server = build(&base());
    let names = |w: &Workbook, n: &str| w.sheet_id(n);
    for op in &a {
        server.apply(op).unwrap();
    }
    let (b1, _) = rebase(&b, &a, &|n| names(&server, n)).unwrap();
    for op in &b1 {
        server.apply(op).unwrap();
    }
    let ordered: Vec<Op> = a.iter().chain(&b1).cloned().collect();
    let (mine1, _) = rebase(&mine, &ordered, &|n| names(&server, n)).unwrap();
    for op in &mine1 {
        server.apply(op).unwrap_or_else(|e| panic!("server {op:?}: {e}"));
    }
    let mut client = build(&base());
    for op in &mine {
        client.apply(op).unwrap();
    }
    let (held, a2) = rebase(&mine, &a, &|n| names(&client, n)).unwrap();
    for op in &a2 {
        client.apply(op).unwrap_or_else(|e| panic!("client {op:?}: {e}"));
    }
    let (_, b2) = rebase(&held, &b1, &|n| names(&client, n)).unwrap();
    for op in &b2 {
        client.apply(op).unwrap_or_else(|e| panic!("client {op:?}: {e}"));
    }
    assert_eq!(state(&server), state(&client), "mine {mine:?}\na {a:?}\nb {b:?}");
}

#[test]
fn three_way_edits_converge() {
    let c = |items: &[(u32, u32, &str)]| Op::SetCells { sheet: 0, cells: cells(items), infer: false };
    let edits: Vec<Vec<Op>> = vec![
        vec![c(&[(9, 0, "=SUM(A2:A5)")])],
        vec![c(&[(9, 1, "=SUM(A1:D1)+A3")])],
        vec![c(&[(4, 0, "55")])],
        vec![rows(0, 2, 1, true)],
        vec![rows(0, 3, 2, true)],
        vec![rows(0, 1, 3, false)],
        vec![rows(0, 2, 2, false)],
        vec![rows(0, 4, 1, false)],
        vec![cols(0, 1, 1, true)],
        vec![cols(0, 0, 2, false)],
        vec![Op::Merge { sheet: 0, area: (1, 0, 3, 1) }],
    ];
    for mine in &edits {
        for a in &edits {
            for b in &edits {
                converges3(mine, a, b);
            }
        }
    }
}
