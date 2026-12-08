//! Pivot operations: JSON, settling, and convergence when pivot edits and
//! other edits happen at once (the pivot counterpart of tests/ops.rs).

use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::ops::{rebase, snapshot, Op};
use xlsx_base_engine::parse::{Axis, StructEdit};
use xlsx_base_engine::pivot::op::PivotOp;
use xlsx_base_engine::pivot::{Pivot, Source, Summary, ValueField};
use xlsx_base_engine::workbook::{Key, Workbook};

fn cells(items: &[(u32, u32, &str)]) -> Vec<(u32, u32, String)> {
    items.iter().map(|(r, c, s)| (*r, *c, s.to_string())).collect()
}

fn set(sheet: u32, items: &[(u32, u32, &str)]) -> Op {
    Op::SetCells { sheet, cells: cells(items), infer: false }
}

fn rows(sheet: u32, at: u32, count: u32, insert: bool) -> Op {
    Op::Restructure(StructEdit { sheet, axis: Axis::Rows, at, count, insert })
}

fn state(wb: &Workbook) -> String {
    let mut out = format!("sheets {:?}\n", wb.sheets());
    let mut keys: Vec<Key> = wb.inputs().map(|(k, _)| k).chain(wb.formatted_cells().map(|(k, _)| k)).collect();
    keys.sort_unstable();
    keys.dedup();
    for (s, r, c) in keys {
        out += &format!("{s}:{r}:{c} {:?} [{}] {:?}\n", wb.input(s, r, c), wb.format_code(s, r, c), wb.value(s, r, c));
    }
    for p in wb.pivots() {
        out += &p.to_json();
        out.push('\n');
    }
    out
}

fn build(ops: &[Op]) -> Workbook {
    let mut wb = Workbook::new();
    for op in ops {
        wb.apply(op).unwrap_or_else(|e| panic!("{op:?}: {e}"));
    }
    wb
}

fn model(wb: &Workbook, rows: Vec<usize>, cols: Vec<usize>) -> Pivot {
    let mut p = wb.new_pivot(1, (2, 0), Source { sheet: 0, area: Some((0, 0, 6, 2)), name: None }).unwrap();
    p.name = "Sales".into();
    p.rows = rows;
    p.cols = cols;
    p.values = vec![ValueField { field: 2, summary: Summary::Sum, name: "Sum of Amount".into(), format: None }];
    p
}

/// Data on sheet 0, a pivot of it on sheet 1 at A3.
fn base() -> Vec<Op> {
    let mut ops = vec![
        Op::AddSheet { id: 1, name: "Pivot".into() },
        set(
            0,
            &[
                (0, 0, "Region"),
                (0, 1, "Kind"),
                (0, 2, "Amount"),
                (1, 0, "East"),
                (1, 1, "a"),
                (1, 2, "1"),
                (2, 0, "West"),
                (2, 1, "b"),
                (2, 2, "2"),
                (3, 0, "East"),
                (3, 1, "b"),
                (3, 2, "4"),
                (4, 0, "North"),
                (4, 1, "a"),
                (4, 2, "8"),
                (5, 0, "West"),
                (5, 1, "a"),
                (5, 2, "16"),
                (6, 0, "South"),
                (6, 1, "b"),
                (6, 2, "32"),
            ],
        ),
        set(1, &[(0, 4, "note"), (12, 0, "below")]),
    ];
    let wb = build(&ops);
    ops.push(Op::Pivot(PivotOp::Create { pivot: model(&wb, vec![0], vec![]), output: None }));
    ops
}

fn base_book() -> Workbook {
    build(&base())
}

fn local_edits() -> Vec<Vec<Op>> {
    let wb = base_book();
    let p = wb.pivot(1, "Sales").unwrap().clone();
    let mut by_kind = p.clone();
    by_kind.rows = vec![1];
    let mut wide = p.clone();
    wide.cols = vec![1];
    let mut filtered = p.clone();
    filtered.fields[0].hidden = vec![0, 1];
    vec![
        vec![Op::Pivot(PivotOp::Set { pivot: by_kind, output: None })],
        vec![Op::Pivot(PivotOp::Set { pivot: wide, output: None })],
        vec![Op::Pivot(PivotOp::Set { pivot: filtered, output: None })],
        vec![set(0, &[(1, 2, "100"), (7, 0, "East"), (6, 0, "East")]), Op::Pivot(PivotOp::Refresh { sheet: 1, name: "Sales".into() })],
        vec![Op::Pivot(PivotOp::Refresh { sheet: 1, name: "Sales".into() })],
        vec![Op::Pivot(PivotOp::Delete { sheet: 1, name: "Sales".into() })],
        vec![set(0, &[(2, 2, "50")])],
        vec![set(1, &[(10, 3, "typed"), (0, 5, "x")])],
        vec![Op::SetFormats { sheet: 1, cells: cells(&[(10, 3, "0.0"), (3, 1, "0%")]) }],
        vec![rows(1, 0, 2, true)],
        vec![rows(1, 4, 1, true)],
        vec![rows(1, 3, 2, false)],
        vec![rows(1, 0, 20, false)],
        vec![rows(0, 2, 1, true)],
        vec![rows(0, 1, 2, false)],
        vec![Op::Restructure(StructEdit { sheet: 1, axis: Axis::Cols, at: 0, count: 1, insert: true })],
    ]
}

fn server_edits() -> Vec<Vec<Op>> {
    let wb = base_book();
    let mut out = local_edits();
    let mut other = model(&wb, vec![1], vec![]);
    other.name = "Other".into();
    other.anchor = (10, 3);
    other.table = (10, 3, 10, 3);
    out.extend([
        vec![Op::Pivot(PivotOp::Create { pivot: other, output: None })],
        vec![Op::DeleteSheet { id: 0, name: "Sheet1".into() }],
        vec![Op::RenameSheet { id: 0, from: "Sheet1".into(), name: "Data".into() }],
    ]);
    out
}

fn converges(mine: &[Op], theirs: &[Op]) {
    let settle = |ops: &[Op]| {
        let mut wb = base_book();
        ops.iter().flat_map(|op| wb.apply_settled(op).unwrap_or_else(|e| panic!("{op:?}: {e}")).0).collect::<Vec<Op>>()
    };
    let (mine, theirs) = (&settle(mine)[..], &settle(theirs)[..]);
    // Settled operations survive JSON.
    for op in mine.iter().chain(theirs) {
        assert_eq!(&Op::from_json(&op.to_json()).unwrap(), op);
    }
    let mut server = base_book();
    for op in theirs {
        server.apply(op).unwrap();
    }
    let (mine2, theirs2) = rebase(mine, theirs, &|n| server.sheet_id(n)).unwrap_or_else(|e| panic!("{mine:?} over {theirs:?}: {e}"));
    for op in &mine2 {
        server.apply(op).unwrap_or_else(|e| panic!("server: {op:?}\n(mine {mine:?}\nover {theirs:?}): {e}"));
    }
    let mut client = base_book();
    for op in mine.iter().chain(&theirs2) {
        client.apply(op).unwrap_or_else(|e| panic!("client: {op:?}\n(theirs {theirs:?}\nover {mine:?}): {e}"));
    }
    assert_eq!(state(&server), state(&client), "mine {mine:?}\ntheirs {theirs:?}\nmine' {mine2:?}\ntheirs' {theirs2:?}");
}

#[test]
fn concurrent_pivot_edits_converge() {
    for theirs in server_edits() {
        for mine in local_edits() {
            converges(&mine, &theirs);
        }
    }
}

#[test]
fn a_refresh_is_sent_with_what_it_showed() {
    let mut wb = base_book();
    let (sent, _) = wb.apply_settled(&Op::Pivot(PivotOp::Refresh { sheet: 1, name: "Sales".into() })).unwrap();
    let [Op::Pivot(PivotOp::Set { pivot, output: Some(out) })] = &sent[..] else { panic!("{sent:?}") };
    assert_eq!(pivot.name, "Sales");
    assert!(out.cells.iter().any(|c| c.2 == "Grand Total"));
    // Creating waits for the server; changes and refreshes don't.
    assert!(!Op::Pivot(PivotOp::Create { pivot: pivot.clone(), output: None }).optimistic());
    assert!(sent[0].optimistic());
}

#[test]
fn json_shapes() {
    let op = Op::Pivot(PivotOp::Delete { sheet: 1, name: "Sales".into() });
    assert_eq!(op.to_json(), r#"{"v":1,"op":"delete_pivot","sheet":1,"name":"Sales"}"#);
    let op = Op::Pivot(PivotOp::Refresh { sheet: 1, name: "Sales".into() });
    assert_eq!(op.to_json(), r#"{"v":1,"op":"refresh_pivot","sheet":1,"name":"Sales"}"#);
    let wb = base_book();
    let create = Op::Pivot(PivotOp::Create { pivot: wb.pivots()[0].clone(), output: None });
    assert_eq!(Op::from_json(&create.to_json()).unwrap(), create);
}

#[test]
fn snapshots_carry_pivots() {
    let wb = base_book();
    let again = build(&snapshot(&wb));
    assert_eq!(state(&again), state(&wb));
    // Typing into the restored pivot is still refused.
    let mut again = again;
    assert!(again.apply(&set(1, &[(3, 1, "9")])).is_err());
}
