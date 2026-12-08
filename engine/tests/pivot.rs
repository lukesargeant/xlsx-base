//! Pivot tables: grouping and layout as Excel 2007+ shows them, refresh,
//! typing over them, and inserts and deletes around them.

use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::ops::Op;
use xlsx_base_engine::pivot::{Layout, Pivot, Source, Sort, Summary, ValueField};
use xlsx_base_engine::value::Value;
use xlsx_base_engine::workbook::Workbook;

/// Region, Product, Sales, Units on sheet 0, rows 1..=6 (headings in row 0).
pub fn sales() -> Workbook {
    let mut wb = Workbook::new();
    let rows = [
        ["Region", "Product", "Sales", "Units"],
        ["East", "Apples", "10", "1"],
        ["West", "Apples", "20", "2"],
        ["east", "Pears", "30", "3"],
        ["West", "Pears", "40", "4"],
        ["North", "Apples", "", "5"],
        ["West", "Apples", "5", "6"],
    ];
    let cells: Vec<(u32, u32, String)> =
        rows.iter().enumerate().flat_map(|(r, row)| row.iter().enumerate().filter(|(_, v)| !v.is_empty()).map(move |(c, v)| (r as u32, c as u32, v.to_string()))).collect();
    wb.set(0, &cells);
    wb.add_sheet("Pivot").unwrap();
    wb
}

pub fn source() -> Source {
    Source { sheet: 0, area: Some((0, 0, 6, 3)), name: None }
}

fn value(p: &Pivot, field: usize, summary: Summary) -> ValueField {
    ValueField { field, summary, name: p.default_value_name(field, summary), format: None }
}

/// The pivot's sheet as text, row by row, from its anchor.
fn grid(wb: &Workbook, sheet: u32, (r0, c0, r1, c1): (u32, u32, u32, u32)) -> Vec<String> {
    (r0..=r1)
        .map(|r| (c0..=c1).map(|c| wb.display(sheet, r, c).text).collect::<Vec<_>>().join("|").trim_end_matches('|').to_string())
        .collect()
}

fn make(wb: &mut Workbook, f: impl FnOnce(&mut Pivot)) -> Pivot {
    let mut p = wb.new_pivot(1, (2, 0), source()).unwrap();
    f(&mut p);
    wb.create_pivot(p.clone()).unwrap();
    wb.pivot(1, &p.name).unwrap().clone()
}

#[test]
fn compact_rows_with_one_value() {
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.rows = vec![0];
        p.values = vec![value(p, 2, Summary::Sum)];
    });
    assert_eq!(p.name, "PivotTable1");
    assert_eq!(
        grid(&wb, 1, p.table),
        // Items are grouped without case ("east" joins "East"), sorted, and
        // a group with no numbers sums to 0.
        ["Row Labels|Sum of Sales", "East|40", "North|0", "West|65", "Grand Total|105"]
    );
    assert_eq!(p.table, (2, 0, 6, 1));
}

#[test]
fn rows_and_columns_with_subtotals() {
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.rows = vec![0, 1];
        p.values = vec![value(p, 3, Summary::Sum)];
    });
    assert_eq!(
        grid(&wb, 1, p.table),
        ["Row Labels|Sum of Units", "East|4", "Apples|1", "Pears|3", "North|5", "Apples|5", "West|12", "Apples|8", "Pears|4", "Grand Total|21"]
    );
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.rows = vec![0];
        p.cols = vec![1];
        p.values = vec![value(p, 2, Summary::Sum)];
    });
    assert_eq!(
        grid(&wb, 1, p.table),
        ["Sum of Sales|Column Labels", "Row Labels|Apples|Pears|Grand Total", "East|10|30|40", "North|0||0", "West|25|40|65", "Grand Total|35|70|105"]
    );
}

#[test]
fn several_values_go_across() {
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.rows = vec![1];
        p.values = vec![value(p, 2, Summary::Sum), value(p, 2, Summary::Count), value(p, 3, Summary::Average)];
    });
    assert_eq!(
        grid(&wb, 1, p.table),
        ["Row Labels|Sum of Sales|Count of Sales|Average of Units", "Apples|35|3|3.5", "Pears|70|2|3.5", "Grand Total|105|5|3.5"]
    );
    // With a column field, the values sit under each item.
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.cols = vec![1];
        p.values = vec![value(p, 2, Summary::Max), value(p, 3, Summary::Min)];
    });
    assert_eq!(
        grid(&wb, 1, p.table),
        ["|Column Labels", "|Apples||Pears||Total Max of Sales|Total Min of Units", "|Max of Sales|Min of Units|Max of Sales|Min of Units", "|20|1|40|3|40|1"]
    );
}

#[test]
fn tabular_layout_puts_fields_in_their_own_columns() {
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.layout = Layout::Tabular;
        p.rows = vec![0, 1];
        p.values = vec![value(p, 3, Summary::Sum)];
    });
    assert_eq!(
        grid(&wb, 1, p.table),
        [
            "Region|Product|Sum of Units",
            "East|Apples|1",
            "|Pears|3",
            "East Total||4",
            "North|Apples|5",
            "North Total||5",
            "West|Apples|8",
            "|Pears|4",
            "West Total||12",
            "Grand Total||21"
        ]
    );
}

#[test]
fn filters_sit_above_and_hide_records() {
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.pages = vec![0];
        p.rows = vec![1];
        p.values = vec![value(p, 2, Summary::Sum)];
        // Only West: East and North are unticked.
        let f = &mut p.fields[0];
        f.hidden = (0..f.items.len() as u32).filter(|&i| !matches!(&f.items[i as usize], xlsx_base_engine::pivot::Item::Text(t) if t == "West")).collect();
    });
    assert_eq!(p.filters, Some((0, 0, 0, 1)));
    assert_eq!(grid(&wb, 1, (0, 0, p.table.2, 1)), ["Region|West", "", "Row Labels|Sum of Sales", "Apples|25", "Pears|40", "Grand Total|65"]);
    // A pivot at the top of a sheet moves down to make room for its filters.
    let mut wb = sales();
    let mut p = wb.new_pivot(1, (0, 0), source()).unwrap();
    p.pages = vec![1, 0];
    p.values = vec![value(&p, 2, Summary::Sum)];
    wb.create_pivot(p).unwrap();
    let p = &wb.pivots()[0];
    assert_eq!((p.anchor, p.filters), ((3, 0), Some((0, 0, 1, 1))));
    assert_eq!(grid(&wb, 1, (0, 0, 4, 1)), ["Product|(All)", "Region|(All)", "", "Sum of Sales", "105"]);
}

#[test]
fn blanks_numbers_and_dates_group_as_excel_does() {
    let mut wb = Workbook::new();
    let cells: Vec<(u32, u32, String)> = [
        (0, 0, "Key"),
        (0, 1, "When"),
        (0, 2, "N"),
        (1, 0, "2"),
        (2, 0, "x"),
        (3, 0, "10"),
        (5, 0, "x"),
        (1, 1, "3/1/2026"),
        (2, 1, "1/1/2026"),
        (3, 1, "3/1/2026"),
        (4, 1, "2/1/2026"),
        (5, 1, "1/1/2026"),
        (1, 2, "1"),
        (2, 2, "1"),
        (3, 2, "1"),
        (4, 2, "1"),
        (5, 2, "1"),
    ]
    .iter()
    .map(|(r, c, v)| (*r, *c, v.to_string()))
    .collect();
    wb.set_typed(0, &cells, true);
    let src = Source { sheet: 0, area: Some((0, 0, 5, 2)), name: None };
    let mut p = wb.new_pivot(0, (0, 5), src.clone()).unwrap();
    p.rows = vec![0];
    p.values = vec![value(&p, 2, Summary::Count)];
    wb.create_pivot(p).unwrap();
    // Numbers before text, numerically; "(blank)" last.
    assert_eq!(grid(&wb, 0, wb.pivots()[0].table), ["Row Labels|Count of N", "2|1", "10|1", "x|2", "(blank)|1", "Grand Total|5"]);
    let mut p = wb.new_pivot(0, (0, 9), src).unwrap();
    p.rows = vec![1];
    p.values = vec![value(&p, 2, Summary::Sum)];
    wb.create_pivot(p).unwrap();
    // Dates are items in date order, shown in the source's format.
    let t = wb.pivots()[1].table;
    assert_eq!(grid(&wb, 0, t), ["Row Labels|Sum of N", "1/1/2026|2", "2/1/2026|1", "3/1/2026|2", "Grand Total|5"]);
    assert_eq!(wb.format_code(0, t.0 + 1, t.1), "m/d/yyyy");
}

#[test]
fn sorting_and_totals_off() {
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.rows = vec![0];
        p.fields[0].sort = Sort::Descending;
        p.grand_row = false;
        p.values = vec![value(p, 3, Summary::CountNums)];
    });
    assert_eq!(grid(&wb, 1, p.table), ["Row Labels|Count of Units", "West|3", "North|1", "East|2"]);
}

#[test]
fn errors_and_averages_follow_excel() {
    let mut wb = sales();
    wb.set(0, &[(3, 2, "=1/0".into())]);
    let p = make(&mut wb, |p| {
        p.rows = vec![0];
        p.values = vec![value(p, 2, Summary::Sum), value(p, 2, Summary::Average), value(p, 2, Summary::Count)];
    });
    assert_eq!(
        grid(&wb, 1, p.table),
        ["Row Labels|Sum of Sales|Average of Sales|Count of Sales", "East|#DIV/0!|#DIV/0!|2", "North|0|#DIV/0!|0", "West|65|21.66666667|3", "Grand Total|#DIV/0!|#DIV/0!|5"]
    );
}

#[test]
fn refresh_picks_up_new_data_and_keeps_item_order() {
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.rows = vec![0];
        p.values = vec![value(p, 2, Summary::Sum)];
    });
    // Excel doesn't follow its source until refreshed.
    wb.set(0, &[(1, 2, "100".into()), (5, 0, "Anywhere".into())]);
    assert_eq!(wb.value(1, 3, 1), Value::Number(40.0));
    wb.refresh_pivot(1, &p.name).unwrap();
    // A new item goes after the known ones (manual order), as in Excel;
    // North has left the data, so it goes.
    assert_eq!(grid(&wb, 1, wb.pivots()[0].table), ["Row Labels|Sum of Sales", "East|130", "West|65", "Anywhere|0", "Grand Total|195"]);
    // When it shrinks, the rows it left are emptied.
    wb.set(0, &[(5, 0, "West".into())]);
    wb.refresh_pivot(1, &p.name).unwrap();
    assert_eq!(wb.pivots()[0].table, (2, 0, 5, 1));
    assert_eq!((wb.input(1, 6, 0), wb.input(1, 6, 1)), (String::new(), String::new()));
}

#[test]
fn typing_over_a_pivot_is_refused() {
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.rows = vec![0];
        p.values = vec![value(p, 2, Summary::Sum)];
    });
    let typing = Op::SetCells { sheet: 1, cells: vec![(3, 1, "7".into())], infer: true };
    assert_eq!(wb.apply(&typing).unwrap_err(), "Cannot change this part of a PivotTable report.");
    assert!(wb.apply(&Op::SetCells { sheet: 1, cells: vec![(3, 5, "7".into())], infer: true }).is_ok());
    // Another pivot can't overlap it.
    let mut q = wb.new_pivot(1, (4, 1), source()).unwrap();
    q.values = vec![value(&q, 2, Summary::Sum)];
    assert!(wb.create_pivot(q).unwrap_err().contains("cannot overlap"));
    // Deleting it empties its cells.
    wb.delete_pivot(1, &p.name).unwrap();
    assert!(wb.inputs().all(|(k, _)| k.0 != 1 || k == (1, 3, 5)));
}

#[test]
fn inserts_and_deletes_move_pivots_and_their_sources() {
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.rows = vec![0];
        p.values = vec![value(p, 2, Summary::Sum)];
    });
    // Rows inserted above the pivot move it; rows inserted inside the source widen it.
    wb.insert_rows(1, 0, 2).unwrap();
    wb.insert_rows(0, 3, 1).unwrap();
    wb.insert_cols(0, 0, 1).unwrap();
    let q = wb.pivot(1, &p.name).unwrap();
    assert_eq!((q.anchor, q.table), ((4, 0), (4, 0, 8, 1)));
    assert_eq!(q.source.area, Some((0, 1, 7, 4)));
    wb.set(0, &[(3, 1, "South".into()), (3, 3, "1".into())]);
    wb.refresh_pivot(1, &p.name).unwrap();
    assert_eq!(grid(&wb, 1, wb.pivots()[0].table)[4], "South|1");
    // Deleting the source's sheet leaves the pivot unable to refresh.
    wb.delete_sheet(0).unwrap();
    assert_eq!(wb.refresh_pivot(1, &p.name).unwrap_err(), "Reference isn't valid.");
    // Deleting all its rows removes it.
    wb.delete_rows(1, 0, 20).unwrap();
    assert!(wb.pivots().is_empty());
}

#[test]
fn models_round_trip_through_json() {
    let mut wb = sales();
    let p = make(&mut wb, |p| {
        p.rows = vec![0];
        p.cols = vec![1];
        p.pages = vec![3];
        p.fields[3].hidden = vec![1, 2];
        p.fields[0].sort = Sort::Ascending;
        p.layout = Layout::Tabular;
        p.subtotals = false;
        p.values = vec![ValueField { field: 2, summary: Summary::CountNums, name: "How many \"sales\"".into(), format: Some("0.0".into()) }];
    });
    assert_eq!(Pivot::from_json(&p.to_json()).unwrap(), p);
    // A short model from the grid fills in the defaults.
    let short = Pivot::from_json(r#"{"name":"P","sheet":1,"at":[0,0],"source":{"sheet":0,"area":[0,0,6,3]},"fields":[{"name":"Region"},{"name":"Sales"}],"values":[{"field":1}]}"#).unwrap();
    assert_eq!(short.values[0].name, "Sum of Sales");
    assert!(short.grand_row && short.subtotals && short.editable);
}

#[test]
fn value_names_must_differ_from_fields() {
    let mut wb = sales();
    let mut p = wb.new_pivot(1, (2, 0), source()).unwrap();
    p.values = vec![ValueField { field: 2, summary: Summary::Sum, name: "Sales".into(), format: None }];
    assert_eq!(wb.create_pivot(p.clone()).unwrap_err(), "PivotTable field name already exists.");
    p.values[0].name = "Sales ".into();
    assert!(wb.create_pivot(p).is_ok());
}
