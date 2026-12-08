//! Performance budgets. Opt-in and bounded so they finish in seconds:
//!
//!     npm run perf     (cargo test --release --test perf -- --ignored --test-threads=1)
//!
//! Budgets are for an optimized native build on a laptop; the browser's
//! WebAssembly build is typically up to about twice as slow. Each test prints
//! its timings so regressions show before budgets fail.

use std::time::{Duration, Instant};

use xlsx_base_engine::eval::Sheet;
use xlsx_base_engine::value::Value;
use xlsx_base_engine::workbook::Workbook;

fn timed<T>(label: &str, budget_ms: u64, f: impl FnOnce() -> T) -> T {
    let start = Instant::now();
    let out = f();
    let took = start.elapsed();
    println!("{label:<48} {:>8.1} ms  (budget {budget_ms} ms)", took.as_secs_f64() * 1000.0);
    assert!(took <= Duration::from_millis(budget_ms), "{label} took {took:?}, budget {budget_ms} ms");
    out
}

#[test]
#[ignore]
fn perf_100k_numbers_and_a_sum() {
    let n = 100_000u32;
    let mut wb = Workbook::new();
    let mut entries: Vec<(u32, u32, String)> = (0..n).map(|r| (r, 0, (r % 97).to_string())).collect();
    entries.push((0, 1, format!("=SUM(A1:A{n})")));
    timed("paste 100k numbers + SUM over them", 250, || wb.set(0, &entries));
    let changed = timed("edit one cell under the SUM", 20, || wb.set(0, &[(500, 0, "1000".into())]));
    assert_eq!(changed.len(), 2);
}

#[test]
#[ignore]
fn perf_100k_chain() {
    let n = 100_000u32;
    let mut wb = Workbook::new();
    let mut entries = vec![(0, 0, "1".to_string())];
    entries.extend((1..n).map(|r| (r, 0, format!("=A{r}+1"))));
    timed("build a 100k-formula chain", 500, || wb.set(0, &entries));
    timed("edit the head of the chain (100k recalcs)", 250, || wb.set(0, &[(0, 0, "2".into())]));
    assert_eq!(wb.value(0, n - 1, 0), Value::Number((n + 1) as f64));
}

#[test]
#[ignore]
fn perf_5k_running_totals() {
    // B_i = SUM($A$1:A_i): quadratic work in total, as in Excel.
    let n = 5_000u32;
    let mut wb = Workbook::new();
    let mut entries: Vec<(u32, u32, String)> = (0..n).map(|r| (r, 0, "1".to_string())).collect();
    entries.extend((0..n).map(|r| (r, 1, format!("=SUM($A$1:A{})", r + 1))));
    timed("build 5k running totals", 600, || wb.set(0, &entries));
    timed("edit A1 (all 5k totals recalc)", 600, || wb.set(0, &[(0, 0, "2".into())]));
    assert_eq!(wb.value(0, n - 1, 1), Value::Number((n + 1) as f64));
}

#[test]
#[ignore]
fn perf_10k_independent_rows() {
    // A typical table: 10k rows each with a formula reading its own row.
    let n = 10_000u32;
    let mut wb = Workbook::new();
    let mut entries = Vec::new();
    for r in 0..n {
        entries.push((r, 0, (r % 50).to_string()));
        entries.push((r, 1, "3".to_string()));
        entries.push((r, 2, format!("=A{0}*B{0}", r + 1)));
    }
    timed("build 10k rows x 3 columns", 100, || wb.set(0, &entries));
    let changed = timed("edit one row", 5, || wb.set(0, &[(4_000, 0, "7".into())]));
    assert_eq!(changed.len(), 2);
}

#[test]
#[ignore]
fn perf_import_20k_rows() {
    let bytes = std::fs::read(format!("{}/tests/fixtures/rows_20k.xlsx", env!("CARGO_MANIFEST_DIR"))).unwrap();
    let imp = timed("import .xlsx: 20k rows x 4 (unzip + parse)", 300, || xlsx_base_engine::xlsx::import(&bytes).unwrap());
    let wb = timed("load 80k imported cells and calculate", 300, || imp.load());
    assert_eq!(wb.inputs().count(), 80_000);
}

#[test]
#[ignore]
fn perf_display_100k_formatted_cells() {
    let n = 100_000u32;
    let mut wb = Workbook::new();
    let cells: Vec<(u32, u32, String)> = (0..n).map(|r| (r, 0, format!("{}", 40_000.0 + r as f64 * 0.37))).collect();
    wb.set(0, &cells);
    let codes = ["#,##0.00;[Red](#,##0.00)", "m/d/yyyy h:mm", "0.00%", "$#,##0"];
    let fmts: Vec<(u32, u32, String)> = (0..n).map(|r| (r, 0, codes[r as usize % 4].to_string())).collect();
    timed("apply 4 formats across 100k cells", 100, || wb.set_formats(0, &fmts));
    let total: usize = timed("display 100k formatted cells", 250, || (0..n).map(|r| wb.display(0, r, 0).text.len()).sum());
    assert!(total > 0);
}

#[test]
#[ignore]
fn perf_export_20k_rows() {
    let bytes = std::fs::read(format!("{}/tests/fixtures/rows_20k.xlsx", env!("CARGO_MANIFEST_DIR"))).unwrap();
    let mut wb = xlsx_base_engine::xlsx::import(&bytes).unwrap().load();
    wb.set(0, &[(10, 0, "99".into())]);
    let out = timed("export after one edit (20k rows, passthrough)", 400, || {
        xlsx_base_engine::xlsx_write::export(Some(&bytes), &wb).unwrap()
    });
    assert!(out.len() > 100_000);
    let fresh = timed("export the same as a new workbook (template)", 400, || {
        xlsx_base_engine::xlsx_write::export(None, &wb).unwrap()
    });
    assert!(fresh.len() > 100_000);
    wb.insert_rows(0, 0, 1).unwrap();
    let moved = timed("export after inserting a row at the top (all move)", 1000, || {
        xlsx_base_engine::xlsx_write::export(Some(&bytes), &wb).unwrap()
    });
    assert!(moved.len() > 100_000);
}

#[test]
#[ignore]
fn perf_insert_and_delete_rows_above_100k_formulas() {
    // The worst case: every cell moves and every formula is rewritten.
    let n = 100_000u32;
    let mut wb = Workbook::new();
    let mut entries = vec![(0, 0, "1".to_string())];
    entries.extend((1..n).map(|r| (r, 0, format!("=A{r}+1"))));
    entries.push((0, 1, format!("=SUM(A1:A{n})")));
    wb.set(0, &entries);
    timed("insert a row above a 100k-formula chain", 700, || wb.insert_rows(0, 0, 1).unwrap());
    assert_eq!(wb.input(0, n, 0), format!("=A{n}+1"));
    timed("delete it again", 700, || wb.delete_rows(0, 0, 1).unwrap());
    assert_eq!(wb.value(0, n - 1, 0), Value::Number(n as f64));
}

#[test]
#[ignore]
fn perf_lookups_over_100k_rows() {
    // MATCH, XLOOKUP and INDEX read their ranges in place, so each lookup
    // costs a scan of the column, not a copy of it. A scan is ~40 ns a cell,
    // one hash lookup each (the same per-cell cost as SUM).
    let n = 100_000u32;
    let mut wb = Workbook::new();
    let mut entries: Vec<(u32, u32, String)> = (0..n).map(|r| (r, 0, r.to_string())).collect();
    entries.extend((0..n).map(|r| (r, 1, format!("v{r}"))));
    for i in 0..10u32 {
        let key = n - 1 - i * 7;
        entries.push((i, 2, format!("=XLOOKUP({key},A1:A{n},B1:B{n})")));
        entries.push((i, 3, format!("=INDEX(B1:B{n},MATCH({key},A1:A{n},0))")));
    }
    timed("200k cells + 20 lookups to the end of 100k rows", 800, || wb.set(0, &entries));
    assert_eq!(wb.value(0, 0, 2), Value::Text(format!("v{}", n - 1)));
    assert_eq!(wb.value(0, 0, 3), Value::Text(format!("v{}", n - 1)));
    timed("edit a looked-up key (20 lookups rerun)", 300, || wb.set(0, &[(n - 1, 1, "new".into())]));
    assert_eq!(wb.value(0, 0, 2), Value::Text("new".into()));
}

#[test]
#[ignore]
fn perf_saved_results_over_100k_rows() {
    // While a file's saved results are shown, each edit also tracks which
    // cells really changed (memory in proportion to them), so a formula with a
    // saved result can tell whether anything it reads changed.
    let n = 100_000u32;
    let mut wb = Workbook::new();
    let column: Vec<(u32, u32, String)> = (0..n).map(|r| (r, 0, (r % 97).to_string())).collect();
    let mut entries = column.clone();
    entries.extend((0..20u32).map(|i| (i, 2, format!("=SUMPRODUCT(A1:A{n})+{i}"))));
    wb.set(0, &entries);
    let saved: Vec<((u32, u32, u32), Value)> = (0..20u32).map(|i| ((0, i, 2), Value::Number(i as f64))).collect();
    wb.restore_saved(saved.iter().map(|(k, v)| (*k, v)), Vec::new());
    timed("paste the same 100k numbers (20 saved results kept)", 450, || wb.set(0, &column));
    assert!(wb.shows_saved(0, 19, 2));
    timed("edit one cell (20 saved results go stale)", 5, || wb.set(0, &[(500, 0, "1000".into())]));
    assert!(!wb.shows_saved(0, 19, 2));
}

#[test]
#[ignore]
fn perf_conditional_formats_over_100k_rows() {
    let n = 100_000u32;
    let mut wb = Workbook::new();
    let entries: Vec<(u32, u32, String)> = (0..n).map(|r| (r, 0, ((r * 7919) % 100_003).to_string())).collect();
    wb.set(0, &entries);
    let json = format!(
        r##"[{{"sqref":"A1:A{n}","type":"top10","rank":10,"fmt":{{"b":1}}}},
            {{"sqref":"A1:A{n}","type":"duplicateValues","fmt":{{"fill":"#FFC7CE"}}}},
            {{"sqref":"A1:A{n}","type":"aboveAverage","fmt":{{"i":1}}}},
            {{"sqref":"A1:A{n}","type":"colorScale","cfvo":[{{"t":"min"}},{{"t":"percentile","v":"50"}},{{"t":"max"}}],"colors":["#F8696B","#FFEB84","#63BE7B"]}},
            {{"sqref":"A1:A{n}","type":"expression","f":["MOD(A1,2)=0"],"fmt":{{"u":1}}}}]"##
    );
    let rules = xlsx_base_engine::cf::rules_from_json(&xlsx_base_engine::ops::Json::parse(&json).unwrap()).unwrap();
    wb.set_cond_formats(0, rules);
    let view = (5000, 0, 5049, 20);
    timed("first view of 5 rules over 100k rows (builds stats)", 300, || wb.cond_looks(0, view, None));
    timed("redraw the view (stats cached)", 15, || wb.cond_looks(0, view, None));
    timed("edit a cell in the range", 20, || wb.set(0, &[(70_000, 0, "999999".into())]));
    let looks = timed("redraw after the edit", 15, || wb.cond_looks(0, view, None));
    assert!(!looks.is_empty());
    // The edited cell is now the largest: in the top 10.
    let one = wb.cond_looks(0, (70_000, 0, 70_000, 0), None);
    assert!(one[0].1.to_json().contains("\"b\":1"));
}

#[test]
#[ignore]
fn perf_pivot_over_100k_rows() {
    // 100k records, 200 regions × 12 months (rows × columns, subtotals and
    // grand totals), two values; then an export, which writes the cache and
    // its records.
    use xlsx_base_engine::pivot::{Source, Summary, ValueField};
    let n = 100_000u32;
    let mut wb = Workbook::new();
    let mut entries: Vec<(u32, u32, String)> = vec![(0, 0, "Region".into()), (0, 1, "Month".into()), (0, 2, "Kind".into()), (0, 3, "Sales".into())];
    for r in 1..=n {
        entries.push((r, 0, format!("R{}", r % 200)));
        entries.push((r, 1, ((r * 7) % 12 + 1).to_string()));
        entries.push((r, 2, if r % 3 == 0 { "a".into() } else { "b".into() }));
        entries.push((r, 3, (r % 1000).to_string()));
    }
    wb.set(0, &entries);
    wb.add_sheet("Pivot").unwrap();
    let mut p = wb.new_pivot(1, (2, 0), Source { sheet: 0, area: Some((0, 0, n, 3)), name: None }).unwrap();
    p.rows = vec![0, 2];
    p.cols = vec![1];
    p.values = vec![
        ValueField { field: 3, summary: Summary::Sum, name: "Sum of Sales".into(), format: None },
        ValueField { field: 3, summary: Summary::Average, name: "Average of Sales".into(), format: None },
    ];
    timed("pivot of 100k rows (200 × 2 rows, 12 columns, 2 values)", 500, || wb.create_pivot(p).unwrap());
    timed("refresh it", 500, || wb.refresh_pivot(1, "PivotTable1").unwrap());
    let bytes = timed("export with its cache and 100k records", 2500, || xlsx_base_engine::xlsx_write::export(None, &wb).unwrap());
    timed("import it again", 1000, || xlsx_base_engine::xlsx::import(&bytes).unwrap());
}
