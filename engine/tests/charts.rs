//! Charts: reading them from files, live values, following inserts, deletes
//! and renames, operations, and export that rewrites only what changed.

use std::collections::BTreeMap;

use xlsx_base_engine::chart::{anchor_json, view_json, Anchor, Body, Chart, ChartData, ChartOp, Data, EditAs, Grouping, Kind, LegendPos, Marker, Props, Pt, Series};
use xlsx_base_engine::chart_xml::parse_chart;
use xlsx_base_engine::ops::{rebase, Op};
use xlsx_base_engine::parse::{Axis, StructEdit};
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;
use xlsx_base_engine::zip::Zip;

fn fixture() -> Vec<u8> {
    std::fs::read(format!("{}/tests/fixtures/charts.xlsx", env!("CARGO_MANIFEST_DIR"))).expect("fixture")
}

fn open(bytes: &[u8]) -> Workbook {
    import(bytes).unwrap().load()
}

fn parts(bytes: &[u8]) -> BTreeMap<String, Vec<u8>> {
    let z = Zip::open(bytes).unwrap();
    z.order.iter().map(|n| (n.clone(), z.read(n).unwrap())).collect()
}

fn part(bytes: &[u8], name: &str) -> String {
    String::from_utf8(parts(bytes).remove(name).unwrap_or_default()).unwrap()
}

fn changed_parts(before: &[u8], after: &[u8]) -> Vec<String> {
    let (a, b) = (parts(before), parts(after));
    let mut names: Vec<String> = a.keys().chain(b.keys()).cloned().collect();
    names.sort();
    names.dedup();
    names.into_iter().filter(|n| a.get(n) != b.get(n)).collect()
}

/// Export, check every XML part parses, re-import, and keep the file for
/// outside checks when XLSX_BASE_EXPORT_DIR is set.
fn round_trip(source: Option<&[u8]>, wb: &Workbook) -> (Vec<u8>, Workbook) {
    let out = export(source, wb).unwrap();
    for (name, data) in parts(&out) {
        if name.ends_with(".xml") || name.ends_with(".rels") {
            let text = String::from_utf8(data).unwrap();
            let mut r = quick_xml::Reader::from_str(&text);
            loop {
                match r.read_event() {
                    Ok(quick_xml::events::Event::Eof) => break,
                    Ok(_) => {}
                    Err(e) => panic!("{name} doesn't parse: {e}"),
                }
            }
        }
    }
    if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
        let name = std::thread::current().name().unwrap_or("charts").replace("::", "_");
        std::fs::create_dir_all(&dir).unwrap();
        // Numbered, since one test may export several files.
        static N: std::sync::atomic::AtomicUsize = std::sync::atomic::AtomicUsize::new(0);
        let n = N.fetch_add(1, std::sync::atomic::Ordering::Relaxed);
        std::fs::write(format!("{dir}/charts_{name}_{n:02}.xlsx"), &out).unwrap();
    }
    let back = open(&out);
    (out, back)
}

fn data(c: &Chart) -> &ChartData {
    match &c.body {
        Body::Chart(d) => d,
        Body::Opaque { label } => panic!("{} is opaque ({label})", c.id),
    }
}

fn chart(wb: &Workbook, sheet: u32, i: usize) -> &Chart {
    wb.charts().on(sheet).nth(i).unwrap_or_else(|| panic!("no chart {i} on sheet {sheet}"))
}

fn formulas(d: &ChartData) -> Vec<String> {
    d.series.iter().flat_map(|s| [&s.name, &s.cat, &s.val]).filter_map(|p| p.as_ref().and_then(|p| p.f.clone())).collect()
}

fn nums(pts: &[Pt]) -> Vec<f64> {
    pts.iter().map(|p| if let Pt::Num(n) = p { *n } else { f64::NAN }).collect()
}

fn m(col: u32, row: u32) -> Marker {
    Marker { col, col_off: 0, row, row_off: 0 }
}

fn rows(sheet: u32, at: u32, count: u32, insert: bool) -> StructEdit {
    StructEdit { sheet, axis: Axis::Rows, at, count, insert }
}

// ---- Import ---------------------------------------------------------------------

#[test]
fn charts_are_read_with_their_kinds_titles_and_series() {
    let wb = open(&fixture());
    let on_data: Vec<&Chart> = wb.charts().on(0).collect();
    assert_eq!(on_data.len(), 8);
    let col = data(on_data[0]);
    assert_eq!((col.kind, col.grouping), (Kind::Column, Grouping::Clustered));
    assert_eq!(col.title.as_deref(), Some("Sales and costs"));
    assert_eq!(col.legend, Some(LegendPos::Bottom));
    assert_eq!((col.cat_title.as_deref(), col.val_title.as_deref()), (Some("Month"), Some("Dollars")));
    assert_eq!(formulas(col), ["Data!$B$1", "Data!$A$2:$A$6", "Data!$B$2:$B$6", "Data!$C$1", "Data!$A$2:$A$6", "Data!$C$2:$C$6"]);
    assert_eq!(col.series[0].val.as_ref().unwrap().fmt.as_deref(), Some("\"$\"#,##0"));
    assert_eq!(on_data[0].name, "Chart 1");
    assert_eq!(on_data[0].anchor, Anchor::Two { from: m(5, 1), to: Marker { col: 12, col_off: 304800, row: 15, row_off: 0 }, edit_as: None });

    let line = data(on_data[1]);
    assert_eq!((line.kind, line.markers, line.title.as_deref(), line.auto_title), (Kind::Line, true, None, true));
    // One series and no title: Excel shows the series name.
    assert_eq!(line.shown_title(&wb).as_deref(), Some("Profit"));
    assert_eq!(data(on_data[2]).kind, Kind::Pie);
    let sc = data(on_data[3]);
    assert_eq!((sc.kind, sc.auto_title, sc.legend), (Kind::Scatter, false, None));
    assert_eq!(formulas(sc), ["Data!$C$1", "Data!$B$2:$B$6", "Data!$C$2:$C$6"]);
    assert_eq!((sc.cat_title.as_deref(), sc.val_title.as_deref()), (Some("Sales"), Some("Costs")));
    assert_eq!((data(on_data[4]).kind, data(on_data[4]).grouping), (Kind::Area, Grouping::Stacked));
    assert!(matches!(on_data[4].anchor, Anchor::One { cx: 4572000, cy: 2743200, .. }));
    assert_eq!((data(on_data[5]).kind, data(on_data[5]).grouping), (Kind::Bar, Grouping::Percent));
    assert!(matches!(on_data[5].anchor, Anchor::Two { edit_as: Some(EditAs::OneCell), .. }));
    // A radar chart and a picture are kept as they are, by anchor.
    assert_eq!(on_data[6].body, Body::Opaque { label: "Chart".into() });
    assert_eq!(on_data[7].body, Body::Opaque { label: "Picture".into() });
    assert_eq!(on_data[7].name, "Picture 8");
    let dough = data(chart(&wb, 1, 0));
    assert_eq!((dough.kind, formulas(dough)[2].as_str()), (Kind::Doughnut, "Data!$C$2:$C$6"));
}

#[test]
fn series_values_come_live_from_the_cells() {
    let mut wb = open(&fixture());
    let sales = || data(chart(&open(&fixture()), 0, 0)).series[0].val.clone().unwrap();
    assert_eq!(nums(&xlsx_base_engine::chart::values(&sales(), &wb)), [120.0, 135.0, 150.0, 128.0, 170.0]);
    wb.set(0, &[(2, 1, "200".into())]);
    assert_eq!(nums(&xlsx_base_engine::chart::values(&sales(), &wb)), [120.0, 200.0, 150.0, 128.0, 170.0]);
    // Profit is a formula: its new result shows too.
    let view = view_json(&wb, 0);
    assert!(view.contains("\"vals\":[40,110,55,43,70]"), "{view}");
    assert!(view.contains("\"cats\":[\"Jan\",\"Feb\",\"Mar\",\"Apr\",\"May\"]"), "{view}");
    // A formula that can't be resolved falls back on the file's cache.
    let lost = Data { f: Some("[1]Other!$A$1:$A$2".into()), cache: vec![Pt::Num(1.0), Pt::Num(2.0)], num: true, ..Data::default() };
    assert_eq!(nums(&xlsx_base_engine::chart::values(&lost, &wb)), [1.0, 2.0]);
}

#[test]
fn unsupported_chart_kinds_parse_as_none() {
    let radar = part(&fixture(), "xl/charts/chart7.xml");
    assert!(parse_chart(&radar).is_none());
    assert!(parse_chart(&part(&fixture(), "xl/charts/chart1.xml")).is_some());
}

// ---- Following edits ------------------------------------------------------------------

#[test]
fn inserting_rows_moves_anchors_and_rewrites_series() {
    let mut wb = open(&fixture());
    wb.restructure(rows(0, 0, 2, true)).unwrap();
    let col = chart(&wb, 0, 0);
    assert_eq!(formulas(data(col))[..3], ["Data!$B$3", "Data!$A$4:$A$8", "Data!$B$4:$B$8"]);
    assert_eq!(col.anchor, Anchor::Two { from: m(5, 3), to: Marker { col: 12, col_off: 304800, row: 17, row_off: 0 }, edit_as: None });
    // The doughnut on another sheet reads Data, so its formulas move too; its anchor doesn't.
    let d = chart(&wb, 1, 0);
    assert_eq!(formulas(data(d))[2], "Data!$C$4:$C$8");
    assert!(matches!(d.anchor, Anchor::Two { from: Marker { row: 2, .. }, .. }));
    // Rows inserted inside a chart stretch it; a "move but don't size" chart keeps its size.
    wb.restructure(rows(0, 40, 3, true)).unwrap();
    let Anchor::Two { from, to, .. } = chart(&wb, 0, 5).anchor else { panic!() };
    assert_eq!((from.row, to.row), (33, 47));
    // Rows inserted just below a chart's bottom edge leave it be.
    let before = chart(&wb, 0, 2).anchor.clone();
    let Anchor::Two { to, .. } = before else { panic!() };
    wb.restructure(rows(0, to.row, 2, true)).unwrap();
    assert_eq!(chart(&wb, 0, 2).anchor, before);
}

#[test]
fn deleting_a_charts_data_leaves_ref_errors_and_cached_values() {
    let mut wb = open(&fixture());
    wb.restructure(StructEdit { sheet: 0, axis: Axis::Cols, at: 1, count: 1, insert: false }).unwrap();
    let col = data(chart(&wb, 0, 0));
    assert_eq!(formulas(col)[..3], ["#REF!", "Data!$A$2:$A$6", "#REF!"]);
    assert_eq!(nums(&xlsx_base_engine::chart::values(col.series[0].val.as_ref().unwrap(), &wb)), [120.0, 135.0, 150.0, 128.0, 170.0]);
    // Costs moved left into B.
    assert_eq!(formulas(col)[5], "Data!$B$2:$B$6");
}

#[test]
fn renaming_and_deleting_sheets_rewrites_series() {
    let mut wb = open(&fixture());
    wb.rename_sheet(0, "Q1 Sales").unwrap();
    assert_eq!(formulas(data(chart(&wb, 1, 0)))[2], "'Q1 Sales'!$C$2:$C$6");
    let (out, back) = round_trip(Some(&fixture()), &wb);
    assert!(part(&out, "xl/charts/chart8.xml").contains("<c:f>'Q1 Sales'!$C$2:$C$6</c:f>"));
    assert_eq!(formulas(data(chart(&back, 1, 0)))[2], "'Q1 Sales'!$C$2:$C$6");

    let mut wb = open(&fixture());
    wb.delete_sheet(0).unwrap();
    assert_eq!(wb.charts().on(0).count(), 0);
    assert_eq!(formulas(data(chart(&wb, 1, 0)))[2], "#REF!");
}

// ---- Export -------------------------------------------------------------------------------

#[test]
fn untouched_charts_stay_byte_identical() {
    let src = fixture();
    let wb = open(&src);
    assert_eq!(export(Some(&src), &wb).unwrap(), src);
    // An edit elsewhere rewrites the sheet but no drawing or chart.
    let mut wb = open(&src);
    wb.set(0, &[(20, 0, "note".into())]);
    let (out, _) = round_trip(Some(&src), &wb);
    assert!(changed_parts(&src, &out).contains(&"xl/worksheets/sheet1.xml".to_string()));
    assert!(changed_parts(&src, &out).iter().all(|p| !p.contains("chart") && !p.contains("drawing")), "{:?}", changed_parts(&src, &out));
}

#[test]
fn edited_data_refreshes_only_the_caches_of_charts_reading_it() {
    let src = fixture();
    let mut wb = open(&src);
    wb.set(0, &[(1, 2, "81".into())]); // C2: Costs and so Profit for Jan
    let (out, back) = round_trip(Some(&src), &wb);
    let changed = changed_parts(&src, &out);
    // Column (costs), line (profit), scatter (costs), area, bar, doughnut; not the pie (sales).
    for p in ["xl/charts/chart1.xml", "xl/charts/chart2.xml", "xl/charts/chart4.xml", "xl/charts/chart5.xml", "xl/charts/chart6.xml", "xl/charts/chart8.xml"] {
        assert!(changed.contains(&p.to_string()), "{p} in {changed:?}");
    }
    assert!(!changed.iter().any(|p| p == "xl/charts/chart3.xml" || p.contains("drawing")), "{changed:?}");
    // The radar chart is kept as it was, stale cache and all.
    assert!(!changed.contains(&"xl/charts/chart7.xml".to_string()));
    let c1 = part(&out, "xl/charts/chart1.xml");
    assert!(c1.contains("<c:pt idx=\"0\"><c:v>81</c:v></c:pt>"));
    // Formatting around the series stays.
    assert!(c1.contains("<a:schemeClr val=\"accent2\"/>") && c1.contains("<c14:style val=\"102\"/>"));
    // Sales wasn't touched, so its XML is as it was.
    let sales_ser = |x: &str| x[x.find("<c:ser>").unwrap()..x.find("</c:ser>").unwrap()].to_string();
    assert_eq!(sales_ser(&c1), sales_ser(&part(&src, "xl/charts/chart1.xml")));
    let profit = data(chart(&back, 0, 1)).series[0].val.clone().unwrap();
    assert_eq!(nums(&profit.cache)[0], 39.0);
}

#[test]
fn inserted_rows_move_anchors_and_formulas_in_the_file() {
    let src = fixture();
    let mut wb = open(&src);
    wb.restructure(rows(0, 0, 2, true)).unwrap();
    let (out, back) = round_trip(Some(&src), &wb);
    for i in 0..8 {
        assert_eq!(chart(&back, 0, i).anchor, chart(&wb, 0, i).anchor, "object {i}");
    }
    assert_eq!(formulas(data(chart(&back, 0, 0))), formulas(data(chart(&wb, 0, 0))));
    assert_eq!(formulas(data(chart(&back, 1, 0))), formulas(data(chart(&wb, 1, 0))));
    // The picture moved, its image stayed.
    assert!(part(&out, "xl/drawings/drawing1.xml").contains("r:embed=\"rId8\""));
    assert_eq!(parts(&out)["xl/media/image1.png"], parts(&src)["xl/media/image1.png"]);
    // The radar chart isn't modelled, but its series still follow the rows:
    // only its formulas change (Excel found it reading the old rows).
    let radar = part(&out, "xl/charts/chart7.xml");
    assert!(radar.contains("<c:f>Data!$B$3</c:f>") && radar.contains("<c:f>Data!$B$4:$B$8</c:f>"), "{radar}");
    assert_eq!(radar.replace("$3<", "$1<").replace("$4:$A$8", "$2:$A$6").replace("$4:$B$8", "$2:$B$6"), part(&src, "xl/charts/chart7.xml"));
}

/// A chart xlsx-base keeps without modelling still names the renamed sheet's
/// new name: Excel refuses a file whose chart names a sheet that isn't there.
#[test]
fn unmodelled_charts_follow_a_renamed_sheet() {
    let src = fixture();
    let mut wb = open(&src);
    wb.rename_sheet(0, "Q1 Sales").unwrap();
    let (out, _) = round_trip(Some(&src), &wb);
    let radar = part(&out, "xl/charts/chart7.xml");
    assert!(radar.contains("<c:f>'Q1 Sales'!$B$2:$B$6</c:f>") && !radar.contains("Data!"), "{radar}");
}

#[test]
fn moving_a_chart_rewrites_only_its_anchor() {
    let src = fixture();
    let mut wb = open(&src);
    let anchor = Anchor::Two { from: m(2, 20), to: m(9, 34), edit_as: None };
    wb.apply(&Op::Chart(ChartOp::Move { sheet: 0, id: "f0_2".into(), anchor: anchor.clone() })).unwrap();
    let (out, back) = round_trip(Some(&src), &wb);
    assert_eq!(changed_parts(&src, &out), ["xl/drawings/drawing1.xml"]);
    assert_eq!(chart(&back, 0, 2).anchor, anchor);
    assert_eq!(chart(&back, 0, 1).anchor, chart(&wb, 0, 1).anchor);
}

#[test]
fn changing_a_charts_properties_rewrites_its_part() {
    let src = fixture();
    let mut wb = open(&src);
    let set = |props| Op::Chart(ChartOp::Set { sheet: 0, id: "f0_0".into(), props });
    wb.apply(&set(Props { title: Some(Some("Q1 & Q2 <figures>".into())), legend: Some(Some(LegendPos::Top)), ..Props::default() })).unwrap();
    wb.apply(&set(Props { val_title: Some(None), ..Props::default() })).unwrap();
    let (out, back) = round_trip(Some(&src), &wb);
    assert_eq!(changed_parts(&src, &out), ["xl/charts/chart1.xml"]);
    let d = data(chart(&back, 0, 0));
    assert_eq!((d.title.as_deref(), d.legend, d.val_title.as_deref(), d.cat_title.as_deref()), (Some("Q1 & Q2 <figures>"), Some(LegendPos::Top), None, Some("Month")));
    let xml = part(&out, "xl/charts/chart1.xml");
    // The title keeps its formatting; series keep their colours.
    assert!(xml.contains("<c:overlay val=\"0\"/><c:spPr><a:noFill/>") && xml.contains("accent1"));

    // A new kind rewrites the plot area.
    for (kind, grouping, tag) in [(Kind::Bar, Grouping::Stacked, "<c:barDir val=\"bar\"/><c:grouping val=\"stacked\"/>"), (Kind::Line, Grouping::Clustered, "<c:lineChart>"), (Kind::Pie, Grouping::Clustered, "<c:pieChart>"), (Kind::Scatter, Grouping::Clustered, "<c:scatterChart>"), (Kind::Area, Grouping::Percent, "<c:grouping val=\"percentStacked\"/>"), (Kind::Doughnut, Grouping::Clustered, "<c:holeSize")] {
        let mut wb = open(&src);
        wb.apply(&set(Props { kind: Some(kind), grouping: Some(grouping), ..Props::default() })).unwrap();
        let (out, back) = round_trip(Some(&src), &wb);
        assert!(part(&out, "xl/charts/chart1.xml").contains(tag), "{kind:?}");
        let d = data(chart(&back, 0, 0));
        assert_eq!((d.kind, d.grouping), (kind, grouping));
        assert_eq!(d.series.len(), 2);
        assert_eq!(nums(&d.series[1].val.as_ref().unwrap().cache), [80.0, 90.0, 95.0, 85.0, 100.0]);
    }
}

#[test]
fn deleting_charts_drops_their_parts() {
    let src = fixture();
    let mut wb = open(&src);
    wb.apply(&Op::Chart(ChartOp::Delete { sheet: 0, id: "f0_1".into() })).unwrap();
    wb.apply(&Op::Chart(ChartOp::Delete { sheet: 1, id: "f1_0".into() })).unwrap();
    let (out, back) = round_trip(Some(&src), &wb);
    let names = parts(&out);
    assert!(!names.contains_key("xl/charts/chart2.xml") && !names.contains_key("xl/charts/chart8.xml"));
    assert!(!names.contains_key("xl/drawings/drawing2.xml") && !names.contains_key("xl/drawings/_rels/drawing2.xml.rels"));
    let types = part(&out, "[Content_Types].xml");
    assert!(!types.contains("chart2.xml") && !types.contains("drawing2.xml") && types.contains("chart3.xml"));
    assert!(!part(&out, "xl/drawings/_rels/drawing1.xml.rels").contains("chart2.xml"));
    assert!(!part(&out, "xl/worksheets/sheet2.xml").contains("<drawing"));
    assert!(!part(&out, "xl/worksheets/_rels/sheet2.xml.rels").contains("drawing2"));
    assert_eq!(back.charts().on(0).count(), 7);
    assert_eq!(back.charts().on(1).count(), 0);
    assert_eq!(data(chart(&back, 0, 1)).kind, Kind::Pie);
    // Deleting a sheet takes its drawing and charts with it.
    let mut wb = open(&src);
    wb.delete_sheet(1).unwrap();
    let (out, _) = round_trip(Some(&src), &wb);
    assert!(!parts(&out).contains_key("xl/charts/chart8.xml") && !part(&out, "[Content_Types].xml").contains("drawing2.xml"));
}

fn new_chart(id: &str, kind: Kind, sheet_name: &str) -> Chart {
    let d = |f: &str| Some(Data { f: Some(f.into()), ..Data::default() });
    let q = xlsx_base_engine::parse::quote_sheet_name(sheet_name);
    Chart {
        id: id.into(),
        name: String::new(),
        anchor: Anchor::Two { from: m(4, 1), to: m(11, 15), edit_as: None },
        body: Body::Chart(ChartData {
            kind,
            grouping: Grouping::Clustered,
            markers: false,
            title: Some("Fresh".into()),
            auto_title: true,
            legend: Some(LegendPos::Right),
            cat_title: None,
            val_title: Some("Units".into()),
            series: vec![
                Series { name: d(&format!("{q}!$B$1")), cat: d(&format!("{q}!$A$2:$A$4")), val: d(&format!("{q}!$B$2:$B$4")) },
                Series { name: d(&format!("{q}!$C$1")), cat: d(&format!("{q}!$A$2:$A$4")), val: d(&format!("{q}!$C$2:$C$4")) },
            ],
        }),
        source: None,
    }
}

#[test]
fn a_new_chart_in_a_new_workbook_gets_a_drawing_and_a_chart_part() {
    let mut wb = Workbook::new();
    let cells: Vec<(u32, u32, String)> =
        [(0, 0, ""), (0, 1, "Apples"), (0, 2, "Pears"), (1, 0, "North"), (1, 1, "3"), (1, 2, "4"), (2, 0, "South"), (2, 1, "5"), (2, 2, "=B3*2"), (3, 0, "West"), (3, 1, "1"), (3, 2, "2")]
            .iter()
            .map(|(r, c, s)| (*r, *c, s.to_string()))
            .collect();
    wb.set(0, &cells);
    wb.apply(&Op::Chart(ChartOp::Add { sheet: 0, chart: new_chart("t1", Kind::Column, "Sheet1") })).unwrap();
    let (out, back) = round_trip(None, &wb);
    let names = parts(&out);
    assert!(names.contains_key("xl/drawings/drawing1.xml") && names.contains_key("xl/charts/chart1.xml"));
    assert!(part(&out, "xl/worksheets/sheet1.xml").contains("<drawing r:id=\"rIdXlsxBase1\"/></worksheet>"));
    let types = part(&out, "[Content_Types].xml");
    assert!(types.contains("/xl/drawings/drawing1.xml") && types.contains("/xl/charts/chart1.xml"));
    let c = chart(&back, 0, 0);
    let d = data(c);
    assert_eq!((d.kind, d.title.as_deref(), d.val_title.as_deref(), d.legend), (Kind::Column, Some("Fresh"), Some("Units"), Some(LegendPos::Right)));
    // Caches are filled in, so other apps show the chart without recalculating.
    assert_eq!(nums(&d.series[1].val.as_ref().unwrap().cache), [4.0, 10.0, 2.0]);
    assert_eq!(d.series[0].cat.as_ref().unwrap().cache, ["North", "South", "West"].map(|s| Pt::Str(s.into())).to_vec());
    assert_eq!(d.series[1].name.as_ref().unwrap().cache, vec![Pt::Str("Pears".into())]);
    assert_eq!(c.anchor, Anchor::Two { from: m(4, 1), to: m(11, 15), edit_as: None });
    // Every kind writes a chart that reads back as itself.
    for kind in [Kind::Bar, Kind::Line, Kind::Pie, Kind::Doughnut, Kind::Scatter, Kind::Area] {
        let mut wb2 = Workbook::new();
        wb2.set(0, &cells);
        let mut ch = new_chart("k", kind, "Sheet1");
        if let Body::Chart(d) = &mut ch.body {
            d.markers = kind == Kind::Line;
            d.grouping = if kind == Kind::Area { Grouping::Stacked } else { Grouping::Clustered };
        }
        wb2.apply(&Op::Chart(ChartOp::Add { sheet: 0, chart: ch.clone() })).unwrap();
        let (_, back) = round_trip(None, &wb2);
        let (a, b) = (data(&ch), data(chart(&back, 0, 0)));
        assert_eq!((b.kind, b.grouping, b.markers, &b.title), (a.kind, a.grouping, a.markers, &a.title), "{kind:?}");
        assert_eq!(formulas(b), formulas(a), "{kind:?}");
        assert_eq!(b.val_title.is_some(), kind.has_axes(), "{kind:?}");
    }
    // A chart on a sheet added in xlsx-base.
    let id = wb.add_sheet("Second sheet").unwrap();
    wb.apply(&Op::Chart(ChartOp::Add { sheet: id, chart: new_chart("t2", Kind::Line, "Sheet1") })).unwrap();
    let (out, back) = round_trip(None, &wb);
    assert!(parts(&out).contains_key("xl/drawings/drawing2.xml"));
    assert_eq!(data(chart(&back, 1, 0)).kind, Kind::Line);
}

#[test]
fn a_new_chart_on_a_sheet_with_charts_joins_its_drawing() {
    let src = fixture();
    let mut wb = open(&src);
    wb.apply(&Op::Chart(ChartOp::Add { sheet: 0, chart: new_chart("t1", Kind::Pie, "Data") })).unwrap();
    let (out, back) = round_trip(Some(&src), &wb);
    let mut changed = changed_parts(&src, &out);
    changed.sort();
    assert_eq!(changed, ["[Content_Types].xml", "xl/charts/chart9.xml", "xl/drawings/_rels/drawing1.xml.rels", "xl/drawings/drawing1.xml"]);
    assert!(part(&out, "xl/drawings/drawing1.xml").contains("<xdr:cNvPr id=\"10\" name=\"Chart 9\"/>"));
    assert_eq!(back.charts().on(0).count(), 9);
    assert_eq!(data(chart(&back, 0, 8)).kind, Kind::Pie);
}

// ---- Operations ---------------------------------------------------------------------------

#[test]
fn chart_operations_round_trip_through_json() {
    let wb = open(&fixture());
    let mut ops: Vec<Op> = wb.charts().all().map(|(s, c)| Op::Chart(ChartOp::Add { sheet: s, chart: c.clone() })).collect();
    ops.push(Op::Chart(ChartOp::Set {
        sheet: 0,
        id: "f0_0".into(),
        props: Props { kind: Some(Kind::Bar), title: Some(None), legend: Some(None), cat_title: Some(Some("\"x\"".into())), ..Props::default() },
    }));
    ops.push(Op::Chart(ChartOp::Move { sheet: 0, id: "f0_0".into(), anchor: Anchor::Abs { x: 1, y: 2, cx: 3, cy: 4 } }));
    ops.push(Op::Chart(ChartOp::Move { sheet: 0, id: "f0_0".into(), anchor: Anchor::One { from: m(1, 2), cx: 3, cy: 4 } }));
    ops.push(Op::Chart(ChartOp::Delete { sheet: 1, id: "f1_0".into() }));
    for op in ops {
        let json = op.to_json();
        assert_eq!(Op::from_json(&json).unwrap(), op, "{json}");
    }
    assert_eq!(anchor_json(&Anchor::Two { from: m(1, 2), to: m(3, 4), edit_as: Some(EditAs::OneCell) }), r#"{"type":"two","from":[1,0,2,0],"to":[3,0,4,0],"edit":"oneCell"}"#);
    assert_eq!(
        Op::from_json(r#"{"v":1,"op":"delete_chart","sheet":0,"id":"c9"}"#).unwrap(),
        Op::Chart(ChartOp::Delete { sheet: 0, id: "c9".into() })
    );
    assert!(Op::from_json(r#"{"v":1,"op":"set_chart","sheet":0,"id":"c9","props":{"kind":"radar"}}"#).is_err());
    assert!(Op::from_json(r#"{"v":1,"op":"move_chart","sheet":0,"id":"c9","anchor":{"type":"two","from":[1,2,3],"to":[1,2,3,4]}}"#).is_err());
}

#[test]
fn a_snapshot_rebuilds_the_charts() {
    let src = fixture();
    let wb = open(&src);
    let snap = xlsx_base_engine::ops::snapshot(&wb);
    let mut copy = Workbook::new();
    for op in &snap {
        copy.apply(op).unwrap();
    }
    assert_eq!(copy.charts(), wb.charts());
    // And export from the copy, with the file, is the file.
    assert_eq!(export(Some(&src), &copy).unwrap(), src);
}

#[test]
fn chart_edits_rebase_over_inserts_and_each_other() {
    let wb = open(&fixture());
    let resolve = |n: &str| wb.sheet_id(n);
    let add = Op::Chart(ChartOp::Add { sheet: 0, chart: new_chart("t1", Kind::Column, "Data") });
    let insert = Op::Restructure(rows(0, 0, 3, true));
    let (mine, _) = rebase(std::slice::from_ref(&add), std::slice::from_ref(&insert), &resolve).unwrap();
    let Op::Chart(ChartOp::Add { chart, .. }) = &mine[0] else { panic!() };
    assert_eq!(formulas(data(chart))[..3], ["Data!$B$4", "Data!$A$5:$A$7", "Data!$B$5:$B$7"]);
    assert_eq!(chart.anchor, Anchor::Two { from: m(4, 4), to: m(11, 18), edit_as: None });
    // Two title changes: the later wins, the earlier keeps what only it changed.
    let a = Op::Chart(ChartOp::Set { sheet: 0, id: "f0_0".into(), props: Props { title: Some(Some("A".into())), legend: Some(None), ..Props::default() } });
    let b = Op::Chart(ChartOp::Set { sheet: 0, id: "f0_0".into(), props: Props { title: Some(Some("B".into())), ..Props::default() } });
    let (mine, theirs) = rebase(std::slice::from_ref(&a), std::slice::from_ref(&b), &resolve).unwrap();
    assert_eq!(mine, vec![a.clone()]);
    // The client, holding A (ordered after B), skips B: it only set the title, which A overrides.
    assert_eq!(theirs, Vec::<Op>::new());
    // Changes to a chart someone deleted go with it.
    let del = Op::Chart(ChartOp::Delete { sheet: 0, id: "f0_0".into() });
    assert_eq!(rebase(std::slice::from_ref(&a), std::slice::from_ref(&del), &resolve).unwrap().0, Vec::<Op>::new());
    // A deleted sheet takes its charts' operations, and breaks references into it.
    let gone = Op::DeleteSheet { id: 0, name: "Data".into() };
    assert_eq!(rebase(std::slice::from_ref(&add), std::slice::from_ref(&gone), &resolve).unwrap().0, Vec::<Op>::new());
    let on_summary = Op::Chart(ChartOp::Add { sheet: 1, chart: new_chart("t2", Kind::Line, "Data") });
    let (mine, _) = rebase(&[on_summary], std::slice::from_ref(&gone), &resolve).unwrap();
    let Op::Chart(ChartOp::Add { chart, .. }) = &mine[0] else { panic!() };
    assert_eq!(formulas(data(chart))[0], "#REF!");
    assert!(add.optimistic());
}

/// Concurrent inserts, deletes and chart edits end the same whichever lands first.
#[test]
fn concurrent_chart_edits_converge() {
    let base = || {
        let mut wb = open(&fixture());
        wb.apply(&Op::Chart(ChartOp::Add { sheet: 0, chart: new_chart("t1", Kind::Column, "Data") })).unwrap();
        wb
    };
    let set = |p: Props| Op::Chart(ChartOp::Set { sheet: 0, id: "t1".into(), props: p });
    let mv = |r: u32| Op::Chart(ChartOp::Move { sheet: 0, id: "t1".into(), anchor: Anchor::Two { from: m(1, r), to: m(6, r + 10), edit_as: None } });
    let edits: Vec<Vec<Op>> = vec![
        vec![Op::Restructure(rows(0, 2, 2, true))],
        vec![Op::Restructure(rows(0, 1, 3, false))],
        vec![Op::Restructure(rows(0, 0, 20, false))],
        vec![Op::Restructure(rows(0, 15, 1, true))],
        vec![Op::Restructure(StructEdit { sheet: 0, axis: Axis::Cols, at: 0, count: 2, insert: true })],
        vec![Op::Restructure(StructEdit { sheet: 0, axis: Axis::Cols, at: 2, count: 1, insert: false })],
        vec![set(Props { title: Some(Some("Mine".into())), ..Props::default() })],
        vec![set(Props { kind: Some(Kind::Line), legend: Some(None), ..Props::default() })],
        vec![mv(4)],
        vec![mv(9), set(Props { title: Some(None), ..Props::default() })],
        vec![Op::Chart(ChartOp::Delete { sheet: 0, id: "t1".into() })],
        vec![Op::Chart(ChartOp::Delete { sheet: 0, id: "f0_3".into() })],
        vec![Op::Chart(ChartOp::Add { sheet: 0, chart: new_chart("t9", Kind::Pie, "Data") })],
        vec![Op::RenameSheet { id: 0, from: "Data".into(), name: "Q1".into() }],
        vec![Op::DeleteSheet { id: 0, name: "Data".into() }],
    ];
    for theirs in &edits {
        for mine in edits.iter().filter(|e| e.iter().all(|o| o.optimistic())) {
            // Two people never add a chart with the same id (the grid makes ids up at random).
            if mine == theirs && matches!(mine[0], Op::Chart(ChartOp::Add { .. })) {
                continue;
            }
            let settle = |ops: &[Op]| {
                let mut wb = base();
                ops.iter().flat_map(|op| wb.apply_settled(op).unwrap().0).collect::<Vec<Op>>()
            };
            let (mine, theirs) = (settle(mine), settle(theirs));
            let mut server = base();
            for op in &theirs {
                server.apply(op).unwrap();
            }
            let (mine2, theirs2) = rebase(&mine, &theirs, &|n| server.sheet_id(n)).unwrap();
            for op in &mine2 {
                server.apply(op).unwrap_or_else(|e| panic!("server {op:?}: {e}\nmine {mine:?}\ntheirs {theirs:?}"));
            }
            let mut client = base();
            for op in mine.iter().chain(&theirs2) {
                client.apply(op).unwrap_or_else(|e| panic!("client {op:?}: {e}\nmine {mine:?}\ntheirs {theirs:?}"));
            }
            assert_eq!(server.charts(), client.charts(), "mine {mine:?}\ntheirs {theirs:?}");
        }
    }
}
