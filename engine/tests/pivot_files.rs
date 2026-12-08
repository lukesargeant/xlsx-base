//! Pivot tables in files: importing Excel's pivot parts, keeping them byte for
//! byte when unchanged, patching moved ones, rewriting edited ones and writing
//! new ones that re-import as the same model. `check_pivot_parts` does the
//! consistency checks Excel's repair would trip on.

use std::collections::HashMap;

use xlsx_base_engine::pivot::{Layout, Pivot, Source, Summary, ValueField};
use xlsx_base_engine::workbook::Workbook;
use xlsx_base_engine::xlsx::import;
use xlsx_base_engine::xlsx_write::export;
use xlsx_base_engine::zip::Zip;

fn fixture() -> Vec<u8> {
    std::fs::read(concat!(env!("CARGO_MANIFEST_DIR"), "/tests/fixtures/pivots.xlsx")).unwrap()
}

fn keep(name: &str, bytes: &[u8]) {
    if let Ok(dir) = std::env::var("XLSX_BASE_EXPORT_DIR") {
        std::fs::write(format!("{dir}/pivot_{name}.xlsx"), bytes).unwrap();
    }
}

fn part(bytes: &[u8], name: &str) -> Option<String> {
    let z = Zip::open(bytes).unwrap();
    z.has(name).then(|| String::from_utf8(z.read(name).unwrap()).unwrap())
}

fn parts(bytes: &[u8]) -> Vec<String> {
    let z = Zip::open(bytes).unwrap();
    z.order.clone()
}

/// Every `name="value"` of the first `<tag …>` in `xml`.
fn attrs_of(tag_text: &str) -> HashMap<String, String> {
    let mut out = HashMap::new();
    let mut rest = tag_text;
    while let Some(eq) = rest.find("=\"") {
        let name = rest[..eq].rsplit(' ').next().unwrap().to_string();
        let after = &rest[eq + 2..];
        let end = after.find('"').unwrap();
        out.insert(name, after[..end].to_string());
        rest = &after[end + 1..];
    }
    out
}

fn tags<'a>(xml: &'a str, name: &str) -> Vec<&'a str> {
    let open = format!("<{name}");
    xml.match_indices(&open)
        .filter(|(i, _)| matches!(xml.as_bytes().get(i + open.len()), Some(b' ' | b'>' | b'/')))
        .map(|(i, _)| &xml[i..i + xml[i..].find('>').unwrap() + 1])
        .collect()
}

fn count(xml: &str, name: &str) -> usize {
    tags(xml, name).len()
}

fn rel_targets(bytes: &[u8], rels: &str) -> Vec<(String, String)> {
    let Some(xml) = part(bytes, rels) else { return Vec::new() };
    let dir = rels.replace("_rels/", "").rsplit_once('/').map(|(d, _)| d.to_string()).unwrap_or_default();
    let dir = dir.rsplit_once('/').map(|(d, _)| d.to_string()).unwrap_or_default();
    let dir = if rels.starts_with("_rels") { String::new() } else { dir };
    let _ = dir;
    tags(&xml, "Relationship")
        .iter()
        .map(|t| {
            let a = attrs_of(t);
            let base = rels.split("/_rels/").next().unwrap_or("");
            let base = if rels.starts_with("_rels/") { "" } else { base };
            let mut segs: Vec<&str> = if base.is_empty() { Vec::new() } else { base.split('/').collect() };
            for s in a["Target"].split('/') {
                if s == ".." {
                    segs.pop();
                } else {
                    segs.push(s);
                }
            }
            (a["Type"].rsplit('/').next().unwrap().to_string(), segs.join("/"))
        })
        .collect()
}

fn rels_of(p: &str) -> String {
    let (dir, file) = p.rsplit_once('/').unwrap();
    format!("{dir}/_rels/{file}.rels")
}

/// What Excel checks before it will open a pivot: each pivotTable relates to
/// an existing cache with a content type, the workbook lists that cache with
/// the table's cacheId, the fields line up with the cache's, item indexes
/// are in range, and the records match the cache's fields.
fn check_pivot_parts(bytes: &[u8]) {
    let types = part(bytes, "[Content_Types].xml").unwrap();
    let wbx = part(bytes, "xl/workbook.xml").unwrap();
    let wb_rels = rel_targets(bytes, "xl/_rels/workbook.xml.rels");
    let rid_target: HashMap<String, String> = tags(&part(bytes, "xl/_rels/workbook.xml.rels").unwrap(), "Relationship")
        .iter()
        .map(|t| {
            let a = attrs_of(t);
            (a["Id"].clone(), format!("xl/{}", a["Target"]))
        })
        .collect();
    let mut cache_by_id: HashMap<String, String> = HashMap::new();
    for t in tags(&wbx, "pivotCache") {
        let a = attrs_of(t);
        let target = rid_target.get(&a["r:id"]).unwrap_or_else(|| panic!("workbook pivotCache {} has no relationship", a["r:id"]));
        assert!(part(bytes, target).is_some(), "missing cache {target}");
        cache_by_id.insert(a["cacheId"].clone(), target.clone());
    }
    let _ = wb_rels;
    for p in parts(bytes) {
        if !p.starts_with("xl/pivotTables/") || p.contains("_rels") {
            continue;
        }
        assert!(types.contains(&format!("PartName=\"/{p}\"")), "no content type for {p}");
        let table = part(bytes, &p).unwrap();
        let root = attrs_of(tags(&table, "pivotTableDefinition")[0]);
        let cache_part = rel_targets(bytes, &rels_of(&p)).into_iter().find(|r| r.0 == "pivotCacheDefinition").expect("table → cache").1;
        assert_eq!(cache_by_id.get(&root["cacheId"]), Some(&cache_part), "{p}: cacheId names the cache it relates to");
        assert!(types.contains(&format!("PartName=\"/{cache_part}\"")));
        let cache = part(bytes, &cache_part).unwrap();
        let fields_in_cache = count(&cache, "cacheField");
        let shared: Vec<usize> = cache
            .split("<cacheField ")
            .skip(1)
            .map(|f| {
                let si = f.split("</cacheField>").next().unwrap();
                ["<s ", "<n ", "<m/>", "<d ", "<b ", "<e "].iter().map(|k| si.matches(k).count()).sum()
            })
            .collect();
        assert_eq!(count(&table, "pivotField"), fields_in_cache, "{p}: one pivotField per cache field");
        for (i, f) in table.split("<pivotField ").skip(1).enumerate() {
            let f = f.split("</pivotField>").next().unwrap();
            for item in tags(f, "item") {
                if let Some(x) = attrs_of(item).get("x") {
                    assert!(x.parse::<usize>().unwrap() < shared[i], "{p}: item x={x} beyond field {i}'s {} shared items", shared[i]);
                }
            }
        }
        for d in tags(&table, "dataField") {
            assert!(attrs_of(d)["fld"].parse::<usize>().unwrap() < fields_in_cache);
        }
        // Records, if any, hold one value per field per record.
        let cache_root = attrs_of(tags(&cache, "pivotCacheDefinition")[0]);
        if let Some(rec) = rel_targets(bytes, &rels_of(&cache_part)).into_iter().find(|r| r.0 == "pivotCacheRecords") {
            let records = part(bytes, &rec.1).expect("records part");
            assert!(types.contains(&format!("PartName=\"/{}\"", rec.1)));
            let n = count(&records, "r");
            assert_eq!(cache_root.get("recordCount").map(|c| c.parse::<usize>().unwrap()), Some(n));
            for r in records.split("<r>").skip(1) {
                let r = r.split("</r>").next().unwrap();
                let vals = ["<x", "<s ", "<n ", "<m/>", "<d ", "<b ", "<e "].iter().map(|k| r.matches(k).count()).sum::<usize>();
                assert_eq!(vals, fields_in_cache);
            }
        }
    }
    // The sheet relates to each table.
    let tables_related: usize = parts(bytes).iter().filter(|p| p.starts_with("xl/worksheets/_rels/")).map(|r| rel_targets(bytes, r).iter().filter(|t| t.0 == "pivotTable").count()).sum();
    let tables: usize = parts(bytes).iter().filter(|p| p.starts_with("xl/pivotTables/") && !p.contains("_rels")).count();
    assert_eq!(tables_related, tables, "every pivotTable part is related from a sheet");
}

fn load(bytes: &[u8]) -> Workbook {
    import(bytes).unwrap().load()
}

#[test]
fn the_fixture_is_consistent() {
    check_pivot_parts(&fixture());
}

#[test]
fn import_models_what_it_can_and_keeps_the_rest() {
    let wb = load(&fixture());
    let p = &wb.pivots()[0];
    assert_eq!((p.name.as_str(), p.sheet, p.table, p.filters), ("PivotTable1", 1, (2, 0, 6, 1), Some((0, 0, 0, 1))));
    assert!(p.editable);
    assert_eq!(p.source, Source { sheet: 0, area: Some((0, 0, 5, 3)), name: None });
    assert_eq!((p.rows.clone(), p.pages.clone(), p.layout), (vec![0], vec![1], Layout::Compact));
    assert_eq!(p.values, vec![ValueField { field: 3, summary: Summary::Sum, name: "Sum of Sales".into(), format: None }]);
    let names: Vec<&str> = p.fields.iter().map(|f| f.name.as_str()).collect();
    assert_eq!(names, ["Region", "Product", "Date", "Sales"]);
    // Items in the order the pivotTable lists them (sorted), not the cache's.
    let regions: Vec<String> = p.fields[0].items.iter().map(|i| i.value().display()).collect();
    assert_eq!(regions, ["East", "North", "West"]);
    // "% of total" isn't modelled: kept, protected, not editable.
    let q = &wb.pivots()[1];
    assert_eq!((q.name.as_str(), q.table, q.editable), ("PivotTable2", (2, 4, 5, 5), false));
    assert!(wb.pivot_at(1, 4, 5).is_some());
}

#[test]
fn untouched_and_refreshed_pivots_export_unchanged() {
    let src = fixture();
    let mut wb = load(&src);
    assert_eq!(export(Some(&src), &wb).unwrap(), src);
    // xlsx-base's refresh lays the pivot out exactly as Excel did.
    let before: Vec<(u32, u32, String)> = (0..8).flat_map(|r| (0..2).map(move |c| (r, c))).map(|(r, c)| (r, c, wb.input(1, r, c))).collect();
    wb.refresh_pivot(1, "PivotTable1").unwrap();
    let after: Vec<(u32, u32, String)> = (0..8).flat_map(|r| (0..2).map(move |c| (r, c))).map(|(r, c)| (r, c, wb.input(1, r, c))).collect();
    assert_eq!(after, before);
    assert_eq!(export(Some(&src), &wb).unwrap(), src);
    assert!(wb.refresh_pivot(1, "PivotTable2").is_err(), "an unmodelled pivot can't refresh");
}

#[test]
fn a_refresh_after_new_data_rewrites_only_what_changed() {
    let src = fixture();
    let mut wb = load(&src);
    // A new value for an existing item: cells change, the layout doesn't.
    wb.set(0, &[(1, 3, "11".into())]);
    wb.refresh_pivot(1, "PivotTable1").unwrap();
    let out = export(Some(&src), &wb).unwrap();
    keep("new_value", &out);
    assert_eq!(part(&out, "xl/pivotTables/pivotTable1.xml"), part(&src, "xl/pivotTables/pivotTable1.xml"));
    assert_eq!(load(&out).input(1, 3, 1), "41");
    // A new item: the pivot's layout changed, so its parts are rewritten. Its
    // cache is shared with PivotTable2, so it gets a cache of its own and
    // PivotTable2's parts stay as they were.
    wb.set(0, &[(6, 0, "South".into()), (6, 1, "Pears".into()), (6, 2, "1/5/2026".into()), (6, 3, "7".into())]);
    wb.refresh_pivot(1, "PivotTable1").unwrap();
    let mut p = wb.pivots()[0].clone();
    // (The source range doesn't grow by itself: widen it, as Change Data Source does.)
    p.source.area = Some((0, 0, 6, 3));
    wb.set_pivot(p).unwrap();
    let out = export(Some(&src), &wb).unwrap();
    keep("new_item", &out);
    check_pivot_parts(&out);
    for same in ["xl/pivotTables/pivotTable2.xml", "xl/pivotCache/pivotCacheDefinition1.xml", "xl/pivotCache/pivotCacheRecords1.xml"] {
        assert_eq!(part(&out, same), part(&src, same), "{same}");
    }
    let t1 = part(&out, "xl/pivotTables/pivotTable1.xml").unwrap();
    assert!(t1.contains(r#"cacheId="2""#) && t1.contains(r#"<location ref="A3:B8""#), "{t1}");
    assert!(part(&out, "xl/pivotCache/pivotCacheDefinition2.xml").unwrap().contains(r#"refreshOnLoad="1""#));
    let back = load(&out);
    let q = &back.pivots()[0];
    assert!(q.editable);
    assert_eq!(q.fields[0].items.iter().map(|i| i.value().display()).collect::<Vec<_>>(), ["East", "North", "West", "South"]);
    assert_eq!(q.source.area, Some((0, 0, 6, 3)));
    assert!(!back.pivots()[1].editable);
}

#[test]
fn edited_layouts_are_rewritten_and_read_back() {
    let src = fixture();
    let mut wb = load(&src);
    let mut p = wb.pivots()[0].clone();
    p.rows = vec![0, 1];
    p.pages.clear();
    p.layout = Layout::Tabular;
    p.values.push(ValueField { field: 3, summary: Summary::Average, name: "Average of Sales".into(), format: Some("0.00".into()) });
    wb.set_pivot(p.clone()).unwrap();
    let out = export(Some(&src), &wb).unwrap();
    keep("edited", &out);
    check_pivot_parts(&out);
    let back = load(&out);
    let q = &back.pivots()[0];
    assert_eq!((q.rows.clone(), q.pages.clone(), q.layout, q.values.len()), (vec![0, 1], vec![], Layout::Tabular, 2));
    assert_eq!(q.values[1].format.as_deref(), Some("0.00"));
    assert_eq!(q.table, wb.pivots()[0].table);
    // Its cells are written as cells too, so the file reads right before a refresh.
    for r in q.table.0..=q.table.2 {
        for c in q.table.1..=q.table.3 {
            assert_eq!(back.input(1, r, c), wb.input(1, r, c), "{r},{c}");
        }
    }
    // Writing again from the re-imported file changes nothing.
    assert_eq!(export(Some(&out), &back).unwrap(), out);
}

#[test]
fn inserts_patch_locations_and_sources_in_place() {
    let src = fixture();
    let mut wb = load(&src);
    wb.insert_rows(1, 0, 2).unwrap();
    wb.insert_rows(0, 3, 1).unwrap();
    let out = export(Some(&src), &wb).unwrap();
    keep("moved", &out);
    check_pivot_parts(&out);
    let t1 = part(&out, "xl/pivotTables/pivotTable1.xml").unwrap();
    let t2 = part(&out, "xl/pivotTables/pivotTable2.xml").unwrap();
    assert!(t1.contains(r#"<location ref="A5:B9""#) && t2.contains(r#"<location ref="E5:F8""#));
    // Only the ref changed.
    assert_eq!(t1.replace("A5:B9", "A3:B7"), part(&src, "xl/pivotTables/pivotTable1.xml").unwrap());
    assert!(part(&out, "xl/pivotCache/pivotCacheDefinition1.xml").unwrap().contains(r#"<worksheetSource ref="A1:D7" sheet="Data"/>"#));
    assert_eq!(part(&out, "xl/pivotCache/pivotCacheRecords1.xml"), part(&src, "xl/pivotCache/pivotCacheRecords1.xml"));
    let back = load(&out);
    assert_eq!(back.pivots()[0].table, (4, 0, 8, 1));
    assert_eq!(back.pivots()[0].source.area, Some((0, 0, 6, 3)));
    // A renamed source sheet is renamed in the cache too.
    let mut wb = load(&src);
    wb.rename_sheet(0, "Q1 Data").unwrap();
    let out = export(Some(&src), &wb).unwrap();
    assert!(part(&out, "xl/pivotCache/pivotCacheDefinition1.xml").unwrap().contains(r#"sheet="Q1 Data""#));
}

#[test]
fn deleted_pivots_take_their_parts_and_unused_caches() {
    let src = fixture();
    let mut wb = load(&src);
    wb.delete_pivot(1, "PivotTable1").unwrap();
    let out = export(Some(&src), &wb).unwrap();
    check_pivot_parts(&out);
    assert!(part(&out, "xl/pivotTables/pivotTable1.xml").is_none());
    assert!(!part(&out, "[Content_Types].xml").unwrap().contains("pivotTable1.xml"));
    assert!(part(&out, "xl/pivotCache/pivotCacheDefinition1.xml").is_some(), "PivotTable2 still uses the cache");
    assert_eq!(load(&out).pivots().len(), 1);
    wb.delete_pivot(1, "PivotTable2").unwrap();
    let out = export(Some(&src), &wb).unwrap();
    keep("deleted", &out);
    check_pivot_parts(&out);
    assert!(parts(&out).iter().all(|p| !p.contains("pivot")), "{:?}", parts(&out));
    let wbx = part(&out, "xl/workbook.xml").unwrap();
    assert!(!wbx.contains("pivotCache"), "{wbx}");
    assert!(!part(&out, "xl/_rels/workbook.xml.rels").unwrap().contains("pivotCache"));
    assert!(!part(&out, "[Content_Types].xml").unwrap().contains("pivot"));
    // Deleting the sheet the pivots are on does the same.
    let mut wb = load(&src);
    wb.delete_sheet(1).unwrap();
    let out = export(Some(&src), &wb).unwrap();
    check_pivot_parts(&out);
    assert!(parts(&out).iter().all(|p| !p.contains("pivot")), "{:?}", parts(&out));
}

fn sales_book() -> Workbook {
    let mut wb = Workbook::new();
    let rows = [["Region", "Product", "Sales"], ["East", "Apples", "10"], ["West", "Apples", "20"], ["East", "Pears", "30"], ["", "Pears", "1.5"]];
    let cells: Vec<(u32, u32, String)> =
        rows.iter().enumerate().flat_map(|(r, row)| row.iter().enumerate().filter(|(_, v)| !v.is_empty()).map(move |(c, v)| (r as u32, c as u32, v.to_string()))).collect();
    wb.set(0, &cells);
    wb.add_sheet("Summary").unwrap();
    wb
}

fn new_pivot(wb: &mut Workbook, f: impl FnOnce(&mut Pivot)) {
    let mut p = wb.new_pivot(1, (2, 0), Source { sheet: 0, area: Some((0, 0, 4, 2)), name: None }).unwrap();
    f(&mut p);
    wb.create_pivot(p).unwrap();
}

#[test]
fn new_pivots_are_written_as_excel_parts() {
    type Shape = (&'static str, Box<dyn Fn(&mut Pivot)>);
    let shapes: Vec<Shape> = vec![
        ("rows", Box::new(|p| {
            p.rows = vec![0];
            p.values = vec![ValueField { field: 2, summary: Summary::Sum, name: "Sum of Sales".into(), format: None }];
        })),
        ("rows_cols_filter", Box::new(|p| {
            p.rows = vec![0];
            p.cols = vec![1];
            p.pages = vec![2];
            p.values = vec![ValueField { field: 2, summary: Summary::Count, name: "Count of Sales".into(), format: None }];
        })),
        ("two_values_tabular", Box::new(|p| {
            p.rows = vec![1, 0];
            p.layout = Layout::Tabular;
            p.subtotals = false;
            p.grand_col = false;
            p.values = vec![
                ValueField { field: 2, summary: Summary::Sum, name: "Sum of Sales".into(), format: None },
                ValueField { field: 2, summary: Summary::Max, name: "Max of Sales".into(), format: None },
            ];
        })),
        ("filtered_items", Box::new(|p| {
            p.rows = vec![1];
            p.pages = vec![0];
            p.fields[0].hidden = vec![0];
            p.values = vec![ValueField { field: 2, summary: Summary::Average, name: "Average of Sales".into(), format: None }];
        })),
        ("empty", Box::new(|_| {})),
    ];
    for (name, shape) in shapes {
        let mut wb = sales_book();
        new_pivot(&mut wb, |p| shape(p));
        let out = export(None, &wb).unwrap();
        keep(&format!("new_{name}"), &out);
        check_pivot_parts(&out);
        let back = load(&out);
        let (a, b) = (&wb.pivots()[0], &back.pivots()[0]);
        assert!(b.editable, "{name}: reads back as a pivot xlsx-base can edit");
        assert_eq!((&b.rows, &b.cols, &b.pages, &b.values, b.layout, b.subtotals, b.grand_col, b.grand_row), (&a.rows, &a.cols, &a.pages, &a.values, a.layout, a.subtotals, a.grand_col, a.grand_row), "{name}");
        assert_eq!((b.table, b.filters, &b.source), (a.table, a.filters, &a.source), "{name}");
        for (fa, fb) in a.fields.iter().zip(&b.fields) {
            if a.rows.iter().chain(&a.cols).chain(&a.pages).any(|&i| a.fields[i].name == fa.name) {
                assert_eq!(fa, fb, "{name}: field {}", fa.name);
            }
        }
        assert_eq!(export(Some(&out), &back).unwrap(), out, "{name}: unchanged on a second export");
    }
}

#[test]
fn a_new_pivot_in_an_opened_file_gets_the_next_cache_id() {
    let src = fixture();
    let mut wb = load(&src);
    let id = wb.add_sheet("More").unwrap();
    let mut p = wb.new_pivot(id, (2, 0), Source { sheet: 0, area: Some((0, 0, 5, 3)), name: None }).unwrap();
    p.rows = vec![2];
    p.values = vec![ValueField { field: 3, summary: Summary::Sum, name: "Sum of Sales".into(), format: None }];
    wb.create_pivot(p).unwrap();
    let out = export(Some(&src), &wb).unwrap();
    keep("new_in_file", &out);
    check_pivot_parts(&out);
    assert!(part(&out, "xl/workbook.xml").unwrap().contains(r#"<pivotCache cacheId="1" r:id="rId6"/><pivotCache cacheId="2" "#));
    assert_eq!(part(&out, "xl/pivotTables/pivotTable1.xml"), part(&src, "xl/pivotTables/pivotTable1.xml"));
    let back = load(&out);
    assert_eq!(back.pivots().len(), 3);
    // Dates are cache items as dates, and labels keep the source's format.
    let cache = part(&out, "xl/pivotCache/pivotCacheDefinition2.xml").unwrap();
    assert!(cache.contains(r#"<cacheField name="Date" numFmtId="14"><sharedItems containsSemiMixedTypes="0" containsNonDate="0" containsDate="1" containsString="0" minDate="2026-01-05T00:00:00" maxDate="2026-02-01T00:00:00" count="2"><d v="2026-01-05T00:00:00"/><d v="2026-02-01T00:00:00"/>"#), "{cache}");
    assert_eq!(back.display(2, 3, 0).text.len(), "1/5/2026".len());
}
