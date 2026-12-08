//! Pivot tables in `.xlsx` files.
//!
//! A pivot is three or four parts: the sheet relates to a pivotTable part
//! (layout: which fields go where, the items shown, the output's location),
//! which relates to a pivotCacheDefinition (the source range, and each field's
//! distinct items, "shared items"), which relates to pivotCacheRecords (the
//! source rows, as indexes into the shared items). The workbook lists every
//! cache in `<pivotCaches>` with the `cacheId` the pivotTable names.
//!
//! Import reads enough of these to model each pivot (`Pivot`); one using
//! features xlsx-base doesn't model is kept as uneditable. Export leaves a pivot's
//! parts byte for byte unless its model changed: a pivot that only moved (rows
//! inserted above it, or into its source) gets its refs patched in place; an
//! edited one has its pivotTable and cache rewritten; a new one gets new parts.
//! Written caches carry `refreshOnLoad="1"`, so Excel rebuilds them from the
//! source on open, but they're complete (fields, shared items, records) so
//! Excel can validate the pivotTable against them first.

use std::collections::{HashMap, HashSet};

use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, XmlVersion};

use crate::numfmt::{builtin, serial_date};
use crate::package::{target_path, PackageEdit};
use crate::parse::col_name;
use crate::value::ErrorKind;
use crate::workbook::{Area, Workbook};
use crate::xlsx::{attr, parse_area, rels_path, Package};
use crate::zip::Zip;

use super::compute::{read_source, render_full, with_fields, Rendered, SourceData};
use super::{Field, Item, Layout, Pivot, Sort, Source, Summary, ValueField};

/// A <dataField>: its field, summary, name and number format.
type DataField = (usize, Summary, String, Option<String>);

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const TABLE_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml";
const CACHE_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml";
const RECORDS_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheRecords+xml";

// ---- Reading -----------------------------------------------------------------

/// A pivot as the file has it, with where its parts are.
pub(crate) struct FilePivot {
    pub pivot: Pivot,
    pub part: String,
    pub sheet_path: String,
    pub cache_part: Option<String>,
    pub cache_id: Option<u32>,
    /// The source as the cache names it: (sheet name, ref), when by range.
    pub source_ref: Option<(String, String)>,
    /// The table's `<pivotTableStyleInfo>`, carried over when it's rewritten.
    pub style_info: Option<String>,
}

/// (id, type, package path) for each internal relationship of `part`.
fn rels_of(zip: &Zip, part: &str) -> Vec<(String, String, String)> {
    let path = rels_path(part);
    let Ok(xml) = zip.read(&path) else { return Vec::new() };
    let mut r = Reader::from_reader(&xml[..]);
    let mut out = Vec::new();
    while let Ok(ev) = r.read_event() {
        match ev {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "Relationship" => {
                if attr(&e, "TargetMode").as_deref() == Some("External") {
                    continue;
                }
                let target = attr(&e, "Target").unwrap_or_default();
                out.push((attr(&e, "Id").unwrap_or_default(), attr(&e, "Type").unwrap_or_default(), target_path(part, &target)));
            }
            Event::Eof => break,
            _ => {}
        }
    }
    out
}

/// The `r:id` attribute (any prefix bound to the relationships namespace).
fn rel_id(e: &BytesStart) -> Option<String> {
    e.attributes()
        .flatten()
        .find(|a| a.key.prefix().is_some() && a.key.local_name().as_ref() == "id")
        .and_then(|a| a.normalized_value(XmlVersion::Implicit1_0).ok().map(|v| v.into_owned()))
}

fn local(e: &BytesStart) -> String {
    e.local_name().as_ref().to_string()
}

fn yes(v: Option<String>, default: bool) -> bool {
    match v.as_deref() {
        Some("1" | "true") => true,
        Some("0" | "false") => false,
        _ => default,
    }
}

/// An ISO date-time from the file (`2026-01-31T00:00:00`) as a serial.
fn iso_serial(s: &str) -> Option<f64> {
    let (date, time) = s.split_once('T').unwrap_or((s, ""));
    let mut d = date.split('-');
    let (y, m, day): (i64, u32, u32) = (d.next()?.parse().ok()?, d.next()?.parse().ok()?, d.next()?.parse().ok()?);
    let mut serial = crate::numfmt::date_serial(y, m, day);
    if !time.is_empty() {
        let t: Vec<f64> = time.split(':').filter_map(|x| x.parse().ok()).collect();
        serial += (t.first().unwrap_or(&0.0) * 3600.0 + t.get(1).unwrap_or(&0.0) * 60.0 + t.get(2).unwrap_or(&0.0)) / 86400.0;
    }
    Some(serial)
}

fn iso(serial: f64) -> String {
    let day = serial.floor();
    let (y, m, d) = serial_date(day as i64);
    let secs = ((serial - day) * 86400.0).round() as i64;
    format!("{y:04}-{m:02}-{d:02}T{:02}:{:02}:{:02}", secs / 3600, (secs / 60) % 60, secs % 60)
}

/// A shared item element as an item.
fn item_of(e: &BytesStart) -> Option<Item> {
    let v = attr(e, "v");
    Some(match local(e).as_str() {
        "m" => Item::Blank,
        "s" => Item::Text(v.unwrap_or_default()),
        "n" => Item::Number(v?.parse().ok()?),
        "d" => Item::Number(iso_serial(&v?)?),
        "b" => Item::Bool(yes(v, false)),
        "e" => Item::Error(ErrorKind::parse(&v?).unwrap_or(ErrorKind::NA)),
        _ => return None,
    })
}

struct CacheField {
    name: String,
    items: Vec<Item>,
    /// Calculated or grouped fields, which xlsx-base doesn't model.
    unsupported: bool,
}

struct Cache {
    /// (sheet, ref) or a table / defined name; None for other kinds of source.
    sheet: Option<String>,
    reference: Option<String>,
    name: Option<String>,
    fields: Vec<CacheField>,
    worksheet: bool,
}

fn read_cache(xml: &[u8]) -> Result<Cache, String> {
    let mut r = Reader::from_reader(xml);
    let mut c = Cache { sheet: None, reference: None, name: None, fields: Vec::new(), worksheet: false };
    let mut in_shared = false;
    loop {
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let (e, open) = match &ev {
            Event::Start(e) => (e.clone(), true),
            Event::Empty(e) => (e.clone(), false),
            Event::End(e) => {
                if e.local_name().as_ref() == "sharedItems" {
                    in_shared = false;
                }
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        match local(&e).as_str() {
            "cacheSource" => c.worksheet = attr(&e, "type").as_deref() == Some("worksheet"),
            "worksheetSource" => {
                c.sheet = attr(&e, "sheet");
                c.reference = attr(&e, "ref");
                c.name = attr(&e, "name");
                if rel_id(&e).is_some() {
                    // A source in another workbook.
                    c.worksheet = false;
                }
            }
            "cacheField" => c.fields.push(CacheField {
                name: attr(&e, "name").unwrap_or_default(),
                items: Vec::new(),
                unsupported: attr(&e, "formula").is_some() || attr(&e, "databaseField").as_deref() == Some("0"),
            }),
            "sharedItems" => in_shared = open,
            "fieldGroup" | "rangePr" | "discretePr" | "groupItems" => {
                if let Some(f) = c.fields.last_mut() {
                    f.unsupported = true;
                }
            }
            _ if in_shared => {
                if let (Some(f), Some(it)) = (c.fields.last_mut(), item_of(&e)) {
                    f.items.push(it);
                }
            }
            _ => {}
        }
    }
    Ok(c)
}

/// Number formats the styles part defines, by id.
fn style_formats(zip: &Zip, pkg: &Package) -> HashMap<u32, String> {
    let mut out = HashMap::new();
    let Some(xml) = pkg.styles.as_ref().and_then(|p| zip.read(p).ok()) else { return out };
    let mut r = Reader::from_reader(&xml[..]);
    while let Ok(ev) = r.read_event() {
        match ev {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "numFmt" => {
                if let (Some(id), Some(code)) = (attr(&e, "numFmtId").and_then(|v| v.parse().ok()), attr(&e, "formatCode")) {
                    out.insert(id, code);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    out
}

/// What a table or defined name refers to: (sheet id, area).
fn named_sources(zip: &Zip, pkg: &Package, sheets: &[(u32, String, String)]) -> HashMap<String, (u32, Area)> {
    let mut out = HashMap::new();
    for (id, _, path) in sheets {
        for (_, kind, target) in rels_of(zip, path) {
            if !kind.ends_with("/table") {
                continue;
            }
            let Ok(xml) = zip.read(&target) else { continue };
            let mut r = Reader::from_reader(&xml[..]);
            while let Ok(ev) = r.read_event() {
                match ev {
                    Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "table" => {
                        if let Some(a) = attr(&e, "ref").and_then(|s| parse_area(&s)) {
                            for n in [attr(&e, "name"), attr(&e, "displayName")].into_iter().flatten() {
                                out.insert(n.to_lowercase(), (*id, a));
                            }
                        }
                        break;
                    }
                    Event::Eof => break,
                    _ => {}
                }
            }
        }
    }
    // Workbook-scoped defined names that are one area on one sheet.
    if let Ok(xml) = zip.read(&pkg.workbook) {
        let mut r = Reader::from_reader(&xml[..]);
        let mut current: Option<String> = None;
        let mut text = String::new();
        while let Ok(ev) = r.read_event() {
            match &ev {
                Event::Start(e) if e.local_name().as_ref() == "definedName" => {
                    current = attr(e, "localSheetId").is_none().then(|| attr(e, "name").unwrap_or_default());
                    text.clear();
                }
                Event::End(e) if e.local_name().as_ref() == "definedName" => {
                    if let Some(name) = current.take() {
                        if let Some((sheet, area)) = text.rsplit_once('!') {
                            let sheet = sheet.trim_matches('\'').replace("''", "'");
                            if let (Some(s), Some(a)) = (sheets.iter().find(|s| s.1.eq_ignore_ascii_case(&sheet)), parse_area(&area.replace('$', ""))) {
                                out.entry(name.to_lowercase()).or_insert((s.0, a));
                            }
                        }
                    }
                }
                Event::Eof => break,
                _ => crate::xlsx::push_text(&mut text, &ev),
            }
        }
    }
    out
}

/// Every pivot table on the file's worksheets.
pub(crate) fn read_pivots(zip: &Zip, pkg: &Package) -> Vec<FilePivot> {
    let sheets: Vec<(u32, String, String)> =
        pkg.worksheets().enumerate().map(|(i, s)| (i as u32, s.name.clone(), s.path.clone().expect("worksheet"))).collect();
    let mut out = Vec::new();
    // cacheId → cache part, from the workbook's list.
    let wb_rels = rels_of(zip, &pkg.workbook);
    let mut caches: HashMap<u32, String> = HashMap::new();
    if let Ok(xml) = zip.read(&pkg.workbook) {
        let mut r = Reader::from_reader(&xml[..]);
        while let Ok(ev) = r.read_event() {
            match ev {
                Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "pivotCache" => {
                    if let (Some(id), Some(rid)) = (attr(&e, "cacheId").and_then(|v| v.parse().ok()), rel_id(&e)) {
                        if let Some((_, _, path)) = wb_rels.iter().find(|r| r.0 == rid) {
                            caches.insert(id, path.clone());
                        }
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
    }
    let mut named: Option<HashMap<String, (u32, Area)>> = None;
    let mut formats: Option<HashMap<u32, String>> = None;
    for (id, _, path) in &sheets {
        for (_, kind, part) in rels_of(zip, path) {
            if !kind.ends_with("/pivotTable") {
                continue;
            }
            let Ok(xml) = zip.read(&part) else { continue };
            let formats = formats.get_or_insert_with(|| style_formats(zip, pkg));
            if let Some(fp) = read_table(zip, &xml, &part, path, *id, &caches, &sheets, &mut named, pkg, formats) {
                out.push(fp);
            }
        }
    }
    out
}

#[allow(clippy::too_many_arguments)]
fn read_table(
    zip: &Zip,
    xml: &[u8],
    part: &str,
    sheet_path: &str,
    sheet: u32,
    caches: &HashMap<u32, String>,
    sheets: &[(u32, String, String)],
    named: &mut Option<HashMap<String, (u32, Area)>>,
    pkg: &Package,
    formats: &HashMap<u32, String>,
) -> Option<FilePivot> {
    struct PF {
        compact: bool,
        outline: bool,
        sort: Sort,
        subtotal: bool,
        /// (shared item index, hidden), in display order.
        items: Vec<(usize, bool)>,
        has_items: bool,
    }
    let mut ok = true;
    let mut name = String::new();
    let mut cache_id = None;
    let mut location: Option<Area> = None;
    let mut page_rows = 0u32;
    let (mut grand_row, mut grand_col) = (true, true);
    let mut pfs: Vec<PF> = Vec::new();
    let (mut rows, mut cols): (Vec<i64>, Vec<i64>) = (Vec::new(), Vec::new());
    let mut pages: Vec<(usize, Option<usize>)> = Vec::new();
    let mut values: Vec<DataField> = Vec::new();
    let mut style_info = None;
    let mut stack: Vec<String> = Vec::new();
    let mut r = Reader::from_reader(xml);
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().ok()?;
        let after = r.buffer_position() as usize;
        let (e, open) = match &ev {
            Event::Start(e) => (e.clone(), true),
            Event::Empty(e) => (e.clone(), false),
            Event::End(_) => {
                stack.pop();
                continue;
            }
            Event::Eof => break,
            _ => continue,
        };
        let tag = local(&e);
        let parent = stack.last().map(String::as_str).unwrap_or("");
        match tag.as_str() {
            "pivotTableDefinition" => {
                name = attr(&e, "name").unwrap_or_default();
                cache_id = attr(&e, "cacheId").and_then(|v| v.parse::<u32>().ok());
                grand_row = yes(attr(&e, "colGrandTotals"), true);
                grand_col = yes(attr(&e, "rowGrandTotals"), true);
                if yes(attr(&e, "dataOnRows"), false) || attr(&e, "dataPosition").is_some() {
                    ok = false;
                }
            }
            "location" => {
                location = attr(&e, "ref").and_then(|s| parse_area(&s));
                page_rows = attr(&e, "rowPageCount").and_then(|v| v.parse().ok()).unwrap_or(0);
                if attr(&e, "colPageCount").and_then(|v| v.parse::<u32>().ok()).unwrap_or(1) > 1 {
                    ok = false;
                }
            }
            "pivotField" => {
                const OTHER_SUBTOTALS: [&str; 11] = [
                    "sumSubtotal",
                    "countASubtotal",
                    "avgSubtotal",
                    "maxSubtotal",
                    "minSubtotal",
                    "productSubtotal",
                    "countSubtotal",
                    "stdDevSubtotal",
                    "stdDevPSubtotal",
                    "varSubtotal",
                    "varPSubtotal",
                ];
                if OTHER_SUBTOTALS.iter().any(|a| yes(attr(&e, a), false)) {
                    ok = false;
                }
                pfs.push(PF {
                    compact: yes(attr(&e, "compact"), true),
                    outline: yes(attr(&e, "outline"), true),
                    sort: match attr(&e, "sortType").as_deref() {
                        Some("ascending") => Sort::Ascending,
                        Some("descending") => Sort::Descending,
                        _ => Sort::Manual,
                    },
                    subtotal: yes(attr(&e, "defaultSubtotal"), true),
                    items: Vec::new(),
                    has_items: false,
                });
            }
            "items" if parent == "pivotField" => {
                if let Some(f) = pfs.last_mut() {
                    f.has_items = true;
                }
            }
            "item" if parent == "items" => match attr(&e, "t").as_deref() {
                Some("default") => {}
                Some(_) => ok = false,
                None => {
                    if attr(&e, "n").is_some() {
                        // A renamed item; xlsx-base shows items as the data has them.
                        ok = false;
                    }
                    match (pfs.last_mut(), attr(&e, "x").and_then(|v| v.parse::<usize>().ok())) {
                        (Some(f), Some(x)) => f.items.push((x, yes(attr(&e, "h"), false))),
                        _ => ok = false,
                    }
                }
            },
            "autoSortScope" | "filters" | "calculatedItems" | "pivotHierarchies" => ok = false,
            "field" if parent == "rowFields" => rows.push(attr(&e, "x").and_then(|v| v.parse().ok()).unwrap_or(-1)),
            "field" if parent == "colFields" => cols.push(attr(&e, "x").and_then(|v| v.parse().ok()).unwrap_or(-1)),
            "pageField" => match attr(&e, "fld").and_then(|v| v.parse().ok()) {
                Some(f) => pages.push((f, attr(&e, "item").and_then(|v| v.parse().ok()))),
                None => ok = false,
            },
            "dataField" => {
                let summary = Summary::from_xml(attr(&e, "subtotal").as_deref().unwrap_or("sum"));
                let fld = attr(&e, "fld").and_then(|v| v.parse::<usize>().ok());
                match (summary, fld) {
                    (Some(s), Some(f)) if attr(&e, "showDataAs").is_none() => {
                        let format = attr(&e, "numFmtId").and_then(|v| v.parse::<u32>().ok()).filter(|&id| id != 0).and_then(|id| {
                            builtin(id).map(str::to_string).or_else(|| formats.get(&id).cloned())
                        });
                        values.push((f, s, attr(&e, "name").unwrap_or_default(), format));
                    }
                    _ => ok = false,
                }
            }
            "pivotTableStyleInfo" => style_info = Some(String::from_utf8_lossy(&xml[before..after]).into_owned()),
            _ => {}
        }
        if open {
            stack.push(tag);
        }
    }
    let table = location?;
    let cache_part = cache_id
        .and_then(|id| caches.get(&id).cloned())
        .or_else(|| rels_of(zip, part).into_iter().find(|r| r.1.ends_with("/pivotCacheDefinition")).map(|r| r.2));
    let cache = cache_part.as_ref().and_then(|p| zip.read(p).ok()).and_then(|x| read_cache(&x).ok());
    let filters = (page_rows > 0 && table.0 > page_rows).then(|| (table.0 - page_rows - 1, table.1, table.0 - 2, table.1 + 1));
    let mut pivot = Pivot::new(&name, sheet, (table.0, table.1), Source { sheet, area: None, name: None });
    pivot.table = table;
    pivot.filters = filters;
    pivot.file = Some(part.to_string());
    pivot.grand_row = grand_row;
    pivot.grand_col = grand_col;
    let mut source_ref = None;
    match &cache {
        Some(c) if c.worksheet => {
            if let Some(n) = &c.name {
                pivot.source.name = Some(n.clone());
                let named = named.get_or_insert_with(|| named_sources(zip, pkg, sheets));
                match named.get(&n.to_lowercase()) {
                    Some(&(s, a)) => {
                        pivot.source.sheet = s;
                        pivot.source.area = Some(a);
                    }
                    None => ok = false,
                }
            } else if let (Some(s), Some(rf)) = (&c.sheet, &c.reference) {
                match sheets.iter().find(|x| x.1.eq_ignore_ascii_case(s)) {
                    Some(x) => {
                        pivot.source.sheet = x.0;
                        pivot.source.area = parse_area(&rf.replace('$', ""));
                    }
                    None => ok = false,
                }
                source_ref = Some((s.clone(), rf.clone()));
            } else if let Some(rf) = &c.reference {
                // No sheet: the pivot's own sheet.
                pivot.source.area = parse_area(&rf.replace('$', ""));
                source_ref = Some((String::new(), rf.clone()));
            } else {
                ok = false;
            }
            if c.fields.iter().any(|f| f.unsupported) || c.fields.len() != pfs.len() {
                ok = false;
            }
        }
        _ => ok = false,
    }
    // The model, if everything it uses is modelled.
    let axis_index = |v: &[i64], n: usize| v.iter().all(|&x| x >= 0 && (x as usize) < n);
    let n = pfs.len();
    // The values field (-2) may only be last among the column fields.
    let cols_plain: Vec<i64> = match cols.iter().position(|&x| x == -2) {
        Some(i) if i == cols.len() - 1 && values.len() > 1 => cols[..i].to_vec(),
        Some(_) => {
            ok = false;
            Vec::new()
        }
        None => cols.clone(),
    };
    if !axis_index(&rows, n) || !axis_index(&cols_plain, n) || pages.iter().any(|p| p.0 >= n) || values.iter().any(|v| v.0 >= n) {
        ok = false;
    }
    if ok {
        let cache = cache.as_ref().expect("checked");
        let axes: Vec<usize> = rows.iter().chain(&cols_plain).map(|&x| x as usize).collect();
        let (all_compact, all_tabular) = (axes.iter().all(|&f| pfs[f].compact && pfs[f].outline), axes.iter().all(|&f| !pfs[f].compact && !pfs[f].outline));
        pivot.layout = if all_compact {
            Layout::Compact
        } else if all_tabular {
            Layout::Tabular
        } else {
            ok = false;
            Layout::Compact
        };
        // Subtotals show for outer fields; the innermost one's setting doesn't show.
        let outer: Vec<usize> = rows.iter().rev().skip(1).chain(cols_plain.iter().rev().skip(1)).map(|&x| x as usize).collect();
        pivot.subtotals = match (outer.iter().all(|&f| pfs[f].subtotal), outer.iter().all(|&f| !pfs[f].subtotal)) {
            (true, _) => true,
            (_, true) => false,
            _ => {
                ok = false;
                true
            }
        };
        for (i, (pf, cf)) in pfs.iter().zip(&cache.fields).enumerate() {
            let mut f = Field::new(&cf.name);
            f.sort = pf.sort;
            if pf.has_items {
                for &(x, hidden) in &pf.items {
                    match cf.items.get(x) {
                        Some(it) => {
                            if hidden {
                                f.hidden.push(f.items.len() as u32);
                            }
                            f.items.push(it.clone());
                        }
                        None => ok = false,
                    }
                }
            } else {
                f.items = cf.items.clone();
            }
            // A filter showing one item names it; the rest are then not shown.
            if let Some(&(_, Some(item))) = pages.iter().find(|p| p.0 == i) {
                let shown = pf.items.get(item).map(|_| item);
                match shown {
                    Some(s) => f.hidden = (0..f.items.len() as u32).filter(|&j| j as usize != s).collect(),
                    None => ok = false,
                }
            }
            pivot.fields.push(f);
        }
        pivot.rows = rows.iter().map(|&x| x as usize).collect();
        pivot.cols = cols_plain.iter().map(|&x| x as usize).collect();
        pivot.pages = pages.iter().map(|p| p.0).collect();
        pivot.values = values.into_iter().map(|(field, summary, name, format)| ValueField { field, summary, name, format }).collect();
        if pivot.validate().is_err() {
            ok = false;
        }
    }
    if !ok {
        // Kept as the file has it: its cells, its place, its parts.
        pivot.editable = false;
        pivot.fields.clear();
        pivot.rows.clear();
        pivot.cols.clear();
        pivot.pages.clear();
        pivot.values.clear();
    }
    Some(FilePivot { pivot, part: part.to_string(), sheet_path: sheet_path.to_string(), cache_part, cache_id, source_ref, style_info })
}

// ---- Deciding what to write -----------------------------------------------------

/// The parts of a model export compares: everything but where it is.
fn core(p: &Pivot) -> Pivot {
    let mut q = p.clone();
    q.anchor = (0, 0);
    q.table = (0, 0, 0, 0);
    q.filters = None;
    q.source.area = None;
    q.source.sheet = 0;
    q.file = None;
    q.editable = true;
    // Items of fields off the axes don't show; refreshing fills them in.
    let axes: HashSet<usize> = q.rows.iter().chain(&q.cols).chain(&q.pages).copied().collect();
    for (i, f) in q.fields.iter_mut().enumerate() {
        if !axes.contains(&i) {
            f.items.clear();
            f.hidden.clear();
            f.sort = Sort::Manual;
        }
    }
    q
}

enum Work {
    New(usize),
    /// Rewrite the file's pivot (index into `file`) from the workbook's.
    Rewrite(usize, usize),
    /// Only its location or source moved.
    Patch(usize, usize),
    Drop(usize),
}

pub(crate) struct Plan {
    file: Vec<FilePivot>,
    work: Vec<Work>,
}

impl Plan {
    pub fn is_empty(&self) -> bool {
        self.work.is_empty()
    }
}

fn area_ref(&(r0, c0, r1, c1): &Area) -> String {
    let a = format!("{}{}", col_name(c0), r0 + 1);
    if (r0, c0) == (r1, c1) {
        a
    } else {
        format!("{a}:{}{}", col_name(c1), r1 + 1)
    }
}

pub(crate) fn plan(zip: &Zip, pkg: &Package, wb: &Workbook, from_file: bool) -> Plan {
    let file = if from_file { read_pivots(zip, pkg) } else { Vec::new() };
    let mut work = Vec::new();
    let mut matched = HashSet::new();
    for (i, p) in wb.pivots().iter().enumerate() {
        let found = p.file.as_ref().and_then(|part| file.iter().position(|f| f.part.eq_ignore_ascii_case(part) && f.pivot.sheet == p.sheet));
        match found {
            None => work.push(Work::New(i)),
            Some(j) => {
                matched.insert(j);
                let fp = &file[j];
                if core(p) != core(&fp.pivot) {
                    work.push(Work::Rewrite(i, j));
                } else {
                    let sheet_name = wb.sheets().iter().find(|s| s.id == p.source.sheet).map(|s| s.name.as_str());
                    let source_moved = match (&fp.source_ref, p.source.area) {
                        (Some((s, rf)), Some(a)) => parse_area(&rf.replace('$', "")) != Some(a) || (!s.is_empty() && Some(s.as_str()) != sheet_name),
                        _ => false,
                    };
                    if p.table != fp.pivot.table || source_moved {
                        work.push(Work::Patch(i, j));
                    }
                }
            }
        }
    }
    for j in 0..file.len() {
        if !matched.contains(&j) {
            work.push(Work::Drop(j));
        }
    }
    Plan { file, work }
}

// ---- Writing --------------------------------------------------------------------

fn esc(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            c if (c as u32) < 0x20 && !matches!(c, '\t' | '\n' | '\r') => {}
            c => out.push(c),
        }
    }
    out
}

fn num(n: f64) -> String {
    if n == 0.0 {
        "0".into()
    } else {
        n.to_string()
    }
}

fn item_xml(it: &Item, date: bool) -> String {
    match it {
        Item::Blank => "<m/>".into(),
        Item::Number(n) if date => format!(r#"<d v="{}"/>"#, iso(*n)),
        Item::Number(n) => format!(r#"<n v="{}"/>"#, num(*n)),
        Item::Text(s) => format!(r#"<s v="{}"/>"#, esc(s)),
        Item::Bool(b) => format!(r#"<b v="{}"/>"#, *b as u8),
        Item::Error(e) => format!(r#"<e v="{}"/>"#, esc(e.as_str())),
    }
}

/// The cache definition and records for a pivot, its fields up to date with `data`.
fn cache_xml(p: &Pivot, data: &SourceData, source: &str, records_rid: &str, orders: &[Vec<u32>]) -> (String, String) {
    let axes: HashSet<usize> = p.rows.iter().chain(&p.cols).chain(&p.pages).copied().collect();
    let mut fields_xml = String::new();
    // Per field: item index → position in the shared items, if enumerated.
    let mut positions: Vec<Option<HashMap<super::ItemKey, u32>>> = Vec::new();
    for (f, field) in p.fields.iter().enumerate() {
        let col = &data.columns[f];
        let date = data.dates[f];
        let (mut text, mut blank, mut number, mut boolean, mut error, mut long) = (false, false, false, false, false, false);
        let mut all_int = true;
        let (mut lo, mut hi) = (f64::INFINITY, f64::NEG_INFINITY);
        for it in col {
            match it {
                Item::Blank => blank = true,
                Item::Number(n) => {
                    number = true;
                    all_int &= n.fract() == 0.0;
                    lo = lo.min(*n);
                    hi = hi.max(*n);
                }
                Item::Text(s) => {
                    text = true;
                    long |= s.chars().count() > 255;
                }
                Item::Bool(_) => boolean = true,
                Item::Error(_) => error = true,
            }
        }
        // Numbers and dates off the axes are written in the records as they
        // are, as Excel does; anything else is listed once and indexed.
        let enumerate = axes.contains(&f) || text || boolean || error || (!number && blank);
        let mut a = String::new();
        let (num_items, date_items) = (number && !date, number && date);
        if !(text || blank || boolean || error) {
            a += r#" containsSemiMixedTypes="0""#;
        }
        if !(text || boolean || error || num_items) {
            a += r#" containsNonDate="0""#;
        }
        if date_items {
            a += r#" containsDate="1""#;
        }
        if !text {
            a += r#" containsString="0""#;
        }
        if blank {
            a += r#" containsBlank="1""#;
        }
        if [text, number, boolean, error].iter().filter(|x| **x).count() > 1 {
            a += r#" containsMixedTypes="1""#;
        }
        if num_items {
            a += r#" containsNumber="1""#;
            if all_int {
                a += r#" containsInteger="1""#;
            }
            a += &format!(r#" minValue="{}" maxValue="{}""#, num(lo), num(hi));
        }
        if date_items {
            a += &format!(r#" minDate="{}" maxDate="{}""#, iso(lo), iso(hi));
        }
        let fmt_id = if date { data.formats[f].as_deref().and_then(|code| (0..200).find(|&i| builtin(i) == Some(code))).unwrap_or(14) } else { 0 };
        if enumerate {
            let order = &orders[f];
            a += &format!(r#" count="{}""#, order.len());
            if long {
                a += r#" longText="1""#;
            }
            let items: String = order.iter().map(|&i| item_xml(&field.items[i as usize], date)).collect();
            fields_xml += &format!(r#"<cacheField name="{}" numFmtId="{fmt_id}"><sharedItems{a}>{items}</sharedItems></cacheField>"#, esc(&field.name));
            positions.push(Some(order.iter().enumerate().map(|(pos, &i)| (field.items[i as usize].key(), pos as u32)).collect()));
        } else {
            if long {
                a += r#" longText="1""#;
            }
            fields_xml += &format!(r#"<cacheField name="{}" numFmtId="{fmt_id}"><sharedItems{a}/></cacheField>"#, esc(&field.name));
            positions.push(None);
        }
    }
    let n = data.records();
    let def = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheDefinition xmlns="{MAIN}" xmlns:r="{REL}" r:id="{records_rid}" refreshOnLoad="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="{n}"><cacheSource type="worksheet">{source}</cacheSource><cacheFields count="{}">{fields_xml}</cacheFields></pivotCacheDefinition>"#,
        p.fields.len()
    );
    let mut rec = String::with_capacity(n * p.fields.len() * 12 + 256);
    rec += &format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotCacheRecords xmlns="{MAIN}" xmlns:r="{REL}" count="{n}">"#);
    for i in 0..n {
        rec += "<r>";
        for (f, pos) in positions.iter().enumerate() {
            let it = &data.columns[f][i];
            match pos {
                Some(m) => rec += &format!(r#"<x v="{}"/>"#, m.get(&it.key()).copied().unwrap_or(0)),
                None => rec += &item_xml(it, data.dates[f]),
            }
        }
        rec += "</r>";
    }
    rec += "</pivotCacheRecords>";
    (def, rec)
}

fn axis_items_xml(tag: &str, items: &[super::compute::AxisItem]) -> String {
    let mut s = format!(r#"<{tag} count="{}">"#, items.len());
    for it in items {
        s += "<i";
        if let Some(t) = it.t {
            s += &format!(r#" t="{t}""#);
        }
        if it.r > 0 {
            s += &format!(r#" r="{}""#, it.r);
        }
        if it.i > 0 {
            s += &format!(r#" i="{}""#, it.i);
        }
        if it.x.is_empty() {
            s += "/>";
            continue;
        }
        s += ">";
        for &x in &it.x {
            s += &if x == 0 { "<x/>".to_string() } else { format!(r#"<x v="{x}"/>"#) };
        }
        s += "</i>";
    }
    s + &format!("</{tag}>")
}

/// The pivotTable part, in the shapes Excel 2016 writes.
fn table_xml(p: &Pivot, r: &Rendered, cache_id: u32, style_info: Option<&str>) -> String {
    let k = p.values.len();
    let tabular = p.layout == Layout::Tabular;
    let mut x = format!(
        r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<pivotTableDefinition xmlns="{MAIN}" name="{}" cacheId="{cache_id}" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values"{}{} updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" outline="1" outlineData="1" multipleFieldFilters="0">"#,
        esc(&p.name),
        if p.grand_col { "" } else { r#" rowGrandTotals="0""# },
        if p.grand_row { "" } else { r#" colGrandTotals="0""# },
    );
    let np = p.pages.len();
    x += &format!(
        r#"<location ref="{}" firstHeaderRow="{}" firstDataRow="{}" firstDataCol="{}"{}/>"#,
        area_ref(&r.output.table),
        r.first_header_row,
        r.first_data_row,
        r.first_data_col,
        if np > 0 { format!(r#" rowPageCount="{np}" colPageCount="1""#) } else { String::new() }
    );
    x += &format!(r#"<pivotFields count="{}">"#, p.fields.len());
    for (f, field) in p.fields.iter().enumerate() {
        let axis = if p.rows.contains(&f) {
            Some("axisRow")
        } else if p.cols.contains(&f) {
            Some("axisCol")
        } else if p.pages.contains(&f) {
            Some("axisPage")
        } else {
            None
        };
        let data = p.values.iter().any(|v| v.field == f);
        x += "<pivotField";
        if let Some(a) = axis {
            x += &format!(r#" axis="{a}""#);
        }
        if data {
            x += r#" dataField="1""#;
        }
        if tabular {
            x += r#" compact="0" outline="0""#;
        }
        let order = &r.orders[f];
        let shown = order.iter().filter(|&&i| !field.is_hidden(i)).count();
        let page = p.pages.contains(&f);
        // A filter showing one item names it in <pageField item>; several
        // shown items are marked hidden ones instead.
        let single_page = page && !field.hidden.is_empty() && shown == 1;
        if page && !field.hidden.is_empty() && !single_page {
            x += r#" multipleItemSelectionAllowed="1""#;
        }
        x += r#" showAll="0""#;
        match field.sort {
            Sort::Ascending => x += r#" sortType="ascending""#,
            Sort::Descending => x += r#" sortType="descending""#,
            Sort::Manual => {}
        }
        let subtotal = p.subtotals || page;
        if axis.is_some() && !subtotal {
            x += r#" defaultSubtotal="0""#;
        }
        match axis {
            None => x += "/>",
            Some(_) => {
                x += &format!(r#"><items count="{}">"#, order.len() + subtotal as usize);
                for (pos, &i) in order.iter().enumerate() {
                    if field.is_hidden(i) && !single_page {
                        x += &format!(r#"<item h="1" x="{pos}"/>"#);
                    } else {
                        x += &format!(r#"<item x="{pos}"/>"#);
                    }
                }
                if subtotal {
                    x += r#"<item t="default"/>"#;
                }
                x += "</items></pivotField>";
            }
        }
    }
    x += "</pivotFields>";
    if !p.rows.is_empty() {
        x += &format!(r#"<rowFields count="{}">{}</rowFields>"#, p.rows.len(), p.rows.iter().map(|f| format!(r#"<field x="{f}"/>"#)).collect::<String>());
    }
    x += &axis_items_xml("rowItems", &r.row_items);
    let mut col_fields: Vec<i64> = p.cols.iter().map(|&f| f as i64).collect();
    if k > 1 {
        col_fields.push(-2);
    }
    if !col_fields.is_empty() {
        x += &format!(r#"<colFields count="{}">{}</colFields>"#, col_fields.len(), col_fields.iter().map(|f| format!(r#"<field x="{f}"/>"#)).collect::<String>());
    }
    x += &axis_items_xml("colItems", &r.col_items);
    if np > 0 {
        x += &format!(r#"<pageFields count="{np}">"#);
        for &f in &p.pages {
            let field = &p.fields[f];
            let shown: Vec<usize> = r.orders[f].iter().enumerate().filter(|(_, &i)| !field.is_hidden(i)).map(|(pos, _)| pos).collect();
            if !field.hidden.is_empty() && shown.len() == 1 {
                x += &format!(r#"<pageField fld="{f}" item="{}" hier="-1"/>"#, shown[0]);
            } else {
                x += &format!(r#"<pageField fld="{f}" hier="-1"/>"#);
            }
        }
        x += "</pageFields>";
    }
    if k > 0 {
        x += &format!(r#"<dataFields count="{k}">"#);
        for v in &p.values {
            x += &format!(r#"<dataField name="{}" fld="{}""#, esc(&v.name), v.field);
            if v.summary != Summary::Sum {
                x += &format!(r#" subtotal="{}""#, v.summary.xml());
            }
            x += r#" baseField="0" baseItem="0""#;
            if let Some(id) = v.format.as_deref().and_then(|code| (1..200).find(|&i| builtin(i) == Some(code))) {
                x += &format!(r#" numFmtId="{id}""#);
            }
            x += "/>";
        }
        x += "</dataFields>";
    }
    x += style_info.unwrap_or(r#"<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>"#);
    x += "</pivotTableDefinition>";
    x
}

/// The `<worksheetSource>` for a pivot.
fn source_xml(p: &Pivot, wb: &Workbook) -> Option<String> {
    if let Some(n) = &p.source.name {
        return Some(format!(r#"<worksheetSource name="{}"/>"#, esc(n)));
    }
    let sheet = &wb.sheets().iter().find(|s| s.id == p.source.sheet)?.name;
    Some(format!(r#"<worksheetSource ref="{}" sheet="{}"/>"#, area_ref(&p.source.area?), esc(sheet)))
}

/// Set (or add) `name="value"` on the first `<local>` start tag.
fn patch_attr(xml: &str, local_name: &str, name: &str, value: &str) -> Result<String, String> {
    let mut r = Reader::from_reader(xml.as_bytes());
    loop {
        let before = r.buffer_position() as usize;
        match r.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == local_name => {
                let after = r.buffer_position() as usize;
                let tag = &xml[before..after];
                let new = format!(r#"{name}="{}""#, esc(value));
                let found = ["\"", "'"].iter().find_map(|q| {
                    let key = format!(" {name}={q}");
                    let at = tag.find(&key)?;
                    let start = at + 1;
                    let end = tag[at + key.len()..].find(q)? + at + key.len() + 1;
                    Some((start, end))
                });
                let edited = match found {
                    Some((s, e)) => format!("{}{}{}", &tag[..s], new, &tag[e..]),
                    None => {
                        let close = if tag.ends_with("/>") { tag.len() - 2 } else { tag.len() - 1 };
                        format!("{} {}{}", &tag[..close], new, &tag[close..])
                    }
                };
                return Ok(format!("{}{}{}", &xml[..before], edited, &xml[after..]));
            }
            Event::Eof => return Err(format!("no <{local_name}>")),
            _ => {}
        }
    }
}

/// The root element's namespace prefix ("x:" or "") and the prefix bound to
/// the relationships namespace, if any.
fn prefixes(xml: &str) -> (String, Option<String>) {
    let mut r = Reader::from_reader(xml.as_bytes());
    while let Ok(ev) = r.read_event() {
        if let Event::Start(e) | Event::Empty(e) = ev {
            let name = e.name().as_ref().to_string();
            let prefix = name.split_once(':').map(|(p, _)| format!("{p}:")).unwrap_or_default();
            let rel = e.attributes().flatten().find_map(|a| {
                let key = a.key.as_ref().to_string();
                let v = a.normalized_value(XmlVersion::Implicit1_0).ok()?;
                (v == REL).then(|| key.strip_prefix("xmlns:").map(str::to_string)).flatten()
            });
            return (prefix, rel);
        }
        if matches!(ev, Event::Eof) {
            break;
        }
    }
    (String::new(), None)
}

/// Add `<pivotCache>` to workbook.xml, creating `<pivotCaches>` where the
/// schema puts it (after `calcPr`, `oleSize` and `customWorkbookViews`).
fn add_cache_entry(xml: &str, cache_id: u32, rid: &str) -> Result<String, String> {
    let (p, rel) = prefixes(xml);
    let (rp, decl) = match rel {
        Some(r) => (r, String::new()),
        None => ("r".to_string(), format!(r#" xmlns:r="{REL}""#)),
    };
    let entry = format!(r#"<{p}pivotCache cacheId="{cache_id}" {rp}:id="{rid}"{decl}/>"#);
    const AFTER: [&str; 6] = ["smartTagPr", "smartTagTypes", "webPublishing", "fileRecoveryPr", "webPublishObjects", "extLst"];
    let mut r = Reader::from_reader(xml.as_bytes());
    let mut depth = 0;
    let mut insert_at = None;
    loop {
        let before = r.buffer_position() as usize;
        match r.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) => {
                if depth == 1 && e.local_name().as_ref() == "pivotCaches" {
                    return crate::xlsx_write::insert_before_close(xml, "pivotCaches", &entry);
                }
                if depth == 1 && insert_at.is_none() && AFTER.iter().any(|a| e.local_name().as_ref() == *a) {
                    insert_at = Some(before);
                }
                depth += 1;
            }
            Event::Empty(e) => {
                if depth == 1 && e.local_name().as_ref() == "pivotCaches" {
                    let after = r.buffer_position() as usize;
                    return Ok(format!("{}<{p}pivotCaches>{entry}</{p}pivotCaches>{}", &xml[..before], &xml[after..]));
                }
                if depth == 1 && insert_at.is_none() && AFTER.iter().any(|a| e.local_name().as_ref() == *a) {
                    insert_at = Some(before);
                }
            }
            Event::End(_) => {
                depth -= 1;
                if depth == 0 && insert_at.is_none() {
                    insert_at = Some(before);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let at = insert_at.ok_or("workbook.xml has no root")?;
    Ok(format!("{}<{p}pivotCaches>{entry}</{p}pivotCaches>{}", &xml[..at], &xml[at..]))
}

/// Remove a `<pivotCache>` entry, and `<pivotCaches>` if that empties it.
fn remove_cache_entry(xml: &str, cache_id: u32) -> Result<String, String> {
    let id = cache_id.to_string();
    let out = crate::xlsx_write::remove_elements(xml, "pivotCache", |v, _| v == id, "cacheId")?;
    let (p, _) = prefixes(&out);
    Ok(out.replace(&format!("<{p}pivotCaches></{p}pivotCaches>"), ""))
}

fn cache_ids(xml: &str) -> Vec<u32> {
    let mut out = Vec::new();
    let mut r = Reader::from_reader(xml.as_bytes());
    while let Ok(ev) = r.read_event() {
        match ev {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "pivotCache" => {
                out.extend(attr(&e, "cacheId").and_then(|v| v.parse::<u32>().ok()));
            }
            Event::Eof => break,
            _ => {}
        }
    }
    out
}

fn text(b: Vec<u8>) -> Result<String, String> {
    String::from_utf8(b).map_err(|_| "a pivot part isn't UTF-8".to_string())
}

impl Plan {
    /// Write the planned changes. `sheet_path` gives each sheet's part.
    pub(crate) fn write(&self, zip: &Zip, pkg: &Package, pe: &mut PackageEdit, wb: &Workbook, sheet_path: &dyn Fn(u32) -> Option<String>) -> Result<(), String> {
        if self.work.is_empty() {
            return Ok(());
        }
        let base = pkg.workbook.rsplit_once('/').map(|(d, _)| format!("{d}/")).unwrap_or_default();
        let mut wbx = text(pe.read(&pkg.workbook)?)?;
        let original_wbx = wbx.clone();
        let mut next_id = cache_ids(&wbx).into_iter().max().map_or(1, |m| m + 1);
        let dropped: HashSet<usize> = self.work.iter().filter_map(|w| if let Work::Drop(j) = w { Some(*j) } else { None }).collect();
        // How many kept pivots use each of the file's caches.
        let mut users: HashMap<String, usize> = HashMap::new();
        for (j, f) in self.file.iter().enumerate() {
            if let (false, Some(c)) = (dropped.contains(&j), &f.cache_part) {
                *users.entry(c.to_ascii_lowercase()).or_default() += 1;
            }
        }
        // A new cache with its records, listed in the workbook: (path, cacheId).
        let mut new_cache = |pe: &mut PackageEdit, wbx: &mut String, p: &Pivot, data: &SourceData, orders: &[Vec<u32>]| -> Result<Option<(String, u32)>, String> {
            let Some(src) = source_xml(p, wb) else { return Ok(None) };
            let cache = pe.free_name(&format!("{base}pivotCache/pivotCacheDefinition{{}}.xml"));
            let records = pe.free_name(&format!("{base}pivotCache/pivotCacheRecords{{}}.xml"));
            let rid = pe.relate(&cache, "/pivotCacheRecords", &records)?;
            let (def, rec) = cache_xml(p, data, &src, &rid, orders);
            pe.add(&records, RECORDS_TYPE, rec.into_bytes())?;
            pe.add(&cache, CACHE_TYPE, def.into_bytes())?;
            let wrid = pe.relate(&pkg.workbook, "/pivotCacheDefinition", &cache)?;
            let id = next_id;
            next_id += 1;
            *wbx = add_cache_entry(wbx, id, &wrid)?;
            Ok(Some((cache, id)))
        };
        for w in &self.work {
            match *w {
                Work::New(i) => {
                    let p = &wb.pivots()[i];
                    // A pivot whose source is gone is written as its cells only.
                    let Ok(data) = read_source(wb, p) else { continue };
                    let p = with_fields(p, &data);
                    let Ok(r) = render_full(&data, &p) else { continue };
                    let Some(sheet) = sheet_path(p.sheet) else { continue };
                    let Some((cache, id)) = new_cache(pe, &mut wbx, &p, &data, &r.orders)? else { continue };
                    let table = pe.free_name(&format!("{base}pivotTables/pivotTable{{}}.xml"));
                    pe.relate(&table, "/pivotCacheDefinition", &cache)?;
                    pe.add(&table, TABLE_TYPE, table_xml(&p, &r, id, None).into_bytes())?;
                    pe.relate(&sheet, "/pivotTable", &table)?;
                }
                Work::Rewrite(i, j) => {
                    let fp = &self.file[j];
                    let p = &wb.pivots()[i];
                    let Ok(data) = read_source(wb, p) else { continue };
                    let p = with_fields(p, &data);
                    let Ok(r) = render_full(&data, &p) else { continue };
                    let shared = fp.cache_part.as_ref().is_some_and(|c| users.get(&c.to_ascii_lowercase()).copied().unwrap_or(0) > 1);
                    let (cache_id, cache_part) = match (&fp.cache_part, fp.cache_id, shared) {
                        (Some(c), Some(id), false) => {
                            // Rewrite the cache in place, keeping its records part if it has one.
                            let Some(src) = source_xml(&p, wb) else { continue };
                            let rec_rel = rels_of(zip, c).into_iter().find(|r| r.1.ends_with("/pivotCacheRecords"));
                            let (rid, records) = match rec_rel {
                                Some((rid, _, path)) if zip.has(&path) => (rid, path),
                                _ => {
                                    let path = pe.free_name(&format!("{base}pivotCache/pivotCacheRecords{{}}.xml"));
                                    (pe.relate(c, "/pivotCacheRecords", &path)?, path)
                                }
                            };
                            let (def, rec) = cache_xml(&p, &data, &src, &rid, &r.orders);
                            if zip.has(&records) {
                                pe.replace(&records, rec.into_bytes());
                            } else {
                                pe.add(&records, RECORDS_TYPE, rec.into_bytes())?;
                            }
                            pe.replace(c, def.into_bytes());
                            (id, c.clone())
                        }
                        _ => {
                            // Another pivot shares this cache: this one gets its own.
                            let Some((cache, id)) = new_cache(pe, &mut wbx, &p, &data, &r.orders)? else { continue };
                            pe.unrelate(&fp.part, "Type", |t| t.ends_with("/pivotCacheDefinition"))?;
                            pe.relate(&fp.part, "/pivotCacheDefinition", &cache)?;
                            if let Some(c) = &fp.cache_part {
                                *users.entry(c.to_ascii_lowercase()).or_default() -= 1;
                            }
                            (id, cache)
                        }
                    };
                    let _ = cache_part;
                    pe.replace(&fp.part, table_xml(&p, &r, cache_id, fp.style_info.as_deref()).into_bytes());
                }
                Work::Patch(i, j) => {
                    let fp = &self.file[j];
                    let p = &wb.pivots()[i];
                    if p.table != fp.pivot.table {
                        let xml = patch_attr(&text(pe.read(&fp.part)?)?, "location", "ref", &area_ref(&p.table))?;
                        pe.replace(&fp.part, xml.into_bytes());
                    }
                    if let (Some(c), Some((sheet, _)), Some(area)) = (&fp.cache_part, &fp.source_ref, p.source.area) {
                        let mut xml = patch_attr(&text(pe.read(c)?)?, "worksheetSource", "ref", &area_ref(&area))?;
                        if !sheet.is_empty() {
                            if let Some(s) = wb.sheets().iter().find(|s| s.id == p.source.sheet) {
                                xml = patch_attr(&xml, "worksheetSource", "sheet", &s.name)?;
                            }
                        }
                        pe.replace(c, xml.into_bytes());
                    }
                }
                Work::Drop(j) => {
                    let fp = &self.file[j];
                    pe.drop(&fp.part)?;
                    let part = fp.part.clone();
                    let sp = fp.sheet_path.clone();
                    pe.unrelate(&fp.sheet_path, "Target", |t| target_path(&sp, t).eq_ignore_ascii_case(&part))?;
                }
            }
        }
        // Caches no kept pivot uses any more go, with their records and entries.
        let mut gone = HashSet::new();
        for j in &dropped {
            let fp = &self.file[*j];
            let Some(c) = &fp.cache_part else { continue };
            if users.get(&c.to_ascii_lowercase()).copied().unwrap_or(0) > 0 || !gone.insert(c.to_ascii_lowercase()) {
                continue;
            }
            for (_, kind, path) in rels_of(zip, c) {
                if kind.ends_with("/pivotCacheRecords") && zip.has(&path) {
                    pe.drop(&path)?;
                }
            }
            pe.drop(c)?;
            let wpath = pkg.workbook.clone();
            let cp = c.clone();
            pe.unrelate(&pkg.workbook, "Target", |t| target_path(&wpath, t).eq_ignore_ascii_case(&cp))?;
            if let Some(id) = fp.cache_id {
                wbx = remove_cache_entry(&wbx, id)?;
            }
        }
        if wbx != original_wbx {
            pe.replace(&pkg.workbook, wbx.into_bytes());
        }
        Ok(())
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn dates_round_trip_through_iso() {
        assert_eq!(iso(46023.0), "2026-01-01T00:00:00");
        assert_eq!(iso_serial("2026-01-01T00:00:00"), Some(46023.0));
        assert_eq!(iso_serial("2026-01-01T12:00:00"), Some(46023.5));
    }

    #[test]
    fn cache_entries_go_where_the_schema_puts_them() {
        let wb = format!(r#"<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets/><calcPr calcId="1"/><extLst/></workbook>"#);
        let out = add_cache_entry(&wb, 3, "rId9").unwrap();
        assert!(out.contains(r#"<calcPr calcId="1"/><pivotCaches><pivotCache cacheId="3" r:id="rId9"/></pivotCaches><extLst/>"#), "{out}");
        let again = add_cache_entry(&out, 4, "rId10").unwrap();
        assert!(again.contains(r#"<pivotCache cacheId="3" r:id="rId9"/><pivotCache cacheId="4" r:id="rId10"/></pivotCaches>"#));
        assert_eq!(remove_cache_entry(&remove_cache_entry(&again, 3).unwrap(), 4).unwrap(), wb);
        let bare = format!(r#"<x:workbook xmlns:x="{MAIN}" xmlns:rel="{REL}"><x:sheets/></x:workbook>"#);
        assert!(add_cache_entry(&bare, 1, "rId1").unwrap().ends_with(r#"<x:pivotCaches><x:pivotCache cacheId="1" rel:id="rId1"/></x:pivotCaches></x:workbook>"#));
    }

    #[test]
    fn attributes_are_patched_in_place() {
        let x = r#"<a><location ref="A3:B6" firstHeaderRow="1"/></a>"#;
        assert_eq!(patch_attr(x, "location", "ref", "A5:B8").unwrap(), r#"<a><location ref="A5:B8" firstHeaderRow="1"/></a>"#);
        assert_eq!(patch_attr(r#"<w sheet='S'/>"#, "w", "ref", "A1").unwrap(), r#"<w sheet='S' ref="A1"/>"#);
    }
}
