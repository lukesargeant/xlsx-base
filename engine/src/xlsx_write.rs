//! Writing `.xlsx` files, changing as little as possible.
//!
//! Given the file a workbook was opened from, export compares the workbook
//! with that file and writes a new package where:
//!
//! - every part we didn't need to change is copied byte for byte, still
//!   compressed exactly as it was;
//! - in the sheet, every unchanged cell keeps its original XML; only edited
//!   cells, and formula cells whose saved results are now out of date, are
//!   written anew (new text as inline strings, so the shared-string table is
//!   left alone);
//! - a changed number format adds a style that copies the cell's existing
//!   one (font, fill, borders) with the new format;
//! - if formulas were added or removed, the calculation chain (a cache Excel
//!   rebuilds) is dropped, and Excel is asked to recalculate on open.
//!
//! A workbook that wasn't opened from a file starts from a minimal template
//! and goes through the same path.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use quick_xml::events::Event;
use quick_xml::Reader;

use crate::eval::Sheet;
use crate::numfmt::builtin;
use crate::parse::{
    add_future_prefixes, adjust_area_list, adjust_refs, adjust_refs_body, col_name, parse_ref, rewrite_sheet_refs, shift_formula, Axis, StructEdit,
    MAX_COLS, MAX_ROWS,
};
use crate::style::{children_of, edit_alignment, edit_border, edit_font, solid_fill, Style, Theme};
use crate::value::{ErrorKind, Value};
use crate::workbook::{moved_frozen, moved_merges, normalize_merges, Area, Key, Workbook};
use crate::xlsx::{attr, frozen_pane, import, locate, parse_area};
use crate::package::PackageEdit;
use crate::zip::{Zip, ZipWriter};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL: &str = "http://schemas.openxmlformats.org/package/2006/relationships";
const STYLES_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml";

/// Export the workbook. `source` is the file it was opened from, if any.
pub fn export(source: Option<&[u8]>, wb: &Workbook) -> Result<Vec<u8>, String> {
    let template;
    let bytes: &[u8] = match source {
        Some(b) => b,
        None => {
            template = template_package();
            &template
        }
    };
    let zip = Zip::open(bytes)?;
    let pkg = locate(&zip)?;
    let mut baseline = match source {
        Some(b) => Baseline::of(b)?,
        None => Baseline::default(),
    };
    // The n-th worksheet in the file is sheet id n (see `Imported::load`).
    let file_sheets: Vec<(&str, &str, &str)> = pkg
        .worksheets()
        .map(|s| (s.name.as_str(), s.rel_id.as_str(), s.path.as_deref().expect("worksheet")))
        .collect();
    let file_count = file_sheets.len() as u32;
    // Rows and columns inserted or deleted in the file's sheets: compare each
    // cell with where the file's cell has moved to, not with its old address.
    let log: Vec<StructEdit> = wb.structure_log().iter().filter(|e| e.sheet < file_count && source.is_some()).copied().collect();
    baseline = baseline.moved(&log);
    let file_names: Vec<String> = file_sheets.iter().map(|s| s.0.to_string()).collect();
    let resolve_file = |name: &str| file_names.iter().position(|n| n.eq_ignore_ascii_case(name)).map(|i| i as u32);
    let mut restructured: HashSet<u32> = log.iter().map(|e| e.sheet).collect();
    // Sheets whose column widths, row heights or hidden lines changed are rewritten too.
    restructured.extend(wb.sheets().iter().map(|s| s.id).filter(|&id| id < file_count && baseline.lines_differ(wb, id)));
    // So are sheets whose merged cells or frozen panes changed.
    restructured.extend(wb.sheets().iter().map(|s| s.id).filter(|&id| id < file_count && baseline.view_differs(wb, id)));
    // And sheets whose filter changed.
    restructured.extend(wb.sheets().iter().map(|s| s.id).filter(|&id| {
        id < file_count
            && match (wb.auto_filter(id), baseline.filters.get(&id)) {
                (None, None) => false,
                (Some(f), Some((area, cols))) => f.area != *area || f.columns != *cols,
                _ => true,
            }
    }));
    // And sheets whose data validation changed.
    let paths: Vec<&str> = file_sheets.iter().map(|s| s.2).collect();
    restructured.extend(crate::validation::changed_sheets(&zip, &paths, wb, &log)?);
    // Pivot tables to add, rewrite, move or drop (see `pivot::xlsx`).
    let pivots = crate::pivot::xlsx::plan(&zip, &pkg, wb, source.is_some());
    // So are sheets whose conditional formats differ from the file's.
    let theme = match &pkg.theme {
        Some(p) => Theme::parse(&zip.read(p)?)?,
        None => Theme::default(),
    };
    let styles_bytes = match &pkg.styles {
        Some(p) => Some(zip.read(p)?),
        None => None,
    };
    let mut cond = crate::cf::Exporter::new(styles_bytes.as_deref(), theme.clone())?;
    let mut cond_sheets: HashMap<u32, Vec<crate::cf::FileRule>> = HashMap::new();
    for s in wb.sheets().iter().filter(|s| s.id < file_count) {
        let file = cond.file_rules(&zip.read(file_sheets[s.id as usize].2)?, s.id, &log, &resolve_file)?;
        if crate::cf::Exporter::needs_rewrite(wb, s.id, &file, !log.is_empty()) {
            restructured.insert(s.id);
            cond_sheets.insert(s.id, file);
        }
    }
    let structure_changed = wb.sheets().len() != file_sheets.len()
        || wb.sheets().iter().enumerate().any(|(i, s)| s.id != i as u32 || s.name != file_sheets[i].0);
    // Sheets added, removed, renamed or reshaped can change any result.
    let diff = Diff::new(&baseline, wb, structure_changed || !log.is_empty());
    // Charts and drawings: what the file has, and whether the workbook's differ
    // (worked out by writing them into a scratch edit of the package).
    let file_paths: Vec<(u32, String)> = file_sheets.iter().enumerate().map(|(i, s)| (i as u32, s.2.to_string())).collect();
    let file_charts = crate::chart_xml::FileCharts::read(&zip, &file_paths)?;
    let file_book = match source {
        Some(b) if file_charts.has_charts() => Some(import(b)?.load()),
        _ => None,
    };
    // A chart's series formula after the file's inserts and deletes and the
    // sheets renamed or deleted since (see `chart_xml::sync`), as for defined names.
    let renames: Vec<(String, Option<String>)> = (0..file_count)
        .filter_map(|i| {
            let old = &file_names[i as usize];
            let new = wb.sheets().iter().find(|s| s.id == i).map(|s| s.name.clone());
            (new.as_deref() != Some(old.as_str())).then(|| (old.clone(), new))
        })
        .collect();
    let fix_chart_formula = |owner: u32, f: &str| -> String {
        let mut text = format!("={f}");
        for e in &log {
            text = adjust_refs(&text, owner, &resolve_file, e);
        }
        for (old, new) in &renames {
            text = rewrite_sheet_refs(&text, old, new.as_deref());
        }
        text[1..].to_string()
    };
    let charts_changed = {
        let mut probe = PackageEdit::new(&zip);
        let known: Vec<(u32, String)> = file_paths.iter().filter(|(id, _)| wb.sheets().iter().any(|s| s.id == *id)).cloned().collect();
        crate::chart_xml::sync(&mut probe, &file_charts, &known, wb, file_book.as_ref(), &fix_chart_formula)?;
        !probe.is_empty()
    };
    if source.is_some() && diff.is_empty() && !structure_changed && restructured.is_empty() && !charts_changed && pivots.is_empty() {
        return Ok(bytes.to_vec());
    }

    let mut styles = match &styles_bytes {
        // A styles part with no cell formats gives cells nothing to point at,
        // as if there were no styles part: start from the template.
        Some(b) => match StyleEditor::new(String::from_utf8(b.clone()).map_err(|_| "styles aren't UTF-8")?, &theme) {
            Err(e) if e == NO_CELL_XFS => {
                // Cells may still name style indexes the file never had; pad
                // with plain formats past them, so styles added here don't
                // land on those cells.
                let mut most = 0;
                for (_, _, path) in &file_sheets {
                    most = most.max(highest_style_index(&zip.read(path)?));
                }
                let plain = r#"<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#;
                let xfs = format!(r#"<cellXfs count="{}">{}</cellXfs>"#, most + 1, plain.repeat(most + 1));
                let template = TEMPLATE_STYLES.replacen(&format!(r#"<cellXfs count="1">{plain}</cellXfs>"#), &xfs, 1);
                StyleEditor::new(template, &theme)?
            }
            r => r?,
        },
        None => StyleEditor::new(TEMPLATE_STYLES.to_string(), &theme)?,
    };
    let mut pe = PackageEdit::new(&zip);
    let base_dir = pkg.workbook.rsplit_once('/').map(|(d, _)| d.to_string()).unwrap_or_default();
    let in_base = |file: &str| if base_dir.is_empty() { file.to_string() } else { format!("{base_dir}/{file}") };

    // Sheet parts: rewrite edited ones, add new ones, drop deleted ones.
    let edited_sheets: HashSet<u32> = diff.edited.iter().chain(diff.stale.iter()).map(|k| k.0).collect();
    let mut new_sheets: Vec<NewSheet> = Vec::new();
    let mut sheet_paths: Vec<(u32, String)> = Vec::new();
    for sheet in wb.sheets() {
        if sheet.id < file_count {
            sheet_paths.push((sheet.id, file_sheets[sheet.id as usize].2.to_string()));
            if edited_sheets.contains(&sheet.id) || restructured.contains(&sheet.id) {
                let path = file_sheets[sheet.id as usize].2;
                let own: Vec<StructEdit> = log.iter().filter(|e| e.sheet == sheet.id).copied().collect();
                let mut xml = rewrite_sheet(&zip.read(path)?, sheet.id, wb, &baseline, &diff, &mut styles, &own, &resolve_file)?;
                if let Some(file) = cond_sheets.get(&sheet.id) {
                    xml = cond.sync(&text(&xml)?, wb, sheet.id, file)?.into_bytes();
                }
                xml = crate::filter::sync(&text(&xml)?, wb, sheet.id)?.into_bytes();
                // Tables and notes beside the sheet move with its rows and columns too.
                if !own.is_empty() {
                    let header = |r: u32, c: u32| Some(wb.input(sheet.id, r, c).to_string()).filter(|t| !t.is_empty() && !t.starts_with('='));
                    xml = crate::sheet_parts::follow_edits(&mut pe, &zip, path, text(&xml)?, &own, &header)?.into_bytes();
                }
                pe.replace(path, xml);
            }
        } else {
            let path = pe.free_name(&in_base("worksheets/sheet{}.xml"));
            let mut xml = rewrite_sheet(template_sheet().as_bytes(), sheet.id, wb, &baseline, &diff, &mut styles, &[], &|_| None)?;
            if !wb.cond_formats(sheet.id).is_empty() {
                xml = cond.sync(&text(&xml)?, wb, sheet.id, &[])?.into_bytes();
            }
            xml = crate::filter::sync(&text(&xml)?, wb, sheet.id)?.into_bytes();
            pe.add(&path, WORKSHEET_TYPE, xml)?;
            sheet_paths.push((sheet.id, path.clone()));
            let rel_id = pe.relate(&pkg.workbook, "/worksheet", &path)?;
            new_sheets.push(NewSheet { id: sheet.id, rel_id, path });
        }
    }
    let kept: HashSet<u32> = wb.sheets().iter().map(|s| s.id).collect();
    let deleted: Vec<u32> = (0..file_count).filter(|i| !kept.contains(i)).collect();
    for &i in &deleted {
        let (_, rel_id, path) = file_sheets[i as usize];
        pe.drop(path)?;
        pe.unrelate(&pkg.workbook, "Id", |id| id == rel_id)?;
    }
    crate::chart_xml::sync(&mut pe, &file_charts, &sheet_paths, wb, file_book.as_ref(), &fix_chart_formula)?;
    if styles.changed() || cond.styles_changed() {
        let xml = match (styles.changed(), &styles_bytes) {
            (true, _) => styles.finish()?,
            (false, Some(b)) => text(b)?,
            (false, None) => TEMPLATE_STYLES.to_string(),
        };
        // Conditional formats' differential formats go in last.
        let xml = cond.finish_styles(xml)?.into_bytes();
        match &pkg.styles {
            Some(p) => pe.replace(p, xml),
            None => {
                // The package had no styles part: add one, with its relationship and content type.
                let path = in_base("styles.xml");
                pe.add(&path, STYLES_TYPE, xml)?;
                pe.relate(&pkg.workbook, "/styles", &path)?;
            }
        }
    }
    // Excel's calculation chain lists formula cells by sheet; rebuilt on open if missing.
    let sheets_moved = structure_changed && (!deleted.is_empty() || !new_sheets.is_empty() || wb.sheets().iter().enumerate().any(|(i, s)| s.id != i as u32));
    if diff.formulas_added_or_removed || sheets_moved || !log.is_empty() {
        if let Some(chain) = &pkg.calc_chain {
            pe.drop(chain)?;
            pe.unrelate(&pkg.workbook, "Type", |kind| kind.ends_with("/calcChain"))?;
        }
    }
    if structure_changed || diff.values_changed || !log.is_empty() {
        let mut wbx = text(&zip.read(&pkg.workbook)?)?;
        // Before any renames: defined names still use the file's sheet names here.
        if !log.is_empty() {
            wbx = adjust_defined_names(&wbx, &log, &resolve_file)?;
        }
        if structure_changed {
            wbx = restructure_workbook(&wbx, &pkg, wb, &new_sheets)?;
        }
        if diff.values_changed || sheets_moved || !log.is_empty() {
            wbx = full_calc_on_load(&wbx)?;
        }
        // A file's own names are kept and adjusted above. A workbook with no
        // file behind it (a shared copy, say) has only the workbook's names to write.
        if source.is_none() {
            wbx = write_defined_names(&wbx, wb)?;
        }
        pe.replace(&pkg.workbook, wbx.into_bytes());
    }
    let sheet_path = |id: u32| {
        if id < file_count {
            Some(file_sheets[id as usize].2.to_string())
        } else {
            new_sheets.iter().find(|s| s.id == id).map(|s| s.path.clone())
        }
    };
    pivots.write(&zip, &pkg, &mut pe, wb, &sheet_path)?;
    pe.finish()
}

const WORKSHEET_TYPE: &str = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";

/// A sheet added in xlsx-base: its id and the workbook's relationship id for it.
struct NewSheet {
    id: u32,
    rel_id: String,
    path: String,
}

fn text(b: &[u8]) -> Result<String, String> {
    String::from_utf8(b.to_vec()).map_err(|_| "a package part isn't UTF-8".to_string())
}

// ---- What changed ------------------------------------------------------

/// The file's contents, keyed by (worksheet index, row, col).
#[derive(Default)]
struct Baseline {
    inputs: HashMap<Key, String>,
    formats: HashMap<Key, String>,
    cached: HashMap<Key, Value>,
    /// Column widths by (sheet, col).
    widths: HashMap<(u32, u32), f64>,
    /// Row heights in points by (sheet, row).
    heights: HashMap<(u32, u32), f64>,
    /// Hidden columns and rows, by (sheet, index).
    hidden_cols: HashSet<(u32, u32)>,
    hidden_rows: HashSet<(u32, u32)>,
    /// Merged areas and frozen panes, by sheet.
    merges: HashMap<u32, Vec<Area>>,
    frozen: HashMap<u32, (u32, u32)>,
    /// Fonts, fills, borders and alignment of styled cells.
    styles: HashMap<Key, Style>,
    /// AutoFilters (range and columns) by sheet, as the file has them.
    filters: HashMap<u32, (Area, Vec<crate::filter::FilterColumn>)>,
}

impl Baseline {
    fn of(bytes: &[u8]) -> Result<Self, String> {
        let imp = import(bytes)?;
        let normalize = |s: &str| if s.starts_with('=') { shift_formula(s, 0, 0) } else { s.to_string() };
        let mut b = Baseline::default();
        for (i, sheet) in imp.sheets.into_iter().enumerate() {
            let i = i as u32;
            b.inputs.extend(sheet.cells.iter().map(|(r, c, v)| ((i, *r, *c), normalize(v))));
            b.formats.extend(sheet.formats.into_iter().map(|(r, c, f)| ((i, r, c), f)));
            b.styles.extend(sheet.styles.into_iter().map(|(r, c, st)| ((i, r, c), st)));
            b.cached.extend(sheet.cached.into_iter().map(|(r, c, v)| ((i, r, c), v)));
            for (a, z, w) in sheet.widths {
                b.widths.extend((a..=z).map(|c| ((i, c), w)));
            }
            b.heights.extend(sheet.heights.into_iter().map(|(r, h)| ((i, r), h)));
            b.hidden_cols.extend(sheet.hidden_cols.into_iter().map(|c| (i, c)));
            b.hidden_rows.extend(sheet.hidden_rows.into_iter().map(|r| (i, r)));
            if !sheet.merges.is_empty() {
                b.merges.insert(i, sheet.merges);
            }
            if let Some(f) = &sheet.auto_filter {
                b.filters.insert(i, f.clone());
            }
            if let Some(f) = sheet.frozen {
                b.frozen.insert(i, f);
            }
        }
        Ok(b)
    }
}

impl Baseline {
    /// The baseline with every cell at the address it has after `log`. Cells
    /// in deleted rows or columns drop out.
    fn moved(self, log: &[StructEdit]) -> Self {
        if log.is_empty() {
            return self;
        }
        fn remap<V>(m: HashMap<Key, V>, log: &[StructEdit]) -> HashMap<Key, V> {
            m.into_iter().filter_map(|(k, v)| map_key(k, log).map(|k| (k, v))).collect()
        }
        let mut merges = self.merges;
        let mut frozen = self.frozen;
        for e in log {
            if let Some(list) = merges.get_mut(&e.sheet) {
                *list = moved_merges(list, e);
            }
            if let Some(f) = frozen.get_mut(&e.sheet) {
                *f = moved_frozen(*f, e);
            }
        }
        // Filters move as the workbook's do (`filter::moved_filter`).
        let mut filters = self.filters;
        for e in log {
            if let Some((area, columns)) = filters.remove(&e.sheet) {
                let f = crate::filter::AutoFilter { area, columns, rows: Vec::new() };
                if let Some(m) = crate::filter::moved_filter(&f, e) {
                    filters.insert(e.sheet, (m.area, m.columns));
                }
            }
        }
        let col = |(s, c): (u32, u32)| map_key((s, 0, c), log).map(|k| (s, k.2));
        let row = |(s, r): (u32, u32)| map_key((s, r, 0), log).map(|k| (s, k.1));
        Baseline {
            inputs: remap(self.inputs, log),
            formats: remap(self.formats, log),
            styles: remap(self.styles, log),
            cached: remap(self.cached, log),
            widths: self.widths.into_iter().filter_map(|(k, w)| col(k).map(|k| (k, w))).collect(),
            heights: self.heights.into_iter().filter_map(|(k, h)| row(k).map(|k| (k, h))).collect(),
            hidden_cols: self.hidden_cols.into_iter().filter_map(col).collect(),
            hidden_rows: self.hidden_rows.into_iter().filter_map(row).collect(),
            merges,
            frozen,
            filters,
        }
    }

    /// Whether a sheet's merged cells or frozen pane differ from the file's.
    fn view_differs(&self, wb: &Workbook, sheet: u32) -> bool {
        let file_merges = self.merges.get(&sheet).map(Vec::as_slice).unwrap_or(&[]);
        let file_frozen = self.frozen.get(&sheet).copied().unwrap_or((0, 0));
        file_merges != wb.merges(sheet) || file_frozen != wb.frozen(sheet)
    }

    /// Whether a sheet's column widths, row heights or hidden lines differ from the file's.
    fn lines_differ(&self, wb: &Workbook, sheet: u32) -> bool {
        let sizes_differ = |axis: Axis, file: &HashMap<(u32, u32), f64>| {
            let mine = wb.size_runs(sheet, axis);
            let count: usize = mine.iter().map(|r| (r.1 - r.0 + 1) as usize).sum();
            count != file.keys().filter(|k| k.0 == sheet).count()
                || mine.iter().any(|&(a, z, v)| (a..=z).any(|i| file.get(&(sheet, i)) != Some(&v)))
        };
        let hidden_differ = |axis: Axis, file: &HashSet<(u32, u32)>| {
            let mine = wb.hidden_lines(sheet, axis);
            mine.len() != file.iter().filter(|k| k.0 == sheet).count() || mine.iter().any(|i| !file.contains(&(sheet, *i)))
        };
        sizes_differ(Axis::Cols, &self.widths)
            || sizes_differ(Axis::Rows, &self.heights)
            || hidden_differ(Axis::Cols, &self.hidden_cols)
            || hidden_differ(Axis::Rows, &self.hidden_rows)
    }
}

struct Diff {
    /// Cells whose content or format differs from the file.
    edited: HashSet<Key>,
    /// Unedited formula cells whose saved result no longer matches ours.
    stale: HashSet<Key>,
    /// Every cell that has content or a format now.
    current: BTreeSet<Key>,
    formulas_added_or_removed: bool,
    values_changed: bool,
}

fn fmt_of(wb: &Workbook, k: Key) -> &str {
    match wb.format_code(k.0, k.1, k.2) {
        "General" => "",
        f => f,
    }
}

fn same_value(a: &Value, b: &Value) -> bool {
    match (a, b) {
        (Value::Number(x), Value::Number(y)) => x == y || (x - y).abs() <= 1e-12 * x.abs().max(y.abs()),
        _ => a == b,
    }
}

impl Diff {
    /// `reshaped`: the workbook's sheets or their rows and columns changed, so
    /// any formula's result may have; otherwise only formulas downstream of an
    /// edited cell can have a new result.
    fn new(base: &Baseline, wb: &Workbook, reshaped: bool) -> Self {
        let mut current: BTreeSet<Key> = wb.inputs().map(|(k, _)| k).collect();
        current.extend(wb.formatted_cells().map(|(k, _)| k));
        current.extend(wb.styled_cells().map(|(k, _)| k));
        let mut all: BTreeSet<Key> = current.clone();
        all.extend(base.inputs.keys().copied());
        all.extend(base.formats.keys().copied());
        all.extend(base.styles.keys().copied());

        let mut d = Diff {
            edited: HashSet::new(),
            stale: HashSet::new(),
            current,
            formulas_added_or_removed: false,
            values_changed: false,
        };
        // A saved result is the file's (Excel's) answer. Where nothing it reads
        // was edited, it stays as saved even if xlsx-base calculates something
        // else: an unedited file must come back unchanged, and Excel's answer
        // is the better one when the two disagree.
        let affected: Option<HashSet<Key>> = (!reshaped).then(|| {
            let seeds = all.iter().copied().filter(|k| wb.input(k.0, k.1, k.2) != base.inputs.get(k).map(String::as_str).unwrap_or(""));
            wb.downstream(seeds.collect())
        });
        for k in all {
            let now = wb.input(k.0, k.1, k.2);
            let was = base.inputs.get(&k).map(String::as_str).unwrap_or("");
            let fmt_was = base.formats.get(&k).map(String::as_str).unwrap_or("");
            if now != was {
                d.edited.insert(k);
                d.values_changed = true;
                if now.starts_with('=') != was.starts_with('=') || (now.starts_with('=') && was.is_empty()) {
                    d.formulas_added_or_removed = true;
                }
            } else if fmt_of(wb, k) != fmt_was || look_changed(wb, base, k) {
                d.edited.insert(k);
            } else if now.starts_with('=') && affected.as_ref().is_none_or(|a| a.contains(&k)) {
                let ours = wb.value(k.0, k.1, k.2);
                // Only a saved result that's now wrong needs rewriting. Keep the
                // file's result where we can't calculate the formula ourselves,
                // and leave formulas the file saved no result for.
                let unsupported = matches!(ours, Value::Error(ErrorKind::Name | ErrorKind::Parse));
                let outdated = base.cached.get(&k).is_some_and(|v| !same_value(v, &ours));
                if outdated && !unsupported {
                    d.stale.insert(k);
                    d.values_changed = true;
                }
            }
        }
        d
    }

    fn is_empty(&self) -> bool {
        self.edited.is_empty() && self.stale.is_empty()
    }
}

// ---- The workbook part -------------------------------------------------

/// Bring workbook.xml's sheet list in line with the workbook: renamed, added,
/// deleted and reordered sheets. Sheet-scoped defined names (`localSheetId`,
/// an index into the sheet list) and the active tab are renumbered to match,
/// and defined names that name a renamed or deleted sheet are rewritten, so
/// Excel finds nothing to repair. Chart sheets and other non-worksheets keep
/// their places.
fn restructure_workbook(xml: &str, pkg: &crate::xlsx::Package, wb: &Workbook, new_sheets: &[NewSheet]) -> Result<String, String> {
    struct El {
        start: usize,
        end: usize,
    }
    let mut r = Reader::from_reader(xml.as_bytes());
    let mut sheet_els: Vec<El> = Vec::new();
    let mut names: Vec<(El, Option<usize>, usize, usize)> = Vec::new(); // element, localSheetId, text span
    let mut views: Vec<El> = Vec::new();
    let mut sheets_block: Option<(usize, usize)> = None;
    let mut sheets_open: Option<usize> = None;
    let mut name_open: Option<(usize, usize, Option<usize>)> = None;
    let mut root_prefix = String::new();
    let mut rel_prefix = String::from("r");
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(ev, Event::Empty(_));
                match e.local_name().as_ref() {
                    "workbook" => root_prefix = element_prefix(&xml[before..after]),
                    "sheets" if empty => sheets_block = Some((before, after)),
                    "sheets" => sheets_open = Some(before),
                    "sheet" => {
                        if let Some(a) = e.attributes().flatten().find(|a| a.key.local_name().as_ref() == "id") {
                            if let Some(p) = a.key.prefix() {
                                rel_prefix = AsRef::<str>::as_ref(&p).to_string();
                            }
                        }
                        sheet_els.push(El { start: before, end: after });
                    }
                    "definedName" => {
                        let local = attr(e, "localSheetId").and_then(|v| v.parse().ok());
                        if empty {
                            names.push((El { start: before, end: after }, local, after, after));
                        } else {
                            name_open = Some((before, after, local));
                        }
                    }
                    "workbookView" => views.push(El { start: before, end: after }),
                    _ => {}
                }
            }
            Event::End(e) => match e.local_name().as_ref() {
                "sheets" => sheets_block = sheets_open.map(|s| (s, after)),
                "definedName" => {
                    if let Some((s, text_start, local)) = name_open.take() {
                        names.push((El { start: s, end: after }, local, text_start, before));
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    let (block_start, block_end) = sheets_block.ok_or("the workbook has no sheets element")?;
    if sheet_els.len() != pkg.sheets.len() {
        return Err("the workbook's sheet list doesn't match its relationships".into());
    }

    // New order: non-worksheets keep their slots; worksheet slots take the
    // workbook's sheets in tab order; any extra sheets go at the end.
    let file_ws: Vec<usize> = pkg.sheets.iter().enumerate().filter(|(_, s)| s.path.is_some()).map(|(i, _)| i).collect();
    let mut queue: std::collections::VecDeque<&crate::workbook::SheetInfo> = wb.sheets().iter().collect();
    let max_sheet_id = sheet_els
        .iter()
        .filter_map(|el| extract_attr(&xml[el.start..el.end], "sheetId").and_then(|v| v.parse::<u32>().ok()))
        .max()
        .unwrap_or(0);
    let mut next_sheet_id = max_sheet_id + 1;
    let mut out_els: Vec<String> = Vec::new();
    let mut new_index: HashMap<usize, usize> = HashMap::new(); // old position -> new position
    let mut renames: Vec<(String, String)> = Vec::new();
    let p = &root_prefix;
    let mut emit = |sheet: &crate::workbook::SheetInfo, out: &mut Vec<String>, new_index: &mut HashMap<usize, usize>| -> Result<(), String> {
        if (sheet.id as usize) < file_ws.len() {
            let old_pos = file_ws[sheet.id as usize];
            let el = &sheet_els[old_pos];
            let tag = &xml[el.start..el.end];
            let old_name = &pkg.sheets[old_pos].name;
            let tag = if *old_name != sheet.name {
                renames.push((old_name.clone(), sheet.name.clone()));
                set_attr(tag, "name", &esc(&sheet.name))
            } else {
                tag.to_string()
            };
            new_index.insert(old_pos, out.len());
            out.push(tag);
        } else {
            let n = new_sheets.iter().find(|n| n.id == sheet.id).ok_or("a new sheet has no part")?;
            out.push(format!(
                r#"<{p}sheet name="{}" sheetId="{}" {rel_prefix}:id="{}"/>"#,
                esc(&sheet.name),
                next_sheet_id,
                n.rel_id
            ));
            next_sheet_id += 1;
        }
        Ok(())
    };
    for (pos, s) in pkg.sheets.iter().enumerate() {
        if s.path.is_none() {
            new_index.insert(pos, out_els.len());
            out_els.push(xml[sheet_els[pos].start..sheet_els[pos].end].to_string());
        } else if let Some(sheet) = queue.pop_front() {
            emit(sheet, &mut out_els, &mut new_index)?;
        }
    }
    while let Some(sheet) = queue.pop_front() {
        emit(sheet, &mut out_els, &mut new_index)?;
    }
    let deleted_names: Vec<String> = file_ws
        .iter()
        .enumerate()
        .filter(|(id, _)| !wb.sheets().iter().any(|s| s.id == *id as u32))
        .map(|(_, pos)| pkg.sheets[*pos].name.clone())
        .collect();

    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let open_tag_end = if xml[block_start..block_end].ends_with("/>") {
        None
    } else {
        Some(block_start + xml[block_start..block_end].find('>').map_or(0, |i| i + 1))
    };
    let body: String = out_els.concat();
    match open_tag_end {
        Some(open_end) => {
            let close_start = block_start + xml[block_start..block_end].rfind("</").unwrap_or(block_end - block_start);
            edits.push((open_end, close_start, body));
        }
        None => edits.push((block_start, block_end, format!("<{p}sheets>{body}</{p}sheets>"))),
    }
    for (el, local, text_start, text_end) in &names {
        let mut text = xml[*text_start..*text_end].to_string();
        for (old, new) in &renames {
            text = rewrite_sheet_refs(&format!("={text}"), old, Some(new))[1..].to_string();
        }
        for old in &deleted_names {
            text = rewrite_sheet_refs(&format!("={text}"), old, None)[1..].to_string();
        }
        match local {
            Some(i) => match new_index.get(i) {
                Some(n) => {
                    let head_end = el.start + xml[el.start..el.end].find('>').map_or(0, |i| i + 1);
                    let head = set_attr(&xml[el.start..head_end], "localSheetId", &n.to_string());
                    edits.push((el.start, head_end, head));
                    if *text_start < *text_end {
                        edits.push((*text_start, *text_end, text));
                    }
                }
                // Scoped to a deleted sheet: it goes with the sheet.
                None => edits.push((el.start, el.end, String::new())),
            },
            None => {
                if *text_start < *text_end {
                    edits.push((*text_start, *text_end, text));
                }
            }
        }
    }
    for el in &views {
        let tag = &xml[el.start..el.end];
        let mut t = tag.to_string();
        for a in ["activeTab", "firstSheet"] {
            if let Some(i) = extract_attr(&t, a).and_then(|v| v.parse::<usize>().ok()) {
                let n = new_index.get(&i).copied().unwrap_or(0);
                t = set_attr(&t, a, &n.to_string());
            }
        }
        if t != tag {
            edits.push((el.start, el.end, t));
        }
    }
    Ok(splice(xml, edits))
}

// ---- The sheet ---------------------------------------------------------

struct CellSpan {
    col: u32,
    start: usize,
    end: usize,
    style: Option<String>,
    /// Shared-formula group id, and whether this cell defines it.
    shared: Option<(String, bool)>,
}

struct RowSpan {
    row: u32,
    start: usize,
    open_end: usize,
    end: usize,
    empty: bool,
    cells: Vec<CellSpan>,
}

/// Where things are in the original sheet XML, by byte offset.
struct Layout {
    /// The namespace prefix used for sheet elements ("" or "x:").
    prefix: String,
    sheet_data: (usize, usize),
    sheet_data_empty: bool,
    sheet_data_close: Option<(usize, usize)>,
    dimension: Option<(usize, usize)>,
    rows: Vec<RowSpan>,
}

fn element_prefix(tag: &str) -> String {
    let name: String = tag.trim_start_matches('<').chars().take_while(|c| !c.is_whitespace() && *c != '>' && *c != '/').collect();
    match name.split_once(':') {
        Some((p, _)) => format!("{p}:"),
        None => String::new(),
    }
}

fn layout(xml: &[u8]) -> Result<Layout, String> {
    let s = std::str::from_utf8(xml).map_err(|_| "the sheet isn't UTF-8")?;
    let mut r = Reader::from_reader(xml);
    let mut out = Layout {
        prefix: String::new(),
        sheet_data: (0, 0),
        sheet_data_empty: false,
        sheet_data_close: None,
        dimension: None,
        rows: Vec::new(),
    };
    let (mut in_data, mut in_row) = (false, false);
    let mut cell: Option<CellSpan> = None;
    let mut row_no: Option<u32> = None;
    let mut next_col = 0u32;
    let mut found_data = false;
    let mut in_dimension = false;
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(ev, Event::Empty(_));
                match e.local_name().as_ref() {
                    // Written as `<dimension …></dimension>` by some tools: the span
                    // runs to the closing tag, so replacing it leaves no stray end.
                    "dimension" if !in_data => {
                        out.dimension = Some((before, after));
                        in_dimension = !empty;
                    }
                    "sheetData" => {
                        found_data = true;
                        out.prefix = element_prefix(&s[before..after]);
                        out.sheet_data = (before, after);
                        out.sheet_data_empty = empty;
                        in_data = !empty;
                    }
                    "row" if in_data => {
                        let n = match attr(e, "r").and_then(|v| v.parse::<u32>().ok()) {
                            Some(n) if n >= 1 => n - 1,
                            _ => row_no.map_or(0, |p| p + 1),
                        };
                        row_no = Some(n);
                        next_col = 0;
                        out.rows.push(RowSpan { row: n, start: before, open_end: after, end: after, empty, cells: Vec::new() });
                        in_row = !empty;
                    }
                    "c" if in_row => {
                        let col = attr(e, "r").as_deref().and_then(parse_ref).map(|p| p.col).unwrap_or(next_col);
                        next_col = col + 1;
                        let span = CellSpan { col, start: before, end: after, style: attr(e, "s"), shared: None };
                        if empty {
                            out.rows.last_mut().expect("row").cells.push(span);
                        } else {
                            cell = Some(span);
                        }
                    }
                    "f" => {
                        if let Some(c) = cell.as_mut() {
                            if attr(e, "t").as_deref() == Some("shared") {
                                if let Some(si) = attr(e, "si") {
                                    c.shared = Some((si, attr(e, "ref").is_some()));
                                }
                            }
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) => match e.local_name().as_ref() {
                "dimension" if in_dimension => {
                    if let Some(d) = out.dimension.as_mut() {
                        d.1 = after;
                    }
                    in_dimension = false;
                }
                "c" => {
                    if let Some(mut c) = cell.take() {
                        c.end = after;
                        out.rows.last_mut().expect("row").cells.push(c);
                    }
                }
                "row" if in_row => {
                    out.rows.last_mut().expect("row").end = after;
                    in_row = false;
                }
                "sheetData" => {
                    out.sheet_data_close = Some((before, after));
                    in_data = false;
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    if !found_data {
        return Err("the sheet has no sheetData".into());
    }
    Ok(out)
}

enum Out {
    Keep(usize, usize),
    New(String),
}

/// Where a cell of the file's sheet is now, after the workbook's row and column
/// inserts and deletes (`log` holds only that sheet's). None if it was deleted.
fn map_key(mut k: Key, log: &[StructEdit]) -> Option<Key> {
    for e in log {
        if e.sheet == k.0 {
            let (r, c) = e.map_cell(k.1, k.2)?;
            k = (k.0, r, c);
        }
    }
    Some(k)
}

/// Write sheet `sheet`'s part: `xml` is its original (or the blank template),
/// and `log` the row and column inserts and deletes made to it since loading.
#[allow(clippy::too_many_arguments)]
fn rewrite_sheet(
    xml: &[u8],
    sheet: u32,
    wb: &Workbook,
    base: &Baseline,
    diff: &Diff,
    styles: &mut StyleEditor,
    log: &[StructEdit],
    resolve: &dyn Fn(&str) -> Option<u32>,
) -> Result<Vec<u8>, String> {
    let lay = layout(xml)?;
    let s = std::str::from_utf8(xml).map_err(|_| "the sheet isn't UTF-8")?;
    let p = &lay.prefix;
    let here = |row: u32, col: u32| map_key((sheet, row, col), log);
    let row_log: Vec<StructEdit> = log.iter().filter(|e| e.axis == Axis::Rows).copied().collect();
    let cols_moved = log.iter().any(|e| e.axis == Axis::Cols);
    let new_row = |row: u32| map_key((sheet, row, 0), &row_log).map(|k| k.1);

    // Cells to write anew: edits, stale results, and whole shared-formula groups
    // whose defining cell is being rewritten (the others refer to it), or any of
    // whose cells moved (a shared formula is only valid where it was written).
    let mut rewrite: HashSet<Key> = diff.edited.iter().chain(diff.stale.iter()).copied().collect();
    let mut broken: HashSet<&str> = HashSet::new();
    for row in &lay.rows {
        for c in &row.cells {
            let Some((si, defines)) = &c.shared else { continue };
            let now = here(row.row, c.col);
            let moved = now != Some((sheet, row.row, c.col));
            if moved || (*defines && now.is_some_and(|k| rewrite.contains(&k))) {
                broken.insert(si.as_str());
            }
        }
    }
    for row in &lay.rows {
        for c in &row.cells {
            if matches!(&c.shared, Some((si, _)) if broken.contains(si.as_str())) {
                if let Some(k) = here(row.row, c.col) {
                    rewrite.insert(k);
                }
            }
        }
    }

    // Everything below is in the workbook's current positions.
    let mut rows: BTreeMap<u32, BTreeMap<u32, Out>> = BTreeMap::new();
    let mut by_row: HashMap<u32, &RowSpan> = HashMap::new();
    let mut original: HashSet<Key> = HashSet::new();
    let mut touched_rows: HashSet<u32> = HashSet::new();
    for row in &lay.rows {
        let Some(nr) = new_row(row.row) else { continue };
        by_row.insert(nr, row);
        if nr != row.row || cols_moved {
            touched_rows.insert(nr);
        }
        let cells = rows.entry(nr).or_default();
        for c in &row.cells {
            let Some(k) = here(row.row, c.col) else { continue };
            original.insert(k);
            if rewrite.contains(&k) {
                touched_rows.insert(nr);
                if let Some(x) = cell_xml(k, c.style.as_deref(), wb, base, styles, p) {
                    cells.insert(k.2, Out::New(x));
                }
            } else if k != (sheet, row.row, c.col) {
                // Unchanged but moved: the same XML at its new address.
                let r = format!("{}{}", col_name(k.2), k.1 + 1);
                cells.insert(k.2, Out::New(set_attr(&s[c.start..c.end], "r", &r)));
            } else {
                cells.insert(c.col, Out::Keep(c.start, c.end));
            }
        }
    }
    let current: BTreeSet<Key> = diff.current.iter().filter(|k| k.0 == sheet).copied().collect();
    for &k in &current {
        if !original.contains(&k) {
            if let Some(x) = cell_xml(k, None, wb, base, styles, p) {
                rows.entry(k.1).or_default().insert(k.2, Out::New(x));
                touched_rows.insert(k.1);
            }
        }
    }
    // Rows whose height or hidden flag isn't what their tag says get a new tag;
    // rows that need one but have no cells get an empty row element.
    let wanted = |r: u32| (wb.size(sheet, Axis::Rows, r), wb.is_hidden(sheet, Axis::Rows, r));
    let mut row_props: BTreeSet<u32> = wb.size_runs(sheet, Axis::Rows).iter().flat_map(|&(a, z, _)| a..=z).collect();
    row_props.extend(wb.hidden_lines(sheet, Axis::Rows));
    for r in row_props {
        rows.entry(r).or_default();
    }
    let mut new_props: HashMap<u32, (Option<f64>, bool)> = HashMap::new();
    for &r in rows.keys() {
        let have = match by_row.get(&r) {
            Some(row) => {
                let tag = &s[row.start..row.open_end];
                (extract_attr(tag, "ht").and_then(|v| v.parse::<f64>().ok()), matches!(extract_attr(tag, "hidden").as_deref(), Some("1" | "true")))
            }
            None => (None, false),
        };
        if wanted(r) != have {
            new_props.insert(r, wanted(r));
            touched_rows.insert(r);
        }
    }

    let mut body = String::new();
    for (r, cells) in &rows {
        let orig = by_row.get(r);
        match orig {
            Some(row) if !touched_rows.contains(r) => body.push_str(&s[row.start..row.end]),
            _ => {
                if cells.is_empty() && orig.is_none() && !new_props.contains_key(r) {
                    continue;
                }
                let open = match orig {
                    Some(row) => {
                        let mut tag = s[row.start..row.open_end].to_string();
                        if row.empty {
                            tag = format!("{}>", tag.trim_end_matches('>').trim_end_matches('/'));
                        }
                        if row.row != *r {
                            tag = set_attr(&tag, "r", &(r + 1).to_string());
                        }
                        // `spans` is an optional hint of the row's columns; drop it rather than recompute it.
                        if cols_moved {
                            tag = remove_attr(&tag, "spans");
                        }
                        tag
                    }
                    None => format!(r#"<{p}row r="{}">"#, r + 1),
                };
                let open = match new_props.get(r) {
                    Some(&(ht, hidden)) => {
                        let mut t = remove_attr(&remove_attr(&remove_attr(&open, "ht"), "customHeight"), "hidden");
                        if let Some(h) = ht {
                            t = set_attr(&set_attr(&t, "ht", &num(h)), "customHeight", "1");
                        }
                        if hidden {
                            t = set_attr(&t, "hidden", "1");
                        }
                        t
                    }
                    None => open,
                };
                body.push_str(&open);
                for out in cells.values() {
                    match out {
                        Out::Keep(a, b) => body.push_str(&s[*a..*b]),
                        Out::New(x) => body.push_str(x),
                    }
                }
                body.push_str(&format!("</{p}row>"));
            }
        }
    }

    let (sd_start, sd_end) = lay.sheet_data;
    let mut head = s[..sd_start].to_string();
    if let Some((a, b)) = lay.dimension {
        head = format!("{}<{p}dimension ref=\"{}\"/>{}", &s[..a], used_range(&current), &s[b..sd_start]);
    }
    let (open, close, tail) = if lay.sheet_data_empty {
        (format!("<{p}sheetData>"), format!("</{p}sheetData>"), &s[sd_end..])
    } else {
        let (close_start, close_end) = lay.sheet_data_close.ok_or("unclosed sheetData")?;
        (s[sd_start..sd_end].to_string(), s[close_start..close_end].to_string(), &s[close_end..])
    };
    let mut out = format!("{head}{open}{body}{close}{tail}");
    // Merged cells, validation, conditional formats, links, the selection and
    // column widths follow inserted and deleted rows and columns too.
    for e in log {
        out = adjust_sheet_extras(&out, e, resolve)?;
    }
    let out = sync_cols(&out, wb, sheet)?;
    let out = sync_merges(&out, wb, sheet)?;
    let out = crate::validation::sync_xml(&out, wb, sheet)?;
    Ok(sync_pane(&out, wb, sheet)?.into_bytes())
}

/// Bring the sheet's `<cols>` in line with the workbook's column widths. If
/// they already match, the XML is returned as it was; otherwise the element is
/// rebuilt column by column, keeping each column's other attributes (style,
/// hidden, outline level) and merging equal neighbours into ranges.
fn sync_cols(xml: &str, wb: &Workbook, sheet: u32) -> Result<String, String> {
    let mut r = Reader::from_reader(xml.as_bytes());
    let mut span: Option<(usize, usize)> = None; // the whole <cols> element
    let mut cols_start = None;
    let mut data_at = None;
    let mut prefix = String::new();
    // Per column: its other attributes as written, its width, and whether it's hidden.
    let mut file: std::collections::BTreeMap<u32, (String, Option<f64>, bool)> = std::collections::BTreeMap::new();
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                "cols" if matches!(ev, Event::Empty(_)) => span = Some((before, after)),
                "cols" => cols_start = Some(before),
                "col" => {
                    let n = |a: &str| attr(e, a).and_then(|v| v.parse::<u32>().ok());
                    let (Some(min), Some(max)) = (n("min"), n("max")) else { continue };
                    let width = attr(e, "width").and_then(|v| v.parse::<f64>().ok());
                    let mut rest = String::new();
                    for a in e.attributes().flatten() {
                        let key: &str = a.key.as_ref();
                        if !matches!(key, "min" | "max" | "width" | "customWidth" | "hidden") {
                            rest.push_str(&format!(r#" {key}="{}""#, a.value));
                        }
                    }
                    let hidden = matches!(attr(e, "hidden").as_deref(), Some("1" | "true"));
                    for c in min.max(1) - 1..max.min(MAX_COLS) {
                        file.insert(c, (rest.clone(), width, hidden));
                    }
                }
                "sheetData" => {
                    prefix = element_prefix(&xml[before..after]);
                    data_at = Some(before);
                    break;
                }
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == "cols" => span = cols_start.map(|s| (s, after)),
            Event::Eof => break,
            _ => {}
        }
    }
    let mine: std::collections::BTreeMap<u32, f64> =
        wb.col_width_runs(sheet).into_iter().flat_map(|(a, z, w)| (a..=z).map(move |c| (c, w))).collect();
    let hidden: BTreeSet<u32> = wb.hidden_lines(sheet, Axis::Cols).into_iter().collect();
    let same = mine.len() == file.values().filter(|v| v.1.is_some()).count()
        && mine.iter().all(|(c, w)| file.get(c).and_then(|v| v.1) == Some(*w))
        && hidden.len() == file.values().filter(|v| v.2).count()
        && hidden.iter().all(|c| file.get(c).is_some_and(|v| v.2));
    if same {
        return Ok(xml.to_string());
    }
    let mut keys: Vec<u32> = file.keys().chain(mine.keys()).chain(hidden.iter()).copied().collect();
    keys.sort_unstable();
    keys.dedup();
    let mut runs: Vec<(u32, u32, String, Option<f64>)> = Vec::new();
    for c in keys {
        let (mut rest, was, _) = file.get(&c).cloned().unwrap_or_default();
        let w = mine.get(&c).copied();
        if hidden.contains(&c) {
            rest = format!(r#" hidden="1"{rest}"#);
        }
        if w != was {
            // A width set by hand is no longer the best fit for the contents.
            rest = remove_attr(&format!("<x{rest}>"), "bestFit").trim_start_matches("<x").trim_end_matches('>').to_string();
        }
        if rest.is_empty() && w.is_none() {
            continue;
        }
        match runs.last_mut() {
            Some(last) if last.1 + 1 == c && last.2 == rest && last.3 == w => last.1 = c,
            _ => runs.push((c, c, rest, w)),
        }
    }
    let body: String = runs
        .iter()
        .map(|(a, z, rest, w)| {
            let width = w.map(|w| format!(r#" width="{w}" customWidth="1""#)).unwrap_or_default();
            format!(r#"<{prefix}col min="{}" max="{}"{width}{rest}/>"#, a + 1, z + 1)
        })
        .collect();
    let element = if body.is_empty() { String::new() } else { format!("<{prefix}cols>{body}</{prefix}cols>") };
    let (a, b) = match span {
        Some(s) => s,
        None => {
            let at = data_at.ok_or("the sheet has no sheetData")?;
            (at, at)
        }
    };
    Ok(splice(xml, vec![(a, b, element)]))
}

/// The worksheet's elements after `<sheetData>`, in the schema's order
/// (CT_Worksheet). New elements go before the first one that comes later.
const AFTER_DATA: [&str; 33] = [
    "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter", "sortState", "dataConsolidate",
    "customSheetViews", "mergeCells", "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks",
    "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties",
    "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture",
    "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
];

/// A worksheet element after `<sheetData>`: its local name and byte span in the sheet XML.
pub(crate) struct TailElement {
    pub name: String,
    pub start: usize,
    pub end: usize,
}

/// The sheet's top-level elements after `<sheetData>` (the cells are skipped
/// unparsed), plus the element prefix the sheet uses (`""` or `"x:"`).
pub(crate) fn tail_elements(xml: &str) -> Result<(Vec<TailElement>, String), String> {
    let at = xml.rfind("sheetData").ok_or("the sheet has no sheetData")?;
    let tail_at = at + xml[at..].find('>').ok_or("unclosed sheetData")? + 1;
    let open_at = xml[..at].rfind('<').ok_or("unclosed sheetData")?;
    let prefix = element_prefix(&xml[open_at..].replacen("</", "<", 1));
    // Up to the worksheet's own end tag.
    let end = xml.rfind("</").filter(|&e| e >= tail_at).ok_or("the sheet has no end")?;
    let tail = &xml[tail_at..end];
    let mut r = Reader::from_reader(tail.as_bytes());
    let mut depth = 0u32;
    let mut out: Vec<TailElement> = Vec::new();
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(e) | Event::Empty(e) => {
                if depth == 0 {
                    out.push(TailElement { name: e.local_name().as_ref().to_string(), start: tail_at + before, end: tail_at + after });
                }
                if matches!(ev, Event::Start(_)) {
                    depth += 1;
                }
            }
            Event::End(_) => {
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    if let Some(last) = out.last_mut() {
                        last.end = tail_at + after;
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    // The end tag itself marks where an element goes when nothing follows it.
    out.push(TailElement { name: String::new(), start: end, end });
    Ok((out, prefix))
}

/// Replace every top-level `<local>` element after `<sheetData>` with
/// `replacement` (any number of elements, or "" to remove them). With none in
/// the file, `replacement` goes where the schema puts `local`. For
/// conditional formats (several `<conditionalFormatting>`), validations, the
/// drawing link, and merges.
pub(crate) fn put_tail_element(xml: &str, local: &str, replacement: &str) -> Result<String, String> {
    let rank = |n: &str| AFTER_DATA.iter().position(|&x| x == n);
    let mine = rank(local).ok_or_else(|| format!("{local} isn't a worksheet element"))?;
    let (els, _) = tail_elements(xml)?;
    let existing: Vec<&TailElement> = els.iter().filter(|e| e.name == local).collect();
    let edits = match existing.split_first() {
        Some((first, rest)) => {
            let mut edits = vec![(first.start, first.end, replacement.to_string())];
            edits.extend(rest.iter().map(|e| (e.start, e.end, String::new())));
            edits
        }
        None => {
            // Unknown elements (other namespaces) don't move the insertion point.
            let at = els.iter().find(|e| e.name.is_empty() || rank(&e.name).is_some_and(|r| r > mine)).map(|e| e.start).unwrap_or(xml.len());
            vec![(at, at, replacement.to_string())]
        }
    };
    Ok(splice(xml, edits))
}

fn area_text(&(r0, c0, r1, c1): &Area) -> String {
    format!("{}{}:{}{}", col_name(c0), r0 + 1, col_name(c1), r1 + 1)
}

/// Bring the sheet's `<mergeCells>` in line with the workbook's merges. If they
/// already match (as sets), the XML is returned as it was; otherwise the
/// element is rewritten, added where the schema puts it, or removed.
fn sync_merges(xml: &str, wb: &Workbook, sheet: u32) -> Result<String, String> {
    let (els, prefix) = tail_elements(xml)?;
    let mut file: Vec<Area> = Vec::new();
    for el in els.iter().filter(|e| e.name == "mergeCells") {
        let mut r = Reader::from_reader(&xml.as_bytes()[el.start..el.end]);
        loop {
            match r.read_event().map_err(|e| e.to_string())? {
                Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "mergeCell" => {
                    if let Some(a) = attr(&e, "ref").as_deref().and_then(parse_area) {
                        file.push(a);
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
    }
    let mine = wb.merges(sheet);
    if normalize_merges(&file) == mine {
        return Ok(xml.to_string());
    }
    let element = if mine.is_empty() {
        String::new()
    } else {
        let body: String = mine.iter().map(|a| format!(r#"<{prefix}mergeCell ref="{}"/>"#, area_text(a))).collect();
        format!(r#"<{prefix}mergeCells count="{}">{body}</{prefix}mergeCells>"#, mine.len())
    };
    put_tail_element(xml, "mergeCells", &element)
}

/// Bring the first sheet view's frozen pane in line with the workbook's. If
/// it already matches, the XML is returned as it was. Otherwise the `<pane>`
/// is rewritten, added or removed, and the view keeps one selection, set to
/// the pane that is now active (Excel keeps one per pane; one is enough).
fn sync_pane(xml: &str, wb: &Workbook, sheet: u32) -> Result<String, String> {
    let mut r = Reader::from_reader(xml.as_bytes());
    // The first <sheetView>: its start tag, and whether it was written empty.
    let mut view: Option<(usize, usize, bool)> = None;
    let mut views_empty: Option<(usize, usize)> = None;
    let mut in_view = false;
    let mut done_view = false;
    // The pane: its tag's span, what it freezes, and which of its panes is active.
    struct Pane {
        start: usize,
        end: usize,
        frozen: Option<(u32, u32)>,
        active: Option<String>,
    }
    let mut pane: Option<Pane> = None;
    let mut selections: Vec<(usize, usize, Option<String>)> = Vec::new();
    let mut before_views: Option<usize> = None;
    let mut prefix = String::new();
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(ev, Event::Empty(_));
                match e.local_name().as_ref() {
                    "sheetViews" if empty => views_empty = Some((before, after)),
                    "sheetView" if !done_view && view.is_none() => {
                        view = Some((before, after, empty));
                        in_view = !empty;
                        done_view = empty;
                    }
                    "pane" if in_view && pane.is_none() => {
                        pane = Some(Pane { start: before, end: after, frozen: frozen_pane(e), active: attr(e, "activePane") })
                    },
                    "selection" if in_view => selections.push((before, after, attr(e, "pane"))),
                    "sheetFormatPr" | "cols" | "sheetData" => {
                        before_views.get_or_insert(before);
                        if e.local_name().as_ref() == "sheetData" {
                            prefix = element_prefix(&xml[before..after]);
                            break;
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) if e.local_name().as_ref() == "sheetView" && in_view => {
                in_view = false;
                done_view = true;
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let file = pane.as_ref().and_then(|p| p.frozen).unwrap_or((0, 0));
    let want = wb.frozen(sheet);
    if file == want {
        return Ok(xml.to_string());
    }
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let new_pane = (want != (0, 0)).then(|| {
        let (rows, cols) = want;
        let active = match (rows > 0, cols > 0) {
            (true, true) => "bottomRight",
            (true, false) => "bottomLeft",
            _ => "topRight",
        };
        let mut t = format!("<{prefix}pane");
        if cols > 0 {
            t.push_str(&format!(r#" xSplit="{cols}""#));
        }
        if rows > 0 {
            t.push_str(&format!(r#" ySplit="{rows}""#));
        }
        t.push_str(&format!(r#" topLeftCell="{}{}" activePane="{active}" state="frozen"/>"#, col_name(cols), rows + 1));
        (t, active)
    });
    // Keep the selection of the pane that was active (or the first), retargeted.
    let old_active = pane.as_ref().and_then(|p| p.active.clone());
    let keep = selections.iter().position(|s| s.2.is_some() && s.2 == old_active).unwrap_or(0);
    for (i, (a, b, _)) in selections.iter().enumerate() {
        if i != keep {
            edits.push((*a, *b, String::new()));
            continue;
        }
        let tag = &xml[*a..*b];
        let t = match &new_pane {
            Some((_, active)) => set_attr(tag, "pane", active),
            None => remove_attr(tag, "pane"),
        };
        if t != tag {
            edits.push((*a, *b, t));
        }
    }
    let pane_xml = new_pane.as_ref().map(|p| p.0.clone()).unwrap_or_default();
    match (&pane, view) {
        (Some(p), _) => edits.push((p.start, p.end, pane_xml)),
        (None, _) if pane_xml.is_empty() => {}
        (None, Some((a, b, true))) => {
            // `<sheetView …/>` opens up to hold the pane.
            let tag = &xml[a..b];
            let open = tag.trim_end_matches('>').trim_end().trim_end_matches('/').to_string();
            edits.push((a, b, format!("{open}>{pane_xml}</{prefix}sheetView>")));
        }
        (None, Some((_, b, false))) => edits.push((b, b, pane_xml)),
        (None, None) => {
            let element = format!(r#"<{prefix}sheetViews><{prefix}sheetView workbookViewId="0">{pane_xml}</{prefix}sheetView></{prefix}sheetViews>"#);
            match views_empty {
                Some((a, b)) => edits.push((a, b, element)),
                None => {
                    let at = before_views.ok_or("the sheet has no sheetData")?;
                    edits.push((at, at, element));
                }
            }
        }
    }
    Ok(splice(xml, edits))
}

/// Remove an attribute from an element's start tag, if present.
fn remove_attr(tag: &str, name: &str) -> String {
    let close = tag.find('>').unwrap_or(tag.len());
    let needle = format!(" {name}=\"");
    let Some(i) = tag[..close].find(&needle) else { return tag.to_string() };
    let ve = i + needle.len() + tag[i + needle.len()..].find('"').map_or(0, |j| j + 1);
    format!("{}{}", &tag[..i], &tag[ve..])
}

/// Adjust the parts of a sheet's XML outside `sheetData` that name cells, for
/// one insert or delete. Items wholly deleted are removed, and so are their
/// containers if nothing is left, as Excel does.
fn adjust_sheet_extras(xml: &str, e: &StructEdit, resolve: &dyn Fn(&str) -> Option<u32>) -> Result<String, String> {
    // Elements that name cells or areas, and the attribute that does.
    const AREAS: [(&str, &str); 8] = [
        ("mergeCell", "ref"),
        ("hyperlink", "ref"),
        ("conditionalFormatting", "sqref"),
        ("dataValidation", "sqref"),
        ("protectedRange", "sqref"),
        ("ignoredError", "sqref"),
        ("autoFilter", "ref"),
        ("selection", "sqref"),
    ];
    const CONTAINERS: [&str; 5] = ["mergeCells", "dataValidations", "hyperlinks", "cols", "protectedRanges"];
    struct Open {
        start: usize,
        open_end: usize,
        kept: usize,
        removed: usize,
    }
    let mut r = Reader::from_reader(xml.as_bytes());
    let mut in_data = false;
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let mut containers: Vec<Open> = Vec::new();
    // A removed element that has children: skip to its end.
    let mut removing: Option<(usize, usize)> = None; // (start, depth)
    let mut depth = 0usize;
    let mut formula_open: Option<usize> = None;
    let child = |containers: &mut Vec<Open>, removed: bool| {
        if let Some(c) = containers.last_mut() {
            if removed {
                c.removed += 1;
            } else {
                c.kept += 1;
            }
        }
    };
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(el) | Event::Empty(el) => {
                let empty = matches!(ev, Event::Empty(_));
                if !empty {
                    depth += 1;
                }
                let name = el.local_name().as_ref().to_string();
                if name == "sheetData" && !empty {
                    in_data = true;
                }
                if removing.is_some() || in_data {
                    continue;
                }
                let tag = &xml[before..after];
                if CONTAINERS.contains(&name.as_str()) && !empty {
                    containers.push(Open { start: before, open_end: after, kept: 0, removed: 0 });
                    continue;
                }
                if matches!(name.as_str(), "formula" | "formula1" | "formula2") && !empty {
                    formula_open = Some(after);
                    continue;
                }
                let mut t = tag.to_string();
                let mut remove = false;
                if name == "col" && e.axis == Axis::Cols {
                    let min = attr(el, "min").and_then(|v| v.parse::<u32>().ok());
                    let max = attr(el, "max").and_then(|v| v.parse::<u32>().ok());
                    if let (Some(min), Some(max)) = (min, max) {
                        match e.map_span(min.saturating_sub(1), max.saturating_sub(1)) {
                            Some((a, b)) => {
                                t = set_attr(&set_attr(&t, "min", &(a + 1).to_string()), "max", &(b + 1).to_string());
                            }
                            None => remove = true,
                        }
                    }
                    child(&mut containers, remove);
                } else if let Some((_, a)) = AREAS.iter().find(|(n, _)| *n == name) {
                    // A selection always exists: one wholly deleted moves to the cells that took its place.
                    let active = attr(el, "activeCell").map(|c| adjust_area_list(&c, e).unwrap_or_else(|| fallback(&c, e)));
                    if let Some(list) = attr(el, a) {
                        match adjust_area_list(&list, e) {
                            // A merge shrunk to one cell is no merge; Excel would call it corrupt.
                            Some(v) if name == "mergeCell" && v.split_once(':').is_none_or(|(x, y)| x == y) => remove = true,
                            Some(v) => t = set_attr(&t, a, &v),
                            None if name == "selection" => t = set_attr(&t, a, active.as_deref().unwrap_or("A1")),
                            None => remove = true,
                        }
                    }
                    if let Some(v) = active.filter(|_| name == "selection") {
                        t = set_attr(&t, "activeCell", &v);
                    }
                    if matches!(name.as_str(), "mergeCell" | "hyperlink" | "dataValidation" | "protectedRange") {
                        child(&mut containers, remove);
                    }
                } else if name == "pane" {
                    if let Some(cell) = attr(el, "topLeftCell") {
                        t = set_attr(&t, "topLeftCell", &adjust_area_list(&cell, e).unwrap_or_else(|| fallback(&cell, e)));
                    }
                }
                if remove {
                    if empty {
                        edits.push((before, after, String::new()));
                    } else {
                        removing = Some((before, depth));
                    }
                } else if t != tag {
                    edits.push((before, after, t));
                }
            }
            Event::Text(_) | Event::GeneralRef(_) => {}
            Event::End(el) => {
                let name = el.local_name().as_ref().to_string();
                if in_data {
                    in_data = name != "sheetData";
                } else if let Some((start, d)) = removing {
                    if d == depth {
                        edits.push((start, after, String::new()));
                        removing = None;
                    }
                } else if let Some(text_start) = formula_open.take().filter(|_| name.starts_with("formula")) {
                    let raw = &xml[text_start..before];
                    let body = quick_xml::escape::unescape(raw).map_err(|e| e.to_string())?;
                    let adjusted = adjust_refs_body(&body, e.sheet, resolve, e);
                    if adjusted != body {
                        edits.push((text_start, before, esc(&adjusted)));
                    }
                } else if CONTAINERS.contains(&name.as_str()) {
                    if let Some(c) = containers.pop() {
                        if c.kept == 0 && c.removed > 0 {
                            edits.retain(|x| x.0 < c.start || x.1 > after);
                            edits.push((c.start, after, String::new()));
                        } else if c.removed > 0 {
                            let tag = &xml[c.start..c.open_end];
                            if extract_attr(tag, "count").is_some() {
                                edits.push((c.start, c.open_end, set_attr(tag, "count", &c.kept.to_string())));
                            }
                        }
                    }
                }
                depth = depth.saturating_sub(1);
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(splice(xml, edits))
}

/// Where a cell that had to name something goes when its own row or column
/// was deleted: the same place, now holding what came after.
fn fallback(cell: &str, e: &StructEdit) -> String {
    let Some(r) = parse_ref(cell) else { return "A1".into() };
    let (row, col) = match e.axis {
        Axis::Rows => (e.at.min(MAX_ROWS - 1 - e.count.min(MAX_ROWS - 1)), r.col),
        Axis::Cols => (r.row, e.at.min(MAX_COLS - 1 - e.count.min(MAX_COLS - 1))),
    };
    format!("{}{}", col_name(col), row + 1)
}

fn used_range(cells: &BTreeSet<Key>) -> String {
    if cells.is_empty() {
        return "A1".into();
    }
    let (r0, r1) = (cells.iter().map(|k| k.1).min().unwrap_or(0), cells.iter().map(|k| k.1).max().unwrap_or(0));
    let (c0, c1) = (cells.iter().map(|k| k.2).min().unwrap_or(0), cells.iter().map(|k| k.2).max().unwrap_or(0));
    let a = format!("{}{}", col_name(c0), r0 + 1);
    let b = format!("{}{}", col_name(c1), r1 + 1);
    if a == b {
        a
    } else {
        format!("{a}:{b}")
    }
}

/// A cell's XML from the workbook's current state, or None if it should go.
fn look_changed(wb: &Workbook, base: &Baseline, k: Key) -> bool {
    let default = Style::default();
    wb.style(k.0, k.1, k.2) != base.styles.get(&k).unwrap_or(&default)
}

fn cell_xml(k: Key, orig_style: Option<&str>, wb: &Workbook, base: &Baseline, styles: &mut StyleEditor, p: &str) -> Option<String> {
    let input = wb.input(k.0, k.1, k.2);
    let fmt = fmt_of(wb, k);
    let fmt_was = base.formats.get(&k).map(String::as_str).unwrap_or("");
    let style: Option<String> = if fmt == fmt_was && !look_changed(wb, base, k) {
        orig_style.map(str::to_string)
    } else {
        let base_xf = orig_style.and_then(|s| s.parse::<usize>().ok()).unwrap_or(0);
        let from = styles.look(base_xf);
        // A style we can't write leaves the cell as it was rather than failing the export.
        let xf = styles.xf_like(base_xf, fmt, &from, wb.style(k.0, k.1, k.2)).unwrap_or(base_xf);
        Some(xf.to_string())
    };
    let style = style.filter(|s| s != "0");
    let r = format!("{}{}", col_name(k.2), k.1 + 1);
    let s_attr = style.map(|s| format!(r#" s="{s}""#)).unwrap_or_default();
    if input.is_empty() {
        return (!s_attr.is_empty()).then(|| format!(r#"<{p}c r="{r}"{s_attr}/>"#));
    }
    let value = wb.value(k.0, k.1, k.2);
    if let Some(body) = input.strip_prefix('=') {
        if matches!(value, Value::Error(ErrorKind::Parse)) {
            // Excel would reject a formula we couldn't parse; keep the text instead.
            return Some(inline_string(&r, &s_attr, &input, p));
        }
        // `[@Qty]` is how Excel shows a reference; files store `Sales[[#This Row],[Qty]]`.
        let body = if wb.tables().is_empty() { body.to_string() } else { crate::structured::file_form(body, wb.tables(), k) };
        let f = esc(&add_future_prefixes(&body));
        let (t, v) = match &value {
            Value::Number(n) => ("", Some(num(*n))),
            Value::Text(t) => (r#" t="str""#, Some(esc(t))),
            Value::Bool(b) => (r#" t="b""#, Some(if *b { "1" } else { "0" }.to_string())),
            // Excel has no circular-reference error; it shows 0.
            Value::Error(ErrorKind::Circ) => ("", Some("0".to_string())),
            Value::Error(e) => (r#" t="e""#, Some(e.as_str().to_string())),
            Value::Empty => ("", None),
        };
        let v = v.map(|v| format!("<{p}v>{v}</{p}v>")).unwrap_or_default();
        return Some(format!(r#"<{p}c r="{r}"{s_attr}{t}><{p}f>{f}</{p}f>{v}</{p}c>"#));
    }
    Some(match value {
        Value::Number(n) => format!(r#"<{p}c r="{r}"{s_attr}><{p}v>{}</{p}v></{p}c>"#, num(n)),
        Value::Bool(b) => format!(r#"<{p}c r="{r}"{s_attr} t="b"><{p}v>{}</{p}v></{p}c>"#, if b { 1 } else { 0 }),
        Value::Error(e) => format!(r#"<{p}c r="{r}"{s_attr} t="e"><{p}v>{}</{p}v></{p}c>"#, e.as_str()),
        Value::Text(t) => inline_string(&r, &s_attr, &t, p),
        Value::Empty => return None,
    })
}

fn inline_string(r: &str, s_attr: &str, t: &str, p: &str) -> String {
    format!(r#"<{p}c r="{r}"{s_attr} t="inlineStr"><{p}is><{p}t xml:space="preserve">{}</{p}t></{p}is></{p}c>"#, esc(t))
}

/// Shortest text that reads back as the same number.
fn num(n: f64) -> String {
    format!("{n}")
}

/// Escape text for XML content and attributes. Control characters, which XML
/// can't hold, use Excel's `_xHHHH_` form.
fn esc(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => out.push_str("&amp;"),
            '<' => out.push_str("&lt;"),
            '>' => out.push_str("&gt;"),
            '"' => out.push_str("&quot;"),
            '\t' | '\n' | '\r' => out.push(ch),
            c if (c as u32) < 0x20 => out.push_str(&format!("_x{:04X}_", c as u32)),
            c => out.push(c),
        }
    }
    out
}

// ---- Styles ------------------------------------------------------------

/// Adds cell styles to styles.xml without disturbing existing ones: a new style
/// is a copy of the cell's old one with a different number format.
struct StyleEditor {
    xml: String,
    xfs: Vec<String>,
    /// Byte range of the `<cellXfs ...>` start tag, and where `</cellXfs>` begins.
    cell_xfs_open: (usize, usize),
    cell_xfs_close: usize,
    /// `<numFmts>` start tag range and close position, if present.
    num_fmts: Option<((usize, usize), usize)>,
    stylesheet_open_end: usize,
    prefix: String,
    custom: Vec<(u32, String)>,
    added_fmts: Vec<(u32, String)>,
    added_xfs: Vec<String>,
    made: HashMap<(usize, u32), usize>,
    /// What each existing xf looks like, to know what a cell's style changes.
    looks: Vec<Style>,
    /// Fonts, fills and borders: the file's, then ones added here.
    fonts: Vec<String>,
    fills: Vec<String>,
    borders: Vec<String>,
    added: [usize; 3],
    containers: [Option<((usize, usize), usize)>; 3],
    default_font_name: Option<String>,
    made_like: HashMap<String, usize>,
}

impl StyleEditor {
    fn new(xml: String, theme: &Theme) -> Result<Self, String> {
        let mut r = Reader::from_reader(xml.as_bytes());
        let mut xfs = Vec::new();
        let mut custom = Vec::new();
        let (mut cell_xfs_open, mut cell_xfs_close) = (None, None);
        let (mut nf_open, mut nf_close) = (None, None);
        let mut stylesheet_open_end = None;
        let mut prefix = String::new();
        let mut in_xfs = false;
        let mut xf_start: Option<usize> = None;
        loop {
            let before = r.buffer_position() as usize;
            let ev = r.read_event().map_err(|e| e.to_string())?;
            let after = r.buffer_position() as usize;
            match &ev {
                Event::Start(e) | Event::Empty(e) => {
                    let empty = matches!(ev, Event::Empty(_));
                    match e.local_name().as_ref() {
                        "styleSheet" => {
                            stylesheet_open_end = Some(after);
                            prefix = element_prefix(&xml[before..after]);
                        }
                        "numFmts" => nf_open = Some((before, after)),
                        "numFmt" => {
                            if let (Some(id), Some(code)) = (attr(e, "numFmtId").and_then(|v| v.parse().ok()), attr(e, "formatCode")) {
                                custom.push((id, code));
                            }
                        }
                        "cellXfs" => {
                            cell_xfs_open = Some((before, after));
                            in_xfs = !empty;
                            if empty {
                                cell_xfs_close = Some(before);
                            }
                        }
                        "xf" if in_xfs => {
                            if empty {
                                xfs.push(xml[before..after].to_string());
                            } else {
                                xf_start = Some(before);
                            }
                        }
                        _ => {}
                    }
                }
                Event::End(e) => match e.local_name().as_ref() {
                    "xf" if in_xfs => {
                        if let Some(st) = xf_start.take() {
                            xfs.push(xml[st..after].to_string());
                        }
                    }
                    "cellXfs" => {
                        cell_xfs_close = Some(before);
                        in_xfs = false;
                    }
                    "numFmts" => nf_close = Some(before),
                    _ => {}
                },
                Event::Eof => break,
                _ => {}
            }
        }
        let (cell_xfs_open, cell_xfs_close) = match (cell_xfs_open, cell_xfs_close) {
            (Some(o), Some(c)) => (o, c),
            _ => return Err(NO_CELL_XFS.into()),
        };
        let looks = crate::style::xf_styles(xml.as_bytes(), theme)?;
        let mut parts: [Vec<String>; 3] = Default::default();
        let mut containers: [Option<((usize, usize), usize)>; 3] = [None, None, None];
        for (i, name) in ["fonts", "fills", "borders"].iter().enumerate() {
            if let Some((open, close, kids)) = children_of(&xml, name)? {
                parts[i] = kids;
                containers[i] = Some((open, close));
            }
        }
        let [fonts, fills, borders] = parts;
        // The default font's name, for a font set back to "default" in a style that named another.
        let default_font_name = fonts.first().and_then(|f| {
            let start = f.find("name val=\"")? + "name val=\"".len();
            Some(f[start..].split('"').next()?.to_string())
        });
        Ok(StyleEditor {
            looks,
            added: [fonts.len(), fills.len(), borders.len()],
            fonts,
            fills,
            borders,
            containers,
            default_font_name,
            made_like: HashMap::new(),
            xml,
            xfs,
            cell_xfs_open,
            cell_xfs_close,
            num_fmts: nf_open.zip(nf_close),
            stylesheet_open_end: stylesheet_open_end.ok_or("not a styles part")?,
            prefix,
            custom,
            added_fmts: Vec::new(),
            added_xfs: Vec::new(),
            made: HashMap::new(),
        })
    }

    fn changed(&self) -> bool {
        !self.added_xfs.is_empty()
    }

    /// What style index `xf` shows (the default look for unknown indexes).
    fn look(&self, xf: usize) -> Style {
        self.looks.get(xf).cloned().unwrap_or_default()
    }

    /// Index of `el` in fonts (0), fills (1) or borders (2), adding it if new.
    fn part_id(&mut self, kind: usize, el: String) -> usize {
        let list = match kind {
            0 => &mut self.fonts,
            1 => &mut self.fills,
            _ => &mut self.borders,
        };
        if let Some(i) = list.iter().position(|x| *x == el) {
            return i;
        }
        list.push(el);
        list.len() - 1
    }

    /// Index of a style like `base` (which looks like `from`) but with number
    /// format `code` and looking like `to`. Only the parts that differ are
    /// replaced; each new font, fill or border copies the old one's XML with
    /// just those settings changed.
    fn xf_like(&mut self, base: usize, code: &str, from: &Style, to: &Style) -> Result<usize, String> {
        let key = format!("{base}|{code}|{}", to.to_json());
        if let Some(i) = self.made_like.get(&key) {
            return Ok(*i);
        }
        // An existing style that already looks right, with this number format,
        // is reused. Always for a cell that had no style of its own (base 0):
        // a new cell formatted like its neighbour (an inserted row) then points
        // at the neighbour's style, as in Excel, rather than at a copy of it.
        // A cell that had a style keeps it, with only the number format
        // changed, so attributes xlsx-base doesn't model (indent, protection) stay.
        let fmt = self.fmt_id(code);
        let existing = |me: &Self| {
            let all = me.xfs.len() + me.added_xfs.len();
            (0..all).find(|&i| {
                let xf = if i < me.xfs.len() { &me.xfs[i] } else { &me.added_xfs[i - me.xfs.len()] };
                me.looks.get(i) == Some(to) && extract_attr(xf, "numFmtId").and_then(|v| v.parse::<u32>().ok()).unwrap_or(0) == fmt
            })
        };
        if from == to && base != 0 {
            return Ok(self.xf_for(base, code));
        }
        if let Some(i) = existing(self) {
            self.made_like.insert(key, i);
            return Ok(i);
        }
        let with_fmt = self.xf_for(base, code);
        if from == to {
            return Ok(with_fmt);
        }
        let p = self.prefix.clone();
        let model = self.xfs.get(with_fmt).or_else(|| self.added_xfs.get(with_fmt - self.xfs.len())).cloned().unwrap_or_else(|| {
            format!(r#"<{p}xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#)
        });
        let id_of = |a: &str| extract_attr(&model, a).and_then(|v| v.parse::<usize>().ok()).unwrap_or(0);
        let mut xf = model.clone();
        if from.font_part() != to.font_part() {
            let font = self.fonts.get(id_of("fontId")).or(self.fonts.first()).cloned().unwrap_or_else(|| format!("<{p}font/>"));
            let edited = edit_font(&font, from, to, self.default_font_name.as_deref())?;
            let id = self.part_id(0, edited);
            xf = set_attr(&set_attr(&xf, "fontId", &id.to_string()), "applyFont", "1");
        }
        if from.fill != to.fill {
            let id = match &to.fill {
                Some(c) => self.part_id(1, solid_fill(&p, c)),
                None => 0,
            };
            xf = set_attr(&set_attr(&xf, "fillId", &id.to_string()), "applyFill", "1");
        }
        if from.borders != to.borders {
            let old = self.borders.get(id_of("borderId")).cloned();
            let edited = edit_border(old.as_deref(), &p, from, to)?;
            let id = self.part_id(2, edited);
            xf = set_attr(&set_attr(&xf, "borderId", &id.to_string()), "applyBorder", "1");
        }
        if (&from.h_align, &from.v_align, from.wrap) != (&to.h_align, &to.v_align, to.wrap) {
            xf = set_attr(&edit_alignment(&xf, to)?, "applyAlignment", "1");
        }
        let index = self.xfs.len() + self.added_xfs.len();
        self.added_xfs.push(xf);
        self.looks.resize(index, Style::default());
        self.looks.push(to.clone());
        self.made_like.insert(key, index);
        Ok(index)
    }

    fn fmt_id(&mut self, code: &str) -> u32 {
        if code.is_empty() {
            return 0;
        }
        if let Some(id) = (0..=49).find(|id| builtin(*id) == Some(code)) {
            return id;
        }
        if let Some((id, _)) = self.custom.iter().chain(self.added_fmts.iter()).find(|(_, c)| c == code) {
            return *id;
        }
        let id = self.custom.iter().chain(self.added_fmts.iter()).map(|(id, _)| *id).max().unwrap_or(163).max(163) + 1;
        self.added_fmts.push((id, code.to_string()));
        id
    }

    /// Index of a style like `base` but with number format `code`.
    fn xf_for(&mut self, base: usize, code: &str) -> usize {
        let id = self.fmt_id(code);
        if let Some(i) = self.made.get(&(base, id)) {
            return *i;
        }
        let p = &self.prefix;
        let model = self.xfs.get(base).or(self.xfs.first()).cloned().unwrap_or_else(|| {
            format!(r#"<{p}xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>"#)
        });
        if extract_attr(&model, "numFmtId").and_then(|v| v.parse::<u32>().ok()).unwrap_or(0) == id {
            return base;
        }
        let mut xf = set_attr(&model, "numFmtId", &id.to_string());
        xf = set_attr(&xf, "applyNumberFormat", "1");
        let index = self.xfs.len() + self.added_xfs.len();
        self.added_xfs.push(xf);
        // Only the number format differs, so it looks like its model.
        let look = self.look(base);
        self.looks.resize(index, Style::default());
        self.looks.push(look);
        self.made.insert((base, id), index);
        index
    }

    fn finish(self) -> Result<String, String> {
        let p = &self.prefix;
        let x = &self.xml;
        let mut edits: Vec<(usize, usize, String)> = Vec::new();
        let total = self.xfs.len() + self.added_xfs.len();
        let (o0, o1) = self.cell_xfs_open;
        let open = &x[o0..o1];
        if open.ends_with("/>") {
            // <cellXfs/> with nothing inside: write it out in full.
            edits.push((o0, o1, format!(r#"<{p}cellXfs count="{total}">{}</{p}cellXfs>"#, self.added_xfs.concat())));
        } else {
            edits.push((o0, o1, set_attr(open, "count", &total.to_string())));
            edits.push((self.cell_xfs_close, self.cell_xfs_close, self.added_xfs.concat()));
        }
        // New fonts, fills and borders go at the end of their lists.
        for (i, (name, list)) in [("fonts", &self.fonts), ("fills", &self.fills), ("borders", &self.borders)].into_iter().enumerate() {
            if list.len() == self.added[i] {
                continue;
            }
            let new = list[self.added[i]..].concat();
            match self.containers[i] {
                Some(((c0, c1), close)) if !x[c0..c1].ends_with("/>") => {
                    edits.push((c0, c1, set_attr(&x[c0..c1], "count", &list.len().to_string())));
                    edits.push((close, close, new));
                }
                Some(((c0, c1), _)) => edits.push((c0, c1, format!(r#"<{p}{name} count="{}">{new}</{p}{name}>"#, list.len()))),
                None => return Err(format!("styles have no {name}")),
            }
        }
        if !self.added_fmts.is_empty() {
            let new: String = self
                .added_fmts
                .iter()
                .map(|(id, code)| format!(r#"<{p}numFmt numFmtId="{id}" formatCode="{}"/>"#, esc(code)))
                .collect();
            let count = self.custom.len() + self.added_fmts.len();
            match self.num_fmts {
                Some(((n0, n1), close)) => {
                    edits.push((n0, n1, set_attr(&x[n0..n1], "count", &count.to_string())));
                    edits.push((close, close, new));
                }
                None => edits.push((
                    self.stylesheet_open_end,
                    self.stylesheet_open_end,
                    format!(r#"<{p}numFmts count="{count}">{new}</{p}numFmts>"#),
                )),
            }
        }
        Ok(splice(x, edits))
    }
}

/// Add the workbook's defined names to a new workbook.xml (which has none),
/// after `<sheets>` as the schema orders it. A sheet-scoped name's
/// `localSheetId` is the sheet's position in the tab order.
fn write_defined_names(xml: &str, wb: &Workbook) -> Result<String, String> {
    let names = wb.defined_names();
    if names.is_empty() || xml.contains("<definedNames") {
        return Ok(xml.to_string());
    }
    let mut out = String::from("<definedNames>");
    for n in names {
        let scope = match n.sheet {
            Some(id) => match wb.sheets().iter().position(|s| s.id == id) {
                Some(i) => format!(r#" localSheetId="{i}""#),
                None => continue,
            },
            None => String::new(),
        };
        out.push_str(&format!(r#"<definedName name="{}"{scope}>{}</definedName>"#, esc(&n.name), esc(n.formula.trim_start_matches('='))));
    }
    out.push_str("</definedNames>");
    let at = xml.find("</sheets>").map(|i| i + "</sheets>".len()).ok_or("the workbook has no sheets element")?;
    Ok(format!("{}{out}{}", &xml[..at], &xml[at..]))
}

/// Adjust defined names (print areas, named ranges) for row and column
/// inserts and deletes. `resolve` maps the file's sheet names to sheet ids.
fn adjust_defined_names(xml: &str, log: &[StructEdit], resolve: &dyn Fn(&str) -> Option<u32>) -> Result<String, String> {
    let mut r = Reader::from_reader(xml.as_bytes());
    let mut edits = Vec::new();
    let mut open: Option<usize> = None;
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(e) if e.local_name().as_ref() == "definedName" => open = Some(after),
            Event::End(e) if e.local_name().as_ref() == "definedName" => {
                if let Some(start) = open.take() {
                    let raw = &xml[start..before];
                    let mut text = quick_xml::escape::unescape(raw).map_err(|e| e.to_string())?.into_owned();
                    // Names point at sheets by name; an unqualified reference has no sheet to move with.
                    for e in log {
                        text = adjust_refs_body(&text, u32::MAX, resolve, e);
                    }
                    if text != quick_xml::escape::unescape(raw).map_err(|e| e.to_string())? {
                        edits.push((start, before, esc(&text)));
                    }
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(splice(xml, edits))
}

/// Apply (start, end, replacement) edits to a string.
pub(crate) fn splice(s: &str, mut edits: Vec<(usize, usize, String)>) -> String {
    edits.sort_by_key(|e| (e.0, e.1));
    let mut out = String::with_capacity(s.len() + 256);
    let mut at = 0;
    for (a, b, rep) in edits {
        out.push_str(&s[at..a]);
        out.push_str(&rep);
        at = b;
    }
    out.push_str(&s[at..]);
    out
}

/// The value of `name="…"` in an element's start tag.
pub(crate) fn extract_attr(tag: &str, name: &str) -> Option<String> {
    let head = &tag[..tag.find('>').map_or(tag.len(), |i| i + 1)];
    let needle = format!(" {name}=\"");
    let i = head.find(&needle)? + needle.len();
    Some(head[i..].split('"').next()?.to_string())
}

/// Set an attribute in an element's start tag, adding it if missing.
pub(crate) fn set_attr(tag: &str, name: &str, value: &str) -> String {
    let close = tag.find('>').unwrap_or(tag.len());
    let head = &tag[..close];
    let needle = format!(" {name}=\"");
    if let Some(i) = head.find(&needle) {
        let vs = i + needle.len();
        let ve = vs + head[vs..].find('"').unwrap_or(0);
        return format!("{}{}{}", &tag[..vs], value, &tag[ve..]);
    }
    let insert_at = if head.ends_with('/') { close - 1 } else { close };
    format!("{} {name}=\"{value}\"{}", &tag[..insert_at], &tag[insert_at..])
}

// ---- Other parts -------------------------------------------------------

/// Ask Excel to recalculate on open: our edits may change results we
/// couldn't compute ourselves.
fn full_calc_on_load(wb_xml: &str) -> Result<String, String> {
    let mut r = Reader::from_reader(wb_xml.as_bytes());
    let mut prefix = String::new();
    let mut insert_after: Option<usize> = None;
    let mut depth = 0usize;
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(ev, Event::Empty(_));
                let name = e.local_name().as_ref().to_string();
                if depth == 0 {
                    prefix = element_prefix(&wb_xml[before..after]);
                }
                if name == "calcPr" && depth == 1 {
                    let tag = &wb_xml[before..after];
                    return Ok(splice(wb_xml, vec![(before, after, set_attr(tag, "fullCalcOnLoad", "1"))]));
                }
                if depth == 1 && empty && ["sheets", "functionGroups", "externalReferences", "definedNames"].contains(&name.as_str()) {
                    insert_after = Some(after);
                }
                if !empty {
                    depth += 1;
                }
            }
            Event::End(e) => {
                depth = depth.saturating_sub(1);
                let name = e.local_name().as_ref().to_string();
                if depth == 1 && ["sheets", "functionGroups", "externalReferences", "definedNames"].contains(&name.as_str()) {
                    insert_after = Some(after);
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let at = insert_after.ok_or("the workbook has no sheets element")?;
    Ok(splice(wb_xml, vec![(at, at, format!(r#"<{prefix}calcPr fullCalcOnLoad="1"/>"#))]))
}

pub(crate) fn insert_before_close(xml: &str, local: &str, snippet: &str) -> Result<String, String> {
    let mut r = Reader::from_reader(xml.as_bytes());
    let mut at = None;
    loop {
        let before = r.buffer_position() as usize;
        match r.read_event().map_err(|e| e.to_string())? {
            Event::End(e) if e.local_name().as_ref() == local => at = Some(before),
            Event::Eof => break,
            _ => {}
        }
    }
    let at = at.ok_or_else(|| format!("no </{local}>"))?;
    Ok(splice(xml, vec![(at, at, snippet.to_string())]))
}

/// Remove `<local …/>` elements whose `attr_name` value satisfies `pred`.
pub(crate) fn remove_elements(xml: &str, local: &str, pred: impl Fn(&str, &str) -> bool, attr_name: &str) -> Result<String, String> {
    let mut r = Reader::from_reader(xml.as_bytes());
    let mut edits = Vec::new();
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Empty(e) if e.local_name().as_ref() == local => {
                let v = attr(e, attr_name).unwrap_or_default();
                if pred(&v, &xml[before..after]) {
                    edits.push((before, after, String::new()));
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(splice(xml, edits))
}

// ---- A blank workbook --------------------------------------------------

const NO_CELL_XFS: &str = "styles have no cellXfs";

/// The largest `s` (style index) any row or cell in a sheet names.
fn highest_style_index(xml: &[u8]) -> usize {
    let mut r = Reader::from_reader(xml);
    let mut most = 0;
    while let Ok(ev) = r.read_event() {
        match ev {
            Event::Start(e) | Event::Empty(e) if matches!(e.local_name().as_ref(), "c" | "row") => {
                if let Some(n) = attr(&e, "s").and_then(|v| v.parse::<usize>().ok()) {
                    most = most.max(n.min(MAX_STYLE_PAD));
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    most
}

/// A file can't make export write more padding formats than this.
const MAX_STYLE_PAD: usize = 64_000;

const TEMPLATE_STYLES: &str = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>"#;

/// A blank worksheet, for new workbooks and sheets added in xlsx-base.
fn template_sheet() -> String {
    format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="{MAIN}" xmlns:r="{REL}"><dimension ref="A1"/><sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/><sheetData/><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>"#)
}

fn template_package() -> Vec<u8> {
    let mut w = ZipWriter::new();
    w.add(
        "[Content_Types].xml",
        format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/styles.xml" ContentType="{STYLES_TYPE}"/></Types>"#)
        .as_bytes(),
    );
    w.add(
        "_rels/.rels",
        format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>"#)
        .as_bytes(),
    );
    w.add(
        "xl/workbook.xml",
        format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{MAIN}" xmlns:r="{REL}"><bookViews><workbookView/></bookViews><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029"/></workbook>"#)
        .as_bytes(),
    );
    w.add(
        "xl/_rels/workbook.xml.rels",
        format!(r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{PKG_REL}"><Relationship Id="rId1" Type="{REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL}/styles" Target="styles.xml"/></Relationships>"#)
        .as_bytes(),
    );
    w.add("xl/worksheets/sheet1.xml", template_sheet().as_bytes());
    w.add("xl/styles.xml", TEMPLATE_STYLES.as_bytes());
    w.finish()
}

// ---- Saved results after a reload ---------------------------------------

/// Show the results `source` saved for formulas xlsx-base can't calculate, on a
/// workbook rebuilt from saved inputs (after a reload) rather than imported.
/// A formula keeps its saved result only if it and everything it reads are
/// as the file has them; one reading an edited cell is out of date. Returns
/// every cell whose value may have changed.
pub fn restore_saved(source: &[u8], wb: &mut Workbook) -> Result<Vec<(Key, Value)>, String> {
    let base = Baseline::of(source)?;
    let log = wb.structure_log().to_vec();
    // The file's contents where they are now, formulas rewritten through the
    // inserts and deletes as xlsx-base rewrote them, so a moved cell compares equal.
    // Formulas that lost or gained cells on the way count as edited.
    let mut file: HashMap<Key, String> = HashMap::with_capacity(base.inputs.len());
    let mut reshaped: Vec<Key> = Vec::new();
    {
        let resolve = |name: &str| wb.sheet_id(name);
        'cells: for (mut k, mut input) in base.inputs {
            let mut changed = false;
            for e in &log {
                if input.starts_with('=') {
                    changed |= wb.edit_reshapes(&input, k.0, e);
                    input = adjust_refs(&input, k.0, &resolve, e);
                }
                match map_key(k, std::slice::from_ref(e)) {
                    Some(to) => k = to,
                    None => continue 'cells,
                }
            }
            if changed {
                reshaped.push(k);
            }
            file.insert(k, input);
        }
    }
    let cached: Vec<(Key, Value)> = base.cached.into_iter().filter_map(|(k, v)| map_key(k, &log).map(|k| (k, v))).collect();
    let mut keys: BTreeSet<Key> = wb.inputs().map(|(k, _)| k).collect();
    keys.extend(file.keys().copied());
    let edited: Vec<Key> =
        keys.into_iter().filter(|k| wb.input(k.0, k.1, k.2) != file.get(k).map(String::as_str).unwrap_or("")).chain(reshaped).collect();
    let unedited = cached.iter().filter(|(k, _)| file.get(k).is_some_and(|i| wb.input(k.0, k.1, k.2) == *i));
    let results: Vec<(Key, &Value)> = unedited.map(|(k, v)| (*k, v)).collect();
    Ok(wb.restore_saved(results, edited))
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn tail_elements_go_where_the_schema_puts_them() {
        let sheet = r#"<worksheet><sheetData><row r="1"><c r="A1"><v>1</v></c></row></sheetData><conditionalFormatting sqref="A1"><cfRule/></conditionalFormatting><conditionalFormatting sqref="B1"/><pageMargins left="0.7"/><extLst><ext/></extLst></worksheet>"#;
        // A drawing link goes after the margins and before the extensions.
        let with = put_tail_element(sheet, "drawing", r#"<drawing r:id="rId1"/>"#).unwrap();
        assert!(with.contains(r#"<pageMargins left="0.7"/><drawing r:id="rId1"/><extLst>"#));
        // Several conditional formats are replaced as a group, in place.
        let cf = put_tail_element(sheet, "conditionalFormatting", "<conditionalFormatting sqref=\"C1\"/>").unwrap();
        assert!(cf.contains(r#"</sheetData><conditionalFormatting sqref="C1"/><pageMargins"#));
        assert_eq!(put_tail_element(sheet, "conditionalFormatting", "").unwrap().matches("conditionalFormatting").count(), 0);
        // Validations go after conditional formats; with nothing after, before the end tag.
        assert!(put_tail_element(sheet, "dataValidations", "<dataValidations/>").unwrap().contains(r#"<conditionalFormatting sqref="B1"/><dataValidations/><pageMargins"#));
        let bare = put_tail_element("<x:worksheet><x:sheetData/></x:worksheet>", "dataValidations", "<x:dataValidations/>").unwrap();
        assert_eq!(bare, "<x:worksheet><x:sheetData/><x:dataValidations/></x:worksheet>");
        assert!(put_tail_element(sheet, "nonsense", "").is_err());
    }

    #[test]
    fn attributes_are_set_in_place_or_added() {
        assert_eq!(set_attr(r#"<xf numFmtId="0" fontId="1"/>"#, "numFmtId", "164"), r#"<xf numFmtId="164" fontId="1"/>"#);
        assert_eq!(set_attr(r#"<xf fontId="1"/>"#, "applyNumberFormat", "1"), r#"<xf fontId="1" applyNumberFormat="1"/>"#);
        assert_eq!(
            set_attr(r#"<xf fontId="1"><alignment/></xf>"#, "numFmtId", "4"),
            r#"<xf fontId="1" numFmtId="4"><alignment/></xf>"#
        );
        assert_eq!(set_attr(r#"<cellXfs count="2">"#, "count", "3"), r#"<cellXfs count="3">"#);
    }

    #[test]
    fn recalc_on_open_is_added_or_set() {
        let with = r#"<workbook xmlns="m"><sheets><sheet name="a"/></sheets><calcPr calcId="1"/></workbook>"#;
        assert!(full_calc_on_load(with).unwrap().contains(r#"<calcPr calcId="1" fullCalcOnLoad="1"/>"#));
        let without = r#"<workbook xmlns="m"><sheets><sheet name="a"/></sheets><definedNames><definedName name="x">A1</definedName></definedNames><extLst/></workbook>"#;
        let out = full_calc_on_load(without).unwrap();
        assert!(out.contains(r#"</definedNames><calcPr fullCalcOnLoad="1"/><extLst/>"#), "{out}");
    }
}
