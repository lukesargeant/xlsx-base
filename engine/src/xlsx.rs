//! Reading `.xlsx` files (Office Open XML spreadsheets).
//!
//! An .xlsx file is a zip of XML parts. To find the first sheet we follow the
//! package's relationships, as the standard requires, rather than assuming
//! file names: `_rels/.rels` → workbook → `workbook.xml.rels` → sheet and
//! shared strings. Cells become the same inputs a person would type, so the
//! workbook recalculates them itself.
//!
//! Size limits keep a hostile or enormous file from exhausting memory.

use std::collections::HashMap;

use quick_xml::events::{BytesStart, Event};
use quick_xml::{Reader, XmlVersion};

use crate::parse::Axis;
use crate::style::{xf_styles, Style, Theme};
use crate::numfmt::builtin;
use crate::parse::{parse_ref, shift_formula};
use crate::value::{literal, Value};
use crate::workbook::{normalize_merges, Area, Workbook};
use crate::zip::Zip;

/// Most cells we will import from a sheet.
pub const MAX_CELLS: usize = 2_000_000;
/// Excel's limit on a cell's text, in characters.
pub const MAX_CELL_TEXT: usize = 32_767;
/// All the cell text an import may build, in bytes. Shared strings are
/// stored once in the file but copied into every cell that uses them, so a
/// small file can otherwise ask for gigabytes.
pub const MAX_TEXT_BYTES: usize = 256 << 20;

/// One worksheet's contents.
#[derive(Debug)]
pub struct ImportedSheet {
    pub name: String,
    /// (row, col, input) with zero-based positions, ready for `Workbook::set`.
    pub cells: Vec<(u32, u32, String)>,
    /// The value the file had saved for each formula cell: shown for formulas
    /// xlsx-base can't calculate, and used by export to tell which results changed.
    pub cached: Vec<(u32, u32, Value)>,
    /// (row, col, number format code) for every cell whose format isn't General,
    /// including formatted cells with no content.
    pub formats: Vec<(u32, u32, String)>,
    /// Column widths as the file gives them (Excel's units: characters of the
    /// default font plus padding), as (first col, last col, width), zero-based.
    pub widths: Vec<(u32, u32, f64)>,
    /// The sheet's default column width in the same units, if it sets one.
    pub default_width: Option<f64>,
    /// (row, col, style) for cells whose font, fill, borders or alignment aren't the default.
    pub styles: Vec<(u32, u32, Style)>,
    /// Hidden columns, zero-based.
    pub hidden_cols: Vec<u32>,
    /// (row, height in points) for rows with a height, zero-based.
    pub heights: Vec<(u32, f64)>,
    /// Hidden rows, zero-based.
    pub hidden_rows: Vec<u32>,
    /// The sheet's default row height in points, if it sets one.
    pub default_height: Option<f64>,
    /// Merged areas, as `normalize_merges` leaves them.
    pub merges: Vec<Area>,
    /// The first sheet view's frozen pane as (rows, columns), if it has one.
    pub frozen: Option<(u32, u32)>,
    /// The sheet's AutoFilter: range and columns (see `filter`).
    pub auto_filter: Option<(Area, Vec<crate::filter::FilterColumn>)>,
    /// Data validation rules (see `validation`).
    pub validations: Vec<crate::validation::Rule>,
    /// Conditional formats, highest priority first.
    pub cond: Vec<crate::cf::Rule>,
}

/// A file's worksheets, in tab order. (Chart sheets and other kinds aren't
/// imported; export carries them through untouched.)
#[derive(Debug)]
pub struct Imported {
    pub sheets: Vec<ImportedSheet>,
    /// Defined names, which validation lists may name.
    pub names: Vec<crate::validation::Name>,
    /// Tables, for structured references (`structured`).
    pub tables: Vec<crate::structured::Table>,
    /// Charts and other drawing objects, by sheet id (`chart_xml`).
    pub charts: Vec<(u32, crate::chart::Chart)>,
    /// Pivot tables on the worksheets (their cells are in the sheets already).
    pub pivots: Vec<crate::pivot::Pivot>,
    /// Whether the file counts days from 1904 (`<workbookPr date1904="1">`).
    pub date1904: bool,
}

impl Imported {
    /// A workbook holding these sheets. The n-th worksheet gets sheet id n,
    /// which is how export later matches the workbook's sheets to the file's.
    /// All sheets exist before any cell is set, so formulas naming other
    /// sheets resolve.
    pub fn load(&self) -> Workbook {
        let names: Vec<String> = self.sheets.iter().map(|s| s.name.clone()).collect();
        let mut wb = Workbook::with_sheets(&names);
        // Before any cell, so dates typed into it later read the same way.
        wb.set_date1904(self.date1904);
        for (id, sheet) in self.sheets.iter().enumerate() {
            wb.set(id as u32, &sheet.cells);
            wb.set_formats(id as u32, &sheet.formats);
            wb.set_styles(id as u32, &sheet.styles);
            if let Some(w) = sheet.default_width {
                wb.set_default_col_width(id as u32, w);
            }
            let widths: Vec<(u32, Option<f64>)> =
                sheet.widths.iter().flat_map(|&(a, b, w)| (a..=b).map(move |c| (c, Some(w)))).collect();
            wb.set_col_widths(id as u32, &widths);
            if let Some(h) = sheet.default_height {
                wb.set_default_size(id as u32, Axis::Rows, h);
            }
            let heights: Vec<(u32, Option<f64>)> = sheet.heights.iter().map(|&(r, h)| (r, Some(h))).collect();
            wb.set_sizes(id as u32, Axis::Rows, &heights);
            let hide = |v: &[u32]| v.iter().map(|&i| (i, true)).collect::<Vec<_>>();
            wb.set_hidden(id as u32, Axis::Cols, &hide(&sheet.hidden_cols));
            wb.set_hidden(id as u32, Axis::Rows, &hide(&sheet.hidden_rows));
            wb.set_merges(id as u32, &sheet.merges);
            if let Some((rows, cols)) = sheet.frozen {
                wb.set_frozen(id as u32, rows, cols);
            }
            wb.set_validations(id as u32, sheet.validations.clone());
            wb.set_cond_formats(id as u32, sheet.cond.clone());
        }
        // Filters after the cells: the rows a filter hides are its hidden data rows.
        for (id, sheet) in self.sheets.iter().enumerate() {
            if let Some((area, columns)) = &sheet.auto_filter {
                let rows = if columns.is_empty() { Vec::new() } else { sheet.hidden_rows.iter().copied().filter(|r| *r > area.0 && *r <= area.2).collect() };
                let _ = wb.set_auto_filter(id as u32, Some(crate::filter::AutoFilter { area: *area, columns: columns.clone(), rows }));
            }
        }
        let _ = wb.set_defined_names(self.names.clone());
        let _ = wb.set_tables(self.tables.clone());
        // Formulas xlsx-base can't calculate show what the file saved for them.
        let saved = self.sheets.iter().enumerate().flat_map(|(id, s)| s.cached.iter().map(move |(r, c, v)| ((id as u32, *r, *c), v)));
        wb.restore_saved(saved, Vec::new());
        for (id, chart) in &self.charts {
            // Ids are made unique on import, so this can't clash.
            let _ = wb.charts_mut().add(*id, chart.clone());
        }
        wb.restore_pivots(self.pivots.clone());
        wb
    }
}

/// A sheet entry in the workbook, in tab order.
pub(crate) struct PkgSheet {
    pub name: String,
    pub rel_id: String,
    /// The part, for worksheets; None for chart sheets and other kinds.
    pub path: Option<String>,
}

/// Where the parts of a spreadsheet package are, found by following its relationships.
pub(crate) struct Package {
    pub workbook: String,
    pub sheets: Vec<PkgSheet>,
    pub shared_strings: Option<String>,
    pub styles: Option<String>,
    pub calc_chain: Option<String>,
    pub theme: Option<String>,
}

impl Package {
    /// The worksheets, in order: the n-th is sheet id n once loaded.
    pub fn worksheets(&self) -> impl Iterator<Item = &PkgSheet> {
        self.sheets.iter().filter(|s| s.path.is_some())
    }
}

pub(crate) fn locate(zip: &Zip) -> Result<Package, String> {
    let root_rels = rels(&zip.read("_rels/.rels")?)?;
    let workbook = root_rels
        .iter()
        .find(|r| r.kind.ends_with("/officeDocument"))
        .map(|r| resolve("", &r.target))
        .ok_or("not a spreadsheet: no workbook in the package")?;
    let base = workbook.rsplit_once('/').map(|(d, _)| d).unwrap_or("").to_string();
    let workbook_rels = rels_path(&workbook);
    let wb_rels = rels(&zip.read(&workbook_rels)?)?;
    let sheets: Vec<PkgSheet> = sheet_list(&zip.read(&workbook)?)?
        .into_iter()
        .map(|(name, rel_id)| {
            let rel = wb_rels.iter().find(|r| r.id == rel_id);
            let path = rel.filter(|r| r.kind.ends_with("/worksheet")).map(|r| resolve(&base, &r.target));
            PkgSheet { name, rel_id, path }
        })
        .collect();
    if !sheets.iter().any(|s| s.path.is_some()) {
        return Err("the workbook has no worksheets".into());
    }
    let part = |kind: &str| wb_rels.iter().find(|r| r.kind.ends_with(kind)).map(|r| resolve(&base, &r.target));
    Ok(Package {
        shared_strings: part("/sharedStrings"),
        styles: part("/styles"),
        calc_chain: part("/calcChain"),
        theme: part("/theme"),
        workbook,
        sheets,
    })
}

/// The workbook's default font, as the file's Normal style gives it (the
/// first `<font>` in styles.xml): its name and size in points. Plain cells
/// are drawn in it, as Excel draws them.
pub fn default_font(bytes: &[u8]) -> Option<(String, f64)> {
    let zip = Zip::open(bytes).ok()?;
    let pkg = locate(&zip).ok()?;
    let xml = zip.read(pkg.styles.as_ref()?).ok()?;
    let mut r = Reader::from_reader(xml.as_slice());
    let (mut in_fonts, mut name, mut size) = (false, None, None);
    loop {
        match r.read_event().ok()? {
            Event::Start(e) if e.local_name().as_ref() == "fonts" => in_fonts = true,
            Event::Start(e) | Event::Empty(e) if in_fonts => match e.local_name().as_ref() {
                "name" => name = attr(&e, "val"),
                "sz" => size = attr(&e, "val").and_then(|v| v.parse().ok()),
                _ => {}
            },
            Event::End(e) if in_fonts && e.local_name().as_ref() == "font" => break,
            Event::Eof => break,
            _ => {}
        }
    }
    Some((name?, size.unwrap_or(11.0)))
}

/// The tables in a file (for a reloaded or shared workbook whose file is set afterwards).
pub fn tables_of(bytes: &[u8]) -> Vec<crate::structured::Table> {
    let Ok(zip) = Zip::open(bytes) else { return Vec::new() };
    let Ok(pkg) = locate(&zip) else { return Vec::new() };
    pkg.worksheets().enumerate().flat_map(|(i, ws)| crate::structured::read_tables(&zip, ws.path.as_deref().unwrap_or(""), i as u32)).collect()
}

/// Whether a file counts days from 1904; false for anything that doesn't read.
pub fn date1904_of(bytes: &[u8]) -> bool {
    let Ok(zip) = Zip::open(bytes) else { return false };
    let Ok(pkg) = locate(&zip) else { return false };
    zip.read(&pkg.workbook).is_ok_and(|xml| uses_1904(&xml))
}

/// `<workbookPr date1904="1"/>` (or "true") in workbook.xml.
fn uses_1904(workbook: &[u8]) -> bool {
    let mut r = Reader::from_reader(workbook);
    loop {
        match r.read_event() {
            Ok(Event::Start(e) | Event::Empty(e)) if e.local_name().as_ref() == "workbookPr" => {
                return attr(&e, "date1904").is_some_and(|v| v == "1" || v == "true");
            }
            Ok(Event::Start(e)) if e.local_name().as_ref() == "sheets" => return false,
            Ok(Event::Eof) | Err(_) => return false,
            _ => {}
        }
    }
}

pub fn import(bytes: &[u8]) -> Result<Imported, String> {
    let zip = Zip::open(bytes)?;
    let pkg = locate(&zip)?;
    let strings = match &pkg.shared_strings {
        Some(p) => shared_strings(&zip.read(p)?)?,
        None => Vec::new(),
    };
    let theme = match &pkg.theme {
        Some(p) => Theme::parse(&zip.read(p)?)?,
        None => Theme::default(),
    };
    let (styles, looks, dxfs) = match &pkg.styles {
        Some(p) => {
            let xml = zip.read(p)?;
            (number_formats(&xml)?, xf_styles(&xml, &theme)?, crate::cf::read_dxfs(&xml, &theme)?)
        }
        None => (Vec::new(), Vec::new(), Vec::new()),
    };
    let mut sheets = Vec::new();
    let mut charts = Vec::new();
    let mut tables = Vec::new();
    let mut total = 0;
    let mut text_budget = MAX_TEXT_BYTES;
    for ws in pkg.worksheets() {
        let path = ws.path.as_deref().expect("worksheet");
        let xml = zip.read(path)?;
        let id = sheets.len() as u32;
        tables.extend(crate::structured::read_tables(&zip, path, id));
        charts.extend(crate::chart_xml::sheet_objects(&zip, id, path, &xml).into_iter().map(|c| (id, c)));
        let mut merges = Vec::new();
        let (cells, cached, formats, rows, xf_of) = sheet_cells(&xml, &strings, &styles, &mut merges, &mut text_budget)?;
        let styles_here = xf_of
            .into_iter()
            .filter_map(|(r, c, xf)| looks.get(xf).filter(|s| !s.is_default()).map(|s| (r, c, s.clone())))
            .collect();
        let cols = sheet_columns(&xml)?;
        let heights = rows.iter().filter_map(|&(r, h, _)| h.map(|h| (r, h))).collect();
        let hidden_rows = rows.iter().filter(|r| r.2).map(|r| r.0).collect();
        total += cells.len();
        if total > MAX_CELLS {
            return Err(format!("this workbook has more than {MAX_CELLS} cells"));
        }
        sheets.push(ImportedSheet {
            name: ws.name.clone(),
            cells,
            cached,
            formats,
            widths: cols.widths,
            default_width: cols.default_width,
            styles: styles_here,
            hidden_cols: cols.hidden,
            heights,
            hidden_rows,
            default_height: cols.default_height,
            merges: normalize_merges(&merges),
            frozen: cols.frozen,
            auto_filter: std::str::from_utf8(&xml).ok().and_then(crate::filter::read),
            validations: crate::validation::read_sheet(&xml)?,
            cond: crate::cf::read_sheet(&xml, &dxfs, &theme)?,
        });
    }
    // A sheet-scoped name's `localSheetId` counts every sheet, chart sheets too.
    let mut n = 0u32;
    let worksheet_ids: Vec<Option<u32>> = pkg.sheets.iter().map(|s| s.path.as_ref().map(|_| { n += 1; n - 1 })).collect();
    let workbook = zip.read(&pkg.workbook)?;
    let names = crate::validation::read_names(&workbook, &|i| worksheet_ids.get(i).copied().flatten())?;
    let pivots = crate::pivot::xlsx::read_pivots(&zip, &pkg).into_iter().map(|f| f.pivot).collect();
    Ok(Imported { sheets, names, tables, charts, pivots, date1904: uses_1904(&workbook) })
}

// ---- Package relationships ---------------------------------------------

pub(crate) struct Rel {
    pub(crate) id: String,
    pub(crate) kind: String,
    pub(crate) target: String,
}

pub(crate) fn rels_path(part: &str) -> String {
    match part.rsplit_once('/') {
        Some((dir, file)) => format!("{dir}/_rels/{file}.rels"),
        None => format!("_rels/{part}.rels"),
    }
}

/// Resolve a relationship target against the directory of the part that owns it.
pub(crate) fn resolve(base: &str, target: &str) -> String {
    let joined = match target.strip_prefix('/') {
        Some(abs) => abs.to_string(),
        None if base.is_empty() => target.to_string(),
        None => format!("{base}/{target}"),
    };
    let mut out: Vec<&str> = Vec::new();
    for seg in joined.split('/') {
        match seg {
            "" | "." => {}
            ".." => {
                out.pop();
            }
            s => out.push(s),
        }
    }
    out.join("/")
}

pub(crate) fn attr(e: &BytesStart, name: &str) -> Option<String> {
    e.attributes()
        .flatten()
        .find(|a| a.key.local_name().as_ref() == name)
        .and_then(|a| a.normalized_value(XmlVersion::Implicit1_0).ok().map(|v| v.into_owned()))
}

pub(crate) fn rels(xml: &[u8]) -> Result<Vec<Rel>, String> {
    let mut r = Reader::from_reader(xml);
    let mut out = Vec::new();
    loop {
        match r.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "Relationship" => {
                if attr(&e, "TargetMode").as_deref() == Some("External") {
                    continue;
                }
                out.push(Rel {
                    id: attr(&e, "Id").unwrap_or_default(),
                    kind: attr(&e, "Type").unwrap_or_default(),
                    target: attr(&e, "Target").unwrap_or_default(),
                });
            }
            Event::Eof => return Ok(out),
            _ => {}
        }
    }
}

/// (name, relationship id) for each sheet, in order.
fn sheet_list(xml: &[u8]) -> Result<Vec<(String, String)>, String> {
    let mut r = Reader::from_reader(xml);
    let mut out = Vec::new();
    loop {
        match r.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) | Event::Empty(e) if e.local_name().as_ref() == "sheet" => {
                // `r:id` has a namespace prefix; its local name is plain `id`.
                let id = e
                    .attributes()
                    .flatten()
                    .find(|a| a.key.prefix().is_some() && a.key.local_name().as_ref() == "id")
                    .and_then(|a| a.normalized_value(XmlVersion::Implicit1_0).ok().map(|v| v.into_owned()))
                    .unwrap_or_default();
                out.push((attr(&e, "name").unwrap_or_default(), id));
            }
            Event::Eof => return Ok(out),
            _ => {}
        }
    }
}

/// Text content, with entity and character references resolved.
pub(crate) fn push_text(out: &mut String, ev: &Event) {
    match ev {
        Event::Text(t) => out.push_str(&t.xml_content(XmlVersion::Implicit1_0)),
        Event::CData(t) => out.push_str(AsRef::<str>::as_ref(t)),
        Event::GeneralRef(r) => {
            if let Ok(Some(ch)) = r.resolve_char_ref() {
                out.push(ch);
            } else {
                out.push_str(match r.as_ref() {
                    "amp" => "&",
                    "lt" => "<",
                    "gt" => ">",
                    "quot" => "\"",
                    "apos" => "'",
                    _ => "",
                });
            }
        }
        _ => {}
    }
}

/// Shared strings: plain `<t>`, or rich text runs `<r><t>` joined. Phonetic
/// guides (`<rPh>`) are display hints, not part of the text.
fn shared_strings(xml: &[u8]) -> Result<Vec<String>, String> {
    let mut r = Reader::from_reader(xml);
    let mut out = Vec::new();
    let mut cur = String::new();
    let (mut in_t, mut in_phonetic) = (false, false);
    loop {
        let ev = r.read_event().map_err(|e| e.to_string())?;
        match &ev {
            Event::Start(e) => match e.local_name().as_ref() {
                "si" => cur.clear(),
                "t" => in_t = true,
                "rPh" => in_phonetic = true,
                _ => {}
            },
            Event::End(e) => match e.local_name().as_ref() {
                "si" => {
                    if cur.chars().count() > MAX_CELL_TEXT {
                        return Err(format!("a shared string is longer than the {MAX_CELL_TEXT} characters a cell can hold"));
                    }
                    out.push(std::mem::take(&mut cur));
                }
                "t" => in_t = false,
                "rPh" => in_phonetic = false,
                _ => {}
            },
            Event::Empty(e) if e.local_name().as_ref() == "si" => out.push(String::new()),
            Event::Eof => return Ok(out),
            ev if in_t && !in_phonetic => push_text(&mut cur, ev),
            _ => {}
        }
    }
}

/// For each cell style (`cellXfs` entry, which cells' `s` attribute indexes),
/// its number format code, or `None` for General. Custom codes come from
/// `numFmts`; ids below 164 are Excel's built-ins.
fn number_formats(xml: &[u8]) -> Result<Vec<Option<String>>, String> {
    let mut r = Reader::from_reader(xml);
    let mut custom: HashMap<u32, String> = HashMap::new();
    let mut xf_ids: Vec<u32> = Vec::new();
    let mut in_cell_xfs = false;
    loop {
        match r.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                "numFmt" => {
                    if let (Some(id), Some(code)) = (attr(&e, "numFmtId").and_then(|v| v.parse().ok()), attr(&e, "formatCode")) {
                        custom.insert(id, code);
                    }
                }
                "cellXfs" => in_cell_xfs = true,
                "xf" if in_cell_xfs => xf_ids.push(attr(&e, "numFmtId").and_then(|v| v.parse().ok()).unwrap_or(0)),
                _ => {}
            },
            Event::End(e) if e.local_name().as_ref() == "cellXfs" => in_cell_xfs = false,
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(xf_ids
        .into_iter()
        .map(|id| {
            let code = custom.get(&id).map(String::as_str).or_else(|| builtin(id)).unwrap_or("General");
            (!code.eq_ignore_ascii_case("general")).then(|| code.to_string())
        })
        .collect())
}

// ---- Sheet cells -------------------------------------------------------

#[derive(Default)]
struct CellXml {
    row: u32,
    col: u32,
    kind: String,
    value: String,
    formula: String,
    formula_kind: String,
    shared_index: Option<String>,
    inline: String,
    style: Option<usize>,
}

#[derive(Clone, Copy, PartialEq)]
enum In {
    Nothing,
    V,
    F,
    InlineT,
}

/// What the part of a sheet before its cells says about columns and default sizes.
#[derive(Default)]
pub(crate) struct Columns {
    /// (first col, last col, width) runs, zero-based.
    pub widths: Vec<(u32, u32, f64)>,
    pub hidden: Vec<u32>,
    pub default_width: Option<f64>,
    /// In points.
    pub default_height: Option<f64>,
    /// The first sheet view's frozen pane: (rows, columns).
    pub frozen: Option<(u32, u32)>,
}

/// The (rows, columns) a `<pane>` freezes, if it's a frozen pane. Split panes
/// (`state="split"`, Excel's draggable splitter) measure in twips, not lines,
/// and aren't frozen.
pub(crate) fn frozen_pane(e: &BytesStart) -> Option<(u32, u32)> {
    if !matches!(attr(e, "state").as_deref(), Some("frozen" | "frozenSplit")) {
        return None;
    }
    let n = |a: &str| {
        attr(e, a).and_then(|v| v.parse::<f64>().ok()).filter(|v| v.is_finite() && *v >= 0.0).map_or(0, |v| v.round() as u32)
    };
    let (rows, cols) = (n("ySplit").min(crate::parse::MAX_ROWS - 1), n("xSplit").min(crate::parse::MAX_COLS - 1));
    (rows > 0 || cols > 0).then_some((rows, cols))
}

/// A `ref` such as `A1:B2` (or a lone `A1`) as an area.
pub(crate) fn parse_area(s: &str) -> Option<Area> {
    let (a, b) = s.trim().split_once(':').unwrap_or((s.trim(), s.trim()));
    let (a, b) = (parse_ref(a)?, parse_ref(b)?);
    Some((a.row, a.col, b.row, b.col))
}

/// Is an XML boolean attribute true?
fn yes(v: Option<String>) -> bool {
    matches!(v.as_deref(), Some("1" | "true"))
}

/// Column widths, hidden columns and default sizes, from the part of a sheet before its cells.
pub(crate) fn sheet_columns(xml: &[u8]) -> Result<Columns, String> {
    let mut r = Reader::from_reader(xml);
    let mut out = Columns::default();
    let mut views = 0;
    loop {
        match r.read_event().map_err(|e| e.to_string())? {
            Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                "sheetView" => views += 1,
                // Only the first view is the one Excel opens with.
                "pane" if views == 1 => out.frozen = frozen_pane(&e),
                "sheetFormatPr" => {
                    out.default_height = attr(&e, "defaultRowHeight").and_then(|v| v.parse::<f64>().ok());
                    out.default_width = attr(&e, "defaultColWidth").and_then(|v| v.parse::<f64>().ok()).or_else(|| {
                        // Excel's rule: the base width in characters, plus padding, rounded up to 8 pixels.
                        let base = attr(&e, "baseColWidth")?.parse::<f64>().ok()?;
                        Some(width_for_px(((base * 7.0 + 5.0) / 8.0).ceil() * 8.0))
                    });
                }
                "col" => {
                    let n = |a: &str| attr(&e, a).and_then(|v| v.parse::<u32>().ok());
                    let w = attr(&e, "width").and_then(|v| v.parse::<f64>().ok());
                    if let (Some(min), Some(max)) = (n("min"), n("max")) {
                        if min >= 1 && max >= min {
                            let last = (max - 1).min(crate::parse::MAX_COLS - 1);
                            if let Some(w) = w {
                                out.widths.push((min - 1, last, w));
                            }
                            if yes(attr(&e, "hidden")) {
                                out.hidden.extend(min - 1..=last);
                            }
                        }
                    }
                }
                "sheetData" => break,
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(out)
}

/// Pixels for a column width in Excel's units, for Calibri 11 (a 7-pixel digit), as Excel computes it.
pub fn px_for_width(w: f64) -> f64 {
    ((256.0 * w + 18.0) / 256.0 * 7.0).floor()
}

/// The column width, in Excel's units, that shows as `px` pixels.
pub fn width_for_px(px: f64) -> f64 {
    (px * 256.0 / 7.0).floor() / 256.0
}

/// Cells, saved formula results, formats, (row, height, hidden) for rows with
/// either, and each styled cell's style index.
type SheetCells = (
    Vec<(u32, u32, String)>,
    Vec<(u32, u32, Value)>,
    Vec<(u32, u32, String)>,
    Vec<(u32, Option<f64>, bool)>,
    Vec<(u32, u32, usize)>,
);

fn sheet_cells(xml: &[u8], strings: &[String], styles: &[Option<String>], merges: &mut Vec<Area>, text_budget: &mut usize) -> Result<SheetCells, String> {
    let mut r = Reader::from_reader(xml);
    let mut cells = Vec::new();
    let mut cached = Vec::new();
    let mut formats = Vec::new();
    let mut rows = Vec::new();
    let mut xf_of = Vec::new();
    // Shared formulas: index → (row, col, formula) of the cell that defines it.
    let mut shared: HashMap<String, (u32, u32, String)> = HashMap::new();
    let mut row: u32 = 0; // zero-based
    let mut next_col: u32 = 0;
    let mut first_row = true;
    let mut cell: Option<CellXml> = None;
    let mut inside = In::Nothing;
    let mut in_phonetic = false;

    loop {
        let ev = r.read_event().map_err(|e| e.to_string())?;
        match &ev {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(ev, Event::Empty(_));
                match e.local_name().as_ref() {
                    "row" => {
                        row = match attr(e, "r").and_then(|v| v.parse::<u32>().ok()) {
                            Some(n) if n >= 1 => n - 1,
                            _ if first_row => 0,
                            _ => row + 1,
                        };
                        first_row = false;
                        let ht = attr(e, "ht").and_then(|v| v.parse::<f64>().ok()).filter(|h| h.is_finite() && *h >= 0.0);
                        let hidden = yes(attr(e, "hidden"));
                        if ht.is_some() || hidden {
                            rows.push((row, ht, hidden));
                        }
                        next_col = 0;
                    }
                    "c" => {
                        let (crow, ccol) = match attr(e, "r").as_deref().and_then(parse_ref) {
                            Some(p) => (p.row, p.col),
                            None => (row, next_col),
                        };
                        next_col = ccol + 1;
                        let c = CellXml {
                            row: crow,
                            col: ccol,
                            kind: attr(e, "t").unwrap_or_default(),
                            style: attr(e, "s").and_then(|v| v.parse().ok()),
                            ..Default::default()
                        };
                        if let Some(code) = c.style.and_then(|i| styles.get(i)).and_then(|f| f.clone()) {
                            formats.push((crow, ccol, code));
                        }
                        if let Some(i) = c.style.filter(|i| *i > 0) {
                            xf_of.push((crow, ccol, i));
                        }
                        if empty {
                            let mark = (cells.len(), cached.len());
                            finish(c, strings, &mut shared, &mut cells, &mut cached);
                            spend(text_budget, &cells[mark.0..], &cached[mark.1..])?;
                        } else {
                            cell = Some(c);
                        }
                    }
                    "v" if !empty => inside = In::V,
                    "f" => {
                        if let Some(c) = cell.as_mut() {
                            c.formula_kind = attr(e, "t").unwrap_or_default();
                            c.shared_index = attr(e, "si");
                        }
                        if !empty {
                            inside = In::F;
                        }
                    }
                    "t" if !empty && cell.is_some() => inside = In::InlineT,
                    "mergeCell" => {
                        if let Some(a) = attr(e, "ref").as_deref().and_then(parse_area) {
                            merges.push(a);
                            if merges.len() > MAX_CELLS {
                                return Err(format!("this sheet has more than {MAX_CELLS} merged areas"));
                            }
                        }
                    }
                    "rPh" if !empty => in_phonetic = true,
                    _ => {}
                }
            }
            Event::End(e) => match e.local_name().as_ref() {
                "v" | "f" | "t" => inside = In::Nothing,
                "rPh" => in_phonetic = false,
                "c" => {
                    if let Some(c) = cell.take() {
                        let mark = (cells.len(), cached.len());
                        finish(c, strings, &mut shared, &mut cells, &mut cached);
                        spend(text_budget, &cells[mark.0..], &cached[mark.1..])?;
                    }
                    if cells.len() > MAX_CELLS || formats.len() > MAX_CELLS {
                        return Err(format!("this sheet has more than {MAX_CELLS} cells"));
                    }
                }
                _ => {}
            },
            Event::Eof => return Ok((cells, cached, formats, rows, xf_of)),
            ev => {
                if let Some(c) = cell.as_mut() {
                    match inside {
                        In::V => push_text(&mut c.value, ev),
                        In::F => push_text(&mut c.formula, ev),
                        In::InlineT if !in_phonetic => push_text(&mut c.inline, ev),
                        _ => {}
                    }
                }
            }
        }
    }
}

/// Charge what `finish` just added against the import's text budget.
fn spend(budget: &mut usize, cells: &[(u32, u32, String)], cached: &[(u32, u32, Value)]) -> Result<(), String> {
    let text = |v: &Value| if let Value::Text(t) = v { t.len() } else { 0 };
    let n = cells.iter().map(|c| c.2.len()).sum::<usize>() + cached.iter().map(|c| text(&c.2)).sum::<usize>();
    *budget = budget.checked_sub(n).ok_or_else(|| format!("this workbook has more than {} MB of text", MAX_TEXT_BYTES >> 20))?;
    Ok(())
}

/// Turn one parsed `<c>` into a typed input, plus its cached value if it's a formula.
fn finish(
    c: CellXml,
    strings: &[String],
    shared: &mut HashMap<String, (u32, u32, String)>,
    cells: &mut Vec<(u32, u32, String)>,
    cached: &mut Vec<(u32, u32, Value)>,
) {
    let saved = match c.kind.as_str() {
        "s" => c.value.trim().parse::<usize>().ok().and_then(|i| strings.get(i)).map(|s| Value::Text(s.clone())),
        "inlineStr" => Some(Value::Text(c.inline.clone())),
        "str" => Some(Value::Text(c.value.clone())),
        "b" => Some(Value::Bool(c.value.trim() == "1")),
        "e" => Some(literal(c.value.trim())),
        _ if c.value.trim().is_empty() => None,
        _ => c.value.trim().parse::<f64>().ok().map(Value::Number),
    };

    let formula = match (c.formula_kind.as_str(), c.formula.trim().is_empty()) {
        // A data table's cells are results, not formulas we can recalculate.
        ("dataTable", _) => None,
        ("shared", false) => {
            let f = clean_formula(&c.formula);
            if let Some(si) = &c.shared_index {
                shared.insert(si.clone(), (c.row, c.col, f.clone()));
            }
            Some(f)
        }
        ("shared", true) => c.shared_index.as_ref().and_then(|si| shared.get(si)).map(|(r0, c0, f)| {
            shift_formula(f, c.row as i64 - *r0 as i64, c.col as i64 - *c0 as i64)
        }),
        (_, false) => Some(clean_formula(&c.formula)),
        (_, true) => None,
    };

    if let Some(f) = formula {
        cells.push((c.row, c.col, f));
        if let Some(v) = saved {
            cached.push((c.row, c.col, v));
        }
        return;
    }
    let input = match saved {
        Some(Value::Text(s)) => as_typed_text(s),
        Some(Value::Number(n)) => format!("{n}"),
        Some(Value::Bool(b)) => (if b { "TRUE" } else { "FALSE" }).to_string(),
        Some(Value::Error(e)) => e.as_str().to_string(),
        _ => return,
    };
    if !input.is_empty() {
        cells.push((c.row, c.col, input));
    }
}

/// Files store formulas without `=`, and newer functions with prefixes such as
/// `_xlfn.` that Excel hides when showing them.
pub(crate) fn clean_formula(f: &str) -> String {
    let mut s = f.trim().to_string();
    for prefix in ["_xlfn._xlws.", "_xlfn.", "_xlws.", "_xlpm."] {
        s = s.replace(prefix, "");
    }
    format!("={s}")
}

/// Text that would be read as something else if typed (a number, TRUE, a
/// formula) gets Excel's leading apostrophe, so it stays text.
fn as_typed_text(s: String) -> String {
    if s.is_empty() {
        return s;
    }
    let reads_as_text = matches!(literal(&s), Value::Text(ref t) if *t == s) && !s.starts_with('=');
    if reads_as_text {
        s
    } else {
        format!("'{s}")
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn relationship_targets_resolve_like_paths() {
        assert_eq!(resolve("xl", "worksheets/sheet1.xml"), "xl/worksheets/sheet1.xml");
        assert_eq!(resolve("xl", "/xl/worksheets/sheet1.xml"), "xl/worksheets/sheet1.xml");
        assert_eq!(resolve("xl/worksheets", "../sharedStrings.xml"), "xl/sharedStrings.xml");
        assert_eq!(resolve("", "xl/workbook.xml"), "xl/workbook.xml");
        assert_eq!(rels_path("xl/workbook.xml"), "xl/_rels/workbook.xml.rels");
    }

    #[test]
    fn text_that_would_change_type_keeps_an_apostrophe() {
        assert_eq!(as_typed_text("007".into()), "'007");
        assert_eq!(as_typed_text("TRUE".into()), "'TRUE");
        assert_eq!(as_typed_text("=not a formula".into()), "'=not a formula");
        assert_eq!(as_typed_text("'quoted".into()), "''quoted");
        assert_eq!(as_typed_text("plain".into()), "plain");
    }

    #[test]
    fn formula_prefixes_are_removed() {
        assert_eq!(clean_formula("_xlfn.XLOOKUP(A1,B:B,C:C)"), "=XLOOKUP(A1,B:B,C:C)");
        assert_eq!(clean_formula("_xlfn._xlws.SORT(A1:A3)"), "=SORT(A1:A3)");
    }
}
