//! AutoFilter: a sheet's filter over a range with headings, as Excel's
//! Data ▸ Filter. Each column may show only some of its values; the rows a
//! filter hides are hidden rows (as Excel saves them, `hidden="1"`), marked
//! as filtered so SUBTOTAL can tell them from rows hidden by hand.
//!
//! Like Excel, a filter doesn't re-run when cells change: the rows it hides
//! are part of its state, decided when it's applied (here or in the file).
//! Column filters xlsx-base doesn't model (custom conditions, top 10, colours,
//! date groups) are kept as the file wrote them and still hide their rows.

use quick_xml::events::Event;
use quick_xml::Reader;

use crate::chart::js;
use crate::ops::Json;
use crate::parse::{col_name, Axis, StructEdit};
use crate::workbook::{Area, Workbook};
use crate::xlsx::{attr, parse_area};

#[derive(Clone, Debug, PartialEq)]
pub struct AutoFilter {
    /// The range, headings in its first row.
    pub area: Area,
    pub columns: Vec<FilterColumn>,
    /// Rows the filter hides, ascending.
    pub rows: Vec<u32>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct FilterColumn {
    /// Column offset from the range's first column (Excel's `colId`).
    pub col: u32,
    /// The values (as shown) a value-list filter keeps; None for a kind xlsx-base doesn't model.
    pub values: Option<Vec<String>>,
    /// Whether a value list keeps blank cells.
    pub blanks: bool,
    /// The `<filterColumn>` as the file wrote it, for kinds xlsx-base doesn't model.
    pub xml: Option<String>,
}

// ---- The workbook's filters -----------------------------------------------------

impl Workbook {
    /// Replace a sheet's filter (None removes it): the rows the old one hid are
    /// shown again and the new one's hidden. Returns cells whose values changed
    /// (SUBTOTAL leaves filtered rows out).
    pub fn set_auto_filter(&mut self, sheet: u32, f: Option<AutoFilter>) -> Vec<(crate::workbook::Key, crate::value::Value)> {
        if let Some(old) = self.filters.remove(&sheet) {
            let show: Vec<(u32, bool)> = old.rows.iter().map(|r| (*r, false)).collect();
            self.set_hidden(sheet, Axis::Rows, &show);
        }
        if let Some(mut f) = f {
            f.rows.sort_unstable();
            f.rows.dedup();
            let hide: Vec<(u32, bool)> = f.rows.iter().map(|r| (*r, true)).collect();
            self.set_hidden(sheet, Axis::Rows, &hide);
            self.filters.insert(sheet, f);
        }
        self.refresh_volatile()
    }

    pub fn auto_filter(&self, sheet: u32) -> Option<&AutoFilter> {
        self.filters.get(&sheet)
    }

    /// Which rows a filter with these columns hides: a data row (below the
    /// headings) goes when any value-list column doesn't keep its cell's shown
    /// value. Rows hidden by a kind xlsx-base doesn't model stay hidden.
    pub fn rows_filtered(&self, sheet: u32, area: Area, columns: &[FilterColumn]) -> Vec<u32> {
        let (r0, c0, r1, _) = area;
        let kept_by_file: Vec<u32> = match self.filters.get(&sheet) {
            Some(f) if columns.iter().any(|c| c.xml.is_some()) => f.rows.clone(),
            _ => Vec::new(),
        };
        let lists: Vec<(u32, std::collections::HashSet<String>, bool)> = columns
            .iter()
            .filter_map(|c| c.values.as_ref().map(|v| (c0 + c.col, v.iter().map(|s| s.to_lowercase()).collect(), c.blanks)))
            .collect();
        (r0 + 1..=r1)
            .filter(|&r| {
                kept_by_file.contains(&r)
                    || lists.iter().any(|(col, keep, blanks)| {
                        let shown = self.display(sheet, r, *col).text;
                        if shown.is_empty() {
                            !blanks
                        } else {
                            !keep.contains(&shown.to_lowercase())
                        }
                    })
            })
            .collect()
    }

    /// A column's distinct shown values in the filter's data rows, in Excel's
    /// sort order, and whether it has blanks: what the dropdown lists.
    pub fn filter_values(&self, sheet: u32, col: u32) -> Option<(Vec<String>, bool)> {
        let f = self.filters.get(&sheet)?;
        let (r0, _, r1, _) = f.area;
        if r1 <= r0 {
            return Some((Vec::new(), false));
        }
        let mut out: Vec<String> = Vec::new();
        let mut seen = std::collections::HashSet::new();
        let mut blanks = false;
        for r in self.sort_order(sheet, r0 + 1, r1, col, false) {
            let t = self.display(sheet, r, col).text;
            if t.is_empty() {
                blanks = true;
            } else if seen.insert(t.to_lowercase()) {
                out.push(t);
            }
        }
        Some((out, blanks))
    }
}

/// A filter after an insert or delete on its sheet: its range and rows move
/// (None once its range is gone), and columns deleted take their filters.
pub fn moved_filter(f: &AutoFilter, e: &StructEdit) -> Option<AutoFilter> {
    let (r0, c0, r1, c1) = f.area;
    let area = e.map_area(r0, c0, r1, c1)?;
    let rows = match e.axis {
        Axis::Rows => f.rows.iter().filter_map(|r| e.map_index(*r)).collect(),
        Axis::Cols => f.rows.clone(),
    };
    let columns = match e.axis {
        Axis::Rows => f.columns.clone(),
        Axis::Cols => f
            .columns
            .iter()
            .filter_map(|c| e.map_index(c0 + c.col).map(|n| FilterColumn { col: n - area.1, ..c.clone() }))
            .collect(),
    };
    Some(AutoFilter { area, columns, rows })
}

// ---- JSON (operations, snapshots, the grid) ----------------------------------------

impl AutoFilter {
    pub fn to_json(&self) -> String {
        let (r0, c0, r1, c1) = self.area;
        let cols: Vec<String> = self
            .columns
            .iter()
            .map(|c| {
                let mut o = format!("{{\"col\":{}", c.col);
                if let Some(v) = &c.values {
                    o += &format!(",\"values\":[{}]", v.iter().map(|s| js(s)).collect::<Vec<_>>().join(","));
                }
                if c.blanks {
                    o += ",\"blanks\":true";
                }
                if let Some(x) = &c.xml {
                    o += &format!(",\"xml\":{}", js(x));
                }
                o + "}"
            })
            .collect();
        let rows: Vec<String> = self.rows.iter().map(|r| r.to_string()).collect();
        format!("{{\"area\":[{r0},{c0},{r1},{c1}],\"columns\":[{}],\"rows\":[{}]}}", cols.join(","), rows.join(","))
    }

    pub fn from_json(j: &Json) -> Result<AutoFilter, String> {
        let num = |v: &Json| match v {
            Json::Num(n) if *n >= 0.0 && n.fract() == 0.0 && *n <= u32::MAX as f64 => Ok(*n as u32),
            _ => Err("Expected a whole number".to_string()),
        };
        let arr = |v: Option<&Json>| match v {
            Some(Json::Arr(a)) => Ok(a.clone()),
            None => Ok(Vec::new()),
            _ => Err("Expected an array".to_string()),
        };
        let a = arr(j.get("area"))?;
        if a.len() != 4 {
            return Err("A filter's area is [r0, c0, r1, c1]".into());
        }
        let area = (num(&a[0])?, num(&a[1])?, num(&a[2])?, num(&a[3])?);
        let mut columns = Vec::new();
        for c in arr(j.get("columns"))? {
            let values = match c.get("values") {
                Some(Json::Arr(v)) => Some(v.iter().map(|x| if let Json::Str(s) = x { Ok(s.clone()) } else { Err("Filter values are text".to_string()) }).collect::<Result<_, _>>()?),
                _ => None,
            };
            let xml = match c.get("xml") {
                Some(Json::Str(s)) => Some(s.clone()),
                _ => None,
            };
            columns.push(FilterColumn { col: num(c.get("col").ok_or("A filter column needs col")?)?, values, blanks: matches!(c.get("blanks"), Some(Json::Bool(true))), xml });
        }
        let rows = arr(j.get("rows"))?.iter().map(num).collect::<Result<_, _>>()?;
        Ok(AutoFilter { area, columns, rows })
    }
}

// ---- The file: <autoFilter> in a sheet ---------------------------------------------

fn esc(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;")
}

/// A sheet's `<autoFilter>`: its range and columns. The rows it hides come
/// from the sheet's hidden rows (see `xlsx::import`).
pub(crate) fn read(xml: &str) -> Option<(Area, Vec<FilterColumn>)> {
    let start = find_element(xml, "autoFilter")?;
    let open_end = start + xml[start..].find('>')? + 1;
    let tag = &xml[start..open_end];
    let mut r = Reader::from_reader(tag.as_bytes());
    let area = match r.read_event().ok()? {
        Event::Start(e) | Event::Empty(e) => attr(&e, "ref").and_then(|v| parse_area(&v))?,
        _ => return None,
    };
    if tag.ends_with("/>") {
        return Some((area, Vec::new()));
    }
    let end = start + xml[start..].find("</autoFilter>")? + "</autoFilter>".len();
    let body = &xml[open_end..end - "</autoFilter>".len()];
    let mut columns = Vec::new();
    let mut from = 0;
    while let Some(i) = find_element(&body[from..], "filterColumn").map(|i| from + i) {
        let tag_end = i + body[i..].find('>')? + 1;
        let self_closing = body[..tag_end].ends_with("/>");
        let el_end = if self_closing { tag_end } else { tag_end + body[tag_end..].find("</filterColumn>")? + "</filterColumn>".len() };
        let el = &body[i..el_end];
        from = el_end;
        let mut rd = Reader::from_reader(el.as_bytes());
        let mut col = None;
        let mut values: Vec<String> = Vec::new();
        let mut blanks = false;
        let mut plain = true;
        let mut list = false;
        loop {
            match rd.read_event() {
                Ok(Event::Start(e)) | Ok(Event::Empty(e)) => match e.local_name().as_ref() {
                    "filterColumn" => col = attr(&e, "colId").and_then(|v| v.parse::<u32>().ok()),
                    "filters" => {
                        list = true;
                        blanks = attr(&e, "blank").is_some_and(|v| v == "1" || v == "true");
                        plain &= attr(&e, "calendarType").is_none();
                    }
                    "filter" => values.extend(attr(&e, "val")),
                    // Date groups, custom conditions, top 10, colours, icons: kept as written.
                    _ => plain = false,
                },
                Ok(Event::Eof) | Err(_) => break,
                _ => {}
            }
        }
        let Some(col) = col else { continue };
        if list && plain {
            columns.push(FilterColumn { col, values: Some(values), blanks, xml: None });
        } else {
            columns.push(FilterColumn { col, values: None, blanks: false, xml: Some(el.to_string()) });
        }
    }
    Some((area, columns))
}

/// The start of the first element named `local` (any prefix). Cells have no
/// such elements, so scanning through `sheetData` finds nothing there.
fn find_element(xml: &str, local: &str) -> Option<usize> {
    let mut from = 0;
    while let Some(i) = xml[from..].find('<').map(|i| from + i) {
        let name_end = xml[i + 1..].find([' ', '>', '/']).map_or(xml.len(), |k| i + 1 + k);
        let name = &xml[i + 1..name_end];
        if name == local || name.rsplit(':').next() == Some(local) && name.contains(':') {
            return Some(i);
        }
        from = i + 1;
    }
    None
}

/// The `<autoFilter>` element for a filter, as Excel writes it.
pub(crate) fn element(f: &AutoFilter) -> String {
    let (r0, c0, r1, c1) = f.area;
    let r = format!("{}{}:{}{}", col_name(c0), r0 + 1, col_name(c1), r1 + 1);
    let mut cols: Vec<&FilterColumn> = f.columns.iter().collect();
    cols.sort_by_key(|c| c.col);
    if cols.is_empty() {
        return format!(r#"<autoFilter ref="{r}"/>"#);
    }
    let mut out = format!(r#"<autoFilter ref="{r}">"#);
    for c in cols {
        if let Some(x) = &c.xml {
            // Kept as the file wrote it, renumbered if columns moved.
            out.push_str(&crate::xlsx_write::set_attr(x, "colId", &c.col.to_string()));
            continue;
        }
        let blank = if c.blanks { r#" blank="1""# } else { "" };
        out.push_str(&format!(r#"<filterColumn colId="{}"><filters{blank}>"#, c.col));
        for v in c.values.iter().flatten() {
            out.push_str(&format!(r#"<filter val="{}"/>"#, esc(v)));
        }
        out.push_str("</filters></filterColumn>");
    }
    out.push_str("</autoFilter>");
    out
}

/// Bring a sheet's `<autoFilter>` (in the XML being written, after any
/// moves) in line with the workbook's filter: added, replaced or removed, in
/// the schema's place. If it already says the same, the XML comes back as it was.
pub(crate) fn sync(xml: &str, wb: &Workbook, sheet: u32) -> Result<String, String> {
    let mine = wb.auto_filter(sheet);
    let there = read(xml);
    let same = match (mine, &there) {
        (None, None) => true,
        (Some(f), Some((area, cols))) => f.area == *area && f.columns == *cols,
        _ => false,
    };
    if same {
        return Ok(xml.to_string());
    }
    crate::xlsx_write::put_tail_element(xml, "autoFilter", &mine.map(element).unwrap_or_default())
}

// ---- WebAssembly interface (the grid's filter dropdowns) ---------------------------

mod ffi {
    use super::*;
    use crate::ffi::{set_out, with_book};

    /// A sheet's filter as JSON (see `AutoFilter::to_json`), or "" if it has none.
    #[no_mangle]
    pub extern "C" fn auto_filter(sheet: u32) -> u32 {
        let json = with_book(|b| b.auto_filter(sheet).map(|f| f.to_json()).unwrap_or_default());
        set_out(json.into_bytes())
    }

    /// A filter column's dropdown: `{"values":[…],"blanks":true}` for column `col`.
    #[no_mangle]
    pub extern "C" fn filter_values(sheet: u32, col: u32) -> u32 {
        let json = with_book(|b| match b.filter_values(sheet, col) {
            Some((v, blanks)) => format!("{{\"values\":[{}],\"blanks\":{blanks}}}", v.iter().map(|s| js(s)).collect::<Vec<_>>().join(",")),
            None => String::new(),
        });
        set_out(json.into_bytes())
    }

    /// The rows a filter (JSON, its `rows` ignored) would hide, as a JSON array.
    ///
    /// # Safety
    /// `ptr` must point to `len` readable bytes.
    #[no_mangle]
    pub unsafe extern "C" fn filter_rows(sheet: u32, ptr: *const u8, len: usize) -> u32 {
        let text = String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len)).into_owned();
        let f = match Json::parse(&text).and_then(|j| AutoFilter::from_json(&j)) {
            Ok(f) => f,
            Err(e) => {
                set_out(e.into_bytes());
                return 0;
            }
        };
        let rows = with_book(|b| b.rows_filtered(sheet, f.area, &f.columns));
        set_out(format!("[{}]", rows.iter().map(|r| r.to_string()).collect::<Vec<_>>().join(",")).into_bytes());
        1
    }
}
