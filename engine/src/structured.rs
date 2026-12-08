//! Tables (Excel's Insert ▸ Table, `xl/tables/tableN.xml`) and the structured
//! references formulas make to them: `Sales[Qty]`, `Sales[[#Headers],[Qty]]`,
//! `Sales[@Qty]`, `[@Qty]` inside the table, `Sales[[Qty]:[Price]]`, `Sales`.
//!
//! A formula keeps its structured references as written (the file stores
//! them so); to calculate, each is replaced by the range it means now, as
//! defined names are (`workbook::make_cell`). The table's range and columns
//! move with inserts and deletes, and a reference to a deleted column becomes
//! #REF!, as in Excel.

use crate::parse::{col_name, quote_sheet_name, StructEdit};
use crate::workbook::Area;

#[derive(Clone, Debug, PartialEq)]
pub struct Table {
    pub name: String,
    pub sheet: u32,
    /// The whole table, headings and totals included.
    pub area: Area,
    /// Column names, left to right.
    pub columns: Vec<String>,
    /// Whether the first row holds headings, and the last row totals.
    pub header: bool,
    pub totals: bool,
    /// Whether the table's own filter has a condition, so the rows hidden in
    /// it are filtered out (SUBTOTAL leaves them out), not hidden by hand.
    pub filtered: bool,
}

impl Table {
    /// The rows of the table's parts: (first, last) of headings, data, totals.
    fn rows(&self, part: Part) -> Option<(u32, u32)> {
        let (r0, _, r1, _) = self.area;
        let data0 = r0 + self.header as u32;
        let data1 = r1.checked_sub(self.totals as u32)?;
        match part {
            Part::All => Some((r0, r1)),
            Part::Data => (data1 >= data0).then_some((data0, data1)),
            Part::Headers => self.header.then_some((r0, r0)),
            Part::Totals => self.totals.then_some((r1, r1)),
            Part::DataHeaders => Some((r0, data1)),
            Part::DataTotals => Some((data0, r1)),
        }
    }

    fn column(&self, name: &str) -> Option<u32> {
        // Spaces around a name don't count, on either side: a heading typed as
        // "Sales " is still `[Sales]`, and Excel writes `[[Sales ]]` for it.
        let n = name.trim();
        self.columns.iter().position(|c| c.trim().eq_ignore_ascii_case(n)).map(|i| self.area.1 + i as u32)
    }
}

#[derive(Clone, Copy, PartialEq)]
enum Part {
    All,
    Data,
    Headers,
    Totals,
    DataHeaders,
    DataTotals,
}

/// A table after an insert or delete on its sheet: its range moves (None once
/// it's gone), deleted columns leave its list, and columns inserted inside it
/// join, named Column1, Column2… (export writes the same names; see `sheet_parts`).
pub fn moved_table(t: &Table, e: &StructEdit) -> Option<Table> {
    if e.sheet != t.sheet {
        return Some(t.clone());
    }
    let (r0, c0, r1, c1) = t.area;
    let area = e.map_area(r0, c0, r1, c1)?;
    let mut columns = t.columns.clone();
    if e.axis == crate::parse::Axis::Cols {
        columns = t.columns.iter().enumerate().filter(|(i, _)| e.map_index(c0 + *i as u32).is_some()).map(|(_, n)| n.clone()).collect();
        if e.insert && e.at > c0 && e.at <= c1 {
            let at = (e.at - c0) as usize;
            for k in 0..e.count as usize {
                let name = (1..).map(|n| format!("Column{n}")).find(|n| !columns.iter().any(|c| c.eq_ignore_ascii_case(n))).expect("a free name");
                columns.insert(at + k, name);
            }
        }
    }
    if columns.len() as u32 != area.3 - area.1 + 1 {
        return None;
    }
    Some(Table { area, columns, ..t.clone() })
}

/// The tables in a sheet's XML parts: read from each table part the sheet relates to.
pub(crate) fn read_tables(zip: &crate::zip::Zip, sheet_path: &str, sheet: u32) -> Vec<Table> {
    let rels_path = crate::xlsx::rels_path(sheet_path);
    let Ok(bytes) = zip.read(&rels_path) else { return Vec::new() };
    let Ok(rels) = crate::xlsx::rels(&bytes) else { return Vec::new() };
    let dir = sheet_path.rsplit_once('/').map_or("", |(d, _)| d);
    let mut out = Vec::new();
    for r in rels.iter().filter(|r| r.kind.ends_with("/table")) {
        let path = crate::xlsx::resolve(dir, &r.target);
        let Ok(xml) = zip.read(&path) else { continue };
        let Ok(xml) = String::from_utf8(xml) else { continue };
        if let Some(t) = parse_table(&xml, sheet) {
            out.push(t);
        }
    }
    out
}

fn parse_table(xml: &str, sheet: u32) -> Option<Table> {
    use quick_xml::events::Event;
    let mut r = quick_xml::Reader::from_reader(xml.as_bytes());
    let mut t: Option<Table> = None;
    loop {
        match r.read_event().ok()? {
            Event::Start(e) | Event::Empty(e) => match e.local_name().as_ref() {
                "table" => {
                    let a = |n: &str| crate::xlsx::attr(&e, n);
                    let name = a("displayName").or_else(|| a("name"))?;
                    let area = crate::xlsx::parse_area(&a("ref")?)?;
                    let header = a("headerRowCount").is_none_or(|v| v != "0");
                    let totals = a("totalsRowCount").is_some_and(|v| v != "0");
                    t = Some(Table { name, sheet, area, columns: Vec::new(), header, totals, filtered: false });
                }
                "filterColumn" => {
                    if let Some(t) = t.as_mut() {
                        t.filtered = true;
                    }
                }
                "tableColumn" => {
                    if let (Some(t), Some(n)) = (t.as_mut(), crate::xlsx::attr(&e, "name")) {
                        t.columns.push(n);
                    }
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    t.filter(|t| t.columns.len() as u32 == t.area.3 - t.area.1 + 1)
}

// ---- Structured references -----------------------------------------------------------

/// One structured reference found in formula text.
struct Found {
    start: usize,
    end: usize,
    /// The table named, or None for an unqualified `[@Qty]` (the table the cell is in).
    table: Option<String>,
    /// The text between the outer brackets.
    spec: String,
}

/// Structured references in a formula body, outside string literals: a name
/// followed by `[`, or (in a formula inside a table) a bare `[`.
fn find(body: &str) -> Vec<Found> {
    let b = body.as_bytes();
    let mut out = Vec::new();
    let mut i = 0;
    let mut in_str = false;
    while i < b.len() {
        let ch = b[i];
        if ch == b'"' {
            in_str = !in_str;
            i += 1;
            continue;
        }
        if in_str {
            i += 1;
            continue;
        }
        // A quoted sheet name ('My Sheet'!A1) isn't a reference to a table.
        if ch == b'\'' {
            i += 1;
            while i < b.len() && !(b[i] == b'\'' && b.get(i + 1) != Some(&b'\'')) {
                i += if b[i] == b'\'' { 2 } else { 1 };
            }
            i += 1;
            continue;
        }
        if ch == b'[' {
            // Walk back over a table name, if any.
            let mut s = i;
            while s > 0 && (b[s - 1].is_ascii_alphanumeric() || b[s - 1] == b'_' || b[s - 1] == b'.' || b[s - 1] == b'\\' || b[s - 1] >= 0x80) {
                s -= 1;
            }
            let name = &body[s..i];
            // `Sheet1!A1` and numbers aren't table names.
            let table = (!name.is_empty() && !name.as_bytes()[0].is_ascii_digit()).then(|| name.to_string());
            // Find the matching close bracket ('-escaped characters skipped).
            let mut depth = 0;
            let mut j = i;
            while j < b.len() {
                match b[j] {
                    b'\'' => j += 1,
                    b'[' => depth += 1,
                    b']' => {
                        depth -= 1;
                        if depth == 0 {
                            break;
                        }
                    }
                    _ => {}
                }
                j += 1;
            }
            if j >= b.len() {
                break;
            }
            let start = if table.is_some() { s } else { i };
            out.push(Found { start, end: j + 1, table, spec: body[i + 1..j].to_string() });
            i = j + 1;
            continue;
        }
        i += 1;
    }
    out
}

/// A part of a table, the columns from and to (by name), and whether it's "this row".
type Spec = (Part, Option<(String, String)>, bool);

/// What a reference's spec selects: a part of the table, columns (by name),
/// and whether it's "this row".
fn parse_spec(spec: &str) -> Option<Spec> {
    let s = spec.trim();
    if s.is_empty() {
        return Some((Part::Data, None, false));
    }
    // `@Qty`, `@[Qty]`, `@` (the whole row).
    if let Some(rest) = s.strip_prefix('@') {
        let col = rest.trim().trim_start_matches('[').trim_end_matches(']').trim();
        let cols = (!col.is_empty()).then(|| (unescape(col), unescape(col)));
        return Some((Part::Data, cols, true));
    }
    // A bare part (`#All`) or column name (`Qty`).
    if s.starts_with('#') {
        return parse_spec(&format!("[{s}]"));
    }
    if !s.starts_with('[') {
        return Some((Part::Data, Some((unescape(s), unescape(s))), false));
    }
    // A list of bracketed items: [#Headers],[Qty] or [Qty]:[Price].
    let mut items: Vec<String> = Vec::new();
    let mut seps: Vec<char> = Vec::new();
    let b = s.as_bytes();
    let mut i = 0;
    while i < b.len() {
        match b[i] {
            b'[' => {
                let mut j = i + 1;
                while j < b.len() && b[j] != b']' {
                    if b[j] == b'\'' {
                        j += 1;
                    }
                    j += 1;
                }
                items.push(s[i + 1..j.min(s.len())].to_string());
                i = j + 1;
            }
            b',' | b':' => {
                seps.push(b[i] as char);
                i += 1;
            }
            _ => i += 1,
        }
    }
    let mut parts: Vec<Part> = Vec::new();
    let mut this_row = false;
    let mut cols: Vec<String> = Vec::new();
    for it in &items {
        match it.trim().to_ascii_lowercase().as_str() {
            "#all" => parts.push(Part::All),
            "#data" => parts.push(Part::Data),
            "#headers" => parts.push(Part::Headers),
            "#totals" => parts.push(Part::Totals),
            "#this row" => this_row = true,
            _ => cols.push(unescape(it.trim())),
        }
    }
    let part = match (parts.contains(&Part::Headers), parts.contains(&Part::Data), parts.contains(&Part::Totals), parts.contains(&Part::All)) {
        (_, _, _, true) => Part::All,
        (true, true, _, _) => Part::DataHeaders,
        (_, true, true, _) => Part::DataTotals,
        (true, _, _, _) => Part::Headers,
        (_, _, true, _) => Part::Totals,
        _ => Part::Data,
    };
    let cols = match cols.len() {
        0 => None,
        1 => Some((cols[0].clone(), cols[0].clone())),
        _ if seps.contains(&':') => Some((cols[0].clone(), cols[cols.len() - 1].clone())),
        _ => return None,
    };
    Some((part, cols, this_row))
}

/// A column name as written in a reference, without its `'` escapes.
fn unescape(s: &str) -> String {
    let mut out = String::with_capacity(s.len());
    let mut chars = s.chars();
    while let Some(c) = chars.next() {
        if c == '\'' {
            if let Some(n) = chars.next() {
                out.push(n);
            }
        } else {
            out.push(c);
        }
    }
    out
}

/// Whether a formula body has structured references (worth resolving).
pub fn has_refs(body: &str) -> bool {
    body.contains('[') && !find(body).is_empty()
}

/// The table a cell is in, for unqualified references.
fn table_at(tables: &[Table], (sheet, row, col): (u32, u32, u32)) -> Option<&Table> {
    tables.iter().find(|t| t.sheet == sheet && row >= t.area.0 && row <= t.area.2 && col >= t.area.1 && col <= t.area.3)
}

/// A formula body with each structured reference replaced by the A1 range it
/// means for the cell `at`, or `#REF!` if it names a column or part the table
/// doesn't have. `sheet_name` gives a sheet's name for qualifying ranges.
/// References to tables that don't exist are left alone (they stay errors).
pub fn resolve(body: &str, tables: &[Table], at: (u32, u32, u32), sheet_name: &dyn Fn(u32) -> Option<String>) -> String {
    let mut out = String::with_capacity(body.len() + 16);
    let mut last = 0;
    for f in find(body) {
        let table = match &f.table {
            Some(n) => tables.iter().find(|t| t.name.eq_ignore_ascii_case(n)),
            None => table_at(tables, at),
        };
        let Some(t) = table else { continue };
        out.push_str(&body[last..f.start]);
        out.push_str(&range_text(t, &f.spec, at, sheet_name).unwrap_or_else(|| "#REF!".to_string()));
        last = f.end;
    }
    out.push_str(&body[last..]);
    out
}

fn range_text(t: &Table, spec: &str, at: (u32, u32, u32), sheet_name: &dyn Fn(u32) -> Option<String>) -> Option<String> {
    let (part, cols, this_row) = parse_spec(spec)?;
    let (c0, c1) = match cols {
        Some((a, b)) => {
            let (x, y) = (t.column(&a)?, t.column(&b)?);
            (x.min(y), x.max(y))
        }
        None => (t.area.1, t.area.3),
    };
    let (r0, r1) = if this_row {
        // The formula's own row, which must be one of the table's data rows.
        let (d0, d1) = t.rows(Part::Data)?;
        if at.0 != t.sheet || at.1 < d0 || at.1 > d1 {
            return None;
        }
        (at.1, at.1)
    } else {
        t.rows(part)?
    };
    let sheet = quote_sheet_name(&sheet_name(t.sheet)?);
    let a = format!("${}${}", col_name(c0), r0 + 1);
    let b = format!("${}${}", col_name(c1), r1 + 1);
    Some(if a == b { format!("{sheet}!{a}") } else { format!("{sheet}!{a}:{b}") })
}

/// A formula body as a file stores it: `[@Qty]` and `Sales[@Qty]` become
/// `Sales[[#This Row],[Qty]]`, as Excel writes them (its `@` is only how it
/// shows them), and unqualified references get their table's name.
pub fn file_form(body: &str, tables: &[Table], at: (u32, u32, u32)) -> String {
    let mut out = String::with_capacity(body.len() + 16);
    let mut last = 0;
    for f in find(body) {
        let table = match &f.table {
            Some(n) => tables.iter().find(|t| t.name.eq_ignore_ascii_case(n)),
            None => table_at(tables, at),
        };
        let Some(t) = table else { continue };
        let spec = f.spec.trim();
        let new_spec = match spec.strip_prefix('@') {
            Some(rest) => {
                let col = rest.trim().trim_start_matches('[').trim_end_matches(']').trim();
                if col.is_empty() {
                    "[#This Row]".to_string()
                } else {
                    format!("[#This Row],[{col}]")
                }
            }
            None => spec.to_string(),
        };
        if f.table.is_some() && new_spec == spec {
            continue;
        }
        out.push_str(&body[last..f.start]);
        out.push_str(&format!("{}[{}]", t.name, new_spec));
        last = f.end;
    }
    out.push_str(&body[last..]);
    out
}

/// A formula body with references to columns or parts a table no longer has
/// replaced by `#REF!` (after a column is deleted), or None if nothing broke.
pub fn drop_broken(body: &str, tables: &[Table], at: (u32, u32, u32), sheet_name: &dyn Fn(u32) -> Option<String>) -> Option<String> {
    let mut out = String::with_capacity(body.len());
    let mut last = 0;
    let mut broke = false;
    for f in find(body) {
        let table = match &f.table {
            Some(n) => tables.iter().find(|t| t.name.eq_ignore_ascii_case(n)),
            None => table_at(tables, at),
        };
        let Some(t) = table else { continue };
        // Broken: a column the table no longer has, or a part it can't have.
        let missing = match parse_spec(&f.spec) {
            None => true,
            Some((part, cols, this_row)) => {
                cols.is_some_and(|(a, b)| t.column(&a).is_none() || t.column(&b).is_none()) || (!this_row && t.rows(part).is_none())
            }
        };
        let _ = sheet_name;
        if missing {
            out.push_str(&body[last..f.start]);
            out.push_str("#REF!");
            last = f.end;
            broke = true;
        }
    }
    out.push_str(&body[last..]);
    broke.then_some(out)
}
