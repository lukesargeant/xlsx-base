//! Reading a pivot's source and laying out its output as Excel 2007+ does.
//!
//! Records are grouped by the display position of each row and column field's
//! item. Every distinct prefix of a record's row items (and of its column
//! items) gets a node id, so the totals a record contributes to (its leaf, each
//! subtotal, the grand total) are found by walking up two short chains, and
//! aggregation is one hash update per (row node, column node) pair.

use std::collections::HashMap;

use crate::eval::Sheet;
use crate::numfmt::{NumFmt, SystemDate};
use crate::parse::MAX_ROWS;
use crate::value::{literal, ErrorKind, Value};
use crate::workbook::{Area, Workbook};

use super::{Field, Item, ItemKey, Layout, Pivot, Summary};

/// What a pivot writes: its table and filter areas, and the cells in them
/// as (row, col, input, number format) with "" for General. Cells of the
/// areas not listed are left empty.
#[derive(Clone, Debug, PartialEq)]
pub struct Output {
    pub table: Area,
    pub filters: Option<Area>,
    pub cells: Vec<(u32, u32, String, String)>,
}

/// The source's columns, read once.
pub(crate) struct SourceData {
    pub names: Vec<String>,
    /// Per field, per record.
    pub columns: Vec<Vec<Item>>,
    /// Per field: the number format of its first number cell, if not General.
    pub formats: Vec<Option<String>>,
    /// Per field: every number in it is formatted as a date.
    pub dates: Vec<bool>,
}

impl SourceData {
    pub fn records(&self) -> usize {
        self.columns.first().map_or(0, Vec::len)
    }
}

/// Excel's message when the source is gone or unusable.
const BAD_SOURCE: &str = "Reference isn't valid.";
const BAD_NAME: &str = "The PivotTable field name is not valid. To create a PivotTable report, you must use data that is organized as a list with labeled columns.";

pub(crate) fn read_source(wb: &Workbook, p: &Pivot) -> Result<SourceData, String> {
    let (r0, c0, r1, c1) = p.source.area.ok_or(BAD_SOURCE)?;
    let sheet = p.source.sheet;
    if !wb.sheets().iter().any(|s| s.id == sheet) {
        return Err(BAD_SOURCE.into());
    }
    // A whole-column source (A:D) stops at the last row with anything in it.
    let r1 = if r1 == MAX_ROWS - 1 {
        wb.inputs().filter(|(k, _)| k.0 == sheet && k.2 >= c0 && k.2 <= c1).map(|(k, _)| k.1).max().unwrap_or(r0).max(r0)
    } else {
        r1
    };
    let mut names: Vec<String> = Vec::new();
    for c in c0..=c1 {
        let name = wb.display(sheet, r0, c).text;
        if name.is_empty() {
            return Err(BAD_NAME.into());
        }
        // Excel numbers a repeated heading: Sales, Sales2.
        let unique = if names.iter().any(|n| n.eq_ignore_ascii_case(&name)) {
            (2..).map(|n| format!("{name}{n}")).find(|n| !names.iter().any(|m| m.eq_ignore_ascii_case(n))).expect("free")
        } else {
            name
        };
        names.push(unique);
    }
    let mut columns = Vec::with_capacity(names.len());
    let mut formats = Vec::with_capacity(names.len());
    let mut dates = Vec::with_capacity(names.len());
    for c in c0..=c1 {
        let mut col = Vec::with_capacity((r1 - r0) as usize);
        let mut first_fmt: Option<String> = None;
        let mut all_dates = true;
        let mut any_number = false;
        let mut last_code: Option<(String, bool)> = None;
        for r in r0 + 1..=r1 {
            let item = match wb.value_ref(sheet, r, c) {
                None => Item::Blank,
                Some(v) => Item::of(v),
            };
            if let Item::Number(_) = item {
                any_number = true;
                let code = wb.format_code(sheet, r, c);
                // Most columns share one code; parse it only when it changes.
                let is_date = match &last_code {
                    Some((c2, d)) if c2 == code => *d,
                    _ => {
                        let d = NumFmt::parse(code).is_date();
                        last_code = Some((code.to_string(), d));
                        d
                    }
                };
                all_dates &= is_date;
                if first_fmt.is_none() && code != "General" {
                    first_fmt = Some(code.to_string());
                }
            }
            col.push(item);
        }
        columns.push(col);
        formats.push(first_fmt);
        dates.push(any_number && all_dates);
    }
    Ok(SourceData { names, columns, formats, dates })
}

/// The pivot with its fields brought up to date with the source: headings
/// as they now are (fields matched by name, so moved columns keep their
/// place on the axes; a field whose column has gone leaves them, as in Excel),
/// and items now present, new ones after the known ones. A new field's items
/// start sorted, as in a new Excel pivot. Items no longer in the data go.
pub(crate) fn refreshed(wb: &Workbook, p: &Pivot) -> Result<Pivot, String> {
    let data = read_source(wb, p)?;
    Ok(with_fields(p, &data))
}

pub(crate) fn with_fields(p: &Pivot, data: &SourceData) -> Pivot {
    let mut out = p.clone();
    let old_index = |name: &str| p.fields.iter().position(|f| f.name.eq_ignore_ascii_case(name));
    let map: Vec<Option<usize>> = (0..p.fields.len()).map(|i| data.names.iter().position(|n| n.eq_ignore_ascii_case(&p.fields[i].name))).collect();
    out.fields = data
        .names
        .iter()
        .enumerate()
        .map(|(j, name)| {
            let mut seen: HashMap<ItemKey, Item> = HashMap::new();
            let mut fresh: Vec<Item> = Vec::new();
            for it in &data.columns[j] {
                let k = it.key();
                if let std::collections::hash_map::Entry::Vacant(e) = seen.entry(k) {
                    e.insert(it.clone());
                    fresh.push(it.clone());
                }
            }
            match old_index(name) {
                Some(i) => {
                    let old = &p.fields[i];
                    let mut f = Field { name: name.clone(), sort: old.sort, items: Vec::new(), hidden: Vec::new() };
                    for (n, it) in old.items.iter().enumerate() {
                        if let Some(now) = seen.remove(&it.key()) {
                            if old.is_hidden(n as u32) {
                                f.hidden.push(f.items.len() as u32);
                            }
                            // Keep the known spelling of a text item.
                            f.items.push(if matches!(now, Item::Text(_)) { it.clone() } else { now });
                        }
                    }
                    let mut added: Vec<Item> = fresh.into_iter().filter(|it| seen.contains_key(&it.key())).collect();
                    added.sort_by(|a, b| a.cmp_asc(b));
                    f.items.extend(added);
                    f
                }
                None => {
                    fresh.sort_by(|a, b| a.cmp_asc(b));
                    Field { name: name.clone(), sort: super::Sort::Manual, items: fresh, hidden: Vec::new() }
                }
            }
        })
        .collect();
    let remap = |v: &[usize]| -> Vec<usize> { v.iter().filter_map(|&i| map.get(i).copied().flatten()).collect() };
    out.rows = remap(&p.rows);
    out.cols = remap(&p.cols);
    out.pages = remap(&p.pages);
    out.values = p.values.iter().filter_map(|v| map.get(v.field).copied().flatten().map(|f| super::ValueField { field: f, ..v.clone() })).collect();
    out
}

// ---- Aggregation ----------------------------------------------------------

#[derive(Clone, Default)]
struct Acc {
    sum: f64,
    count: u64,
    nums: u64,
    min: f64,
    max: f64,
    err: Option<ErrorKind>,
}

impl Acc {
    fn add(&mut self, it: &Item) {
        match it {
            Item::Blank => {}
            Item::Number(n) => {
                if self.nums == 0 {
                    self.min = *n;
                    self.max = *n;
                } else {
                    self.min = self.min.min(*n);
                    self.max = self.max.max(*n);
                }
                self.sum += n;
                self.nums += 1;
                self.count += 1;
            }
            // Text and TRUE/FALSE are counted, never summed.
            Item::Text(_) | Item::Bool(_) => self.count += 1,
            Item::Error(e) => {
                self.count += 1;
                self.err.get_or_insert(*e);
            }
        }
    }

    /// The summary as Excel's pivot shows it: an error in the records shows
    /// for sums, averages and extremes; an average of no numbers is #DIV/0!,
    /// a min or max of none is 0.
    fn result(&self, s: Summary) -> Value {
        match s {
            Summary::Count => Value::Number(self.count as f64),
            Summary::CountNums => Value::Number(self.nums as f64),
            _ if self.err.is_some() => Value::Error(self.err.unwrap()),
            Summary::Sum => Value::Number(self.sum),
            Summary::Average if self.nums == 0 => Value::Error(ErrorKind::Div0),
            Summary::Average => Value::Number(self.sum / self.nums as f64),
            Summary::Max => Value::Number(if self.nums == 0 { 0.0 } else { self.max }),
            Summary::Min => Value::Number(if self.nums == 0 { 0.0 } else { self.min }),
        }
    }
}

/// Distinct item prefixes along one axis, as a tree: node 0 is the root (the
/// grand total), each other node one item under its parent.
struct Tree {
    parent: Vec<u32>,
    level: Vec<u32>,
    /// The item's display position within its field.
    rank: Vec<u32>,
    children: Vec<Vec<u32>>,
    index: HashMap<(u32, u32), u32>,
}

impl Tree {
    fn new() -> Tree {
        Tree { parent: vec![0], level: vec![0], rank: vec![0], children: vec![Vec::new()], index: HashMap::new() }
    }

    /// The leaf for a path of ranks, adding nodes as needed.
    fn insert(&mut self, path: &[u32]) -> u32 {
        let mut at = 0;
        for (l, &rk) in path.iter().enumerate() {
            at = match self.index.get(&(at, rk)) {
                Some(&n) => n,
                None => {
                    let n = self.parent.len() as u32;
                    self.parent.push(at);
                    self.level.push(l as u32 + 1);
                    self.rank.push(rk);
                    self.children.push(Vec::new());
                    self.children[at as usize].push(n);
                    self.index.insert((at, rk), n);
                    n
                }
            };
        }
        at
    }

    fn sort(&mut self) {
        let rank = self.rank.clone();
        for c in &mut self.children {
            c.sort_by_key(|&n| rank[n as usize]);
        }
    }

    /// Ranks from the top level down to `n`.
    fn path(&self, mut n: u32) -> Vec<u32> {
        let mut out = Vec::new();
        while n != 0 {
            out.push(self.rank[n as usize]);
            n = self.parent[n as usize];
        }
        out.reverse();
        out
    }
}

/// One line of an axis: a row of the table, or a column of its data area.
#[derive(Clone, Copy, Debug, PartialEq)]
enum Line {
    /// An item: in compact rows also its group's heading (and subtotal) row.
    Node(u32),
    /// A subtotal after a group (tabular rows; columns in both layouts).
    Sub(u32),
    Grand,
    /// The only line when the axis has no fields.
    Total,
}

/// One entry of `<rowItems>` / `<colItems>`.
#[derive(Clone, Debug, PartialEq)]
pub(crate) struct AxisItem {
    pub t: Option<&'static str>,
    pub r: u32,
    pub i: u32,
    pub x: Vec<u32>,
}

/// The output, plus what the pivotTable part says about the layout.
pub(crate) struct Rendered {
    pub output: Output,
    pub row_items: Vec<AxisItem>,
    pub col_items: Vec<AxisItem>,
    pub first_header_row: u32,
    pub first_data_row: u32,
    pub first_data_col: u32,
    /// Per field: item indexes in display order (the order the file lists them).
    pub orders: Vec<Vec<u32>>,
}

pub(crate) fn render(wb: &Workbook, p: &Pivot) -> Result<Output, String> {
    Ok(render_full(&read_source(wb, p)?, p)?.output)
}

/// A cell's text as Excel would type it back: text that would read as
/// something else (a number, TRUE, a formula) gets a leading apostrophe.
pub(crate) fn text_input(s: &str) -> String {
    if s.is_empty() {
        return String::new();
    }
    match literal(s) {
        Value::Text(ref t) if t == s && !s.starts_with('=') => s.to_string(),
        _ => format!("'{s}"),
    }
}

pub(crate) fn num_input(n: f64) -> String {
    if n == 0.0 {
        "0".into()
    } else {
        n.to_string()
    }
}

fn value_input(v: &Value) -> String {
    match v {
        Value::Empty => String::new(),
        Value::Number(n) => num_input(*n),
        Value::Text(s) => text_input(s),
        Value::Bool(b) => (if *b { "TRUE" } else { "FALSE" }).into(),
        Value::Error(e) => e.as_str().into(),
    }
}

/// An item as its label shows it: numbers and dates through the source's format.
pub(crate) fn label_text(it: &Item, fmt: Option<&str>) -> String {
    match (it, fmt) {
        (Item::Blank, _) => "(blank)".into(),
        (Item::Number(n), Some(code)) => match SystemDate::of(code) {
            Some(sd) => sd.format(&Value::Number(*n)).text,
            None => NumFmt::parse(code).format(&Value::Number(*n)).text,
        },
        _ => it.value().display(),
    }
}

/// An item's label cell: (input, format).
fn label_cell(it: &Item, fmt: Option<&str>) -> (String, String) {
    match it {
        Item::Blank => ("(blank)".into(), String::new()),
        Item::Number(n) => (num_input(*n), fmt.unwrap_or("").to_string()),
        other => (value_input(&other.value()), String::new()),
    }
}

pub(crate) fn render_full(data: &SourceData, p: &Pivot) -> Result<Rendered, String> {
    p.validate()?;
    if data.names.len() != p.fields.len() {
        return Err("The PivotTable needs refreshing: its source's columns have changed".into());
    }
    let compact = p.layout == Layout::Compact;
    let (nr, nc, k) = (p.rows.len(), p.cols.len(), p.values.len());
    let orders: Vec<Vec<u32>> = p.fields.iter().map(Field::display_order).collect();
    // Per field: item index → display rank, and whether the item is shown.
    let ranks: Vec<Vec<u32>> = orders
        .iter()
        .map(|o| {
            let mut r = vec![0; o.len()];
            for (pos, &i) in o.iter().enumerate() {
                r[i as usize] = pos as u32;
            }
            r
        })
        .collect();
    let used: Vec<usize> = p.rows.iter().chain(&p.cols).chain(&p.pages).copied().collect();
    // Item index of each record, for the fields on the axes.
    let mut codes: HashMap<usize, Vec<u32>> = HashMap::new();
    for &f in &used {
        let lookup: HashMap<ItemKey, u32> = p.fields[f].items.iter().enumerate().map(|(i, it)| (it.key(), i as u32)).collect();
        let col = &data.columns[f];
        let mut v = Vec::with_capacity(col.len());
        for it in col {
            v.push(*lookup.get(&it.key()).ok_or("The PivotTable needs refreshing: its source has new items")?);
        }
        codes.insert(f, v);
    }
    let mut rows = Tree::new();
    let mut cols = Tree::new();
    let mut slots: HashMap<u64, usize> = HashMap::new();
    let mut accs: Vec<Acc> = Vec::new();
    let mut rpath = vec![0u32; nr];
    let mut cpath = vec![0u32; nc];
    'records: for rec in 0..data.records() {
        for &f in &used {
            if p.fields[f].is_hidden(codes[&f][rec]) {
                continue 'records;
            }
        }
        for (l, &f) in p.rows.iter().enumerate() {
            rpath[l] = ranks[f][codes[&f][rec] as usize];
        }
        for (l, &f) in p.cols.iter().enumerate() {
            cpath[l] = ranks[f][codes[&f][rec] as usize];
        }
        let rleaf = rows.insert(&rpath);
        let cleaf = cols.insert(&cpath);
        let mut rn = rleaf;
        loop {
            let mut cn = cleaf;
            loop {
                let key = ((rn as u64) << 32) | cn as u64;
                let at = *slots.entry(key).or_insert_with(|| {
                    accs.extend(std::iter::repeat_n(Acc::default(), k.max(1)));
                    accs.len() - k.max(1)
                });
                for (v, vf) in p.values.iter().enumerate() {
                    accs[at + v].add(&data.columns[vf.field][rec]);
                }
                if cn == 0 {
                    break;
                }
                cn = cols.parent[cn as usize];
            }
            if rn == 0 {
                break;
            }
            rn = rows.parent[rn as usize];
        }
    }
    rows.sort();
    cols.sort();

    // The lines of each axis, in order.
    let mut row_lines: Vec<Line> = Vec::new();
    if nr > 0 {
        let mut stack: Vec<(u32, bool)> = rows.children[0].iter().rev().map(|&n| (n, false)).collect();
        while let Some((n, done)) = stack.pop() {
            let level = rows.level[n as usize] as usize;
            let leaf = level == nr;
            if done {
                if p.subtotals {
                    row_lines.push(Line::Sub(n));
                }
                continue;
            }
            if compact || leaf {
                row_lines.push(Line::Node(n));
            }
            if !leaf {
                if !compact {
                    stack.push((n, true));
                }
                stack.extend(rows.children[n as usize].iter().rev().map(|&c| (c, false)));
            }
        }
        if p.grand_row {
            row_lines.push(Line::Grand);
        }
    } else if k > 0 || nc > 0 {
        row_lines.push(Line::Total);
    }
    // Columns: (line, value index).
    let mut col_lines: Vec<(Line, Option<usize>)> = Vec::new();
    let per = |line: Line, out: &mut Vec<(Line, Option<usize>)>| {
        if k == 0 {
            out.push((line, None));
        } else {
            out.extend((0..k).map(|v| (line, Some(v))));
        }
    };
    if nc > 0 {
        let mut stack: Vec<(u32, bool)> = cols.children[0].iter().rev().map(|&n| (n, false)).collect();
        while let Some((n, done)) = stack.pop() {
            let leaf = cols.level[n as usize] as usize == nc;
            if done {
                if p.subtotals {
                    per(Line::Sub(n), &mut col_lines);
                }
                continue;
            }
            if leaf {
                per(Line::Node(n), &mut col_lines);
            } else {
                stack.push((n, true));
                stack.extend(cols.children[n as usize].iter().rev().map(|&c| (c, false)));
            }
        }
        if p.grand_col {
            per(Line::Grand, &mut col_lines);
        }
    } else {
        col_lines.extend((0..k).map(|v| (Line::Total, Some(v))));
    }

    let label_cols: u32 = if nr == 0 {
        (nc > 0) as u32
    } else if compact {
        1
    } else {
        nr as u32
    };
    let header_rows: u32 = if nc == 0 { 1 } else { 1 + nc as u32 + (k > 1) as u32 };
    let np = p.pages.len() as u32;
    // Filters sit above the table with a blank row between; push the table
    // down if there's no room, as Excel moves it.
    let mut anchor = p.anchor;
    if np > 0 && anchor.0 < np + 1 {
        anchor.0 = np + 1;
    }
    let empty = row_lines.is_empty() && col_lines.is_empty();
    let table: Area = if empty {
        // Excel's empty pivot holds its place as A3:C20 (three columns, eighteen rows).
        (anchor.0, anchor.1, anchor.0 + 17, anchor.1 + 2)
    } else {
        let w = (label_cols + col_lines.len() as u32).max(1);
        let h = header_rows + row_lines.len() as u32;
        (anchor.0, anchor.1, anchor.0 + h - 1, anchor.1 + w - 1)
    };
    let mut cells: Vec<(u32, u32, String, String)> = Vec::new();
    let field_fmt = |f: usize| data.formats[f].as_deref();
    let item_of = |f: usize, rank: u32| &p.fields[f].items[orders[f][rank as usize] as usize];
    let caption = |v: usize| p.values[v].name.clone();

    // Filters.
    let filters = (np > 0).then(|| (anchor.0 - np - 1, anchor.1, anchor.0 - 2, anchor.1 + 1));
    for (i, &f) in p.pages.iter().enumerate() {
        let r = anchor.0 - np - 1 + i as u32;
        cells.push((r, anchor.1, text_input(&p.fields[f].name), String::new()));
        let field = &p.fields[f];
        let shown: Vec<usize> = (0..field.items.len()).filter(|&i| !field.is_hidden(i as u32)).collect();
        let (input, fmt) = if field.hidden.is_empty() {
            ("(All)".to_string(), String::new())
        } else if shown.len() == 1 {
            label_cell(&field.items[shown[0]], field_fmt(f))
        } else {
            ("(Multiple Items)".to_string(), String::new())
        };
        cells.push((r, anchor.1 + 1, input, fmt));
    }

    let mut put = |r: u32, c: u32, input: String, fmt: String| {
        if !input.is_empty() {
            cells.push((anchor.0 + r, anchor.1 + c, input, fmt));
        }
    };
    if !empty {
        let last_header = header_rows - 1;
        // Row headings.
        if nr > 0 {
            if compact {
                put(last_header, 0, "Row Labels".into(), String::new());
            } else {
                for (i, &f) in p.rows.iter().enumerate() {
                    put(last_header, i as u32, text_input(&p.fields[f].name), String::new());
                }
            }
        }
        // Column headings.
        if nc == 0 {
            for (j, (_, v)) in col_lines.iter().enumerate() {
                put(0, label_cols + j as u32, text_input(&caption(v.unwrap_or(0))), String::new());
            }
        } else {
            if k == 1 {
                put(0, 0, text_input(&caption(0)), String::new());
            }
            if compact {
                put(0, label_cols, "Column Labels".into(), String::new());
            } else {
                for (i, &f) in p.cols.iter().enumerate() {
                    put(0, label_cols + i as u32, text_input(&p.fields[f].name), String::new());
                }
                if k > 1 {
                    put(0, label_cols + nc as u32, "Values".into(), String::new());
                }
            }
            let mut printed: Vec<Option<u32>> = vec![None; nc];
            for (j, (line, v)) in col_lines.iter().enumerate() {
                let c = label_cols + j as u32;
                match line {
                    Line::Node(n) => {
                        let path = cols.path(*n);
                        let mut node = *n;
                        let mut chain = vec![0u32; nc];
                        for l in (0..nc).rev() {
                            chain[l] = node;
                            node = cols.parent[node as usize];
                        }
                        for l in 0..nc {
                            if printed[l] != Some(chain[l]) {
                                printed[l] = Some(chain[l]);
                                for d in printed.iter_mut().skip(l + 1) {
                                    *d = None;
                                }
                                let (input, fmt) = label_cell(item_of(p.cols[l], path[l]), field_fmt(p.cols[l]));
                                put(1 + l as u32, c, input, fmt);
                            }
                        }
                        if k > 1 {
                            put(1 + nc as u32, c, text_input(&caption(v.unwrap_or(0))), String::new());
                        }
                    }
                    Line::Sub(n) => {
                        let l = cols.level[*n as usize] as usize - 1;
                        let path = cols.path(*n);
                        let name = label_text(item_of(p.cols[l], path[l]), field_fmt(p.cols[l]));
                        let text = match v {
                            Some(v) if k > 1 => format!("{name} {}", caption(*v)),
                            _ => format!("{name} Total"),
                        };
                        put(1 + l as u32, c, text_input(&text), String::new());
                        for d in printed.iter_mut().skip(l) {
                            *d = None;
                        }
                    }
                    Line::Grand => {
                        let text = match v {
                            Some(v) if k > 1 => format!("Total {}", caption(*v)),
                            _ => "Grand Total".into(),
                        };
                        put(1, c, text_input(&text), String::new());
                    }
                    Line::Total => {}
                }
            }
        }
        // Row labels and values.
        let mut printed: Vec<Option<u32>> = vec![None; nr];
        for (i, line) in row_lines.iter().enumerate() {
            let r = header_rows + i as u32;
            let row_node = match line {
                Line::Node(n) | Line::Sub(n) => *n,
                Line::Grand | Line::Total => 0,
            };
            let mut values_here = true;
            match line {
                Line::Node(n) => {
                    let path = rows.path(*n);
                    let level = path.len();
                    if compact {
                        let (input, fmt) = label_cell(item_of(p.rows[level - 1], path[level - 1]), field_fmt(p.rows[level - 1]));
                        put(r, 0, input, fmt);
                        // A group's heading row shows its subtotal, if subtotals are on.
                        values_here = level == nr || p.subtotals;
                    } else {
                        let mut node = *n;
                        let mut chain = vec![0u32; nr];
                        for l in (0..nr).rev() {
                            chain[l] = node;
                            node = rows.parent[node as usize];
                        }
                        for l in 0..nr {
                            if printed[l] != Some(chain[l]) {
                                printed[l] = Some(chain[l]);
                                for d in printed.iter_mut().skip(l + 1) {
                                    *d = None;
                                }
                                let (input, fmt) = label_cell(item_of(p.rows[l], path[l]), field_fmt(p.rows[l]));
                                put(r, l as u32, input, fmt);
                            }
                        }
                    }
                }
                Line::Sub(n) => {
                    let path = rows.path(*n);
                    let l = path.len() - 1;
                    let text = format!("{} Total", label_text(item_of(p.rows[l], path[l]), field_fmt(p.rows[l])));
                    put(r, l as u32, text_input(&text), String::new());
                    for d in printed.iter_mut().skip(l) {
                        *d = None;
                    }
                }
                Line::Grand => put(r, 0, "Grand Total".into(), String::new()),
                Line::Total => {}
            }
            if !values_here {
                continue;
            }
            for (j, (cl, v)) in col_lines.iter().enumerate() {
                let Some(v) = v else { continue };
                let col_node = match cl {
                    Line::Node(n) | Line::Sub(n) => *n,
                    Line::Grand | Line::Total => 0,
                };
                let Some(&at) = slots.get(&(((row_node as u64) << 32) | col_node as u64)) else { continue };
                let value = accs[at + v].result(p.values[*v].summary);
                put(r, label_cols + j as u32, value_input(&value), p.values[*v].format.clone().unwrap_or_default());
            }
        }
    }

    // What the pivotTable part lists for each line: the items it shows (as
    // display positions), `r` repeated from the line before.
    let axis_items = |lines: Vec<(Line, Option<usize>)>, tree: &Tree, has_fields: bool| -> Vec<AxisItem> {
        let mut out: Vec<AxisItem> = Vec::new();
        let mut prev: Vec<u32> = Vec::new();
        for (line, v) in lines {
            let multi = k > 1;
            let i = if multi { v.unwrap_or(0) as u32 } else { 0 };
            let (t, members) = match line {
                Line::Node(n) => {
                    let mut m = tree.path(n);
                    if multi && has_fields && v.is_some() {
                        m.push(i);
                    }
                    (None, m)
                }
                Line::Sub(n) => (Some("default"), tree.path(n)),
                Line::Grand => (Some("grand"), vec![i]),
                Line::Total => (None, if multi { vec![i] } else { Vec::new() }),
            };
            let r = if t == Some("grand") { 0 } else { prev.iter().zip(&members).take_while(|(a, b)| a == b).count() as u32 };
            let r = r.min(members.len().saturating_sub(1) as u32);
            out.push(AxisItem { t, r, i, x: members[r as usize..].to_vec() });
            prev = members;
        }
        if out.is_empty() {
            out.push(AxisItem { t: None, r: 0, i: 0, x: Vec::new() });
        }
        out
    };
    let row_items = axis_items(row_lines.iter().map(|l| (*l, None)).collect(), &rows, nr > 0);
    let col_items = axis_items(col_lines.clone(), &cols, nc > 0);
    Ok(Rendered {
        output: Output { table, filters, cells },
        row_items,
        col_items,
        first_header_row: if nc == 0 && k > 1 { 0 } else { 1 },
        first_data_row: if empty { 1 } else { header_rows },
        first_data_col: if empty { 0 } else { label_cols },
        orders,
    })
}
