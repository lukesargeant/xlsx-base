//! Pivot tables: a summary of a source range, grouped by the items of some of
//! its columns ("fields") and written into a sheet as plain cells.
//!
//! A pivot is a model (`Pivot`: where its data comes from, which fields go on
//! rows, columns and filters, how values are summarized) plus the cells it
//! last wrote. Its output is ordinary cells, as in an Excel file, so formulas
//! can read it and export writes it like any other cells; the model is what
//! refreshes it and what export writes as Excel's pivot parts.
//!
//! - `compute`: reading the source and laying out the output as Excel 2007+ does
//! - `xlsx`: reading the file's pivot parts and writing new or edited ones
//! - `op`: pivot operations for multiplayer
//!
//! Like Excel, a pivot doesn't follow its source: it changes only when it is
//! refreshed or its layout is edited. Typing over its cells is refused.

pub(crate) mod compute;
pub mod op;
pub(crate) mod xlsx;

use crate::eval::Sheet;
use crate::ops::Json;
use crate::parse::StructEdit;
use crate::value::{ErrorKind, Value};
use crate::workbook::{areas_overlap, Area, Key, Workbook};

pub use compute::Output;

/// How a value field summarizes its records (Excel's "Summarize Values By").
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Summary {
    Sum,
    /// Non-empty cells, as COUNTA.
    Count,
    Average,
    Max,
    Min,
    /// Numbers only, as COUNT.
    CountNums,
}

impl Summary {
    pub const ALL: [Summary; 6] = [Summary::Sum, Summary::Count, Summary::Average, Summary::Max, Summary::Min, Summary::CountNums];

    /// The name in the file (`<dataField subtotal="…">`) and in JSON.
    pub fn xml(self) -> &'static str {
        match self {
            Summary::Sum => "sum",
            Summary::Count => "count",
            Summary::Average => "average",
            Summary::Max => "max",
            Summary::Min => "min",
            Summary::CountNums => "countNums",
        }
    }

    pub fn from_xml(s: &str) -> Option<Summary> {
        Summary::ALL.into_iter().find(|v| v.xml() == s)
    }

    /// The word Excel starts a value field's default name with: "Sum of Sales".
    /// Count Numbers is also "Count of …" in Excel.
    pub fn label(self) -> &'static str {
        match self {
            Summary::Sum => "Sum",
            Summary::Count | Summary::CountNums => "Count",
            Summary::Average => "Average",
            Summary::Max => "Max",
            Summary::Min => "Min",
        }
    }
}

/// The order a field's items are shown in.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Sort {
    /// The field's item list as it stands: sorted when the pivot was made,
    /// new items appended at refresh, as Excel does.
    Manual,
    Ascending,
    Descending,
}

impl Sort {
    fn name(self) -> &'static str {
        match self {
            Sort::Manual => "manual",
            Sort::Ascending => "ascending",
            Sort::Descending => "descending",
        }
    }
}

/// Excel 2007+'s report layouts. (Outline form isn't modelled; a file using
/// it opens as a pivot xlsx-base keeps but can't edit.)
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Layout {
    /// Excel's default: row fields share one indented column headed "Row Labels".
    Compact,
    /// Each row field in its own column, headed by its name, subtotals below.
    Tabular,
}

/// One distinct value of a field. Text compares without case, as Excel's
/// pivot items do ("east" and "East" are one item, shown as first seen).
#[derive(Clone, Debug)]
pub enum Item {
    Blank,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(ErrorKind),
}

impl PartialEq for Item {
    fn eq(&self, o: &Item) -> bool {
        self.key() == o.key()
    }
}

/// An item as a hashable key.
#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub enum ItemKey {
    Blank,
    Number(u64),
    Text(String),
    Bool(bool),
    Error(&'static str),
}

impl Item {
    pub fn of(v: &Value) -> Item {
        match v {
            Value::Empty => Item::Blank,
            Value::Text(s) if s.is_empty() => Item::Blank,
            Value::Number(n) => Item::Number(*n),
            Value::Text(s) => Item::Text(s.clone()),
            Value::Bool(b) => Item::Bool(*b),
            Value::Error(e) => Item::Error(*e),
        }
    }

    pub fn key(&self) -> ItemKey {
        match self {
            Item::Blank => ItemKey::Blank,
            // -0 and 0 are one item.
            Item::Number(n) => ItemKey::Number(if *n == 0.0 { 0 } else { n.to_bits() }),
            Item::Text(s) => ItemKey::Text(s.to_lowercase()),
            Item::Bool(b) => ItemKey::Bool(*b),
            Item::Error(e) => ItemKey::Error(e.as_str()),
        }
    }

    pub fn value(&self) -> Value {
        match self {
            Item::Blank => Value::Empty,
            Item::Number(n) => Value::Number(*n),
            Item::Text(s) => Value::Text(s.clone()),
            Item::Bool(b) => Value::Bool(*b),
            Item::Error(e) => Value::Error(*e),
        }
    }

    /// Excel's ascending order for pivot items: numbers (and dates), text
    /// without case, FALSE before TRUE, errors, and "(blank)" last.
    pub fn cmp_asc(&self, o: &Item) -> std::cmp::Ordering {
        let rank = |i: &Item| match i {
            Item::Number(_) => 0,
            Item::Text(_) => 1,
            Item::Bool(_) => 2,
            Item::Error(_) => 3,
            Item::Blank => 4,
        };
        match (self, o) {
            (Item::Number(a), Item::Number(b)) => a.partial_cmp(b).unwrap_or(std::cmp::Ordering::Equal),
            (Item::Text(a), Item::Text(b)) => a.to_lowercase().cmp(&b.to_lowercase()),
            (Item::Bool(a), Item::Bool(b)) => a.cmp(b),
            (Item::Error(a), Item::Error(b)) => a.as_str().cmp(b.as_str()),
            _ => rank(self).cmp(&rank(o)),
        }
    }
}

/// A column of the source, with its items and how they're shown.
#[derive(Clone, Debug, PartialEq)]
pub struct Field {
    /// The column's heading.
    pub name: String,
    pub sort: Sort,
    /// Every item seen at the last refresh, in manual order.
    pub items: Vec<Item>,
    /// Indexes into `items` of the items filtered out (unticked).
    pub hidden: Vec<u32>,
}

impl Field {
    pub fn new(name: &str) -> Field {
        Field { name: name.to_string(), sort: Sort::Manual, items: Vec::new(), hidden: Vec::new() }
    }

    /// Indexes into `items` in the order they're shown.
    pub fn display_order(&self) -> Vec<u32> {
        let mut order: Vec<u32> = (0..self.items.len() as u32).collect();
        match self.sort {
            Sort::Manual => {}
            Sort::Ascending => order.sort_by(|&a, &b| self.items[a as usize].cmp_asc(&self.items[b as usize])),
            Sort::Descending => order.sort_by(|&a, &b| {
                // Descending reverses everything but "(blank)", which stays last.
                let (x, y) = (&self.items[a as usize], &self.items[b as usize]);
                match (matches!(x, Item::Blank), matches!(y, Item::Blank)) {
                    (true, false) => std::cmp::Ordering::Greater,
                    (false, true) => std::cmp::Ordering::Less,
                    _ => y.cmp_asc(x),
                }
            }),
        }
        order
    }

    pub fn is_hidden(&self, i: u32) -> bool {
        self.hidden.contains(&i)
    }
}

/// A field in the Values area.
#[derive(Clone, Debug, PartialEq)]
pub struct ValueField {
    /// Index into `Pivot::fields`.
    pub field: usize,
    pub summary: Summary,
    /// The caption shown ("Sum of Sales" unless renamed).
    pub name: String,
    /// The number format of its cells, if the file set one.
    pub format: Option<String>,
}

/// Where a pivot's records come from: a range with its headings in the first
/// row. `area` is None once the range has been deleted (Excel's "Reference
/// isn't valid"). `name` is the table or defined name the file used for it,
/// written back as is.
#[derive(Clone, Debug, PartialEq)]
pub struct Source {
    pub sheet: u32,
    pub area: Option<Area>,
    pub name: Option<String>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Pivot {
    pub name: String,
    pub sheet: u32,
    /// Top-left cell of the table (Excel's `<location ref>`); filters sit above it.
    pub anchor: (u32, u32),
    pub source: Source,
    pub fields: Vec<Field>,
    /// Indexes into `fields`, outermost first.
    pub rows: Vec<usize>,
    pub cols: Vec<usize>,
    /// Filter (page) fields, top first.
    pub pages: Vec<usize>,
    pub values: Vec<ValueField>,
    /// The "Grand Total" row at the bottom (Excel's `colGrandTotals`: totals
    /// down each column).
    pub grand_row: bool,
    /// The "Grand Total" column on the right (Excel's `rowGrandTotals`).
    pub grand_col: bool,
    /// Subtotals for outer row and column fields.
    pub subtotals: bool,
    pub layout: Layout,
    /// The pivotTable part this came from, for an imported pivot.
    pub file: Option<String>,
    /// False for an imported pivot xlsx-base can't model (calculated fields,
    /// grouping, outline form, value filters…): it keeps its cells and parts
    /// as they are, and can't be refreshed or changed, only deleted.
    pub editable: bool,
    /// The cells the pivot covers: the table, and the filters above it.
    pub table: Area,
    pub filters: Option<Area>,
}

impl Pivot {
    /// A new, empty pivot of `source` with its table at `anchor`. Fields
    /// are filled in by the first refresh.
    pub fn new(name: &str, sheet: u32, anchor: (u32, u32), source: Source) -> Pivot {
        Pivot {
            name: name.to_string(),
            sheet,
            anchor,
            source,
            fields: Vec::new(),
            rows: Vec::new(),
            cols: Vec::new(),
            pages: Vec::new(),
            values: Vec::new(),
            grand_row: true,
            grand_col: true,
            subtotals: true,
            layout: Layout::Compact,
            file: None,
            editable: true,
            table: (anchor.0, anchor.1, anchor.0, anchor.1),
            filters: None,
        }
    }

    /// Whether the pivot covers a cell.
    pub fn covers(&self, r: u32, c: u32) -> bool {
        let inside = |a: &Area| r >= a.0 && r <= a.2 && c >= a.1 && c <= a.3;
        inside(&self.table) || self.filters.as_ref().is_some_and(inside)
    }

    pub fn areas(&self) -> Vec<Area> {
        std::iter::once(self.table).chain(self.filters).collect()
    }

    /// A value field's default caption: "Sum of Sales".
    pub fn default_value_name(&self, field: usize, summary: Summary) -> String {
        let base = format!("{} of {}", summary.label(), self.fields.get(field).map(|f| f.name.as_str()).unwrap_or(""));
        self.unique_value_name(&base, None)
    }

    /// Excel refuses a value caption equal to a field's name or another
    /// value's ("PivotTable field name already exists"); its own defaults
    /// add a number instead ("Sum of Sales2").
    pub fn unique_value_name(&self, base: &str, except: Option<usize>) -> String {
        let taken = |n: &str| {
            self.fields.iter().any(|f| f.name.eq_ignore_ascii_case(n))
                || self.values.iter().enumerate().any(|(i, v)| Some(i) != except && v.name.eq_ignore_ascii_case(n))
        };
        if !taken(base) {
            return base.to_string();
        }
        (2..).map(|n| format!("{base}{n}")).find(|n| !taken(n)).expect("a free name")
    }

    /// Checks a model before it's used: indexes in range, no field twice on
    /// the axes, value captions acceptable.
    pub fn validate(&self) -> Result<(), String> {
        let n = self.fields.len();
        let axes: Vec<usize> = self.rows.iter().chain(&self.cols).chain(&self.pages).copied().collect();
        if axes.iter().chain(self.values.iter().map(|v| &v.field)).any(|&f| f >= n) {
            return Err("A PivotTable field is missing from the source".into());
        }
        let mut seen = std::collections::HashSet::new();
        if !axes.iter().all(|f| seen.insert(*f)) {
            return Err("A field can be in only one of Filters, Columns and Rows".into());
        }
        for (i, v) in self.values.iter().enumerate() {
            if v.name.trim().is_empty() {
                return Err("A value field needs a name".into());
            }
            if self.fields.iter().any(|f| f.name.eq_ignore_ascii_case(&v.name))
                || self.values.iter().enumerate().any(|(j, w)| j != i && w.name.eq_ignore_ascii_case(&v.name))
            {
                return Err("PivotTable field name already exists.".into());
            }
        }
        for f in &self.fields {
            if f.hidden.iter().any(|&h| h as usize >= f.items.len()) {
                return Err("A hidden item is missing from its field".into());
            }
        }
        if self.name.trim().is_empty() {
            return Err("A PivotTable needs a name".into());
        }
        Ok(())
    }

    /// The model after an insert or delete of rows or columns: the table and
    /// filters move with their cells (shrinking if lines inside them go),
    /// the source range moves, widens and shrinks as a formula's range would.
    /// None if its top-left cell was deleted: the pivot goes with it. (Excel
    /// refuses such a delete; xlsx-base's grid does too, but one can still
    /// arrive from someone who hadn't seen the pivot yet. Keying on that one
    /// cell, rather than on whether any of the table is left, keeps copies
    /// agreeing when someone else inserted rows inside the deleted ones.)
    pub fn moved(&self, e: &StructEdit) -> Option<Pivot> {
        let mut p = self.clone();
        if p.source.sheet == e.sheet {
            p.source.area = p.source.area.and_then(|(r0, c0, r1, c1)| e.map_area(r0, c0, r1, c1));
        }
        if p.sheet == e.sheet {
            e.map_cell(p.anchor.0, p.anchor.1)?;
            let (r0, c0, r1, c1) = p.table;
            p.table = e.map_area(r0, c0, r1, c1)?;
            p.anchor = (p.table.0, p.table.1);
            p.filters = p.filters.and_then(|(r0, c0, r1, c1)| e.map_area(r0, c0, r1, c1));
        }
        Some(p)
    }
}

/// The message Excel gives for typing over a pivot.
pub const REFUSED: &str = "Cannot change this part of a PivotTable report.";

// ---- The workbook's pivots ----------------------------------------------------

impl Workbook {
    pub fn pivots(&self) -> &[Pivot] {
        &self.pivots
    }

    /// The pivot covering a cell, if any.
    pub fn pivot_at(&self, sheet: u32, r: u32, c: u32) -> Option<&Pivot> {
        self.pivots.iter().find(|p| p.sheet == sheet && p.covers(r, c))
    }

    fn pivot_index(&self, sheet: u32, name: &str) -> Result<usize, String> {
        self.pivots.iter().position(|p| p.sheet == sheet && p.name.eq_ignore_ascii_case(name)).ok_or_else(|| format!("No PivotTable called {name}"))
    }

    pub fn pivot(&self, sheet: u32, name: &str) -> Option<&Pivot> {
        self.pivot_index(sheet, name).ok().map(|i| &self.pivots[i])
    }

    /// "PivotTable1", "PivotTable2"… : the first name no pivot in the workbook uses.
    pub fn unused_pivot_name(&self) -> String {
        (1..).map(|n| format!("PivotTable{n}")).find(|n| !self.pivots.iter().any(|p| p.name.eq_ignore_ascii_case(n))).expect("a free name")
    }

    /// Whether any of these cells belongs to a pivot (where typing is refused).
    pub fn cells_in_pivot(&self, sheet: u32, cells: &[(u32, u32, String)]) -> bool {
        self.pivots.iter().any(|p| p.sheet == sheet && cells.iter().any(|(r, c, _)| p.covers(*r, *c)))
    }

    /// A new pivot from `source` (headings in its first row) with its table at
    /// `anchor`, empty until fields are added. The source's columns become
    /// its fields.
    pub fn new_pivot(&self, sheet: u32, anchor: (u32, u32), source: Source) -> Result<Pivot, String> {
        let p = Pivot::new(&self.unused_pivot_name(), sheet, anchor, source);
        compute::refreshed(self, &p)
    }

    /// Add a pivot and write its cells (over whatever is there, so the caller
    /// asks first, as Excel does). Fails if it would overlap another pivot.
    pub fn create_pivot(&mut self, p: Pivot) -> Result<Vec<(Key, Value)>, String> {
        if !self.sheets().iter().any(|s| s.id == p.sheet) {
            return Err("No such sheet".into());
        }
        if self.pivots.iter().any(|q| q.name.eq_ignore_ascii_case(&p.name)) {
            return Err(format!("There's already a PivotTable called {}", p.name));
        }
        let p = compute::refreshed(self, &p)?;
        let out = compute::render(self, &p)?;
        self.place_pivot(None, p, out)
    }

    /// Change a pivot's layout or fields and recompute it from its source.
    pub fn set_pivot(&mut self, p: Pivot) -> Result<Vec<(Key, Value)>, String> {
        let i = self.pivot_index(p.sheet, &p.name)?;
        if !self.pivots[i].editable {
            return Err("xlsx-base can't change this PivotTable (it uses features xlsx-base doesn't have yet)".into());
        }
        let mut p = p;
        p.file = self.pivots[i].file.clone();
        let p = compute::refreshed(self, &p)?;
        let out = compute::render(self, &p)?;
        self.place_pivot(Some(i), p, out)
    }

    /// Recompute a pivot from its source as it is now (Excel's Refresh).
    pub fn refresh_pivot(&mut self, sheet: u32, name: &str) -> Result<Vec<(Key, Value)>, String> {
        let i = self.pivot_index(sheet, name)?;
        let p = self.pivots[i].clone();
        if !p.editable {
            return Err("xlsx-base can't refresh this PivotTable (it uses features xlsx-base doesn't have yet)".into());
        }
        let p = compute::refreshed(self, &p)?;
        let out = compute::render(self, &p)?;
        self.place_pivot(Some(i), p, out)
    }

    /// Remove a pivot and empty its cells. Number formats stay, as they do
    /// for cells a pivot stops covering (see `place_pivot`).
    pub fn delete_pivot(&mut self, sheet: u32, name: &str) -> Result<Vec<(Key, Value)>, String> {
        let i = self.pivot_index(sheet, name)?;
        let p = self.pivots.remove(i);
        let mut clear: Vec<(u32, u32, String)> = Vec::new();
        for (r0, c0, r1, c1) in p.areas() {
            for r in r0..=r1 {
                for c in c0..=c1 {
                    if !self.input(sheet, r, c).is_empty() {
                        clear.push((r, c, String::new()));
                    }
                }
            }
        }
        Ok(self.set(sheet, &clear))
    }

    /// Put a pivot in place (replacing the one at `replace`) with the given
    /// output, written as cells: everything it covered before and doesn't now
    /// is emptied. Number formats are set only inside its new areas: a cell
    /// it leaves keeps its format, so a concurrent format edit there lands the
    /// same whichever order the two arrive in (see `op::transform`). Used directly for settled operations, which carry their output.
    pub(crate) fn place_pivot(&mut self, replace: Option<usize>, mut p: Pivot, out: Output) -> Result<Vec<(Key, Value)>, String> {
        p.validate()?;
        p.table = out.table;
        p.filters = out.filters;
        p.anchor = (out.table.0, out.table.1);
        if let Some(q) = self.pivots.iter().enumerate().find(|(i, q)| Some(*i) != replace && q.sheet == p.sheet && p.areas().iter().any(|a| q.areas().iter().any(|b| areas_overlap(*a, *b)))) {
            return Err(format!("A PivotTable report cannot overlap another PivotTable report ({}).", q.1.name));
        }
        let sheet = p.sheet;
        let old: Vec<Area> = replace.map(|i| self.pivots[i].areas()).unwrap_or_default();
        let mut wanted: std::collections::HashMap<(u32, u32), (&str, &str)> = std::collections::HashMap::new();
        for (r, c, input, fmt) in &out.cells {
            wanted.insert((*r, *c), (input.as_str(), fmt.as_str()));
        }
        let mut inputs: Vec<(u32, u32, String)> = Vec::new();
        let mut fmts: Vec<(u32, u32, String)> = Vec::new();
        let mut visit = |r: u32, c: u32, inside: bool, wb: &Workbook| {
            let (input, fmt) = wanted.get(&(r, c)).copied().unwrap_or(("", ""));
            if wb.input(sheet, r, c) != input {
                inputs.push((r, c, input.to_string()));
            }
            let now = wb.format_code(sheet, r, c);
            if inside && now != fmt && !(fmt.is_empty() && now == "General") {
                fmts.push((r, c, fmt.to_string()));
            }
        };
        let mut seen = std::collections::HashSet::new();
        for (r0, c0, r1, c1) in p.areas().into_iter().chain(old.iter().copied()) {
            for r in r0..=r1 {
                for c in c0..=c1 {
                    if seen.insert((r, c)) {
                        visit(r, c, p.covers(r, c), self);
                    }
                }
            }
        }
        match replace {
            Some(i) => self.pivots[i] = p,
            None => self.pivots.push(p),
        }
        // Formats first, so values show through them at once.
        self.set_formats(sheet, &fmts);
        let mut changed = self.set(sheet, &inputs);
        changed.extend(fmts.iter().map(|&(r, c, _)| ((sheet, r, c), self.value(sheet, r, c))));
        Ok(changed)
    }

    /// Replace every pivot (restoring a saved workbook, whose cells already
    /// hold their output).
    pub fn restore_pivots(&mut self, list: Vec<Pivot>) {
        self.pivots = list;
    }

    /// Hook for `Workbook::restructure`: pivots move with their cells.
    pub(crate) fn pivots_restructured(&mut self, e: &StructEdit) {
        self.pivots = std::mem::take(&mut self.pivots).iter().filter_map(|p| p.moved(e)).collect();
    }

    /// Hook for `Workbook::delete_sheet`: pivots on the sheet go with it, and
    /// pivots reading it lose their source.
    pub(crate) fn pivots_sheet_deleted(&mut self, id: u32) {
        self.pivots.retain(|p| p.sheet != id);
        for p in &mut self.pivots {
            if p.source.sheet == id {
                p.source.area = None;
            }
        }
    }
}

// ---- JSON ---------------------------------------------------------------------

pub(crate) fn push_str(out: &mut String, s: &str) {
    out.push('"');
    for ch in s.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            '\n' => out.push_str("\\n"),
            '\r' => out.push_str("\\r"),
            '\t' => out.push_str("\\t"),
            c if (c as u32) < 0x20 => out.push_str(&format!("\\u{:04x}", c as u32)),
            c => out.push(c),
        }
    }
    out.push('"');
}

fn push_num(out: &mut String, v: f64) {
    if v.is_finite() {
        out.push_str(&v.to_string());
    } else {
        out.push_str("null");
    }
}

pub(crate) fn area_json(a: &Area) -> String {
    format!("[{},{},{},{}]", a.0, a.1, a.2, a.3)
}

fn opt_str(out: &mut String, s: &Option<String>) {
    match s {
        Some(s) => push_str(out, s),
        None => out.push_str("null"),
    }
}

fn list(v: &[usize]) -> String {
    format!("[{}]", v.iter().map(|i| i.to_string()).collect::<Vec<_>>().join(","))
}

impl Item {
    /// Blank is null, numbers, text and booleans are themselves, errors are `{"e":"#N/A"}`.
    pub fn push_json(&self, out: &mut String) {
        match self {
            Item::Blank => out.push_str("null"),
            Item::Number(n) => push_num(out, *n),
            Item::Text(s) => push_str(out, s),
            Item::Bool(b) => out.push_str(if *b { "true" } else { "false" }),
            Item::Error(e) => {
                out.push_str("{\"e\":");
                push_str(out, e.as_str());
                out.push('}');
            }
        }
    }

    pub fn from_json(j: &Json) -> Result<Item, String> {
        Ok(match j {
            Json::Null => Item::Blank,
            Json::Num(n) => Item::Number(*n),
            Json::Str(s) => Item::Text(s.clone()),
            Json::Bool(b) => Item::Bool(*b),
            Json::Obj(_) => match j.get("e") {
                Some(Json::Str(e)) => Item::Error(ErrorKind::parse(e).ok_or("Unknown error item")?),
                _ => return Err("An item object is {\"e\":\"#N/A\"}".into()),
            },
            Json::Arr(_) => return Err("An item can't be an array".into()),
        })
    }
}

impl Pivot {
    pub fn to_json(&self) -> String {
        let mut o = String::from("{\"name\":");
        push_str(&mut o, &self.name);
        o.push_str(&format!(",\"sheet\":{},\"at\":[{},{}],\"source\":{{\"sheet\":{},\"area\":", self.sheet, self.anchor.0, self.anchor.1, self.source.sheet));
        match &self.source.area {
            Some(a) => o.push_str(&area_json(a)),
            None => o.push_str("null"),
        }
        o.push_str(",\"name\":");
        opt_str(&mut o, &self.source.name);
        o.push_str("},\"fields\":[");
        for (i, f) in self.fields.iter().enumerate() {
            if i > 0 {
                o.push(',');
            }
            o.push_str("{\"name\":");
            push_str(&mut o, &f.name);
            o.push_str(&format!(",\"sort\":\"{}\",\"items\":[", f.sort.name()));
            for (j, it) in f.items.iter().enumerate() {
                if j > 0 {
                    o.push(',');
                }
                it.push_json(&mut o);
            }
            o.push_str(&format!("],\"hidden\":{}}}", list(&f.hidden.iter().map(|&h| h as usize).collect::<Vec<_>>())));
        }
        o.push_str(&format!("],\"rows\":{},\"cols\":{},\"pages\":{},\"values\":[", list(&self.rows), list(&self.cols), list(&self.pages)));
        for (i, v) in self.values.iter().enumerate() {
            if i > 0 {
                o.push(',');
            }
            o.push_str(&format!("{{\"field\":{},\"summary\":\"{}\",\"name\":", v.field, v.summary.xml()));
            push_str(&mut o, &v.name);
            o.push_str(",\"format\":");
            opt_str(&mut o, &v.format);
            o.push('}');
        }
        o.push_str(&format!(
            "],\"grand_row\":{},\"grand_col\":{},\"subtotals\":{},\"layout\":\"{}\",\"file\":",
            self.grand_row,
            self.grand_col,
            self.subtotals,
            match self.layout {
                Layout::Compact => "compact",
                Layout::Tabular => "tabular",
            }
        ));
        opt_str(&mut o, &self.file);
        o.push_str(&format!(",\"editable\":{},\"table\":{},\"filters\":", self.editable, area_json(&self.table)));
        match &self.filters {
            Some(a) => o.push_str(&area_json(a)),
            None => o.push_str("null"),
        }
        o.push('}');
        o
    }

    pub fn from_json(text: &str) -> Result<Pivot, String> {
        Pivot::from_value(&Json::parse(text)?)
    }

    /// Read a pivot. Optional parts (layout flags, file link, areas) take
    /// their defaults when missing, so the grid can send a short model.
    pub fn from_value(j: &Json) -> Result<Pivot, String> {
        let get = |k: &str| j.get(k).ok_or_else(|| format!("A PivotTable needs \"{k}\""));
        let name = string(get("name")?)?;
        let sheet = uint(get("sheet")?)?;
        let anchor = match get("at")? {
            Json::Arr(a) if a.len() == 2 => (uint(&a[0])?, uint(&a[1])?),
            _ => return Err("\"at\" is [row, col]".into()),
        };
        let src = get("source")?;
        let source = Source {
            sheet: uint(src.get("sheet").ok_or("A source needs \"sheet\"")?)?,
            area: match src.get("area") {
                None | Some(Json::Null) => None,
                Some(a) => Some(area_of(a)?),
            },
            name: match src.get("name") {
                None | Some(Json::Null) => None,
                Some(s) => Some(string(s)?),
            },
        };
        let mut fields = Vec::new();
        if let Some(Json::Arr(fs)) = j.get("fields") {
            for f in fs {
                let sort = match f.get("sort") {
                    None | Some(Json::Null) => Sort::Manual,
                    Some(Json::Str(s)) if s == "manual" => Sort::Manual,
                    Some(Json::Str(s)) if s == "ascending" => Sort::Ascending,
                    Some(Json::Str(s)) if s == "descending" => Sort::Descending,
                    _ => return Err("\"sort\" is manual, ascending or descending".into()),
                };
                let items = match f.get("items") {
                    Some(Json::Arr(a)) => a.iter().map(Item::from_json).collect::<Result<_, _>>()?,
                    None => Vec::new(),
                    _ => return Err("\"items\" must be an array".into()),
                };
                let hidden = match f.get("hidden") {
                    Some(h) => indexes(h)?.into_iter().map(|i| i as u32).collect(),
                    None => Vec::new(),
                };
                fields.push(Field { name: string(f.get("name").ok_or("A field needs \"name\"")?)?, sort, items, hidden });
            }
        }
        let idx = |k: &str| match j.get(k) {
            None => Ok(Vec::new()),
            Some(v) => indexes(v),
        };
        let mut values = Vec::new();
        if let Some(Json::Arr(vs)) = j.get("values") {
            for v in vs {
                values.push(ValueField {
                    field: uint(v.get("field").ok_or("A value needs \"field\"")?)? as usize,
                    summary: match v.get("summary") {
                        None => Summary::Sum,
                        Some(Json::Str(s)) => Summary::from_xml(s).ok_or_else(|| format!("Unknown summary {s}"))?,
                        _ => return Err("\"summary\" must be a string".into()),
                    },
                    name: match v.get("name") {
                        Some(Json::Str(s)) => s.clone(),
                        _ => String::new(),
                    },
                    format: match v.get("format") {
                        Some(Json::Str(s)) => Some(s.clone()),
                        _ => None,
                    },
                });
            }
        }
        let flag = |k: &str, d: bool| match j.get(k) {
            Some(Json::Bool(b)) => *b,
            _ => d,
        };
        let mut p = Pivot::new(&name, sheet, anchor, source);
        p.fields = fields;
        p.rows = idx("rows")?;
        p.cols = idx("cols")?;
        p.pages = idx("pages")?;
        p.values = values;
        p.grand_row = flag("grand_row", true);
        p.grand_col = flag("grand_col", true);
        p.subtotals = flag("subtotals", true);
        p.editable = flag("editable", true);
        p.layout = match j.get("layout") {
            Some(Json::Str(s)) if s == "tabular" => Layout::Tabular,
            _ => Layout::Compact,
        };
        p.file = match j.get("file") {
            Some(Json::Str(s)) => Some(s.clone()),
            _ => None,
        };
        if let Some(t) = j.get("table").filter(|t| **t != Json::Null) {
            p.table = area_of(t)?;
        }
        p.filters = match j.get("filters") {
            None | Some(Json::Null) => None,
            Some(a) => Some(area_of(a)?),
        };
        // A value with no caption gets Excel's default.
        for i in 0..p.values.len() {
            if p.values[i].name.is_empty() {
                let (f, s) = (p.values[i].field, p.values[i].summary);
                let base = format!("{} of {}", s.label(), p.fields.get(f).map(|f| f.name.as_str()).unwrap_or(""));
                p.values[i].name = p.unique_value_name(&base, Some(i));
            }
        }
        Ok(p)
    }
}

pub(crate) fn uint(v: &Json) -> Result<u32, String> {
    match v {
        Json::Num(n) if n.fract() == 0.0 && *n >= 0.0 && *n <= u32::MAX as f64 => Ok(*n as u32),
        _ => Err("Expected a whole number from 0".into()),
    }
}

pub(crate) fn string(v: &Json) -> Result<String, String> {
    match v {
        Json::Str(s) => Ok(s.clone()),
        _ => Err("Expected a string".into()),
    }
}

fn indexes(v: &Json) -> Result<Vec<usize>, String> {
    match v {
        Json::Arr(a) => a.iter().map(|x| uint(x).map(|n| n as usize)).collect(),
        _ => Err("Expected an array of indexes".into()),
    }
}

pub(crate) fn area_of(v: &Json) -> Result<Area, String> {
    match v {
        Json::Arr(a) if a.len() == 4 => {
            let (r0, c0, r1, c1) = (uint(&a[0])?, uint(&a[1])?, uint(&a[2])?, uint(&a[3])?);
            Ok((r0.min(r1), c0.min(c1), r0.max(r1), c0.max(c1)))
        }
        _ => Err("An area is [first row, first col, last row, last col]".into()),
    }
}

/// A list of pivots as a JSON array (saving with the sheet).
pub fn list_to_json(list: &[Pivot]) -> String {
    format!("[{}]", list.iter().map(Pivot::to_json).collect::<Vec<_>>().join(","))
}

pub fn list_from_json(text: &str) -> Result<Vec<Pivot>, String> {
    match Json::parse(text)? {
        Json::Arr(items) => items.iter().map(Pivot::from_value).collect(),
        _ => Err("Expected an array of PivotTables".into()),
    }
}

impl Workbook {
    /// The labels a pivot shows for each field's items, in item order.
    pub fn pivot_labels(&self, sheet: u32, name: &str) -> Result<Vec<Vec<String>>, String> {
        let p = self.pivot(sheet, name).ok_or_else(|| format!("No PivotTable called {name}"))?;
        // A field's format comes from its source column; without one, labels are plain.
        let formats = compute::read_source(self, p).map(|d| d.formats).unwrap_or_default();
        Ok(p.fields.iter().enumerate().map(|(i, f)| f.items.iter().map(|it| compute::label_text(it, formats.get(i).and_then(|x| x.as_deref()))).collect()).collect())
    }

    /// Excel's "current region": the block of cells around (row, col) bounded
    /// by empty rows and columns. A lone empty cell is its own region.
    pub fn current_region(&self, sheet: u32, row: u32, col: u32) -> Area {
        use std::collections::HashSet;
        let filled: HashSet<(u32, u32)> = self.inputs().filter(|(k, i)| k.0 == sheet && !i.is_empty()).map(|(k, _)| (k.1, k.2)).collect();
        let (mut r0, mut c0, mut r1, mut c1) = (row, col, row, col);
        // Grow while any cell touching the edge (diagonals included) has something in it.
        loop {
            let any = |r: u32, c: u32| filled.contains(&(r, c));
            let row_has = |r: u32, a: u32, b: u32| (a..=b).any(|c| any(r, c));
            let col_has = |c: u32, a: u32, b: u32| (a..=b).any(|r| any(r, c));
            let (lo_c, hi_c) = (c0.saturating_sub(1), (c1 + 1).min(crate::parse::MAX_COLS - 1));
            let (lo_r, hi_r) = (r0.saturating_sub(1), (r1 + 1).min(crate::parse::MAX_ROWS - 1));
            let mut grew = false;
            if r0 > 0 && row_has(r0 - 1, lo_c, hi_c) {
                r0 -= 1;
                grew = true;
            }
            if r1 + 1 < crate::parse::MAX_ROWS && row_has(r1 + 1, lo_c, hi_c) {
                r1 += 1;
                grew = true;
            }
            if c0 > 0 && col_has(c0 - 1, lo_r, hi_r) {
                c0 -= 1;
                grew = true;
            }
            if c1 + 1 < crate::parse::MAX_COLS && col_has(c1 + 1, lo_r, hi_r) {
                c1 += 1;
                grew = true;
            }
            if !grew {
                return (r0, c0, r1, c1);
            }
        }
    }
}
