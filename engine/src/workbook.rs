//! Sheets, cells, the dependency graph and incremental recalculation.
//!
//! Cells are keyed by (sheet id, row, col). Sheet ids are stable for a
//! sheet's life and never reused, so references survive renames and
//! reordering. Formulas may read cells on any sheet.
//!
//! When cells change, the engine collects everything downstream of them (the
//! "dirty" set) and recalculates it in dependency order with an iterative
//! Tarjan pass (see `recalc`), so chains of any length are safe. Cells in a
//! cycle become #CIRC!; cells merely reading a cycle are evaluated normally,
//! so IFERROR can catch it.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use crate::eval::{eval, is_function, Sheet};
use crate::numfmt::{Formatted, NumFmt, SystemDate};
use crate::parse::{adjust_refs, parse_formula_in, parse_formula_tabs, rewrite_sheet_refs, shift_formula, Axis, CellRef, Expr, StructEdit, MAX_COLS, MAX_ROWS};
use crate::style::Style;
use crate::value::{literal_with_format, ErrorKind, Value};

/// (sheet id, row, col), zero-based.
pub type Key = (u32, u32, u32);

/// A rectangle of cells on one sheet: (first row, first col, last row, last col), zero-based, inclusive.
pub type Area = (u32, u32, u32, u32);

/// Whether two areas share a cell.
pub fn areas_overlap(a: Area, b: Area) -> bool {
    a.0 <= b.2 && b.0 <= a.2 && a.1 <= b.3 && b.1 <= a.3
}

/// Merged areas as Excel accepts them: corners in order, more than one cell,
/// and no two overlapping (the first of an overlapping pair wins). Sorted by
/// top-left corner. Import uses this too, so a file's merges and the
/// workbook's compare equal until someone changes them.
pub fn normalize_merges(list: &[Area]) -> Vec<Area> {
    let mut items: Vec<(usize, Area)> = list
        .iter()
        .map(|&(r0, c0, r1, c1)| (r0.min(r1), c0.min(c1), r0.max(r1), c0.max(c1)))
        .filter(|a| a.0 != a.2 || a.1 != a.3)
        .enumerate()
        .collect();
    // "First wins" follows the given order, so settle overlaps in that order.
    // A sweep down the rows keeps this near-linear for the usual small merges.
    let mut by_top = items.clone();
    by_top.sort_by_key(|&(i, a)| (a.0, i));
    let mut dropped = vec![false; items.len()];
    let mut open: Vec<(usize, Area)> = Vec::new();
    for &(i, a) in &by_top {
        open.retain(|(_, o)| o.2 >= a.0);
        for &(j, o) in &open {
            if areas_overlap(a, o) {
                // Whichever came later in the list goes.
                let later = i.max(j);
                dropped[later] = true;
            }
        }
        open.push((i, a));
    }
    // A merge dropped for clashing with one that was itself dropped is
    // still out; files with overlapping merges are corrupt anyway.
    items.retain(|(i, _)| !dropped[*i]);
    let mut out: Vec<Area> = items.into_iter().map(|(_, a)| a).collect();
    out.sort_unstable();
    out
}

struct Cell {
    input: String,
    expr: Option<Expr>,
    value: Value,
    points: Vec<Key>,
    ranges: Vec<(CellRef, CellRef)>,
    /// The formula uses a defined name (known or not): it's read again when
    /// names change, or rows and columns move what a name refers to.
    named: bool,
}

#[derive(Clone, Debug, PartialEq)]
pub struct SheetInfo {
    pub id: u32,
    pub name: String,
}

pub struct Workbook {
    /// Sheets in tab order.
    sheets: Vec<SheetInfo>,
    next_sheet_id: u32,
    cells: HashMap<Key, Cell>,
    /// For each cell, the formula cells that reference it directly.
    rdeps: HashMap<Key, HashSet<Key>>,
    ranges: RangeIndex,
    formats: Formats,
    /// Number format per cell, by id into `formats`. Absent means General.
    /// Kept separately from contents: clearing a cell keeps its format, as in Excel.
    cell_fmt: HashMap<Key, u32>,
    /// Font, fill, border and alignment per cell, by id into `style_table`.
    /// Absent means the default look. Kept apart from contents, like formats.
    cell_style: HashMap<Key, u32>,
    style_table: Vec<Style>,
    style_ids: HashMap<String, u32>,
    /// Rows and columns inserted or deleted since the workbook was loaded, in
    /// order, so export can match cells to where they were in the file.
    structure_log: Vec<StructEdit>,
    /// Sizes set on each sheet's rows and columns: column widths in Excel's
    /// units (characters plus padding), row heights in points.
    sizes: HashMap<(u32, Axis), BTreeMap<u32, f64>>,
    /// Hidden rows and columns.
    hidden: HashMap<(u32, Axis), BTreeSet<u32>>,
    /// Each sheet's default column width and row height, where the file set one.
    default_sizes: HashMap<(u32, Axis), f64>,
    /// The result the opened file saved for each formula xlsx-base can't
    /// calculate (it uses a function xlsx-base lacks), shown in place of #NAME?
    /// until a cell the formula reads changes.
    saved: HashMap<Key, Value>,
    /// Formulas whose saved result went out of date that way, so the grid can
    /// say why they now show #NAME?.
    stale: HashSet<Key>,
    /// Merged areas per sheet, as `normalize_merges` leaves them.
    merges: HashMap<u32, Vec<Area>>,
    /// Frozen panes per sheet: (rows, columns) pinned at the top and left.
    frozen: HashMap<u32, (u32, u32)>,
    /// Data validation rules and the defined names their lists use (see `validation`).
    pub(crate) validation: crate::validation::Validations,
    /// Conditional formats per sheet (see `cf`).
    pub(crate) cond: crate::cf::CondFormats,
    /// Charts and other drawing objects (`chart.rs`).
    charts: crate::chart::Charts,
    /// Pivot tables (`pivot.rs`), whose output is ordinary cells.
    pub(crate) pivots: Vec<crate::pivot::Pivot>,
    /// Tables from the opened file (see `structured`), for structured references.
    tables: Vec<crate::structured::Table>,
    /// AutoFilters by sheet (see `filter`).
    pub(crate) filters: HashMap<u32, crate::filter::AutoFilter>,
    /// Formulas Excel calls volatile (TODAY, NOW, OFFSET, INDIRECT): they
    /// recalculate after every edit, after everything else, since what they
    /// read isn't known until they run.
    volatile: HashSet<Key>,
    /// The date and time now as a serial, for TODAY and NOW (set by the grid).
    clock: f64,
    /// Rows and columns, from A1, that have held a cell on any sheet (see
    /// `Sheet::extent`). Only grows: an overestimate costs a little time when
    /// reading whole columns, never a wrong result.
    extent: (u32, u32),
    /// Whether days count from 1904 (a setting of the file; see `numfmt::date1904`).
    date1904: bool,
    /// The cell whose formula is being evaluated (ROW(), INDIRECT("A1")).
    current: std::cell::Cell<Option<Key>>,
}

/// Merges after an insert or delete on their sheet: they move, grow and
/// shrink as ranges do, and one left a single cell is no merge.
pub fn moved_merges(list: &[Area], e: &StructEdit) -> Vec<Area> {
    normalize_merges(&list.iter().filter_map(|&(r0, c0, r1, c1)| e.map_area(r0, c0, r1, c1)).collect::<Vec<_>>())
}

/// A frozen pane (rows, cols) after an insert or delete on its sheet. The
/// freeze line stays with its cells: lines inserted above it are frozen too,
/// and deleting frozen lines unfreezes that many.
pub fn moved_frozen((rows, cols): (u32, u32), e: &StructEdit) -> (u32, u32) {
    let n = if e.axis == Axis::Rows { rows } else { cols };
    let n = if n == 0 { 0 } else { e.map_span(0, n - 1).map_or(0, |(_, hi)| hi + 1) };
    if e.axis == Axis::Rows {
        (n, cols)
    } else {
        (rows, n)
    }
}

/// While saved results are in play, the cells a recalculation actually
/// changed, so a formula with a saved result can tell whether what it reads
/// changed (retyping the same value changes nothing).
#[derive(Default)]
struct Changes {
    changed: HashSet<Key>,
    /// Each seed's value before the edit; None for a formula that was only
    /// rewritten (moved, or a sheet it names renamed), whose value stands.
    before: HashMap<Key, Option<Value>>,
}

impl Default for Workbook {
    fn default() -> Self {
        Workbook {
            sheets: vec![SheetInfo { id: 0, name: "Sheet1".into() }],
            next_sheet_id: 1,
            cells: HashMap::new(),
            rdeps: HashMap::new(),
            ranges: RangeIndex::default(),
            formats: Formats::default(),
            cell_fmt: HashMap::new(),
            cell_style: HashMap::new(),
            style_table: vec![Style::default()],
            style_ids: HashMap::from([(Style::default().to_json(), 0)]),
            structure_log: Vec::new(),
            sizes: HashMap::new(),
            hidden: HashMap::new(),
            default_sizes: HashMap::new(),
            saved: HashMap::new(),
            stale: HashSet::new(),
            merges: HashMap::new(),
            frozen: HashMap::new(),
            validation: Default::default(),
            cond: Default::default(),
            charts: Default::default(),
            pivots: Vec::new(),
            filters: HashMap::new(),
            extent: (0, 0),
            date1904: false,
            tables: Vec::new(),
            volatile: HashSet::new(),
            clock: 0.0,
            current: std::cell::Cell::new(None),
        }
    }
}

/// Format codes, each stored and parsed once and shared by every cell using it.
struct Formats {
    codes: Vec<String>,
    parsed: Vec<NumFmt>,
    /// Built-in 14 and 22, which show as the viewer's short date (`numfmt::SystemDate`).
    system: Vec<Option<SystemDate>>,
    ids: HashMap<String, u32>,
}

impl Default for Formats {
    fn default() -> Self {
        let mut f = Formats { codes: Vec::new(), parsed: Vec::new(), system: Vec::new(), ids: HashMap::new() };
        f.id("General");
        f
    }
}

impl Formats {
    fn id(&mut self, code: &str) -> u32 {
        let code = if code.trim().is_empty() || code.trim().eq_ignore_ascii_case("general") { "General" } else { code };
        if let Some(id) = self.ids.get(code) {
            return *id;
        }
        let id = self.codes.len() as u32;
        self.codes.push(code.to_string());
        self.parsed.push(NumFmt::parse(code));
        self.system.push(SystemDate::of(code));
        self.ids.insert(code.to_string(), id);
        id
    }
}

/// Functions whose results are counts or lengths, so a formula using them
/// doesn't take on the format of the cells it reads.
const COUNTING: [&str; 7] = ["COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "LEN", "ISNUMBER", "ISTEXT"];

/// Characters Excel doesn't allow in sheet names.
const BAD_SHEET_CHARS: [char; 7] = ['[', ']', ':', '*', '?', '/', '\\'];

/// First row, last row, and the formula reading them.
type RowSpan = (u32, u32, Key);

/// Finds the formulas whose ranges cover a cell. Ranges are bucketed by
/// (sheet, column), so a lookup only scans ranges in that cell's column; very
/// wide ranges go in a short list that is always scanned.
#[derive(Default)]
struct RangeIndex {
    by_col: HashMap<(u32, u32), Vec<RowSpan>>,
    wide: Vec<(CellRef, CellRef, Key)>,
}

const WIDE_COLS: u32 = 256;

impl RangeIndex {
    fn add(&mut self, owner: Key, a: CellRef, b: CellRef) {
        if b.col - a.col + 1 > WIDE_COLS {
            self.wide.push((a, b, owner));
        } else {
            for c in a.col..=b.col {
                self.by_col.entry((a.sheet, c)).or_default().push((a.row, b.row, owner));
            }
        }
    }

    fn remove(&mut self, owner: Key, ranges: &[(CellRef, CellRef)]) {
        for (a, b) in ranges {
            if b.col - a.col + 1 > WIDE_COLS {
                self.wide.retain(|e| e.2 != owner);
                continue;
            }
            for c in a.col..=b.col {
                if let Some(v) = self.by_col.get_mut(&(a.sheet, c)) {
                    v.retain(|e| e.2 != owner);
                    if v.is_empty() {
                        self.by_col.remove(&(a.sheet, c));
                    }
                }
            }
        }
    }
}

impl Sheet for Workbook {
    fn value(&self, sheet: u32, row: u32, col: u32) -> Value {
        self.cells.get(&(sheet, row, col)).map(|c| c.value.clone()).unwrap_or(Value::Empty)
    }

    fn value_ref(&self, sheet: u32, row: u32, col: u32) -> Option<&Value> {
        self.cells.get(&(sheet, row, col)).map(|c| &c.value)
    }

    fn now(&self) -> f64 {
        // The grid's clock is a 1900-system serial.
        if self.date1904 {
            self.clock - crate::numfmt::DAYS_1900_TO_1904
        } else {
            self.clock
        }
    }

    fn current(&self) -> Option<Key> {
        self.current.get()
    }

    fn sheet_named(&self, name: &str) -> Option<u32> {
        self.sheet_id(name)
    }

    fn row_hidden(&self, sheet: u32, row: u32) -> (bool, bool) {
        let in_filtered_table = || {
            self.is_hidden(sheet, Axis::Rows, row)
                && self.tables.iter().any(|t| t.sheet == sheet && t.filtered && t.area.0 < row && row <= t.area.2)
        };
        let filtered = self.filtered_rows(sheet).contains(&row) || in_filtered_table();
        (!filtered && self.is_hidden(sheet, Axis::Rows, row), filtered)
    }

    fn extent(&self) -> (u32, u32) {
        self.extent
    }

    fn is_subtotal(&self, sheet: u32, row: u32, col: u32) -> bool {
        self.cells.get(&(sheet, row, col)).and_then(|c| c.expr.as_ref()).is_some_and(|e| calls(e, "SUBTOTAL"))
    }
}

/// Whether an expression calls the function `name` anywhere in it.
fn calls(e: &Expr, name: &str) -> bool {
    match e {
        Expr::Call(n, args) => n == name || args.iter().any(|a| calls(a, name)),
        Expr::Neg(x) | Expr::Percent(x) => calls(x, name),
        Expr::Bin(_, a, b) => calls(a, name) || calls(b, name),
        _ => false,
    }
}

/// Functions recalculated after every change (Excel's volatile ones, and SUBTOTAL).
fn is_volatile(e: &Expr) -> bool {
    // SUBTOTAL too: hiding rows changes it without changing any cell.
    ["TODAY", "NOW", "OFFSET", "INDIRECT", "SUBTOTAL"].iter().any(|f| calls(e, f))
}

impl Workbook {
    pub fn new() -> Self {
        Self::default()
    }

    /// An empty workbook with these sheets, given ids 0, 1, 2… in order.
    /// Names are taken as they are (they come from a file or a saved state).
    pub fn with_sheets(names: &[String]) -> Self {
        Self::with_sheet_infos(names.iter().enumerate().map(|(i, n)| SheetInfo { id: i as u32, name: n.clone() }).collect())
    }

    /// An empty workbook with exactly these sheets, ids included (restoring a
    /// saved state). Falls back to one "Sheet1" if the list is empty.
    pub fn with_sheet_infos(sheets: Vec<SheetInfo>) -> Self {
        let mut wb = Workbook::default();
        if !sheets.is_empty() {
            wb.next_sheet_id = sheets.iter().map(|s| s.id).max().unwrap_or(0) + 1;
            wb.sheets = sheets;
        }
        wb
    }

    // ---- Sheets ----------------------------------------------------------

    /// Sheets in tab order.
    pub fn sheets(&self) -> &[SheetInfo] {
        &self.sheets
    }

    /// A sheet's id by name, ignoring case as Excel does.
    pub fn sheet_id(&self, name: &str) -> Option<u32> {
        self.sheets.iter().find(|s| s.name.eq_ignore_ascii_case(name)).map(|s| s.id)
    }

    fn sheet_name(&self, id: u32) -> Option<&str> {
        self.sheets.iter().find(|s| s.id == id).map(|s| s.name.as_str())
    }

    /// Check a name against Excel's rules (and other sheets, except `except`).
    fn check_name(&self, name: &str, except: Option<u32>) -> Result<(), String> {
        if name.trim().is_empty() {
            return Err("A sheet name can't be blank".into());
        }
        if name.chars().count() > 31 {
            return Err("A sheet name can be at most 31 characters".into());
        }
        if name.contains(BAD_SHEET_CHARS) {
            return Err("A sheet name can't contain [ ] : * ? / \\".into());
        }
        if name.starts_with('\'') || name.ends_with('\'') {
            return Err("A sheet name can't start or end with an apostrophe".into());
        }
        if name.eq_ignore_ascii_case("History") {
            return Err("\"History\" is reserved by Excel".into());
        }
        match self.sheet_id(name) {
            Some(id) if Some(id) != except => Err(format!("There's already a sheet called {name}")),
            _ => Ok(()),
        }
    }

    /// Add a sheet at the end. Returns its id.
    pub fn add_sheet(&mut self, name: &str) -> Result<u32, String> {
        self.check_name(name, None)?;
        let id = self.next_sheet_id;
        self.next_sheet_id += 1;
        self.sheets.push(SheetInfo { id, name: name.to_string() });
        Ok(id)
    }

    /// The id the next added sheet gets. Ids are never reused.
    pub fn next_sheet_id(&self) -> u32 {
        self.next_sheet_id
    }

    /// Never hand out ids below `next` (restoring a workbook whose
    /// highest-id sheets were deleted: their ids stay taken).
    pub fn reserve_sheet_ids(&mut self, next: u32) {
        self.next_sheet_id = self.next_sheet_id.max(next);
    }

    /// A name not yet used: "Sheet2", "Sheet3", …
    pub fn unused_sheet_name(&self) -> String {
        (1..).map(|n| format!("Sheet{n}")).find(|n| self.sheet_id(n).is_none()).expect("a free name")
    }

    /// Rename a sheet, rewriting formulas that refer to it by name.
    /// Returns the cells whose formulas changed.
    pub fn rename_sheet(&mut self, id: u32, name: &str) -> Result<Vec<(Key, Value)>, String> {
        self.check_name(name, Some(id))?;
        let old = self.sheet_name(id).ok_or("No such sheet")?.to_string();
        let readers = self.formulas_reading(id);
        self.sheets.iter_mut().find(|s| s.id == id).expect("sheet").name = name.to_string();
        crate::validation::on_rename(self, &old, name);
        self.cond.rename_sheet(&old, Some(name));
        self.charts.sheet_renamed(id, &old, Some(name));
        let entries: Vec<(Key, String)> = readers
            .into_iter()
            .filter_map(|k| {
                let input = &self.cells[&k].input;
                let new = rewrite_sheet_refs(input, &old, Some(name));
                (new != *input).then_some((k, new))
            })
            .collect();
        let mut out = self.set_keys(&entries, false, Some(&HashSet::new()));
        out.extend(self.refresh_named());
        Ok(out)
    }

    /// Delete a sheet and its cells. Formulas elsewhere that read it get #REF!
    /// in place of those references, as in Excel. The last sheet can't go.
    pub fn delete_sheet(&mut self, id: u32) -> Result<Vec<(Key, Value)>, String> {
        if self.sheets.len() <= 1 {
            return Err("A workbook needs at least one sheet".into());
        }
        let name = self.sheet_name(id).ok_or("No such sheet")?.to_string();
        let readers: Vec<Key> = self.formulas_reading(id).into_iter().filter(|k| k.0 != id).collect();
        let own: Vec<Key> = self.cells.keys().filter(|k| k.0 == id).copied().collect();
        // Rewrite the readers while the name still resolves, then drop the sheet.
        let rewritten: Vec<(Key, String)> = readers
            .iter()
            .map(|k| (*k, rewrite_sheet_refs(&self.cells[k].input, &name, None)))
            .collect();
        for k in &own {
            self.detach(*k);
            self.cells.remove(k);
        }
        self.cell_fmt.retain(|k, _| k.0 != id);
        self.saved.retain(|k, _| k.0 != id);
        self.stale.retain(|k| k.0 != id);
        self.cell_style.retain(|k, _| k.0 != id);
        for axis in [Axis::Rows, Axis::Cols] {
            self.sizes.remove(&(id, axis));
            self.hidden.remove(&(id, axis));
            self.default_sizes.remove(&(id, axis));
        }
        self.merges.remove(&id);
        self.frozen.remove(&id);
        self.filters.remove(&id);
        self.tables.retain(|t| t.sheet != id);
        crate::validation::on_delete_sheet(self, id, &name);
        self.cond.remove_sheet(id);
        self.cond.rename_sheet(&name, None);
        self.charts.sheet_renamed(id, &name, None);
        self.pivots_sheet_deleted(id);
        self.sheets.retain(|s| s.id != id);
        let reshaped: HashSet<Key> = readers.iter().copied().collect();
        let mut changes = self.set_keys(&rewritten, false, Some(&reshaped));
        changes.extend(self.refresh_named());
        changes.retain(|(k, _)| k.0 != id);
        Ok(changes)
    }

    /// Move a sheet to position `to` in the tab order.
    pub fn move_sheet(&mut self, id: u32, to: usize) -> Result<(), String> {
        let from = self.sheets.iter().position(|s| s.id == id).ok_or("No such sheet")?;
        let sheet = self.sheets.remove(from);
        self.sheets.insert(to.min(self.sheets.len()), sheet);
        Ok(())
    }

    /// Charts and other drawing objects on every sheet.
    pub fn charts(&self) -> &crate::chart::Charts {
        &self.charts
    }

    pub fn charts_mut(&mut self) -> &mut crate::chart::Charts {
        &mut self.charts
    }

    // ---- Column widths, row heights, hidden lines --------------------------

    /// Excel's default column width: 8.43 characters, which is 64 pixels.
    pub const DEFAULT_COL_WIDTH: f64 = 9.140625;
    /// Excel's default row height in points (20 pixels).
    pub const DEFAULT_ROW_HEIGHT: f64 = 15.0;

    /// Set or clear (None) sizes: column widths in Excel's units, row heights in points.
    pub fn set_sizes(&mut self, sheet: u32, axis: Axis, sizes: &[(u32, Option<f64>)]) {
        let m = self.sizes.entry((sheet, axis)).or_default();
        for &(i, v) in sizes {
            match v {
                Some(v) if v.is_finite() && v >= 0.0 => {
                    m.insert(i, v);
                }
                _ => {
                    m.remove(&i);
                }
            }
        }
    }

    pub fn size(&self, sheet: u32, axis: Axis, i: u32) -> Option<f64> {
        self.sizes.get(&(sheet, axis)).and_then(|m| m.get(&i).copied())
    }

    /// Set sizes as runs of equal size: (first, last, size).
    pub fn size_runs(&self, sheet: u32, axis: Axis) -> Vec<(u32, u32, f64)> {
        let mut runs: Vec<(u32, u32, f64)> = Vec::new();
        for (&i, &v) in self.sizes.get(&(sheet, axis)).into_iter().flatten() {
            match runs.last_mut() {
                Some(last) if last.1 + 1 == i && last.2 == v => last.1 = i,
                _ => runs.push((i, i, v)),
            }
        }
        runs
    }

    pub fn default_size(&self, sheet: u32, axis: Axis) -> f64 {
        self.default_sizes.get(&(sheet, axis)).copied().unwrap_or(match axis {
            Axis::Cols => Self::DEFAULT_COL_WIDTH,
            Axis::Rows => Self::DEFAULT_ROW_HEIGHT,
        })
    }

    pub fn set_default_size(&mut self, sheet: u32, axis: Axis, v: f64) {
        self.default_sizes.insert((sheet, axis), v);
    }

    /// Hide or show rows or columns.
    pub fn set_hidden(&mut self, sheet: u32, axis: Axis, lines: &[(u32, bool)]) {
        let set = self.hidden.entry((sheet, axis)).or_default();
        for &(i, h) in lines {
            if h {
                set.insert(i);
            } else {
                set.remove(&i);
            }
        }
    }

    pub fn is_hidden(&self, sheet: u32, axis: Axis, i: u32) -> bool {
        self.hidden.get(&(sheet, axis)).is_some_and(|s| s.contains(&i))
    }

    /// Hidden rows or columns, in order.
    pub fn hidden_lines(&self, sheet: u32, axis: Axis) -> Vec<u32> {
        self.hidden.get(&(sheet, axis)).map(|s| s.iter().copied().collect()).unwrap_or_default()
    }

    pub fn set_col_widths(&mut self, sheet: u32, widths: &[(u32, Option<f64>)]) {
        self.set_sizes(sheet, Axis::Cols, widths);
    }

    pub fn col_width(&self, sheet: u32, col: u32) -> Option<f64> {
        self.size(sheet, Axis::Cols, col)
    }

    pub fn col_width_runs(&self, sheet: u32) -> Vec<(u32, u32, f64)> {
        self.size_runs(sheet, Axis::Cols)
    }

    pub fn default_col_width(&self, sheet: u32) -> f64 {
        self.default_size(sheet, Axis::Cols)
    }

    pub fn set_default_col_width(&mut self, sheet: u32, w: f64) {
        self.set_default_size(sheet, Axis::Cols, w);
    }

    // ---- Merged cells and frozen panes -------------------------------------

    /// Replace a sheet's merged areas (restoring a file's or a saved state's).
    pub fn set_merges(&mut self, sheet: u32, list: &[Area]) {
        let list = normalize_merges(list);
        if list.is_empty() {
            self.merges.remove(&sheet);
        } else {
            self.merges.insert(sheet, list);
        }
    }

    /// A sheet's merged areas, sorted by top-left corner.
    pub fn merges(&self, sheet: u32) -> &[Area] {
        self.merges.get(&sheet).map(Vec::as_slice).unwrap_or(&[])
    }

    /// The merged area covering a cell, if any.
    pub fn merge_at(&self, sheet: u32, row: u32, col: u32) -> Option<Area> {
        self.merges(sheet).iter().copied().find(|&a| areas_overlap(a, (row, col, row, col)))
    }

    /// Merge an area into one cell. Merges it overlaps are replaced, as when
    /// Excel merges a selection that takes them in. The cells keep their
    /// contents: Excel keeps only the top-left value, and the caller clears
    /// the rest so the clearing can be undone.
    pub fn merge(&mut self, sheet: u32, area: Area) -> Result<(), String> {
        let (r0, c0, r1, c1) = area;
        let area = (r0.min(r1), c0.min(c1), r0.max(r1), c0.max(c1));
        if area.0 == area.2 && area.1 == area.3 {
            return Err("Select more than one cell to merge".into());
        }
        if area.2 >= MAX_ROWS || area.3 >= MAX_COLS {
            return Err("That area is outside the sheet".into());
        }
        let mut list: Vec<Area> = self.merges(sheet).iter().copied().filter(|&m| !areas_overlap(m, area)).collect();
        list.push(area);
        self.set_merges(sheet, &list);
        Ok(())
    }

    /// Unmerge every merged area that shares a cell with `area`. Returns how many went.
    pub fn unmerge(&mut self, sheet: u32, area: Area) -> usize {
        let before = self.merges(sheet).to_vec();
        let kept: Vec<Area> = before.iter().copied().filter(|&m| !areas_overlap(m, area)).collect();
        let gone = before.len() - kept.len();
        self.set_merges(sheet, &kept);
        gone
    }

    /// Freeze the top `rows` rows and left `cols` columns; (0, 0) unfreezes.
    pub fn set_frozen(&mut self, sheet: u32, rows: u32, cols: u32) {
        let (rows, cols) = (rows.min(MAX_ROWS - 1), cols.min(MAX_COLS - 1));
        if rows == 0 && cols == 0 {
            self.frozen.remove(&sheet);
        } else {
            self.frozen.insert(sheet, (rows, cols));
        }
    }

    /// (rows, columns) frozen on a sheet; (0, 0) when nothing is.
    pub fn frozen(&self, sheet: u32) -> (u32, u32) {
        self.frozen.get(&sheet).copied().unwrap_or((0, 0))
    }

    // ---- Rows and columns ------------------------------------------------

    /// Insert `count` empty rows before row `at` (zero-based).
    pub fn insert_rows(&mut self, sheet: u32, at: u32, count: u32) -> Result<Vec<(Key, Value)>, String> {
        self.restructure(StructEdit { sheet, axis: Axis::Rows, at, count, insert: true })
    }

    /// Delete rows `at..at + count`.
    pub fn delete_rows(&mut self, sheet: u32, at: u32, count: u32) -> Result<Vec<(Key, Value)>, String> {
        self.restructure(StructEdit { sheet, axis: Axis::Rows, at, count, insert: false })
    }

    /// Insert `count` empty columns before column `at` (zero-based).
    pub fn insert_cols(&mut self, sheet: u32, at: u32, count: u32) -> Result<Vec<(Key, Value)>, String> {
        self.restructure(StructEdit { sheet, axis: Axis::Cols, at, count, insert: true })
    }

    /// Delete columns `at..at + count`.
    pub fn delete_cols(&mut self, sheet: u32, at: u32, count: u32) -> Result<Vec<(Key, Value)>, String> {
        self.restructure(StructEdit { sheet, axis: Axis::Cols, at, count, insert: false })
    }

    /// Inserts and deletes since loading, oldest first.
    pub fn structure_log(&self) -> &[StructEdit] {
        &self.structure_log
    }

    /// Restore the log saved alongside a workbook's cells (after a reload),
    /// without applying it: the cells are already where it put them.
    pub fn set_structure_log(&mut self, log: Vec<StructEdit>) {
        self.structure_log = log;
    }

    /// Move cells and formats for an insert or delete, and rewrite every
    /// formula that refers to the moved cells, on any sheet. Returns every
    /// cell whose value may have changed, including the cells left empty.
    pub fn restructure(&mut self, e: StructEdit) -> Result<Vec<(Key, Value)>, String> {
        self.restructure_with(e, true)
    }

    /// An insert or delete that only moves things: inserted lines don't copy
    /// their neighbours' formats and styles. Operations from someone else
    /// apply this way, because what they copied arrives with them, settled
    /// (see `ops::apply_settled`); copying again here could copy something
    /// else, if the neighbour was being reformatted at the same moment.
    pub fn restructure_moving_only(&mut self, e: StructEdit) -> Result<Vec<(Key, Value)>, String> {
        self.restructure_with(e, false)
    }

    fn restructure_with(&mut self, e: StructEdit, copy_formats: bool) -> Result<Vec<(Key, Value)>, String> {
        if self.sheet_name(e.sheet).is_none() {
            return Err("No such sheet".into());
        }
        let (limit, what) = match e.axis {
            Axis::Rows => (MAX_ROWS, "rows"),
            Axis::Cols => (MAX_COLS, "columns"),
        };
        if e.count == 0 || e.at >= limit || e.count > limit - e.at {
            return Err(format!("Those {what} are outside the sheet"));
        }
        let index = |k: &Key| match e.axis {
            Axis::Rows => k.1,
            Axis::Cols => k.2,
        };
        // Excel refuses an insert that would push content off the sheet.
        if e.insert && self.cells.keys().any(|k| k.0 == e.sheet && index(k) >= limit - e.count) {
            return Err(format!("There's content in the last {what}, so there's no room to insert"));
        }

        // Every cell's new place and input. A cell left behind is emptied unless
        // another moves into its place; formulas are rewritten in place.
        let mut planned: HashMap<Key, String> = HashMap::new();
        // Formulas that will read different cells, not just the same cells at
        // new addresses: a saved result for them (or anything reading them) is out of date.
        let mut reshaped: HashSet<Key> = HashSet::new();
        {
            let resolve = |name: &str| self.sheet_id(name);
            for (k, cell) in &self.cells {
                let to = if k.0 == e.sheet { e.map_cell(k.1, k.2).map(|(r, c)| (k.0, r, c)) } else { Some(*k) };
                let input = if cell.input.starts_with('=') { adjust_refs(&cell.input, k.0, &resolve, &e) } else { cell.input.clone() };
                if let (Some(to), true) = (to, reads_reshaped(cell, &e)) {
                    reshaped.insert(to);
                }
                match to {
                    Some(to) if to == *k => {
                        if input != cell.input {
                            planned.insert(to, input);
                        }
                    }
                    Some(to) => {
                        planned.entry(*k).or_default();
                        planned.insert(to, input);
                    }
                    None => {
                        planned.entry(*k).or_default();
                    }
                }
            }
        }
        // Formats and styles move with their cells.
        let moved = |m: HashMap<Key, u32>| -> HashMap<Key, u32> {
            m.into_iter()
                .filter_map(|(k, id)| {
                    if k.0 != e.sheet {
                        return Some((k, id));
                    }
                    e.map_cell(k.1, k.2).map(|(r, c)| ((k.0, r, c), id))
                })
                .collect()
        };
        self.cell_fmt = moved(std::mem::take(&mut self.cell_fmt));
        self.cell_style = moved(std::mem::take(&mut self.cell_style));
        // Inserted lines take the formatting of the line before them (number
        // formats, fonts, fills, borders, alignment), as Excel's Insert does by
        // default ("Format Same As Above"); inserted at the top or left edge,
        // of the line after them. Cell by cell: only cells that have one.
        if e.insert && copy_formats {
            let src = if e.at > 0 { e.at - 1 } else { e.at.saturating_add(e.count) };
            let end = e.at.saturating_add(e.count).min(limit);
            for m in [&mut self.cell_fmt, &mut self.cell_style] {
                let copies: Vec<(Key, u32)> = m
                    .iter()
                    .filter(|(k, _)| k.0 == e.sheet && index(k) == src)
                    .flat_map(|(k, id)| {
                        (e.at..end).map(move |i| match e.axis {
                            Axis::Rows => ((k.0, i, k.2), *id),
                            Axis::Cols => ((k.0, k.1, i), *id),
                        })
                    })
                    .collect();
                m.extend(copies);
            }
        }
        // So do saved results.
        let remap = |k: Key| if k.0 == e.sheet { e.map_cell(k.1, k.2).map(|(r, c)| (k.0, r, c)) } else { Some(k) };
        self.saved = std::mem::take(&mut self.saved).into_iter().filter_map(|(k, v)| remap(k).map(|k| (k, v))).collect();
        self.stale = std::mem::take(&mut self.stale).into_iter().filter_map(remap).collect();
        // Sizes and hidden flags move with their rows or columns. Inserted
        // ones take the size of the one before (above, or to the left), as in
        // Excel, but aren't hidden.
        let lk = (e.sheet, e.axis);
        if let Some(m) = self.sizes.remove(&lk) {
            let before = e.at.checked_sub(1).and_then(|i| m.get(&i).copied());
            let mut moved: BTreeMap<u32, f64> = m.into_iter().filter_map(|(i, v)| e.map_index(i).map(|i| (i, v))).collect();
            if let (true, Some(v)) = (e.insert, before) {
                for i in e.at..(e.at + e.count).min(limit) {
                    moved.insert(i, v);
                }
            }
            self.sizes.insert(lk, moved);
        }
        if let Some(set) = self.hidden.remove(&lk) {
            self.hidden.insert(lk, set.into_iter().filter_map(|i| e.map_index(i)).collect());
        }
        if let Some(list) = self.merges.remove(&e.sheet) {
            self.set_merges(e.sheet, &moved_merges(&list, &e));
        }
        if let Some(f) = self.frozen.get(&e.sheet).copied() {
            let (rows, cols) = moved_frozen(f, &e);
            self.set_frozen(e.sheet, rows, cols);
        }
        // Tables move with their cells; references to columns they lose become #REF!.
        if self.tables.iter().any(|t| t.sheet == e.sheet) {
            self.tables = self.tables.iter().filter_map(|t| crate::structured::moved_table(t, &e)).collect();
        }
        // A filter moves with its range; its hidden rows already moved with the others.
        if let Some(f) = self.filters.remove(&e.sheet) {
            if let Some(moved) = crate::filter::moved_filter(&f, &e) {
                self.filters.insert(e.sheet, moved);
            }
        }
        crate::validation::on_restructure(self, &e);
        let sheets = &self.sheets;
        self.cond.restructure(&e, &|n: &str| sheets.iter().find(|s| s.name.eq_ignore_ascii_case(n)).map(|s| s.id));
        {
            // Chart series formulas follow the moved cells, like formulas in cells.
            let sheets = &self.sheets;
            let resolve = |n: &str| sheets.iter().find(|s| s.name.eq_ignore_ascii_case(n)).map(|s| s.id);
            self.charts.restructure(&e, &resolve);
        }
        self.pivots_restructured(&e);
        self.structure_log.push(e);
        // Empty the vacated cells first, so nothing briefly reads a stale neighbour.
        let mut entries: Vec<(Key, String)> = planned.into_iter().collect();
        entries.sort_by(|a, b| a.1.is_empty().cmp(&b.1.is_empty()).reverse().then(a.0.cmp(&b.0)));
        let mut out = self.set_keys(&entries, false, Some(&reshaped));
        out.extend(self.break_table_refs());
        // Names moved with their cells (validation::on_restructure); formulas using them follow.
        out.extend(self.refresh_named());
        Ok(out)
    }

    /// Formula cells that read anything on sheet `id`.
    fn formulas_reading(&self, id: u32) -> Vec<Key> {
        let mut out: Vec<Key> = self
            .cells
            .iter()
            .filter(|(_, c)| c.points.iter().any(|p| p.0 == id) || c.ranges.iter().any(|(a, _)| a.sheet == id))
            .map(|(k, _)| *k)
            .collect();
        out.sort_unstable();
        out
    }

    // ---- Cells -----------------------------------------------------------

    /// The text the cell holds, as typed (formulas normalized).
    pub fn input(&self, sheet: u32, row: u32, col: u32) -> String {
        self.cells.get(&(sheet, row, col)).map(|c| c.input.clone()).unwrap_or_default()
    }

    /// Set several cells on one sheet, then recalculate once. Returns every
    /// cell whose value may have changed, on any sheet, sorted by position.
    pub fn set(&mut self, sheet: u32, entries: &[(u32, u32, String)]) -> Vec<(Key, Value)> {
        self.set_typed(sheet, entries, false)
    }

    /// Like `set`, for entries a person typed: a cell still in General format
    /// takes the format implied by what was typed (`12%`, `$5`, a date), or for
    /// a formula, the format of the first cell it reads.
    pub fn set_typed(&mut self, sheet: u32, entries: &[(u32, u32, String)], infer_formats: bool) -> Vec<(Key, Value)> {
        let keyed: Vec<(Key, String)> = entries.iter().map(|(r, c, i)| ((sheet, *r, *c), i.clone())).collect();
        self.set_keys(&keyed, infer_formats, None)
    }

    /// Set cells and recalculate. `rewrite` is None for new contents, or for
    /// formulas only rewritten to follow a structure change or a sheet rename,
    /// the cells among them that now read different cells.
    fn set_keys(&mut self, entries: &[(Key, String)], infer_formats: bool, rewrite: Option<&HashSet<Key>>) -> Vec<(Key, Value)> {
        let mut seeds = Vec::with_capacity(entries.len());
        // Tracking what changed costs a little, so only while saved results exist.
        let mut changes = (!self.saved.is_empty()).then(Changes::default);
        for (key, input) in entries {
            let key = *key;
            match rewrite {
                // New contents: whatever the file saved for this cell no longer applies.
                None => {
                    if let Some(t) = &mut changes {
                        t.before.insert(key, Some(self.value(key.0, key.1, key.2)));
                    }
                    self.saved.remove(&key);
                    self.stale.remove(&key);
                }
                Some(reshaped) => {
                    if reshaped.contains(&key) {
                        if self.saved.remove(&key).is_some() {
                            self.stale.insert(key);
                        }
                        if let Some(t) = &mut changes {
                            t.changed.insert(key);
                        }
                    }
                    if let Some(t) = &mut changes {
                        t.before.insert(key, None);
                    }
                }
            }
            self.detach(key);
            if input.is_empty() {
                self.cells.remove(&key);
            } else {
                let (cell, typed_fmt) = {
                    let resolve = |name: &str| self.sheet_id(name);
                    let names = |n: &str| self.name_or_table(key.0, n);
                    let expand = |b: &str| self.expand_structured(b, key);
                    let tabs = || self.sheets.iter().map(|s| s.id).collect();
                    make_cell(input, key.0, &resolve, &names, &expand, &tabs)
                };
                if infer_formats && !self.cell_fmt.contains_key(&key) {
                    let inherited = match &cell.expr {
                        Some(e) if !starts_with_counting(e) => {
                            first_ref(e).and_then(|r| self.cell_fmt.get(&r).copied())
                        }
                        _ => None,
                    };
                    if let Some(id) = typed_fmt.map(|code| self.formats.id(code)).or(inherited) {
                        self.cell_fmt.insert(key, id);
                    }
                }
                self.attach(key, &cell);
                self.extent = (self.extent.0.max(key.1 + 1), self.extent.1.max(key.2 + 1));
                self.cells.insert(key, cell);
            }
            if let Some(t) = &mut changes {
                // Formulas are compared once evaluated; plain values now.
                if let Some(Some(old)) = t.before.get(&key) {
                    if !self.cells.get(&key).is_some_and(|c| c.expr.is_some()) && *old != self.value(key.0, key.1, key.2) {
                        t.changed.insert(key);
                    }
                }
            }
            seeds.push(key);
        }

        let mut dirty = self.downstream(seeds);
        self.recalc(&dirty, changes.as_mut());
        dirty.extend(self.recalc_volatile(changes.as_mut()));

        let mut keys: Vec<Key> = dirty.into_iter().collect();
        keys.sort_unstable();
        self.cond.touched(&keys, self);
        keys.into_iter().map(|k| (k, self.value(k.0, k.1, k.2))).collect()
    }

    /// Set number format codes on one sheet; "" or "General" clears.
    pub fn set_formats(&mut self, sheet: u32, entries: &[(u32, u32, String)]) {
        for (row, col, code) in entries {
            let id = self.formats.id(code);
            if id == 0 {
                self.cell_fmt.remove(&(sheet, *row, *col));
            } else {
                self.cell_fmt.insert((sheet, *row, *col), id);
            }
        }
    }

    /// Set cells' styles (font, fill, borders, alignment); the default style clears.
    pub fn set_styles(&mut self, sheet: u32, entries: &[(u32, u32, Style)]) {
        for (row, col, st) in entries {
            let key = (sheet, *row, *col);
            if st.is_default() {
                self.cell_style.remove(&key);
                continue;
            }
            let json = st.to_json();
            let id = match self.style_ids.get(&json) {
                Some(id) => *id,
                None => {
                    let id = self.style_table.len() as u32;
                    self.style_table.push(st.clone());
                    self.style_ids.insert(json, id);
                    id
                }
            };
            self.cell_style.insert(key, id);
        }
    }

    pub fn style(&self, sheet: u32, row: u32, col: u32) -> &Style {
        let id = self.cell_style.get(&(sheet, row, col)).copied().unwrap_or(0);
        &self.style_table[id as usize]
    }

    /// Every cell with a style other than the default.
    pub fn styled_cells(&self) -> impl Iterator<Item = (Key, &Style)> {
        self.cell_style.iter().map(|(k, id)| (*k, &self.style_table[*id as usize]))
    }

    pub fn format_code(&self, sheet: u32, row: u32, col: u32) -> &str {
        let id = self.cell_fmt.get(&(sheet, row, col)).copied().unwrap_or(0);
        &self.formats.codes[id as usize]
    }

    /// The cell as shown: its value through its number format.
    pub fn display(&self, sheet: u32, row: u32, col: u32) -> Formatted {
        let id = self.cell_fmt.get(&(sheet, row, col)).copied().unwrap_or(0) as usize;
        let value = self.value(sheet, row, col);
        match self.formats.system[id] {
            Some(system) => system.format(&value),
            None => self.formats.parsed[id].format(&value),
        }
    }

    /// The order Excel's Sort puts rows `r0..=r1` in, by the values in
    /// column `col`: the source row for each new position. Ascending is
    /// numbers (and dates), then text (ignoring case), then FALSE, TRUE, then
    /// errors; descending reverses that; blanks go last either way. Rows that
    /// compare equal keep their order.
    pub fn sort_order(&self, sheet: u32, r0: u32, r1: u32, col: u32, descending: bool) -> Vec<u32> {
        fn rank(v: &Value) -> u8 {
            match v {
                Value::Number(_) => 0,
                Value::Text(_) => 1,
                Value::Bool(_) => 2,
                Value::Error(_) => 3,
                Value::Empty => 4,
            }
        }
        let mut rows: Vec<u32> = (r0..=r1).collect();
        let val = |r: u32| self.cells.get(&(sheet, r, col)).map(|c| &c.value).unwrap_or(&Value::Empty);
        rows.sort_by(|&a, &b| {
            let (x, y) = (val(a), val(b));
            let (ra, rb) = (rank(x), rank(y));
            // Blanks (and empty text) last, whichever way.
            let blank = |v: &Value, r: u8| r == 4 || matches!(v, Value::Text(t) if t.is_empty());
            match (blank(x, ra), blank(y, rb)) {
                (true, true) => return std::cmp::Ordering::Equal,
                (true, false) => return std::cmp::Ordering::Greater,
                (false, true) => return std::cmp::Ordering::Less,
                _ => {}
            }
            let o = ra.cmp(&rb).then_with(|| match (x, y) {
                (Value::Number(p), Value::Number(q)) => p.partial_cmp(q).unwrap_or(std::cmp::Ordering::Equal),
                (Value::Text(p), Value::Text(q)) => p.to_lowercase().cmp(&q.to_lowercase()),
                (Value::Bool(p), Value::Bool(q)) => p.cmp(q),
                _ => std::cmp::Ordering::Equal,
            });
            if descending {
                o.reverse()
            } else {
                o
            }
        });
        rows
    }

    /// What Excel's status bar shows for a selection: how many cells have a
    /// value, and for the numbers among them their sum, average, smallest and
    /// largest, shown in the number format of the first number (reading
    /// order), as Excel does. An error in the selection hides the sums, as in
    /// Excel. JSON: `{"count":3,"numbers":2,"sum":"$3.00","average":"$1.50",
    /// "min":"$1.00","max":"$2.00"}` (the number fields only when there are
    /// numbers and no errors).
    pub fn selection_stats(&self, sheet: u32, r0: u32, c0: u32, r1: u32, c1: u32) -> String {
        let area = (r1 as u64 - r0 as u64 + 1) * (c1 as u64 - c0 as u64 + 1);
        let inside = |&(s, r, c): &Key| s == sheet && r >= r0 && r <= r1 && c >= c0 && c <= c1;
        // Whichever is smaller: the selection's cells, or the workbook's.
        let keys: Vec<Key> = if area <= self.cells.len() as u64 {
            (r0..=r1).flat_map(|r| (c0..=c1).map(move |c| (sheet, r, c))).filter(|k| self.cells.contains_key(k)).collect()
        } else {
            let mut k: Vec<Key> = self.cells.keys().filter(|k| inside(k)).copied().collect();
            k.sort_unstable_by_key(|&(_, r, c)| (r, c));
            k
        };
        let (mut count, mut numbers, mut sum, mut min, mut max, mut error) = (0u64, 0u64, 0.0f64, f64::INFINITY, f64::NEG_INFINITY, false);
        let mut first: Option<Key> = None;
        for k in keys {
            match &self.cells[&k].value {
                Value::Empty => continue,
                Value::Number(n) => {
                    numbers += 1;
                    sum += n;
                    min = min.min(*n);
                    max = max.max(*n);
                    first.get_or_insert(k);
                }
                Value::Error(_) => error = true,
                _ => {}
            }
            count += 1;
        }
        let mut out = format!("{{\"count\":{count},\"numbers\":{numbers}");
        if let (Some((s, r, c)), false) = (first, error) {
            let id = self.cell_fmt.get(&(s, r, c)).copied().unwrap_or(0) as usize;
            let show = |n: f64| {
                let v = Value::Number(n);
                let f = match self.formats.system[id] {
                    Some(system) => system.format(&v),
                    None => self.formats.parsed[id].format(&v),
                };
                crate::chart::js(&f.text)
            };
            out += &format!(
                ",\"sum\":{},\"average\":{},\"min\":{},\"max\":{}",
                show(sum),
                show(sum / numbers as f64),
                show(min),
                show(max)
            );
        }
        out.push('}');
        out
    }

    /// How many cells have content.
    pub fn cell_count(&self) -> usize {
        self.cells.len()
    }

    /// Every cell with content, and its input.
    pub fn inputs(&self) -> impl Iterator<Item = (Key, &str)> {
        self.cells.iter().map(|(k, c)| (*k, c.input.as_str()))
    }

    /// Every cell with a format other than General.
    pub fn formatted_cells(&self) -> impl Iterator<Item = (Key, &str)> {
        self.cell_fmt.iter().map(|(k, id)| (*k, self.formats.codes[*id as usize].as_str()))
    }

    fn detach(&mut self, key: Key) {
        self.volatile.remove(&key);
        let Some(cell) = self.cells.get(&key) else { return };
        for p in &cell.points {
            if let Some(set) = self.rdeps.get_mut(p) {
                set.remove(&key);
                if set.is_empty() {
                    self.rdeps.remove(p);
                }
            }
        }
        let ranges = cell.ranges.clone();
        self.ranges.remove(key, &ranges);
    }

    fn attach(&mut self, key: Key, cell: &Cell) {
        if cell.expr.as_ref().is_some_and(is_volatile) {
            self.volatile.insert(key);
        }
        for p in &cell.points {
            self.rdeps.entry(*p).or_default().insert(key);
        }
        for (a, b) in &cell.ranges {
            self.ranges.add(key, *a, *b);
        }
    }

    /// The seeds plus every formula downstream of them, found in rounds: each
    /// round's newly dirty cells are matched against direct references, and
    /// against ranges by binary search over that round's rows in each column.
    pub fn downstream(&self, seeds: Vec<Key>) -> HashSet<Key> {
        let mut dirty: HashSet<Key> = HashSet::with_capacity(seeds.len());
        let mut frontier: Vec<Key> = seeds.into_iter().filter(|k| dirty.insert(*k)).collect();
        while !frontier.is_empty() {
            let mut next = Vec::new();
            for k in &frontier {
                if let Some(readers) = self.rdeps.get(k) {
                    next.extend(readers.iter().filter(|d| dirty.insert(**d)).copied());
                }
            }
            if self.ranges.by_col.is_empty() && self.ranges.wide.is_empty() {
                frontier = next;
                continue;
            }
            let rows = rows_by_col(frontier.iter().copied());
            for (col, rows) in &rows {
                let Some(entries) = self.ranges.by_col.get(col) else { continue };
                for (r0, r1, owner) in entries {
                    if !dirty.contains(owner) && any_between(rows, *r0, *r1) && dirty.insert(*owner) {
                        next.push(*owner);
                    }
                }
            }
            for (a, b, owner) in &self.ranges.wide {
                if !dirty.contains(owner) && frontier.iter().any(|k| contains(*a, *b, *k)) && dirty.insert(*owner) {
                    next.push(*owner);
                }
            }
            frontier = next;
        }
        dirty
    }

    /// Recalculate the dirty cells, each after the dirty cells it reads.
    ///
    /// One pass of Tarjan's algorithm over the dirty cells, following each
    /// formula to the dirty cells it reads. Tarjan finishes a group of cells only
    /// after everything that group reads, so each group is handled as it
    /// finishes: a lone cell is evaluated; a cycle (several cells, or one reading
    /// itself) becomes #CIRC!. Inputs are listed only while a cell is being
    /// visited, so memory stays proportional to the dirty set, not the edges.
    /// Recalculate the volatile formulas and what reads them; returns those cells.
    fn recalc_volatile(&mut self, changes: Option<&mut Changes>) -> HashSet<Key> {
        if self.volatile.is_empty() {
            return HashSet::new();
        }
        let dirty = self.downstream(self.volatile.iter().copied().collect());
        self.recalc(&dirty, changes);
        dirty
    }

    /// Set the clock TODAY and NOW read (a serial with the time as its
    /// fraction), and recalculate them. Returns the changed cells.
    /// Count days from 1904-01-01 (`on`) or 1900 (Excel's default), as the
    /// workbook's file says. Every formula is recalculated when this changes
    /// (DATE, YEAR and the rest read serials through it), and every cell may
    /// show differently; returns them all then.
    pub fn set_date1904(&mut self, on: bool) -> Vec<(Key, Value)> {
        crate::numfmt::set_date1904(on);
        if self.date1904 == on {
            return Vec::new();
        }
        self.date1904 = on;
        let formulas: HashSet<Key> = self.cells.iter().filter(|(_, c)| c.expr.is_some()).map(|(k, _)| *k).collect();
        self.recalc(&formulas, None);
        let mut keys: Vec<Key> = self.cells.keys().copied().collect();
        keys.sort_unstable();
        keys.into_iter().map(|k| (k, self.value(k.0, k.1, k.2))).collect()
    }

    pub fn date1904(&self) -> bool {
        self.date1904
    }

    pub fn set_clock(&mut self, serial: f64) -> Vec<(Key, Value)> {
        self.clock = serial;
        self.refresh_volatile()
    }

    /// Recalculate the volatile formulas (after hiding rows, say, which
    /// SUBTOTAL notices); returns the changed cells.
    pub fn refresh_volatile(&mut self) -> Vec<(Key, Value)> {
        let mut keys: Vec<Key> = self.recalc_volatile(None).into_iter().collect();
        keys.sort_unstable();
        self.cond.touched(&keys, self);
        keys.into_iter().map(|k| (k, self.value(k.0, k.1, k.2))).collect()
    }

    fn recalc(&mut self, dirty: &HashSet<Key>, mut changes: Option<&mut Changes>) {
        // Only formulas need evaluating or ordering; changed values are already set.
        let formulas: HashSet<Key> =
            dirty.iter().filter(|k| self.cells.get(k).is_some_and(|c| c.expr.is_some())).copied().collect();
        let by_col = rows_by_col(formulas.iter().copied());
        let mut index: HashMap<Key, u32> = HashMap::with_capacity(dirty.len());
        let mut low: HashMap<Key, u32> = HashMap::with_capacity(dirty.len());
        let mut on_stack: HashSet<Key> = HashSet::new();
        let mut stack: Vec<Key> = Vec::new();
        let mut next: u32 = 0;
        let mut roots: Vec<Key> = formulas.iter().copied().collect();
        roots.sort_unstable();

        for root in roots {
            if index.contains_key(&root) {
                continue;
            }
            // Frames: (cell, the dirty cells it reads, next one to follow).
            let mut frames: Vec<(Key, Vec<Key>, usize)> = Vec::new();
            index.insert(root, next);
            low.insert(root, next);
            next += 1;
            stack.push(root);
            on_stack.insert(root);
            frames.push((root, self.dirty_inputs(root, &formulas, &by_col), 0));

            while let Some(top) = frames.last_mut() {
                let v = top.0;
                if top.2 < top.1.len() {
                    let w = top.1[top.2];
                    top.2 += 1;
                    if let std::collections::hash_map::Entry::Vacant(e) = index.entry(w) {
                        e.insert(next);
                        low.insert(w, next);
                        next += 1;
                        stack.push(w);
                        on_stack.insert(w);
                        let inputs = self.dirty_inputs(w, &formulas, &by_col);
                        frames.push((w, inputs, 0));
                    } else if on_stack.contains(&w) {
                        let iw = index[&w];
                        let lv = low.get_mut(&v).expect("visited");
                        *lv = (*lv).min(iw);
                    }
                    continue;
                }
                let (v, inputs, _) = frames.pop().expect("frame");
                let lv = low[&v];
                if let Some(parent) = frames.last() {
                    let lp = low.get_mut(&parent.0).expect("visited");
                    *lp = (*lp).min(lv);
                }
                if lv != index[&v] {
                    continue;
                }
                let mut group = Vec::new();
                loop {
                    let w = stack.pop().expect("tarjan stack");
                    on_stack.remove(&w);
                    group.push(w);
                    if w == v {
                        break;
                    }
                }
                if group.len() == 1 && !inputs.contains(&v) {
                    self.evaluate(v, changes.as_deref_mut());
                } else {
                    for k in group {
                        if let Some(cell) = self.cells.get_mut(&k) {
                            cell.value = Value::Error(ErrorKind::Circ);
                        }
                        if let Some(t) = changes.as_deref_mut() {
                            t.changed.insert(k);
                        }
                    }
                }
            }
        }
    }

    /// The dirty formulas that formula `k` reads, using a (sheet, column)
    /// index of the dirty formulas so ranges are answered by binary search.
    fn dirty_inputs(&self, k: Key, formulas: &HashSet<Key>, by_col: &HashMap<(u32, u32), Vec<u32>>) -> Vec<Key> {
        let Some(cell) = self.cells.get(&k) else { return Vec::new() };
        let mut out: Vec<Key> = cell.points.iter().filter(|p| formulas.contains(p)).copied().collect();
        for (a, b) in &cell.ranges {
            let mut add = |col: u32, rows: &Vec<u32>| {
                let from = rows.partition_point(|r| *r < a.row);
                out.extend(rows[from..].iter().take_while(|r| **r <= b.row).map(|r| (a.sheet, *r, col)));
            };
            if (b.col - a.col + 1) as usize <= by_col.len() {
                for col in a.col..=b.col {
                    if let Some(rows) = by_col.get(&(a.sheet, col)) {
                        add(col, rows);
                    }
                }
            } else {
                for ((sheet, col), rows) in by_col {
                    if *sheet == a.sheet && *col >= a.col && *col <= b.col {
                        add(*col, rows);
                    }
                }
            }
        }
        out
    }

    /// Evaluate `formula` (with or without its `=`) as if it were in cell
    /// (`row`, `col`) of `sheet`, without storing it. `anchor` is the cell the
    /// formula was written for: relative references move by the distance from
    /// the anchor, as when the formula is copied, and `$` parts stay.
    ///
    /// This is how Excel reads the formulas in conditional formats and data
    /// validations: written once for the top-left cell of the range they
    /// apply to, and meant relative to each cell. An empty result stays
    /// `Value::Empty` (a cell formula would show 0), so callers can tell
    /// "nothing" from zero. References are parsed per call; callers evaluate
    /// only the cells they need (the visible ones, the one being typed in).
    pub fn eval_at(&self, sheet: u32, anchor: (u32, u32), (row, col): (u32, u32), formula: &str) -> Value {
        let text = if formula.starts_with('=') { formula.to_string() } else { format!("={formula}") };
        let shifted = shift_formula(&text, row as i64 - anchor.0 as i64, col as i64 - anchor.1 as i64);
        let resolve = |name: &str| self.sheet_id(name);
        let expr = parse_formula_in(&shifted[1..], sheet, &resolve);
        let was = self.current.replace(Some((sheet, row, col)));
        let v = eval(&expr, self);
        self.current.set(was);
        v
    }

    fn evaluate(&mut self, k: Key, changes: Option<&mut Changes>) {
        let Some(cell) = self.cells.get(&k) else { return };
        let Some(expr) = &cell.expr else { return };
        self.current.set(Some(k));
        let evaluated = eval(expr, self);
        self.current.set(None);
        let mut value = match evaluated {
            // A formula pointing at an empty cell shows 0.
            Value::Empty => Value::Number(0.0),
            v => v,
        };
        if let Some(saved) = self.saved.get(&k) {
            // Excel would recalculate once an input changes; xlsx-base can't, so
            // the saved result goes and the formula shows what xlsx-base makes of
            // it (#NAME?) rather than a number that may be wrong.
            if changes.as_deref().is_some_and(|t| self.reads_changed(k, &t.changed)) {
                self.saved.remove(&k);
                self.stale.insert(k);
            } else {
                value = saved.clone();
            }
        }
        if let Some(t) = changes {
            let differs = match t.before.get(&k) {
                Some(Some(old)) => *old != value,
                Some(None) => false,
                None => self.cells[&k].value != value,
            };
            if differs {
                t.changed.insert(k);
            }
        }
        if let Some(cell) = self.cells.get_mut(&k) {
            cell.value = value;
        }
    }

    /// Whether formula `k` reads any of the `changed` cells. Ranges are
    /// checked from whichever side is smaller: the range's cells or the changes.
    fn reads_changed(&self, k: Key, changed: &HashSet<Key>) -> bool {
        let Some(cell) = self.cells.get(&k) else { return false };
        cell.points.iter().any(|p| changed.contains(p))
            || cell.ranges.iter().any(|(a, b)| {
                let area = (b.row - a.row + 1) as u64 * (b.col - a.col + 1) as u64;
                if area <= changed.len() as u64 {
                    (a.row..=b.row).any(|r| (a.col..=b.col).any(|c| changed.contains(&(a.sheet, r, c))))
                } else {
                    changed.iter().any(|k| contains(*a, *b, *k))
                }
            })
    }

    // ---- Results saved in the file -----------------------------------------

    /// Take the results a file saved for its formulas, keeping those of
    /// formulas xlsx-base can't calculate. `edited` are cells whose contents
    /// differ from the file's (after a reload, say): formulas reading them,
    /// directly or not, are out of date and keep showing #NAME?. Returns every
    /// cell whose value may have changed.
    pub fn restore_saved<'a>(&mut self, results: impl IntoIterator<Item = (Key, &'a Value)>, edited: Vec<Key>) -> Vec<(Key, Value)> {
        let affected = if edited.is_empty() { HashSet::new() } else { self.downstream(edited) };
        let mut seeds = Vec::new();
        for (k, v) in results {
            if !self.cells.get(&k).and_then(|c| c.expr.as_ref()).is_some_and(|e| unsupported(e).is_some()) {
                continue;
            }
            if affected.contains(&k) {
                self.stale.insert(k);
            } else {
                self.saved.insert(k, v.clone());
                seeds.push(k);
            }
        }
        let dirty = self.downstream(seeds);
        self.recalc(&dirty, None);
        let mut keys: Vec<Key> = dirty.into_iter().collect();
        keys.sort_unstable();
        self.cond.touched(&keys, self);
        keys.into_iter().map(|k| (k, self.value(k.0, k.1, k.2))).collect()
    }

    /// Whether a structure edit changes which cells formula `input` (on
    /// `sheet`) reads, rather than just their addresses (see `reads_reshaped`).
    pub fn edit_reshapes(&self, input: &str, sheet: u32, e: &StructEdit) -> bool {
        let resolve = |name: &str| self.sheet_id(name);
        let names = |n: &str| self.name_or_table(sheet, n);
        let expand = |b: &str| self.expand_structured(b, (sheet, 0, 0));
        let tabs = || self.sheets.iter().map(|s| s.id).collect();
        reads_reshaped(&make_cell(input, sheet, &resolve, &names, &expand, &tabs).0, e)
    }

    /// Read again every formula that uses a defined name, after the names
    /// changed or rows and columns moved what they refer to. Returns the
    /// cells whose values changed.
    pub(crate) fn refresh_named(&mut self) -> Vec<(Key, Value)> {
        let mut entries: Vec<(Key, String)> = self.cells.iter().filter(|(_, c)| c.named).map(|(k, c)| (*k, c.input.clone())).collect();
        if entries.is_empty() {
            return Vec::new();
        }
        entries.sort_unstable_by_key(|e| e.0);
        // The same input, so a result saved in the file stands where it still applies.
        let keep: HashSet<Key> = entries.iter().map(|e| e.0).collect();
        self.set_keys(&entries, false, Some(&keep))
    }

    /// The workbook's tables (see `structured`).
    pub fn tables(&self) -> &[crate::structured::Table] {
        &self.tables
    }

    /// Replace the tables (from the opened file), moved through the inserts
    /// and deletes made since it was opened. Formulas naming them are read
    /// again; the changed cells come back.
    pub fn set_tables(&mut self, tables: Vec<crate::structured::Table>) -> Vec<(Key, Value)> {
        let mut tables = tables;
        for e in self.structure_log.clone() {
            tables = tables.iter().filter_map(|t| crate::structured::moved_table(t, &e)).collect();
        }
        self.tables = tables;
        self.refresh_named()
    }

    /// A defined name's formula, or else a table's name standing for its data (`=SUM(Sales)`).
    fn name_or_table(&self, sheet: u32, name: &str) -> Option<String> {
        self.name_formula(sheet, name).map(str::to_string).or_else(|| {
            self.tables.iter().any(|t| t.name.eq_ignore_ascii_case(name.trim())).then(|| self.expand_structured(&format!("{name}[]"), (sheet, 0, 0))).flatten()
        })
    }

    /// Rewrite formulas naming table columns that are gone as `#REF!`, as Excel does.
    fn break_table_refs(&mut self) -> Vec<(Key, Value)> {
        if self.tables.is_empty() {
            return Vec::new();
        }
        let names = |id: u32| self.sheet_name(id).map(str::to_string);
        let mut entries: Vec<(Key, String)> = self
            .cells
            .iter()
            .filter(|(_, c)| c.named && c.input.contains('['))
            .filter_map(|(k, c)| crate::structured::drop_broken(&c.input[1..], &self.tables, *k, &names).map(|b| (*k, format!("={b}"))))
            .collect();
        if entries.is_empty() {
            return Vec::new();
        }
        entries.sort_unstable_by_key(|e| e.0);
        let keys: HashSet<Key> = entries.iter().map(|e| e.0).collect();
        self.set_keys(&entries, false, Some(&keys))
    }

    /// A formula body with structured references resolved, if it has any.
    fn expand_structured(&self, body: &str, at: Key) -> Option<String> {
        if self.tables.is_empty() || !crate::structured::has_refs(body) {
            return None;
        }
        Some(crate::structured::resolve(body, &self.tables, at, &|id| self.sheet_name(id).map(str::to_string)))
    }

    /// Rows a filter hides on a sheet (see `filter`).
    pub fn filtered_rows(&self, sheet: u32) -> HashSet<u32> {
        self.filters.get(&sheet).map(|f| f.rows.iter().copied().collect()).unwrap_or_default()
    }

    /// Whether the cell shows a result saved in the file rather than its own.
    pub fn shows_saved(&self, sheet: u32, row: u32, col: u32) -> bool {
        self.saved.contains_key(&(sheet, row, col))
    }

    /// Why a formula shows what it does, when xlsx-base can't calculate it: for
    /// the status line when the cell is selected.
    pub fn note(&self, sheet: u32, row: u32, col: u32) -> Option<String> {
        let k = (sheet, row, col);
        let what = match unsupported(self.cells.get(&k)?.expr.as_ref()?)? {
            Unsupported::Function(f) => format!("xlsx-base doesn't have {f} yet"),
            Unsupported::Name(n) => format!("There's no name {n} in this workbook"),
            Unsupported::Syntax => "xlsx-base can't read this formula yet".to_string(),
        };
        Some(if self.saved.contains_key(&k) {
            format!("{what}, so this shows the result saved in the file")
        } else if self.stale.contains(&k) {
            format!("{what}, and the result saved in the file went out of date when a cell it reads changed")
        } else {
            what
        })
    }
}

/// Rows of the given cells, grouped by (sheet, column) and sorted.
fn rows_by_col(keys: impl Iterator<Item = Key>) -> HashMap<(u32, u32), Vec<u32>> {
    let mut map: HashMap<(u32, u32), Vec<u32>> = HashMap::new();
    for (s, r, c) in keys {
        map.entry((s, c)).or_default().push(r);
    }
    for rows in map.values_mut() {
        rows.sort_unstable();
    }
    map
}

/// Whether sorted `rows` has any value in `lo..=hi`.
fn any_between(rows: &[u32], lo: u32, hi: u32) -> bool {
    let i = rows.partition_point(|r| *r < lo);
    i < rows.len() && rows[i] <= hi
}

fn contains(a: CellRef, b: CellRef, k: Key) -> bool {
    k.0 == a.sheet && k.1 >= a.row && k.1 <= b.row && k.2 >= a.col && k.2 <= b.col
}

/// A defined name's formula (without `=`) as seen from a sheet, if there's such a name.
type Names<'a> = &'a dyn Fn(&str) -> Option<String>;

/// A cell from typed input on `sheet`, and the format the typing implies (`12%` → `0%`).
/// Defined names in a formula are replaced by what they stand for (`names`),
/// so the cell reads, and depends on, the cells a name refers to.
/// A formula body with its structured references (`Sales[Qty]`) resolved to
/// ranges, if it has any (see `structured`).
type Expand<'a> = &'a dyn Fn(&str) -> Option<String>;

fn make_cell(input: &str, sheet: u32, resolve: &dyn Fn(&str) -> Option<u32>, names: Names, expand: Expand, tabs: crate::parse::Tabs) -> (Cell, Option<&'static str>) {
    if input.starts_with('=') && input.len() > 1 {
        let input = shift_formula(input, 0, 0);
        // Structured references calculate as the ranges they mean now; the
        // input keeps them as written. Like names, they're read again when
        // tables move (`refresh_named`).
        let structured = expand(&input[1..]);
        let mut expr = parse_formula_tabs(structured.as_deref().unwrap_or(&input[1..]), sheet, resolve, tabs);
        // Marked even when no table is known yet (cells are read before a file's tables).
        let named = inline_names(&mut expr, sheet, resolve, names, 0) | structured.is_some() || crate::structured::has_refs(&input[1..]);
        let mut points = Vec::new();
        let mut ranges = Vec::new();
        collect_refs(&expr, &mut points, &mut ranges);
        points.sort_unstable();
        points.dedup();
        (Cell { input, expr: Some(expr), value: Value::Empty, points, ranges, named }, None)
    } else {
        let (value, fmt) = literal_with_format(input);
        (Cell { input: input.to_string(), expr: None, value, points: vec![], ranges: vec![], named: false }, fmt)
    }
}

/// Replace each defined name in `e` with its parsed formula (names naming
/// names are followed a few levels; deeper, or unknown, they stay names and
/// show #NAME?). Returns whether `e` used any name.
fn inline_names(e: &mut Expr, sheet: u32, resolve: &dyn Fn(&str) -> Option<u32>, names: Names, depth: u32) -> bool {
    match e {
        Expr::Name(n) => {
            if depth < 8 {
                if let Some(f) = names(n) {
                    let mut inner = parse_formula_in(f.trim().trim_start_matches('='), sheet, resolve);
                    inline_names(&mut inner, sheet, resolve, names, depth + 1);
                    *e = inner;
                }
            }
            true
        }
        // Every argument is visited (no short-circuit): each may hold names to inline.
        #[allow(clippy::unnecessary_fold)]
        Expr::Call(_, args) => args.iter_mut().fold(false, |any, a| inline_names(a, sheet, resolve, names, depth) || any),
        Expr::Neg(x) | Expr::Percent(x) => inline_names(x, sheet, resolve, names, depth),
        Expr::Bin(_, a, b) => {
            let x = inline_names(a, sheet, resolve, names, depth);
            inline_names(b, sheet, resolve, names, depth) || x
        }
        _ => false,
    }
}

/// What makes a formula impossible for xlsx-base to calculate yet.
enum Unsupported<'a> {
    Function(&'a str),
    /// A name the workbook doesn't define (or one defined in terms of itself).
    Name(&'a str),
    /// Formula syntax xlsx-base can't read yet: a reference to another
    /// workbook (`[1]Sheet1!A1`), the union or intersection operators.
    Syntax,
}

/// The first function xlsx-base lacks or name it can't resolve, left to right.
fn unsupported(e: &Expr) -> Option<Unsupported<'_>> {
    match e {
        Expr::Error(ErrorKind::Parse) => Some(Unsupported::Syntax),
        // A 3-D reference outside a function's arguments.
        Expr::Call(name, _) if name == crate::parse::SHEETS_3D => Some(Unsupported::Syntax),
        Expr::Call(name, _) if !is_function(name) => Some(Unsupported::Function(name)),
        Expr::Call(_, args) => args.iter().find_map(unsupported),
        Expr::Name(n) => Some(Unsupported::Name(n)),
        Expr::Neg(x) | Expr::Percent(x) => unsupported(x),
        Expr::Bin(_, a, b) => unsupported(a).or_else(|| unsupported(b)),
        _ => None,
    }
}

/// Whether a structure edit changes which cells a formula reads, rather than
/// just their addresses: it reads a deleted cell, a range loses cells, or an
/// insert lands inside a range (which grows).
fn reads_reshaped(cell: &Cell, e: &StructEdit) -> bool {
    if cell.expr.is_none() {
        return false;
    }
    let idx = |r: u32, c: u32| if e.axis == Axis::Rows { r } else { c };
    let end = e.at + e.count;
    let points = cell.points.iter().any(|p| !e.insert && p.0 == e.sheet && (e.at..end).contains(&idx(p.1, p.2)));
    points
        || cell.ranges.iter().any(|(a, b)| {
            let (lo, hi) = (idx(a.row, a.col), idx(b.row, b.col));
            a.sheet == e.sheet && if e.insert { lo < e.at && e.at <= hi } else { lo < end && e.at <= hi }
        })
}

/// The first cell a formula reads, left to right (a range's top-left corner).
fn first_ref(e: &Expr) -> Option<Key> {
    match e {
        Expr::Ref(r) => Some((r.sheet, r.row, r.col)),
        Expr::Range(a, _) => Some((a.sheet, a.row, a.col)),
        Expr::Neg(x) | Expr::Percent(x) => first_ref(x),
        Expr::Bin(_, a, b) => first_ref(a).or_else(|| first_ref(b)),
        Expr::Call(_, args) => args.iter().find_map(first_ref),
        _ => None,
    }
}

fn starts_with_counting(e: &Expr) -> bool {
    matches!(e, Expr::Call(name, _) if COUNTING.contains(&name.as_str()))
}

/// Recursion here is bounded by the parser's nesting limit.
fn collect_refs(e: &Expr, points: &mut Vec<Key>, ranges: &mut Vec<(CellRef, CellRef)>) {
    match e {
        Expr::Ref(r) => points.push((r.sheet, r.row, r.col)),
        Expr::Range(a, b) => ranges.push((*a, *b)),
        Expr::Neg(x) | Expr::Percent(x) => collect_refs(x, points, ranges),
        Expr::Bin(_, a, b) => {
            collect_refs(a, points, ranges);
            collect_refs(b, points, ranges);
        }
        Expr::Call(_, args) => {
            for a in args {
                collect_refs(a, points, ranges);
            }
        }
        _ => {}
    }
}
