//! Operations: every change to a workbook as one versioned value that can be
//! written as JSON, sent to other people editing the same document, and
//! replayed in the same order everywhere.
//!
//! This is the groundwork for multiplayer (see `docs/collaboration.md`): a
//! server gives each operation a sequence number, and every copy of the
//! workbook that applies the same operations in that order ends up the same.
//! When two people edit at once, `rebase` adjusts one person's operations so
//! they still mean what that person intended once the other's have landed.
//!
//! The crate has no serde on purpose (two small dependencies, quick builds), so
//! JSON is written by hand and read with the small parser in `Json`.

use crate::eval::Sheet;
use crate::parse::{adjust_refs, rewrite_sheet_refs, Axis, StructEdit};
use crate::value::Value;
use crate::style::Style;
use crate::workbook::{areas_overlap, moved_frozen, Area, Key, SheetInfo, Workbook};

/// The operation format's version. Every operation carries it as `"v"`; a
/// reader rejects any other version rather than guess at its meaning.
/// Adding an optional field is allowed within a version; changing what an
/// existing field means needs a new one.
pub const VERSION: u32 = 1;

/// One change to a workbook. Rows, columns and sheet ids are zero-based, as
/// everywhere in the engine.
#[derive(Clone, Debug, PartialEq)]
pub enum Op {
    /// Set cells' inputs ("" empties a cell). With `infer`, a General cell
    /// takes the format implied by what was typed (`12%`, `$5`, a date), as
    /// typing does in Excel. Operations sent to others are settled first (see
    /// `Workbook::apply_settled`), so they carry `infer: false` and any
    /// inferred formats as a `SetFormats` before them.
    SetCells { sheet: u32, cells: Vec<(u32, u32, String)>, infer: bool },
    /// Set number format codes; "" or "General" clears.
    SetFormats { sheet: u32, cells: Vec<(u32, u32, String)> },
    /// Add a sheet at the end of the tabs. The id is the one the workbook will
    /// allocate; carrying it lets every copy check it agrees.
    AddSheet { id: u32, name: String },
    /// Rename a sheet; formulas naming it are rewritten. `from` is the name it
    /// had, so a rename can be rebased (and undone) without the workbook.
    RenameSheet { id: u32, from: String, name: String },
    /// Delete a sheet; references to it become #REF!. `name` is its name, for
    /// rewriting formulas in operations rebased over the delete.
    DeleteSheet { id: u32, name: String },
    /// Move a sheet to a position in the tab order.
    MoveSheet { id: u32, to: u32 },
    /// Insert or delete rows or columns. Sent to others settled: followed by
    /// the sizes an insert's new lines took and the formulas it rewrote (see
    /// `apply_settled`).
    Restructure(StructEdit),
    /// Set or clear (None) row heights in points or column widths in Excel's units.
    SetSizes { sheet: u32, axis: Axis, sizes: Vec<(u32, Option<f64>)> },
    /// Hide (true) or show rows or columns.
    SetHidden { sheet: u32, axis: Axis, lines: Vec<(u32, bool)> },
    /// A sheet's default row height or column width (from its file).
    SetDefaultSize { sheet: u32, axis: Axis, size: f64 },
    /// Set cells' styles (font, fill, borders, alignment) as `style.rs` JSON;
    /// "" or "{}" is the default. Per cell, like formats.
    SetStyles { sheet: u32, cells: Vec<(u32, u32, String)> },
    /// Merge an area into one cell; merges it overlaps go, as in Excel. The
    /// cells it covers keep their contents (the grid clears them with a
    /// `SetCells` alongside, so undo can bring them back).
    Merge { sheet: u32, area: Area },
    /// Unmerge exactly these merged areas. Exact areas, not "whatever touches
    /// the selection", so two people's merges and unmerges converge: an area
    /// someone else has already replaced is simply no longer there to unmerge.
    Unmerge { sheet: u32, areas: Vec<Area> },
    /// Replace a sheet's merged areas. Sent after an insert or delete (settled:
    /// the merges it left, which depend on what else moved at the same time)
    /// and in snapshots; editing uses `Merge` and `Unmerge`.
    SetMerges { sheet: u32, merges: Vec<Area> },
    /// Freeze the top `rows` rows and left `cols` columns; 0, 0 unfreezes.
    SetFrozen { sheet: u32, rows: u32, cols: u32 },
    /// Replace a sheet's AutoFilter (None removes it), with the rows it hides
    /// (see `filter`): the later of two wins.
    SetFilter { sheet: u32, filter: Option<crate::filter::AutoFilter> },
    /// Replace a sheet's conditional formats, highest priority first (see `cf`).
    SetCondFormats { sheet: u32, rules: Vec<crate::cf::Rule> },
    /// Replace the whole workbook with empty sheets, ids kept. Starts a
    /// snapshot; never sent by an editing client.
    /// `next` is the id the next added sheet gets: ids are never reused, so
    /// it can be past the highest id here (a deleted sheet's id stays taken).
    RestoreSheets { sheets: Vec<SheetInfo>, next: Option<u32> },
    /// Restore the log of inserts and deletes since the file was opened,
    /// without applying it (the cells are already where it put them). Part of
    /// a snapshot; never sent by an editing client.
    RestoreLog { log: Vec<StructEdit> },
    /// Replace a sheet's data validation rules (see `validation`).
    SetValidations { sheet: u32, rules: Vec<crate::validation::Rule> },
    /// The defined names validation lists use, as read from the file. Part
    /// of a snapshot; never sent by an editing client (xlsx-base doesn't edit names).
    RestoreNames { names: Vec<crate::validation::Name> },
    /// Add, change, move or delete a chart (`chart::ChartOp`).
    Chart(crate::chart::ChartOp),
    /// Create, change, refresh or delete a pivot table (`pivot::op`).
    Pivot(crate::pivot::op::PivotOp),
}

impl Op {
    /// The sheet the operation acts on, if it acts on one that must exist.
    pub fn sheet(&self) -> Option<u32> {
        match self {
            Op::SetCells { sheet, .. }
            | Op::SetFormats { sheet, .. }
            | Op::SetSizes { sheet, .. }
            | Op::SetHidden { sheet, .. }
            | Op::SetDefaultSize { sheet, .. }
            | Op::SetStyles { sheet, .. }
            | Op::Merge { sheet, .. }
            | Op::Unmerge { sheet, .. }
            | Op::SetMerges { sheet, .. }
            | Op::SetFrozen { sheet, .. }
            | Op::SetFilter { sheet, .. }
            | Op::SetValidations { sheet, .. }
            | Op::SetCondFormats { sheet, .. } => Some(*sheet),
            Op::Restructure(e) => Some(e.sheet),
            Op::Chart(c) => Some(c.sheet()),
            Op::RenameSheet { id, .. } | Op::DeleteSheet { id, .. } | Op::MoveSheet { id, .. } => Some(*id),
            Op::Pivot(p) => Some(p.sheet()),
            Op::AddSheet { .. } | Op::RestoreSheets { .. } | Op::RestoreLog { .. } | Op::RestoreNames { .. } => None,
        }
    }

    /// Whether a client may apply this before the server has ordered it.
    /// Cell, format, line and row/column operations can always be rebased.
    /// Sheet operations wait for the server's answer: they're rare, a clash
    /// (two new sheets wanting the same id, two renames to the same name)
    /// can't be resolved on the client without renumbering sheets, and
    /// snapshot operations replace everything.
    pub fn optimistic(&self) -> bool {
        matches!(
            self,
            Op::SetCells { .. }
                | Op::SetFormats { .. }
                | Op::Restructure(_)
                | Op::SetSizes { .. }
                | Op::SetHidden { .. }
                | Op::SetDefaultSize { .. }
                | Op::SetStyles { .. }
                | Op::Merge { .. }
                | Op::Unmerge { .. }
                | Op::SetMerges { .. }
                | Op::SetFrozen { .. }
                | Op::SetFilter { .. }
                | Op::SetValidations { .. }
                | Op::SetCondFormats { .. }
                | Op::Chart(_)
        ) || matches!(self, Op::Pivot(p) if p.optimistic())
    }
}

// ---- Applying ----------------------------------------------------------------

/// Cells whose values may have changed, with their new values.
pub type Changes = Vec<(Key, Value)>;

impl Workbook {
    /// Apply an operation. Returns every cell whose value may have changed, as
    /// the direct methods do (empty for operations that change no cells).
    pub fn apply(&mut self, op: &Op) -> Result<Changes, String> {
        if let Some(id) = op.sheet() {
            if !self.sheets().iter().any(|s| s.id == id) {
                return Err(format!("No sheet with id {id}"));
            }
        }
        match op {
            Op::SetCells { sheet, cells, infer } => {
                if self.cells_in_pivot(*sheet, cells) {
                    return Err(crate::pivot::REFUSED.into());
                }
                Ok(self.set_typed(*sheet, cells, *infer))
            }
            Op::SetFormats { sheet, cells } => {
                self.set_formats(*sheet, cells);
                Ok(cells.iter().map(|&(r, c, _)| ((*sheet, r, c), self.value(*sheet, r, c))).collect())
            }
            Op::AddSheet { id, name } => {
                if self.sheets().iter().any(|s| s.id == *id) {
                    return Err(format!("Sheet id {id} is taken"));
                }
                let got = self.add_sheet(name)?;
                if got != *id {
                    // The copies disagree about ids; undo what can be undone and
                    // let the caller resync from a snapshot. (The workbook has
                    // still used up `got`: see the follow-ups in the doc.)
                    let _ = self.delete_sheet(got);
                    return Err(format!("Sheet id {id} expected, but this workbook gives {got}"));
                }
                Ok(Vec::new())
            }
            Op::RenameSheet { id, from, name } => {
                let now = self.sheets().iter().find(|s| s.id == *id).map(|s| s.name.clone()).unwrap_or_default();
                if now != *from {
                    return Err(format!("Sheet {id} is called {now}, not {from}"));
                }
                self.rename_sheet(*id, name)
            }
            Op::DeleteSheet { id, name } => {
                let now = self.sheets().iter().find(|s| s.id == *id).map(|s| s.name.clone()).unwrap_or_default();
                if now != *name {
                    return Err(format!("Sheet {id} is called {now}, not {name}"));
                }
                self.delete_sheet(*id)
            }
            Op::MoveSheet { id, to } => self.move_sheet(*id, *to as usize).map(|_| Vec::new()),
            // What an insert's new lines copied from their neighbours comes
            // with it as settled operations, so applying it only moves things.
            Op::Restructure(e) => self.restructure_moving_only(*e),
            Op::SetSizes { sheet, axis, sizes } => {
                self.set_sizes(*sheet, *axis, sizes);
                Ok(Vec::new())
            }
            Op::SetHidden { sheet, axis, lines } => {
                self.set_hidden(*sheet, *axis, lines);
                // SUBTOTAL(109, …) leaves hidden rows out.
                Ok(self.refresh_volatile())
            }
            Op::SetDefaultSize { sheet, axis, size } => {
                if !size.is_finite() || *size < 0.0 {
                    return Err("A default size must be a non-negative number".into());
                }
                self.set_default_size(*sheet, *axis, *size);
                Ok(Vec::new())
            }
            Op::SetCondFormats { sheet, rules } => {
                self.set_cond_formats(*sheet, rules.clone());
                Ok(Vec::new())
            }
            Op::SetStyles { sheet, cells } => {
                let styles = cells
                    .iter()
                    .map(|(r, c, json)| {
                        let st = if json.is_empty() { Ok(Style::default()) } else { Style::from_json(json) };
                        st.map(|st| (*r, *c, st))
                    })
                    .collect::<Result<Vec<_>, _>>()?;
                self.set_styles(*sheet, &styles);
                Ok(Vec::new())
            }
            Op::Merge { sheet, area } => self.merge(*sheet, *area).map(|_| Vec::new()),
            Op::Unmerge { sheet, areas } => {
                let kept: Vec<Area> = self.merges(*sheet).iter().copied().filter(|m| !areas.contains(m)).collect();
                self.set_merges(*sheet, &kept);
                Ok(Vec::new())
            }
            Op::SetMerges { sheet, merges } => {
                self.set_merges(*sheet, merges);
                Ok(Vec::new())
            }
            Op::SetFrozen { sheet, rows, cols } => {
                self.set_frozen(*sheet, *rows, *cols);
                Ok(Vec::new())
            }
            Op::SetFilter { sheet, filter } => Ok(self.set_auto_filter(*sheet, filter.clone())),
            Op::RestoreSheets { sheets, next } => {
                *self = Workbook::with_sheet_infos(sheets.clone());
                if let Some(n) = next {
                    self.reserve_sheet_ids(*n);
                }
                Ok(Vec::new())
            }
            Op::RestoreLog { log } => {
                self.set_structure_log(log.clone());
                Ok(Vec::new())
            }
            Op::SetValidations { sheet, rules } => {
                self.set_validations(*sheet, rules.clone());
                Ok(Vec::new())
            }
            Op::RestoreNames { names } => Ok(self.set_defined_names(names.clone())),
            Op::Chart(c) => c.apply(self).map(|_| Vec::new()),
            Op::Pivot(p) => p.apply(self),
        }
    }

    /// Apply an operation and return the operations that make the same change
    /// without depending on this workbook's state, which are what get sent to
    /// others. Two kinds differ, because the workbook fills in something from
    /// the cells around them, which someone else may be changing at the same
    /// moment:
    /// - typed entries infer formats from what was typed and from the cells a
    ///   formula reads, so the inferred formats go first as a `SetFormats`,
    ///   followed by a plain `SetCells`;
    /// - inserted rows or columns take the size of the one before them, so an
    ///   insert is followed by a `SetSizes` saying what the new lines got;
    /// - an insert or delete rewrites formulas, and ranges at the edge of the
    ///   lines moved come out differently depending on whether a concurrent
    ///   insert or delete landed first (inserting just past a range's end
    ///   doesn't widen it), so it is followed by a `SetCells` with every
    ///   formula it rewrote, as rewritten. Whichever of two concurrent
    ///   operations the server orders later then overwrites those cells with
    ///   text both sides agree on;
    /// - for the same reason, merged areas and the frozen pane on the sheet
    ///   come out differently (rows inserted inside a merge someone else is
    ///   deleting keep it alive on one side only), so it is followed by
    ///   `SetMerges` and `SetFrozen` with what the sheet has afterwards.
    pub fn apply_settled(&mut self, op: &Op) -> Result<(Vec<Op>, Changes), String> {
        if let Op::Pivot(p) = op {
            return p.apply_settled(self);
        }
        if let Op::Restructure(e) = op {
            let formulas: Vec<(Key, String)> = self.inputs().filter(|(_, i)| i.starts_with('=')).map(|(k, i)| (k, i.to_string())).collect();
            let had = (!self.merges(e.sheet).is_empty(), self.frozen(e.sheet) != (0, 0), self.auto_filter(e.sheet).is_some());
            let rules = crate::validation::before_restructure(self);
            let cond_before: Vec<(u32, Vec<crate::cf::Rule>)> = self.sheets().iter().map(|s| (s.id, self.cond_formats(s.id).to_vec())).collect();
            let charts = self.charts().clone();
            let changes = {
                // Settling a local insert: here the new lines copy their neighbours' formatting.
                if let Some(id) = op.sheet() {
                    if !self.sheets().iter().any(|s| s.id == id) {
                        return Err(format!("No sheet with id {id}"));
                    }
                }
                self.restructure(*e)?
            };
            let mut ops = vec![op.clone()];
            if had.0 || !self.merges(e.sheet).is_empty() {
                ops.push(Op::SetMerges { sheet: e.sheet, merges: self.merges(e.sheet).to_vec() });
            }
            if had.1 || self.frozen(e.sheet) != (0, 0) {
                let (rows, cols) = self.frozen(e.sheet);
                ops.push(Op::SetFrozen { sheet: e.sheet, rows, cols });
            }
            if had.2 || self.auto_filter(e.sheet).is_some() {
                ops.push(Op::SetFilter { sheet: e.sheet, filter: self.auto_filter(e.sheet).cloned() });
            }
            if e.insert {
                let sizes: Vec<(u32, Option<f64>)> = (e.at..e.at.saturating_add(e.count)).map(|i| (i, self.size(e.sheet, e.axis, i))).collect();
                ops.push(Op::SetSizes { sheet: e.sheet, axis: e.axis, sizes });
                // And the formats and styles the new cells took from their neighbours.
                let new = |k: &Key| {
                    let i = if e.axis == Axis::Rows { k.1 } else { k.2 };
                    k.0 == e.sheet && i >= e.at && i < e.at.saturating_add(e.count)
                };
                let mut fmts: Vec<(u32, u32, String)> = self.formatted_cells().filter(|(k, _)| new(k)).map(|(k, f)| (k.1, k.2, f.to_string())).collect();
                let mut styles: Vec<(u32, u32, String)> = self.styled_cells().filter(|(k, _)| new(k)).map(|(k, st)| (k.1, k.2, st.to_json())).collect();
                fmts.sort();
                styles.sort();
                if !fmts.is_empty() {
                    ops.push(Op::SetFormats { sheet: e.sheet, cells: fmts });
                }
                if !styles.is_empty() {
                    ops.push(Op::SetStyles { sheet: e.sheet, cells: styles });
                }
            }
            let mut rewritten: Vec<(Key, String)> = formulas
                .into_iter()
                .filter_map(|(k, was)| {
                    let (r, c) = if k.0 == e.sheet { e.map_cell(k.1, k.2)? } else { (k.1, k.2) };
                    let now = self.input(k.0, r, c);
                    (now != was).then_some(((k.0, r, c), now))
                })
                .collect();
            rewritten.sort();
            // Conditional formats' ranges and formulas move too, and settle the same way.
            for (id, was) in cond_before {
                let now = self.cond_formats(id);
                if now != was.as_slice() {
                    ops.push(Op::SetCondFormats { sheet: id, rules: now.to_vec() });
                }
            }
            for s in self.sheets() {
                let cells: Vec<(u32, u32, String)> = rewritten.iter().filter(|(k, _)| k.0 == s.id).map(|(k, i)| (k.1, k.2, i.clone())).collect();
                if !cells.is_empty() {
                    ops.push(Op::SetCells { sheet: s.id, cells, infer: false });
                }
            }
            ops.extend(crate::validation::settle_restructure(&rules, self));
            // Charts' series formulas and anchors are settled the same way.
            ops.extend(crate::chart::settled(&charts, self.charts()).into_iter().map(Op::Chart));
            return Ok((ops, changes));
        }
        let Op::SetCells { sheet, cells, infer: true } = op else {
            return Ok((vec![op.clone()], self.apply(op)?));
        };
        let before: Vec<String> = cells.iter().map(|&(r, c, _)| self.format_code(*sheet, r, c).to_string()).collect();
        let changes = self.apply(op)?;
        let inferred: Vec<(u32, u32, String)> = cells
            .iter()
            .zip(before)
            .filter_map(|(&(r, c, _), was)| {
                let now = self.format_code(*sheet, r, c);
                (now != was).then(|| (r, c, now.to_string()))
            })
            .collect();
        let plain = Op::SetCells { sheet: *sheet, cells: cells.clone(), infer: false };
        let ops = if inferred.is_empty() { vec![plain] } else { vec![Op::SetFormats { sheet: *sheet, cells: inferred }, plain] };
        Ok((ops, changes))
    }
}

/// Operations that rebuild this workbook from nothing: a snapshot. Applying
/// them to any workbook gives the same sheets, inputs, formats, sizes, hidden
/// lines, default sizes, styles, merges, frozen panes and structure log (and
/// so the same values).
pub fn snapshot(wb: &Workbook) -> Vec<Op> {
    let mut ops = vec![Op::RestoreSheets { sheets: wb.sheets().to_vec(), next: Some(wb.next_sheet_id()) }];
    if !wb.structure_log().is_empty() {
        ops.push(Op::RestoreLog { log: wb.structure_log().to_vec() });
    }
    ops.extend(crate::validation::snapshot_ops(wb));
    let fresh = Workbook::new();
    let mut formats: Vec<(Key, String)> = wb.formatted_cells().map(|(k, f)| (k, f.to_string())).collect();
    let mut inputs: Vec<(Key, String)> = wb.inputs().map(|(k, i)| (k, i.to_string())).collect();
    let mut styles: Vec<(Key, String)> = wb.styled_cells().map(|(k, st)| (k, st.to_json())).collect();
    formats.sort();
    inputs.sort();
    styles.sort();
    for s in wb.sheets() {
        let id = s.id;
        for axis in [Axis::Rows, Axis::Cols] {
            let d = wb.default_size(id, axis);
            if d != fresh.default_size(0, axis) {
                ops.push(Op::SetDefaultSize { sheet: id, axis, size: d });
            }
            let sizes: Vec<(u32, Option<f64>)> =
                wb.size_runs(id, axis).into_iter().flat_map(|(a, z, v)| (a..=z).map(move |i| (i, Some(v)))).collect();
            if !sizes.is_empty() {
                ops.push(Op::SetSizes { sheet: id, axis, sizes });
            }
            let lines: Vec<(u32, bool)> = wb.hidden_lines(id, axis).into_iter().map(|i| (i, true)).collect();
            if !lines.is_empty() {
                ops.push(Op::SetHidden { sheet: id, axis, lines });
            }
        }
        let cells: Vec<(u32, u32, String)> = formats.iter().filter(|(k, _)| k.0 == id).map(|(k, f)| (k.1, k.2, f.clone())).collect();
        if !cells.is_empty() {
            ops.push(Op::SetFormats { sheet: id, cells });
        }
        let cells: Vec<(u32, u32, String)> = styles.iter().filter(|(k, _)| k.0 == id).map(|(k, f)| (k.1, k.2, f.clone())).collect();
        if !cells.is_empty() {
            ops.push(Op::SetStyles { sheet: id, cells });
        }
        if !wb.merges(id).is_empty() {
            ops.push(Op::SetMerges { sheet: id, merges: wb.merges(id).to_vec() });
        }
        let (rows, cols) = wb.frozen(id);
        if (rows, cols) != (0, 0) {
            ops.push(Op::SetFrozen { sheet: id, rows, cols });
        }
        if let Some(f) = wb.auto_filter(id) {
            ops.push(Op::SetFilter { sheet: id, filter: Some(f.clone()) });
        }
        if !wb.cond_formats(id).is_empty() {
            ops.push(Op::SetCondFormats { sheet: id, rules: wb.cond_formats(id).to_vec() });
        }
    }
    // Every sheet exists before any cell is set, so formulas across sheets resolve.
    for s in wb.sheets() {
        let cells: Vec<(u32, u32, String)> = inputs.iter().filter(|(k, _)| k.0 == s.id).map(|(k, i)| (k.1, k.2, i.clone())).collect();
        if !cells.is_empty() {
            ops.push(Op::SetCells { sheet: s.id, cells, infer: false });
        }
    }
    ops.extend(crate::chart::snapshot(wb.charts()).into_iter().map(Op::Chart));
    ops.extend(crate::pivot::op::snapshot_ops(wb));
    ops
}

// ---- Rebasing ------------------------------------------------------------------

/// Adjust `mine` to apply after `theirs`, and `theirs` to apply after `mine`,
/// where both were made against the same state. The server's order puts
/// `theirs` first, then the adjusted `mine`; a client that has already
/// applied `mine` applies the adjusted `theirs` instead and ends up the same.
///
/// - The server, given a client's operations made against an older sequence
///   number, rebases them over everything ordered since (except that client's
///   own) and keeps the first result.
/// - A client holding unconfirmed operations, when someone else's arrive,
///   keeps the first result as its new unconfirmed list and applies the second.
///
/// `resolve` maps sheet names to ids (the workbook's `sheet_id`), for
/// adjusting formulas over inserts and deletes. An error means the two can't
/// be reconciled; the client then reloads from the server.
pub fn rebase(mine: &[Op], theirs: &[Op], resolve: &dyn Fn(&str) -> Option<u32>) -> Result<(Vec<Op>, Vec<Op>), String> {
    let mut m = mine.to_vec();
    let mut t_out = Vec::new();
    for t in theirs {
        let (m2, t2) = list_over_one(&m, t, false, resolve)?;
        m = m2;
        t_out.extend(t2);
    }
    Ok((m, t_out))
}

/// `xs` after `y`, and `y` after `xs`.
fn list_over_one(xs: &[Op], y: &Op, xs_first: bool, r: &dyn Fn(&str) -> Option<u32>) -> Result<(Vec<Op>, Vec<Op>), String> {
    let mut ys = vec![y.clone()];
    let mut xs_out = Vec::new();
    for x in xs {
        let (x2, ys2) = if ys.len() == 1 {
            (x.transform(&ys[0], xs_first, r)?, ys[0].transform(x, !xs_first, r)?)
        } else {
            one_over_list(x, &ys, xs_first, r)?
        };
        xs_out.extend(x2);
        ys = ys2;
    }
    Ok((xs_out, ys))
}

/// `x` after `ys`, and `ys` after `x`.
fn one_over_list(x: &Op, ys: &[Op], x_first: bool, r: &dyn Fn(&str) -> Option<u32>) -> Result<(Vec<Op>, Vec<Op>), String> {
    let mut xs = vec![x.clone()];
    let mut ys_out = Vec::new();
    for y in ys {
        let (xs2, y2) = list_over_one(&xs, y, x_first, r)?;
        xs = xs2;
        ys_out.extend(y2);
    }
    Ok((xs, ys_out))
}

/// A sheet name not taken: "Name (2)", "Name (3)", … as Excel names copies.
fn free_name(name: &str, taken: &dyn Fn(&str) -> bool) -> String {
    (2..).map(|n| format!("{name} ({n})")).find(|n| !taken(n)).expect("a free name")
}

impl Op {
    /// This operation, adjusted to apply after `over`, which was made against
    /// the same state. `self_first` says whether this one comes first in the
    /// agreed order (so `over` overrides it where both write the same thing).
    /// Empty means it no longer does anything; more than one happens when a
    /// delete has to go around lines someone else inserted inside it.
    pub fn transform(&self, over: &Op, self_first: bool, resolve: &dyn Fn(&str) -> Option<u32>) -> Result<Vec<Op>, String> {
        use Op::*;
        if matches!(over, RestoreSheets { .. } | RestoreLog { .. }) {
            return Err("The workbook was replaced; reload it".into());
        }
        if matches!(self, RestoreSheets { .. } | RestoreLog { .. }) {
            return Ok(vec![self.clone()]);
        }
        if let Some(out) = crate::validation::transform(self, over, self_first, resolve) {
            return out;
        }
        if let Chart(c) = self {
            return Ok(c.transform(over, self_first, resolve)?.into_iter().map(Chart).collect());
        }
        if let Some(out) = crate::pivot::op::transform(self, over, self_first) {
            return Ok(out);
        }
        // Whatever acts on a deleted sheet goes with it.
        if let DeleteSheet { id, name } = over {
            if self.sheet() == Some(*id) {
                return Ok(Vec::new());
            }
            if let SetCells { sheet, cells, infer } = self {
                let cells = cells.iter().map(|(r, c, i)| (*r, *c, rewrite_sheet_refs(i, name, None))).collect();
                return Ok(vec![SetCells { sheet: *sheet, cells, infer: *infer }]);
            }
            if let SetCondFormats { sheet, rules } = self {
                return Ok(vec![SetCondFormats { sheet: *sheet, rules: crate::cf::renamed_rules(rules, name, None) }]);
            }
            return Ok(vec![self.clone()]);
        }
        let out = match (self, over) {
            // ---- Over an insert or delete of rows or columns
            (SetCells { sheet, cells, infer }, Restructure(e)) => {
                let cells: Vec<(u32, u32, String)> = cells
                    .iter()
                    .filter_map(|(r, c, input)| {
                        let (r, c) = if *sheet == e.sheet { e.map_cell(*r, *c)? } else { (*r, *c) };
                        let input = if input.starts_with('=') { adjust_refs(input, *sheet, resolve, e) } else { input.clone() };
                        Some((r, c, input))
                    })
                    .collect();
                non_empty(&cells, || SetCells { sheet: *sheet, cells: cells.clone(), infer: *infer })
            }
            (SetFormats { sheet, cells }, Restructure(e)) if *sheet == e.sheet => {
                let cells: Vec<_> = cells.iter().filter_map(|(r, c, f)| e.map_cell(*r, *c).map(|(r, c)| (r, c, f.clone()))).collect();
                non_empty(&cells, || SetFormats { sheet: *sheet, cells: cells.clone() })
            }
            (SetSizes { sheet, axis, sizes }, Restructure(e)) if *sheet == e.sheet && *axis == e.axis => {
                let out: Vec<(u32, Option<f64>)> = sizes.iter().filter_map(|(i, v)| e.map_index(*i).map(|i| (i, *v))).collect();
                non_empty(&out, || SetSizes { sheet: *sheet, axis: *axis, sizes: out.clone() })
            }
            (SetHidden { sheet, axis, lines }, Restructure(e)) if *sheet == e.sheet && *axis == e.axis => {
                let out: Vec<(u32, bool)> = lines.iter().filter_map(|(i, h)| e.map_index(*i).map(|i| (i, *h))).collect();
                non_empty(&out, || SetHidden { sheet: *sheet, axis: *axis, lines: out.clone() })
            }
            (SetStyles { sheet, cells }, Restructure(e)) if *sheet == e.sheet => {
                let cells: Vec<_> = cells.iter().filter_map(|(r, c, f)| e.map_cell(*r, *c).map(|(r, c)| (r, c, f.clone()))).collect();
                non_empty(&cells, || SetStyles { sheet: *sheet, cells: cells.clone() })
            }
            // Merges move, grow and shrink as the workbook moves them; one
            // left a single cell, or deleted, is no merge.
            (Merge { sheet, area }, Restructure(e)) if *sheet == e.sheet => match map_merge(*area, e) {
                Some(area) => vec![Merge { sheet: *sheet, area }],
                None => Vec::new(),
            },
            (Unmerge { sheet, areas }, Restructure(e)) if *sheet == e.sheet => {
                let areas: Vec<Area> = areas.iter().filter_map(|a| map_merge(*a, e)).collect();
                non_empty(&areas, || Unmerge { sheet: *sheet, areas: areas.clone() })
            }
            (SetMerges { sheet, merges }, Restructure(e)) if *sheet == e.sheet => {
                vec![SetMerges { sheet: *sheet, merges: crate::workbook::moved_merges(merges, e) }]
            }
            (SetFilter { sheet, filter }, Restructure(e)) if *sheet == e.sheet => {
                vec![SetFilter { sheet: *sheet, filter: filter.as_ref().and_then(|f| crate::filter::moved_filter(f, e)) }]
            }
            (SetFrozen { sheet, rows, cols }, Restructure(e)) if *sheet == e.sheet => {
                let (rows, cols) = moved_frozen((*rows, *cols), e);
                vec![SetFrozen { sheet: *sheet, rows, cols }]
            }
            (Restructure(mine), Restructure(e)) => restructure_over(mine, e, self_first).into_iter().map(Restructure).collect(),
            (SetCondFormats { sheet, rules }, Restructure(e)) => {
                // Kept even if nothing is left: the list is then empty on both sides.
                vec![SetCondFormats { sheet: *sheet, rules: crate::cf::moved_rules(rules, *sheet, e, resolve) }]
            }

            // ---- Over the same kind of write: in the agreed order the later
            // one wins, so the earlier drops whatever the later also writes.
            (SetCells { sheet, cells, infer }, SetCells { sheet: s2, cells: c2, .. }) if self_first && sheet == s2 => {
                let cells: Vec<_> = cells.iter().filter(|(r, c, _)| !c2.iter().any(|(r2, cc, _)| r2 == r && cc == c)).cloned().collect();
                non_empty(&cells, || SetCells { sheet: *sheet, cells: cells.clone(), infer: *infer })
            }
            (SetFormats { sheet, cells }, SetFormats { sheet: s2, cells: c2 }) if self_first && sheet == s2 => {
                let cells: Vec<_> = cells.iter().filter(|(r, c, _)| !c2.iter().any(|(r2, cc, _)| r2 == r && cc == c)).cloned().collect();
                non_empty(&cells, || SetFormats { sheet: *sheet, cells: cells.clone() })
            }
            (SetSizes { sheet, axis, sizes }, SetSizes { sheet: s2, axis: a2, sizes: z2 }) if self_first && sheet == s2 && axis == a2 => {
                let sizes: Vec<_> = sizes.iter().filter(|(i, _)| !z2.iter().any(|(j, _)| i == j)).copied().collect();
                non_empty(&sizes, || SetSizes { sheet: *sheet, axis: *axis, sizes: sizes.clone() })
            }
            (SetHidden { sheet, axis, lines }, SetHidden { sheet: s2, axis: a2, lines: l2 }) if self_first && sheet == s2 && axis == a2 => {
                let lines: Vec<_> = lines.iter().filter(|(i, _)| !l2.iter().any(|(j, _)| i == j)).copied().collect();
                non_empty(&lines, || SetHidden { sheet: *sheet, axis: *axis, lines: lines.clone() })
            }
            (SetDefaultSize { sheet, axis, .. }, SetDefaultSize { sheet: s2, axis: a2, .. }) if self_first && sheet == s2 && axis == a2 => {
                Vec::new()
            }
            (SetStyles { sheet, cells }, SetStyles { sheet: s2, cells: c2 }) if self_first && sheet == s2 => {
                let cells: Vec<_> = cells.iter().filter(|(r, c, _)| !c2.iter().any(|(r2, cc, _)| r2 == r && cc == c)).cloned().collect();
                non_empty(&cells, || SetStyles { sheet: *sheet, cells: cells.clone() })
            }
            // Of two overlapping merges, the later replaces the earlier (as
            // applying them in order does), so the earlier gives way.
            (Merge { sheet, area }, Merge { sheet: s2, area: a2 }) if self_first && sheet == s2 && areas_overlap(*area, *a2) => Vec::new(),
            (SetFrozen { sheet, .. }, SetFrozen { sheet: s2, .. }) if self_first && sheet == s2 => Vec::new(),
            (SetFilter { sheet, .. }, SetFilter { sheet: s2, .. }) if self_first && sheet == s2 => Vec::new(),
            // Rows hidden or shown by hand at the same moment stay that way,
            // whichever lands first: a filter shows its old rows and hides its
            // new ones, so it re-applies the other person's choice after itself.
            (SetFilter { sheet, .. }, SetHidden { sheet: s2, axis: Axis::Rows, lines }) if sheet == s2 => {
                vec![self.clone(), SetHidden { sheet: *s2, axis: Axis::Rows, lines: lines.clone() }]
            }
            // A settled list takes in concurrent merges and unmerges whatever
            // the order, so they aren't lost to someone's insert; of two
            // lists, the later wins.
            (SetMerges { sheet, merges }, Merge { sheet: s2, area }) if sheet == s2 => {
                let mut list: Vec<Area> = merges.iter().copied().filter(|m| !areas_overlap(*m, *area)).collect();
                list.push(*area);
                vec![SetMerges { sheet: *sheet, merges: crate::workbook::normalize_merges(&list) }]
            }
            (SetMerges { sheet, merges }, Unmerge { sheet: s2, areas }) if sheet == s2 => {
                vec![SetMerges { sheet: *sheet, merges: merges.iter().copied().filter(|m| !areas.contains(m)).collect() }]
            }
            (SetMerges { sheet, .. }, SetMerges { sheet: s2, .. }) if self_first && sheet == s2 => Vec::new(),
            // A sheet's whole rule list: the later one wins.
            (SetCondFormats { sheet, .. }, SetCondFormats { sheet: s2, .. }) if self_first && sheet == s2 => Vec::new(),
            (SetCondFormats { sheet, rules }, RenameSheet { from, name, .. }) => {
                vec![SetCondFormats { sheet: *sheet, rules: crate::cf::renamed_rules(rules, from, Some(name)) }]
            }

            // ---- Over a rename
            (SetCells { sheet, cells, infer }, RenameSheet { from, name, .. }) => {
                let cells = cells.iter().map(|(r, c, i)| (*r, *c, rewrite_sheet_refs(i, from, Some(name)))).collect();
                vec![SetCells { sheet: *sheet, cells, infer: *infer }]
            }
            (RenameSheet { id, name: mine, .. }, RenameSheet { id: id2, name, .. }) if id == id2 => {
                if self_first {
                    Vec::new()
                } else {
                    vec![RenameSheet { id: *id, from: name.clone(), name: mine.clone() }]
                }
            }
            (RenameSheet { name: mine, .. }, RenameSheet { name, .. } | AddSheet { name, .. }) if mine.eq_ignore_ascii_case(name) => {
                // Someone else took the name first: this rename is refused,
                // as it would be if they had been a moment earlier. (Ordered
                // first, it would stand; only a client holding it unconfirmed
                // would need that, and clients don't hold sheet operations.)
                if self_first {
                    vec![self.clone()]
                } else {
                    Vec::new()
                }
            }
            (DeleteSheet { id, .. }, RenameSheet { id: id2, name, .. }) if id == id2 => vec![DeleteSheet { id: *id, name: name.clone() }],

            // ---- Over a new sheet
            (AddSheet { id, name }, AddSheet { id: id2, name: n2 } | RenameSheet { id: id2, name: n2, .. }) => {
                if self_first {
                    // Only a client holding this unconfirmed would need it
                    // adjusted, and clients don't hold sheet operations.
                    return Ok(vec![self.clone()]);
                }
                let id = if matches!(over, AddSheet { .. }) && *id <= *id2 { *id2 + 1 } else { *id };
                let name = if name.eq_ignore_ascii_case(n2) {
                    free_name(name, &|n| resolve(n).is_some() || n.eq_ignore_ascii_case(n2))
                } else {
                    name.clone()
                };
                vec![AddSheet { id, name }]
            }

            // ---- Over a move: the later move of the same sheet wins.
            (MoveSheet { id, .. }, MoveSheet { id: id2, .. }) if self_first && id == id2 => Vec::new(),

            _ => vec![self.clone()],
        };
        Ok(out)
    }
}

/// A merged area after an insert or delete, as `moved_merges` moves it.
fn map_merge((r0, c0, r1, c1): Area, e: &StructEdit) -> Option<Area> {
    e.map_area(r0, c0, r1, c1).filter(|a| a.0 != a.2 || a.1 != a.3)
}

fn non_empty<T>(items: &[T], op: impl FnOnce() -> Op) -> Vec<Op> {
    if items.is_empty() {
        Vec::new()
    } else {
        vec![op()]
    }
}

/// An insert or delete, adjusted to apply after another on the same sheet.
fn restructure_over(mine: &StructEdit, e: &StructEdit, mine_first: bool) -> Vec<StructEdit> {
    if mine.sheet != e.sheet || mine.axis != e.axis {
        return vec![*mine];
    }
    if mine.insert {
        let at = if e.insert {
            // Two inserts at the same line: the one ordered first stays nearer
            // the top (or left), the other goes after it.
            if mine.at > e.at || (mine.at == e.at && !mine_first) {
                mine.at.saturating_add(e.count)
            } else {
                mine.at
            }
        } else if mine.at > e.at && mine.at < e.at + e.count {
            // Inserting inside lines someone deleted at the same moment: the
            // delete takes the new lines too (see below), so the insert goes.
            return Vec::new();
        } else {
            e.map_index(mine.at).unwrap_or(e.at)
        };
        return vec![StructEdit { at, ..*mine }];
    }
    let (lo, hi) = (mine.at, mine.at + mine.count - 1);
    if e.insert {
        if e.at > lo && e.at <= hi {
            // Someone inserted lines inside the ones being deleted: the delete
            // takes them too. Keeping them (deleting either side) diverges once
            // a third edit is in flight: a range reaching into the deleted
            // lines grows over the new ones on one copy, but has already shrunk
            // past them on another, where inserting at its edge doesn't widen
            // it. Removing them is the same whatever the order, and matches
            // "an edit in deleted lines is dropped".
            return vec![StructEdit { count: mine.count + e.count, ..*mine }];
        }
        let at = if e.at <= lo { lo.saturating_add(e.count) } else { lo };
        return vec![StructEdit { at, ..*mine }];
    }
    // Both deleting: delete whatever of mine is left.
    match e.map_span(lo, hi) {
        None => Vec::new(),
        Some((a, b)) => vec![StructEdit { at: a, count: b - a + 1, ..*mine }],
    }
}

// ---- Writing JSON --------------------------------------------------------------

fn push_str(out: &mut String, s: &str) {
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

/// A number as JSON. Rust's `Display` for f64 is the shortest text that reads
/// back to the same value, and never uses exponents, so it's valid JSON.
/// JSON has no infinities or NaN; they're written as null.
fn push_num(out: &mut String, v: f64) {
    if v.is_finite() {
        out.push_str(&v.to_string());
    } else {
        out.push_str("null");
    }
}

fn axis_name(a: Axis) -> &'static str {
    match a {
        Axis::Rows => "rows",
        Axis::Cols => "cols",
    }
}

fn push_cells(out: &mut String, cells: &[(u32, u32, String)]) {
    out.push('[');
    for (i, (r, c, s)) in cells.iter().enumerate() {
        if i > 0 {
            out.push(',');
        }
        out.push_str(&format!("[{r},{c},"));
        push_str(out, s);
        out.push(']');
    }
    out.push(']');
}

impl Op {
    /// The operation as one JSON object, `{"v":1,"op":"…",…}`.
    pub fn to_json(&self) -> String {
        let name = match self {
            Op::SetCells { .. } => "set_cells",
            Op::SetFormats { .. } => "set_formats",
            Op::AddSheet { .. } => "add_sheet",
            Op::RenameSheet { .. } => "rename_sheet",
            Op::DeleteSheet { .. } => "delete_sheet",
            Op::MoveSheet { .. } => "move_sheet",
            Op::Restructure(e) if e.insert => "insert",
            Op::Restructure(_) => "delete",
            Op::SetSizes { .. } => "set_sizes",
            Op::SetHidden { .. } => "set_hidden",
            Op::SetDefaultSize { .. } => "set_default_size",
            Op::SetStyles { .. } => "set_styles",
            Op::Merge { .. } => "merge",
            Op::Unmerge { .. } => "unmerge",
            Op::SetMerges { .. } => "set_merges",
            Op::SetFrozen { .. } => "set_frozen",
            Op::SetFilter { .. } => "set_filter",
            Op::SetCondFormats { .. } => "set_cond_formats",
            Op::RestoreSheets { .. } => "restore_sheets",
            Op::RestoreLog { .. } => "restore_log",
            Op::SetValidations { .. } => "set_validations",
            Op::RestoreNames { .. } => "restore_names",
            Op::Chart(c) => c.name(),
            Op::Pivot(p) => p.op_name(),
        };
        let mut o = format!("{{\"v\":{VERSION},\"op\":\"{name}\"");
        match self {
            Op::SetCells { sheet, cells, infer } => {
                o.push_str(&format!(",\"sheet\":{sheet},\"cells\":"));
                push_cells(&mut o, cells);
                o.push_str(&format!(",\"infer\":{infer}"));
            }
            Op::SetFormats { sheet, cells } => {
                o.push_str(&format!(",\"sheet\":{sheet},\"cells\":"));
                push_cells(&mut o, cells);
            }
            Op::AddSheet { id, name } => {
                o.push_str(&format!(",\"id\":{id},\"name\":"));
                push_str(&mut o, name);
            }
            Op::RenameSheet { id, from, name } => {
                o.push_str(&format!(",\"id\":{id},\"from\":"));
                push_str(&mut o, from);
                o.push_str(",\"name\":");
                push_str(&mut o, name);
            }
            Op::DeleteSheet { id, name } => {
                o.push_str(&format!(",\"id\":{id},\"name\":"));
                push_str(&mut o, name);
            }
            Op::MoveSheet { id, to } => o.push_str(&format!(",\"id\":{id},\"to\":{to}")),
            Op::Restructure(e) => {
                o.push_str(&format!(",\"sheet\":{},\"axis\":\"{}\",\"at\":{},\"count\":{}", e.sheet, axis_name(e.axis), e.at, e.count))
            }
            Op::SetSizes { sheet, axis, sizes } => {
                o.push_str(&format!(",\"sheet\":{sheet},\"axis\":\"{}\",\"sizes\":[", axis_name(*axis)));
                for (i, (n, v)) in sizes.iter().enumerate() {
                    if i > 0 {
                        o.push(',');
                    }
                    o.push_str(&format!("[{n},"));
                    match v {
                        Some(v) => push_num(&mut o, *v),
                        None => o.push_str("null"),
                    }
                    o.push(']');
                }
                o.push(']');
            }
            Op::SetHidden { sheet, axis, lines } => {
                let items: Vec<String> = lines.iter().map(|(n, h)| format!("[{n},{h}]")).collect();
                o.push_str(&format!(",\"sheet\":{sheet},\"axis\":\"{}\",\"lines\":[{}]", axis_name(*axis), items.join(",")));
            }
            Op::SetDefaultSize { sheet, axis, size } => {
                o.push_str(&format!(",\"sheet\":{sheet},\"axis\":\"{}\",\"size\":", axis_name(*axis)));
                push_num(&mut o, *size);
            }
            Op::SetCondFormats { sheet, rules } => {
                o.push_str(&format!(",\"sheet\":{sheet},\"rules\":{}", crate::cf::rules_to_json(rules)));
            }
            Op::SetStyles { sheet, cells } => {
                o.push_str(&format!(",\"sheet\":{sheet},\"cells\":"));
                push_cells(&mut o, cells);
            }
            Op::Merge { sheet, area: (r0, c0, r1, c1) } => o.push_str(&format!(",\"sheet\":{sheet},\"area\":[{r0},{c0},{r1},{c1}]")),
            Op::Unmerge { sheet, areas } => {
                let items: Vec<String> = areas.iter().map(|(r0, c0, r1, c1)| format!("[{r0},{c0},{r1},{c1}]")).collect();
                o.push_str(&format!(",\"sheet\":{sheet},\"areas\":[{}]", items.join(",")));
            }
            Op::SetMerges { sheet, merges } => {
                let items: Vec<String> = merges.iter().map(|(r0, c0, r1, c1)| format!("[{r0},{c0},{r1},{c1}]")).collect();
                o.push_str(&format!(",\"sheet\":{sheet},\"merges\":[{}]", items.join(",")));
            }
            Op::SetFrozen { sheet, rows, cols } => o.push_str(&format!(",\"sheet\":{sheet},\"rows\":{rows},\"cols\":{cols}")),
            Op::SetFilter { sheet, filter } => {
                o.push_str(&format!(",\"sheet\":{sheet},\"filter\":{}", filter.as_ref().map_or("null".to_string(), |f| f.to_json())));
            }
            Op::RestoreSheets { sheets, next } => {
                if let Some(n) = next {
                    o.push_str(&format!(",\"next\":{n}"));
                }
                o.push_str(",\"sheets\":[");
                for (i, s) in sheets.iter().enumerate() {
                    if i > 0 {
                        o.push(',');
                    }
                    o.push_str(&format!("[{},", s.id));
                    push_str(&mut o, &s.name);
                    o.push(']');
                }
                o.push(']');
            }
            Op::RestoreLog { log } => {
                let items: Vec<String> = log
                    .iter()
                    .map(|e| {
                        let kind = if e.insert { "insert" } else { "delete" };
                        format!("[{},\"{}\",\"{kind}\",{},{}]", e.sheet, axis_name(e.axis), e.at, e.count)
                    })
                    .collect();
                o.push_str(&format!(",\"log\":[{}]", items.join(",")));
            }
            Op::SetValidations { sheet, rules } => {
                o.push_str(&format!(",\"sheet\":{sheet},\"rules\":{}", crate::validation::rules_json(rules)))
            }
            Op::RestoreNames { names } => o.push_str(&format!(",\"names\":{}", crate::validation::names_json(names))),
            Op::Chart(c) => c.to_json_fields(&mut o),
            Op::Pivot(p) => p.push_json(&mut o),
        }
        o.push('}');
        o
    }

    /// Read one operation. Rejects other versions, unknown operations, and
    /// missing or mistyped fields; ignores fields it doesn't know.
    pub fn from_json(text: &str) -> Result<Op, String> {
        Op::from_value(&Json::parse(text)?)
    }

    /// Read a JSON array of operations (a batch, or a snapshot).
    pub fn list_from_json(text: &str) -> Result<Vec<Op>, String> {
        match Json::parse(text)? {
            Json::Arr(items) => items.iter().map(Op::from_value).collect(),
            _ => Err("Expected an array of operations".into()),
        }
    }

    pub fn from_value(j: &Json) -> Result<Op, String> {
        let Json::Obj(_) = j else { return Err("An operation must be an object".into()) };
        match j.get("v") {
            Some(Json::Num(v)) if *v == VERSION as f64 => {}
            Some(Json::Num(v)) => return Err(format!("Unsupported operation version {v}")),
            Some(_) => return Err("\"v\" must be a number".into()),
            None => return Err("An operation needs a version (\"v\")".into()),
        }
        let kind = match j.get("op") {
            Some(Json::Str(s)) => s.as_str(),
            _ => return Err("An operation needs a name (\"op\")".into()),
        };
        if let Some(c) = crate::chart::ChartOp::from_json(kind, j) {
            return c.map(Op::Chart);
        }
        let u = |k: &str| field(j, k).and_then(|v| uint(v, k));
        let s = |k: &str| field(j, k).and_then(|v| string(v, k));
        let axis = || field(j, "axis").and_then(axis_of);
        let op = match kind {
            "set_cells" => Op::SetCells {
                sheet: u("sheet")?,
                cells: cells_of(field(j, "cells")?)?,
                infer: match j.get("infer") {
                    None | Some(Json::Null) => false,
                    Some(Json::Bool(b)) => *b,
                    Some(_) => return Err("\"infer\" must be true or false".into()),
                },
            },
            "set_formats" => Op::SetFormats { sheet: u("sheet")?, cells: cells_of(field(j, "cells")?)? },
            "add_sheet" => Op::AddSheet { id: u("id")?, name: s("name")? },
            "rename_sheet" => Op::RenameSheet { id: u("id")?, from: s("from")?, name: s("name")? },
            "delete_sheet" => Op::DeleteSheet { id: u("id")?, name: s("name")? },
            "move_sheet" => Op::MoveSheet { id: u("id")?, to: u("to")? },
            "insert" | "delete" => Op::Restructure(StructEdit {
                sheet: u("sheet")?,
                axis: axis()?,
                at: u("at")?,
                count: u("count")?,
                insert: kind == "insert",
            }),
            "set_sizes" => Op::SetSizes {
                sheet: u("sheet")?,
                axis: axis()?,
                sizes: pairs(field(j, "sizes")?, |v| match v {
                    Json::Null => Ok(None),
                    Json::Num(n) => Ok(Some(*n)),
                    _ => Err("A size must be a number or null".into()),
                })?,
            },
            "set_hidden" => Op::SetHidden {
                sheet: u("sheet")?,
                axis: axis()?,
                lines: pairs(field(j, "lines")?, |v| match v {
                    Json::Bool(b) => Ok(*b),
                    _ => Err("Hidden must be true or false".into()),
                })?,
            },
            "set_default_size" => Op::SetDefaultSize {
                sheet: u("sheet")?,
                axis: axis()?,
                size: match field(j, "size")? {
                    Json::Num(n) => *n,
                    _ => return Err("\"size\" must be a number".into()),
                },
            },
            "set_styles" => Op::SetStyles { sheet: u("sheet")?, cells: cells_of(field(j, "cells")?)? },
            "merge" => Op::Merge { sheet: u("sheet")?, area: area_of(field(j, "area")?)? },
            "unmerge" => Op::Unmerge { sheet: u("sheet")?, areas: array(field(j, "areas")?, "areas")?.iter().map(area_of).collect::<Result<_, _>>()? },
            "set_merges" => Op::SetMerges { sheet: u("sheet")?, merges: array(field(j, "merges")?, "merges")?.iter().map(area_of).collect::<Result<_, _>>()? },
            "set_frozen" => Op::SetFrozen { sheet: u("sheet")?, rows: u("rows")?, cols: u("cols")? },
            "set_filter" => Op::SetFilter {
                sheet: u("sheet")?,
                filter: match j.get("filter") {
                    None | Some(Json::Null) => None,
                    Some(f) => Some(crate::filter::AutoFilter::from_json(f)?),
                },
            },
            "set_cond_formats" => Op::SetCondFormats { sheet: u("sheet")?, rules: crate::cf::rules_from_json(field(j, "rules")?)? },
            "restore_sheets" => Op::RestoreSheets {
                sheets: array(field(j, "sheets")?, "sheets")?
                    .iter()
                    .map(|item| match item {
                        Json::Arr(a) if a.len() == 2 => Ok(SheetInfo { id: uint(&a[0], "sheet id")?, name: string(&a[1], "sheet name")? }),
                        _ => Err("A sheet is [id, \"name\"]".to_string()),
                    })
                    .collect::<Result<_, _>>()?,
                // Optional: snapshots before it was added leave it out.
                next: match j.get("next") {
                    None | Some(Json::Null) => None,
                    Some(v) => Some(uint(v, "next")?),
                },
            },
            "restore_log" => Op::RestoreLog {
                log: array(field(j, "log")?, "log")?
                    .iter()
                    .map(|item| match item {
                        Json::Arr(a) if a.len() == 5 => Ok(StructEdit {
                            sheet: uint(&a[0], "sheet")?,
                            axis: axis_of(&a[1])?,
                            insert: match &a[2] {
                                Json::Str(k) if k == "insert" => true,
                                Json::Str(k) if k == "delete" => false,
                                _ => return Err("A log entry's kind is \"insert\" or \"delete\"".to_string()),
                            },
                            at: uint(&a[3], "at")?,
                            count: uint(&a[4], "count")?,
                        }),
                        _ => Err("A log entry is [sheet, axis, kind, at, count]".to_string()),
                    })
                    .collect::<Result<_, _>>()?,
            },
            "set_validations" => Op::SetValidations { sheet: u("sheet")?, rules: crate::validation::rules_from_json(field(j, "rules")?)? },
            "restore_names" => Op::RestoreNames { names: crate::validation::names_from_json(field(j, "names")?)? },
            "create_pivot" | "set_pivot" | "refresh_pivot" | "delete_pivot" => Op::Pivot(crate::pivot::op::PivotOp::from_value(kind, j)?),
            other => return Err(format!("Unknown operation \"{other}\"")),
        };
        Ok(op)
    }
}

/// A list of operations as a JSON array.
pub fn list_to_json(ops: &[Op]) -> String {
    let items: Vec<String> = ops.iter().map(Op::to_json).collect();
    format!("[{}]", items.join(","))
}

fn field<'a>(j: &'a Json, k: &str) -> Result<&'a Json, String> {
    j.get(k).ok_or_else(|| format!("Missing \"{k}\""))
}

fn uint(v: &Json, what: &str) -> Result<u32, String> {
    match v {
        Json::Num(n) if n.fract() == 0.0 && *n >= 0.0 && *n <= u32::MAX as f64 => Ok(*n as u32),
        _ => Err(format!("\"{what}\" must be a whole number from 0")),
    }
}

fn string(v: &Json, what: &str) -> Result<String, String> {
    match v {
        Json::Str(s) => Ok(s.clone()),
        _ => Err(format!("\"{what}\" must be a string")),
    }
}

fn array<'a>(v: &'a Json, what: &str) -> Result<&'a [Json], String> {
    match v {
        Json::Arr(a) => Ok(a),
        _ => Err(format!("\"{what}\" must be an array")),
    }
}

fn axis_of(v: &Json) -> Result<Axis, String> {
    match v {
        Json::Str(s) if s == "rows" => Ok(Axis::Rows),
        Json::Str(s) if s == "cols" => Ok(Axis::Cols),
        _ => Err("\"axis\" must be \"rows\" or \"cols\"".into()),
    }
}

fn cells_of(v: &Json) -> Result<Vec<(u32, u32, String)>, String> {
    array(v, "cells")?
        .iter()
        .map(|item| match item {
            Json::Arr(a) if a.len() == 3 => Ok((uint(&a[0], "row")?, uint(&a[1], "col")?, string(&a[2], "cell text")?)),
            _ => Err("A cell is [row, col, \"text\"]".to_string()),
        })
        .collect()
}

fn area_of(v: &Json) -> Result<Area, String> {
    match v {
        Json::Arr(a) if a.len() == 4 => Ok((uint(&a[0], "row")?, uint(&a[1], "col")?, uint(&a[2], "row")?, uint(&a[3], "col")?)),
        _ => Err("An area is [top, left, bottom, right]".to_string()),
    }
}

fn pairs<T>(v: &Json, value: impl Fn(&Json) -> Result<T, String>) -> Result<Vec<(u32, T)>, String> {
    array(v, "lines")?
        .iter()
        .map(|item| match item {
            Json::Arr(a) if a.len() == 2 => Ok((uint(&a[0], "index")?, value(&a[1])?)),
            _ => Err("Expected [index, value]".to_string()),
        })
        .collect()
}

// ---- Reading JSON --------------------------------------------------------------

/// A parsed JSON value. Objects keep their keys in order (duplicates: the
/// first wins on lookup).
#[derive(Clone, Debug, PartialEq)]
pub enum Json {
    Null,
    Bool(bool),
    Num(f64),
    Str(String),
    Arr(Vec<Json>),
    Obj(Vec<(String, Json)>),
}

/// How deeply arrays and objects may nest. Operations need four levels; the
/// limit keeps hostile input from exhausting the stack.
const MAX_DEPTH: usize = 64;

impl Json {
    /// Parse JSON text (RFC 8259), the whole of it.
    pub fn parse(text: &str) -> Result<Json, String> {
        let mut p = Parser { s: text.as_bytes(), i: 0, text };
        let v = p.value(0)?;
        p.ws();
        if p.i != p.s.len() {
            return Err(p.err("Unexpected text after the value"));
        }
        Ok(v)
    }

    pub fn get(&self, key: &str) -> Option<&Json> {
        match self {
            Json::Obj(items) => items.iter().find(|(k, _)| k == key).map(|(_, v)| v),
            _ => None,
        }
    }
}

struct Parser<'a> {
    s: &'a [u8],
    i: usize,
    text: &'a str,
}

impl Parser<'_> {
    fn err(&self, msg: &str) -> String {
        format!("{msg} at byte {}", self.i)
    }

    fn ws(&mut self) {
        while matches!(self.s.get(self.i), Some(b' ' | b'\t' | b'\n' | b'\r')) {
            self.i += 1;
        }
    }

    fn eat(&mut self, word: &str) -> bool {
        if self.s[self.i..].starts_with(word.as_bytes()) {
            self.i += word.len();
            true
        } else {
            false
        }
    }

    fn value(&mut self, depth: usize) -> Result<Json, String> {
        if depth > MAX_DEPTH {
            return Err(self.err("Nested too deeply"));
        }
        self.ws();
        match self.s.get(self.i) {
            None => Err(self.err("Unexpected end")),
            Some(b'{') => {
                self.i += 1;
                let mut items = Vec::new();
                self.ws();
                if self.eat("}") {
                    return Ok(Json::Obj(items));
                }
                loop {
                    self.ws();
                    if self.s.get(self.i) != Some(&b'"') {
                        return Err(self.err("Expected a key"));
                    }
                    let k = self.string()?;
                    self.ws();
                    if !self.eat(":") {
                        return Err(self.err("Expected ':'"));
                    }
                    let v = self.value(depth + 1)?;
                    items.push((k, v));
                    self.ws();
                    if self.eat(",") {
                        continue;
                    }
                    if self.eat("}") {
                        return Ok(Json::Obj(items));
                    }
                    return Err(self.err("Expected ',' or '}'"));
                }
            }
            Some(b'[') => {
                self.i += 1;
                let mut items = Vec::new();
                self.ws();
                if self.eat("]") {
                    return Ok(Json::Arr(items));
                }
                loop {
                    items.push(self.value(depth + 1)?);
                    self.ws();
                    if self.eat(",") {
                        continue;
                    }
                    if self.eat("]") {
                        return Ok(Json::Arr(items));
                    }
                    return Err(self.err("Expected ',' or ']'"));
                }
            }
            Some(b'"') => self.string().map(Json::Str),
            Some(b't') if self.eat("true") => Ok(Json::Bool(true)),
            Some(b'f') if self.eat("false") => Ok(Json::Bool(false)),
            Some(b'n') if self.eat("null") => Ok(Json::Null),
            Some(b'-' | b'0'..=b'9') => self.number(),
            Some(_) => Err(self.err("Unexpected character")),
        }
    }

    fn number(&mut self) -> Result<Json, String> {
        let start = self.i;
        let digits = |p: &mut Self| {
            let from = p.i;
            while matches!(p.s.get(p.i), Some(b'0'..=b'9')) {
                p.i += 1;
            }
            p.i > from
        };
        self.eat("-");
        if self.eat("0") {
            // JSON allows no leading zeros.
        } else if !digits(self) {
            return Err(self.err("Expected a digit"));
        }
        if self.eat(".") && !digits(self) {
            return Err(self.err("Expected a digit after '.'"));
        }
        if matches!(self.s.get(self.i), Some(b'e' | b'E')) {
            self.i += 1;
            if !self.eat("+") {
                self.eat("-");
            }
            if !digits(self) {
                return Err(self.err("Expected an exponent"));
            }
        }
        let n: f64 = self.text[start..self.i].parse().map_err(|_| self.err("Bad number"))?;
        if !n.is_finite() {
            return Err(self.err("Number out of range"));
        }
        Ok(Json::Num(n))
    }

    fn hex4(&mut self) -> Result<u32, String> {
        let h = self.text.get(self.i..self.i + 4).ok_or_else(|| self.err("Short \\u escape"))?;
        let v = u32::from_str_radix(h, 16).map_err(|_| self.err("Bad \\u escape"))?;
        if !h.bytes().all(|b| b.is_ascii_hexdigit()) {
            return Err(self.err("Bad \\u escape"));
        }
        self.i += 4;
        Ok(v)
    }

    /// A string, starting at its opening quote.
    fn string(&mut self) -> Result<String, String> {
        self.i += 1;
        let mut out = String::new();
        loop {
            // Copy the run up to the next quote, backslash or control character
            // in one go; those are all ASCII, so the run is whole UTF-8.
            let from = self.i;
            while matches!(self.s.get(self.i), Some(&b) if b != b'"' && b != b'\\' && b >= 0x20) {
                self.i += 1;
            }
            out.push_str(&self.text[from..self.i]);
            match self.s.get(self.i) {
                None => return Err(self.err("Unterminated string")),
                Some(b'"') => {
                    self.i += 1;
                    return Ok(out);
                }
                Some(b'\\') => {
                    self.i += 1;
                    let Some(&c) = self.s.get(self.i) else { return Err(self.err("Unterminated string")) };
                    self.i += 1;
                    match c {
                        b'"' => out.push('"'),
                        b'\\' => out.push('\\'),
                        b'/' => out.push('/'),
                        b'b' => out.push('\u{8}'),
                        b'f' => out.push('\u{c}'),
                        b'n' => out.push('\n'),
                        b'r' => out.push('\r'),
                        b't' => out.push('\t'),
                        b'u' => {
                            let hi = self.hex4()?;
                            let code = if (0xD800..0xDC00).contains(&hi) {
                                // A surrogate pair spells one character beyond U+FFFF.
                                if !self.eat("\\u") {
                                    return Err(self.err("Unpaired surrogate"));
                                }
                                let lo = self.hex4()?;
                                if !(0xDC00..0xE000).contains(&lo) {
                                    return Err(self.err("Unpaired surrogate"));
                                }
                                0x10000 + ((hi - 0xD800) << 10) + (lo - 0xDC00)
                            } else {
                                hi
                            };
                            out.push(char::from_u32(code).ok_or_else(|| self.err("Unpaired surrogate"))?);
                        }
                        _ => return Err(self.err("Bad escape")),
                    }
                }
                Some(_) => return Err(self.err("Control character in string")),
            }
        }
    }
}
