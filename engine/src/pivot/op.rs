//! Pivot operations (see docs/collaboration.md, section 8 and "Pivot tables").
//!
//! A pivot's output is computed from its source, but the source may be
//! changing in someone else's copy at the same moment, so operations sent to
//! others carry their output: `Create` and `Set` are settled with the cells
//! they wrote, and a `Refresh` is sent as the `Set` it amounts to (the model
//! with its refreshed items, and the cells). Every copy then shows exactly
//! what the person who refreshed saw, the way a pivot in Excel shows its
//! source as of its last refresh, rather than copies differing because a
//! concurrent source edit landed before the refresh in one and after it in
//! another.

use crate::ops::{Json, Op};
use crate::parse::StructEdit;
use crate::value::Value;
use crate::workbook::{Key, Workbook};

use super::{area_json, area_of, push_str, string, uint, Output, Pivot};

/// The operations as sent, with their output written out, and the cells they changed.
pub type Settled = (Vec<Op>, Vec<(Key, Value)>);

#[derive(Clone, Debug, PartialEq)]
pub enum PivotOp {
    /// Add a pivot. Settled, `output` holds the cells it wrote.
    Create { pivot: Pivot, output: Option<Output> },
    /// Replace the model of the pivot with the same sheet and name, and
    /// recompute it (or, settled, write `output`).
    Set { pivot: Pivot, output: Option<Output> },
    /// Recompute from the source as it is. Never sent: settles to a `Set`.
    Refresh { sheet: u32, name: String },
    /// Remove a pivot and empty its cells.
    Delete { sheet: u32, name: String },
}

impl PivotOp {
    pub fn sheet(&self) -> u32 {
        match self {
            PivotOp::Create { pivot, .. } | PivotOp::Set { pivot, .. } => pivot.sheet,
            PivotOp::Refresh { sheet, .. } | PivotOp::Delete { sheet, .. } => *sheet,
        }
    }

    pub fn name(&self) -> &str {
        match self {
            PivotOp::Create { pivot, .. } | PivotOp::Set { pivot, .. } => &pivot.name,
            PivotOp::Refresh { name, .. } | PivotOp::Delete { name, .. } => name,
        }
    }

    /// Creating waits for the server, like adding a sheet: two people making
    /// "PivotTable2" at once, or pivots that would overlap, can't be
    /// reconciled on a client. Changing, refreshing and deleting can.
    pub fn optimistic(&self) -> bool {
        !matches!(self, PivotOp::Create { .. })
    }

    pub fn op_name(&self) -> &'static str {
        match self {
            PivotOp::Create { .. } => "create_pivot",
            PivotOp::Set { .. } => "set_pivot",
            PivotOp::Refresh { .. } => "refresh_pivot",
            PivotOp::Delete { .. } => "delete_pivot",
        }
    }

    pub fn push_json(&self, o: &mut String) {
        match self {
            PivotOp::Create { pivot, output } | PivotOp::Set { pivot, output } => {
                o.push_str(",\"pivot\":");
                o.push_str(&pivot.to_json());
                if let Some(out) = output {
                    o.push_str(&format!(",\"output\":{{\"table\":{},\"filters\":", area_json(&out.table)));
                    match &out.filters {
                        Some(a) => o.push_str(&area_json(a)),
                        None => o.push_str("null"),
                    }
                    o.push_str(",\"cells\":[");
                    for (i, (r, c, input, fmt)) in out.cells.iter().enumerate() {
                        if i > 0 {
                            o.push(',');
                        }
                        o.push_str(&format!("[{r},{c},"));
                        push_str(o, input);
                        o.push(',');
                        push_str(o, fmt);
                        o.push(']');
                    }
                    o.push_str("]}");
                }
            }
            PivotOp::Refresh { sheet, name } | PivotOp::Delete { sheet, name } => {
                o.push_str(&format!(",\"sheet\":{sheet},\"name\":"));
                push_str(o, name);
            }
        }
    }

    pub fn from_value(kind: &str, j: &Json) -> Result<PivotOp, String> {
        let pivot = || Pivot::from_value(j.get("pivot").ok_or("Missing \"pivot\"")?);
        let output = || -> Result<Option<Output>, String> {
            let Some(o) = j.get("output").filter(|o| **o != Json::Null) else { return Ok(None) };
            let table = area_of(o.get("table").ok_or("An output needs \"table\"")?)?;
            let filters = match o.get("filters") {
                None | Some(Json::Null) => None,
                Some(a) => Some(area_of(a)?),
            };
            let cells = match o.get("cells") {
                Some(Json::Arr(a)) => a
                    .iter()
                    .map(|c| match c {
                        Json::Arr(x) if x.len() == 4 => Ok((uint(&x[0])?, uint(&x[1])?, string(&x[2])?, string(&x[3])?)),
                        _ => Err("An output cell is [row, col, \"input\", \"format\"]".to_string()),
                    })
                    .collect::<Result<_, _>>()?,
                _ => return Err("An output needs \"cells\"".into()),
            };
            Ok(Some(Output { table, filters, cells }))
        };
        let sheet_name = || -> Result<(u32, String), String> {
            Ok((uint(j.get("sheet").ok_or("Missing \"sheet\"")?)?, string(j.get("name").ok_or("Missing \"name\"")?)?))
        };
        Ok(match kind {
            "create_pivot" => PivotOp::Create { pivot: pivot()?, output: output()? },
            "set_pivot" => PivotOp::Set { pivot: pivot()?, output: output()? },
            "refresh_pivot" => {
                let (sheet, name) = sheet_name()?;
                PivotOp::Refresh { sheet, name }
            }
            "delete_pivot" => {
                let (sheet, name) = sheet_name()?;
                PivotOp::Delete { sheet, name }
            }
            other => return Err(format!("Unknown operation \"{other}\"")),
        })
    }

    /// Apply to a workbook: with an output, write it as given; without, compute.
    pub fn apply(&self, wb: &mut Workbook) -> Result<Vec<(Key, Value)>, String> {
        match self {
            PivotOp::Create { pivot, output: None } => wb.create_pivot(pivot.clone()),
            PivotOp::Create { pivot, output: Some(out) } => {
                if wb.pivots().iter().any(|q| q.name.eq_ignore_ascii_case(&pivot.name)) {
                    return Err(format!("There's already a PivotTable called {}", pivot.name));
                }
                wb.place_pivot(None, pivot.clone(), out.clone())
            }
            PivotOp::Set { pivot, output: None } => wb.set_pivot(pivot.clone()),
            PivotOp::Set { pivot, output: Some(out) } => {
                let i = wb.pivot_index(pivot.sheet, &pivot.name)?;
                let mut p = pivot.clone();
                p.file = wb.pivots()[i].file.clone();
                p.editable = wb.pivots()[i].editable;
                wb.place_pivot(Some(i), p, out.clone())
            }
            PivotOp::Refresh { sheet, name } => wb.refresh_pivot(*sheet, name),
            // Already gone (its rows were deleted while this was on its way):
            // nothing left to do.
            PivotOp::Delete { sheet, name } if wb.pivot(*sheet, name).is_none() => Ok(Vec::new()),
            PivotOp::Delete { sheet, name } => wb.delete_pivot(*sheet, name),
        }
    }

    /// Apply, and return the operation as sent: with its output written out.
    pub fn apply_settled(&self, wb: &mut Workbook) -> Result<Settled, String> {
        let changes = self.apply(wb)?;
        let settled = match self {
            PivotOp::Delete { .. } => self.clone(),
            _ => {
                let p = wb.pivot(self.sheet(), self.name()).ok_or("The PivotTable went missing")?.clone();
                let output = Some(current_output(wb, &p));
                match self {
                    PivotOp::Create { .. } => PivotOp::Create { pivot: p, output },
                    _ => PivotOp::Set { pivot: p, output },
                }
            }
        };
        Ok((vec![Op::Pivot(settled)], changes))
    }

    fn moved(&self, e: &StructEdit) -> Option<PivotOp> {
        let move_out = |p: &Pivot, out: &Option<Output>| -> Option<(Pivot, Option<Output>)> {
            let moved = p.moved(e)?;
            let out = out.as_ref().map(|o| {
                if p.sheet != e.sheet {
                    return o.clone();
                }
                Output {
                    table: moved.table,
                    filters: moved.filters,
                    cells: o.cells.iter().filter_map(|(r, c, i, f)| e.map_cell(*r, *c).map(|(r, c)| (r, c, i.clone(), f.clone()))).collect(),
                }
            });
            Some((moved, out))
        };
        Some(match self {
            PivotOp::Create { pivot, output } => {
                let (pivot, output) = move_out(pivot, output)?;
                PivotOp::Create { pivot, output }
            }
            PivotOp::Set { pivot, output } => {
                let (pivot, output) = move_out(pivot, output)?;
                PivotOp::Set { pivot, output }
            }
            other => other.clone(),
        })
    }
}

/// The cells a pivot covers as they are now, as an output.
pub(crate) fn current_output(wb: &Workbook, p: &Pivot) -> Output {
    let mut cells = Vec::new();
    for (r0, c0, r1, c1) in p.areas() {
        for r in r0..=r1 {
            for c in c0..=c1 {
                let input = wb.input(p.sheet, r, c);
                if !input.is_empty() {
                    let f = wb.format_code(p.sheet, r, c);
                    cells.push((r, c, input, if f == "General" { String::new() } else { f.to_string() }));
                }
            }
        }
    }
    Output { table: p.table, filters: p.filters, cells }
}

/// The snapshot's pivots: each re-created with the cells it covers.
pub(crate) fn snapshot_ops(wb: &Workbook) -> Vec<Op> {
    wb.pivots().iter().map(|p| Op::Pivot(PivotOp::Create { pivot: p.clone(), output: Some(current_output(wb, p)) })).collect()
}

/// `this` adjusted to apply after `over` (see `Op::transform`), where either
/// is a pivot operation; None leaves it to the general rules.
pub(crate) fn transform(this: &Op, over: &Op, self_first: bool) -> Option<Vec<Op>> {
    match (this, over) {
        (Op::Pivot(x), Op::Restructure(e)) => Some(x.moved(e).map(Op::Pivot).into_iter().collect()),
        (Op::Pivot(x), Op::DeleteSheet { id, .. }) => {
            if x.sheet() == *id {
                return Some(Vec::new());
            }
            let x = match x {
                PivotOp::Create { pivot, output } | PivotOp::Set { pivot, output } if pivot.source.sheet == *id => {
                    let mut pivot = pivot.clone();
                    pivot.source.area = None;
                    if matches!(x, PivotOp::Create { .. }) {
                        PivotOp::Create { pivot, output: output.clone() }
                    } else {
                        PivotOp::Set { pivot, output: output.clone() }
                    }
                }
                other => other.clone(),
            };
            Some(vec![Op::Pivot(x)])
        }
        // Typing or formatting made at the same time as a pivot was laid out
        // over those cells: the pivot's cells win whichever lands first (the
        // person typing couldn't have meant to type into a pivot they
        // hadn't seen, and typing into one is refused).
        (Op::SetCells { sheet, cells, infer }, Op::Pivot(PivotOp::Create { pivot, output: Some(out) } | PivotOp::Set { pivot, output: Some(out) }))
            if *sheet == pivot.sheet =>
        {
            let inside = |r: u32, c: u32| out_covers(out, r, c);
            let cells: Vec<_> = cells.iter().filter(|(r, c, _)| !inside(*r, *c)).cloned().collect();
            Some(if cells.is_empty() { Vec::new() } else { vec![Op::SetCells { sheet: *sheet, cells, infer: *infer }] })
        }
        (Op::SetFormats { sheet, cells }, Op::Pivot(PivotOp::Create { pivot, output: Some(out) } | PivotOp::Set { pivot, output: Some(out) }))
            if *sheet == pivot.sheet =>
        {
            let cells: Vec<_> = cells.iter().filter(|(r, c, _)| !out_covers(out, *r, *c)).cloned().collect();
            Some(if cells.is_empty() { Vec::new() } else { vec![Op::SetFormats { sheet: *sheet, cells }] })
        }
        (Op::Pivot(x), Op::Pivot(y)) if x.sheet() == y.sheet() && x.name().eq_ignore_ascii_case(y.name()) => Some(match (x, y) {
            // Whatever was meant for a pivot someone deleted goes with it.
            (_, PivotOp::Delete { .. }) => Vec::new(),
            (PivotOp::Delete { .. }, _) => vec![this.clone()],
            // Two changes to one pivot: the later in the agreed order wins.
            _ if self_first => Vec::new(),
            _ => vec![this.clone()],
        }),
        _ => None,
    }
}

fn out_covers(o: &Output, r: u32, c: u32) -> bool {
    let inside = |a: &crate::workbook::Area| r >= a.0 && r <= a.2 && c >= a.1 && c <= a.3;
    inside(&o.table) || o.filters.as_ref().is_some_and(inside)
}
