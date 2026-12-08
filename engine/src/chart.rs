//! Charts and other drawing objects on sheets: the model, live series values,
//! how they follow inserts, deletes and sheet renames, and their operations.
//!
//! A sheet's drawing part (`xdr:wsDr`) holds anchored objects. Charts xlsx-base
//! understands (column/bar, line, pie, doughnut, scatter, area with one chart
//! group) are read into `ChartData`; everything else (pictures, shapes, other
//! chart types, combination charts) is kept as an opaque object: only its
//! anchor is known, it's drawn as a labelled placeholder, and export copies
//! its XML as it was (moving its anchor if rows or columns moved).
//!
//! A series names its data with formulas (`Sheet1!$B$2:$B$5`) and the file
//! caches the values. xlsx-base reads the values live from the cells, so charts
//! follow edits; the cache is only used when a formula can't be resolved
//! (another workbook, a deleted sheet). Reading and writing the XML is in
//! `chart_xml`.

use crate::eval::Sheet;
use crate::ops::Json;
use crate::parse::{adjust_refs, parse_ref, rewrite_sheet_refs, Axis, StructEdit};
use crate::value::Value;
use crate::workbook::Workbook;

/// English Metric Units per pixel at 96 dpi (914,400 per inch).
pub const EMU_PER_PX: f64 = 9525.0;

// ---- The model -----------------------------------------------------------------

/// A corner of an anchor: a cell plus an offset into it, in EMU.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct Marker {
    pub col: u32,
    pub col_off: i64,
    pub row: u32,
    pub row_off: i64,
}

/// How a two-cell anchor behaves when cells move (`editAs`): Excel's
/// "move and size with cells" (the default), "move but don't size", or neither.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum EditAs {
    TwoCell,
    OneCell,
    Absolute,
}

/// Where an object sits. Sizes and positions are in EMU.
#[derive(Clone, Debug, PartialEq)]
pub enum Anchor {
    /// From one cell corner to another; `edit_as` as written in the file
    /// (None when the attribute is absent, which means two-cell).
    Two { from: Marker, to: Marker, edit_as: Option<EditAs> },
    /// From a cell corner, with a fixed size.
    One { from: Marker, cx: i64, cy: i64 },
    /// At a position on the sheet, with a fixed size.
    Abs { x: i64, y: i64, cx: i64, cy: i64 },
}

impl Anchor {
    /// The anchor after rows or columns were inserted or deleted on its sheet,
    /// as Excel moves objects: corners move with their cells (a corner in
    /// deleted lines goes to where they were), a two-cell anchor grows or
    /// shrinks with what's inserted or deleted inside it, "move but don't
    /// size" keeps its size, and absolute anchors stay put.
    pub fn moved(&self, e: &StructEdit) -> Anchor {
        match self {
            Anchor::Two { from, to, edit_as } => match edit_as {
                Some(EditAs::Absolute) => self.clone(),
                Some(EditAs::OneCell) => {
                    let f = move_marker(*from, e, false);
                    let (d_row, d_col) = (f.row as i64 - from.row as i64, f.col as i64 - from.col as i64);
                    let shift = |v: u32, d: i64| (v as i64 + d).max(0) as u32;
                    let t = Marker { row: shift(to.row, d_row), col: shift(to.col, d_col), ..*to };
                    Anchor::Two { from: f, to: t, edit_as: *edit_as }
                }
                _ => Anchor::Two { from: move_marker(*from, e, false), to: move_marker(*to, e, true), edit_as: *edit_as },
            },
            Anchor::One { from, cx, cy } => Anchor::One { from: move_marker(*from, e, false), cx: *cx, cy: *cy },
            Anchor::Abs { .. } => self.clone(),
        }
    }
}

/// A corner after an insert or delete. An end corner at the very top (or
/// left) of its cell belongs to the line before, so inserting lines just
/// below an object doesn't stretch it.
fn move_marker(m: Marker, e: &StructEdit, end: bool) -> Marker {
    let (i, off) = match e.axis {
        Axis::Rows => (m.row, m.row_off),
        Axis::Cols => (m.col, m.col_off),
    };
    let (i2, off2) = if end && off == 0 && i > 0 {
        match e.map_index(i - 1) {
            Some(j) => (j + 1, 0),
            None => (e.at, 0),
        }
    } else {
        match e.map_index(i) {
            Some(j) => (j, off),
            None => (e.at, 0),
        }
    };
    match e.axis {
        Axis::Rows => Marker { row: i2, row_off: off2, ..m },
        Axis::Cols => Marker { col: i2, col_off: off2, ..m },
    }
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Kind {
    /// Vertical bars (Excel's "column").
    Column,
    /// Horizontal bars.
    Bar,
    Line,
    Pie,
    Doughnut,
    Scatter,
    Area,
}

impl Kind {
    pub fn name(self) -> &'static str {
        match self {
            Kind::Column => "column",
            Kind::Bar => "bar",
            Kind::Line => "line",
            Kind::Pie => "pie",
            Kind::Doughnut => "doughnut",
            Kind::Scatter => "scatter",
            Kind::Area => "area",
        }
    }

    pub fn parse(s: &str) -> Option<Kind> {
        [Kind::Column, Kind::Bar, Kind::Line, Kind::Pie, Kind::Doughnut, Kind::Scatter, Kind::Area].into_iter().find(|k| k.name() == s)
    }

    /// Whether the chart has axes (pies and doughnuts don't).
    pub fn has_axes(self) -> bool {
        !matches!(self, Kind::Pie | Kind::Doughnut)
    }
}

/// How several series share a category: side by side (or plain lines), stacked, or stacked to 100%.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum Grouping {
    Clustered,
    Stacked,
    Percent,
}

impl Grouping {
    pub fn name(self) -> &'static str {
        match self {
            Grouping::Clustered => "clustered",
            Grouping::Stacked => "stacked",
            Grouping::Percent => "percent",
        }
    }

    pub fn parse(s: &str) -> Option<Grouping> {
        [Grouping::Clustered, Grouping::Stacked, Grouping::Percent].into_iter().find(|g| g.name() == s)
    }
}

/// Legend position, as the file writes it: right, left, top, bottom, top right.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum LegendPos {
    Right,
    Left,
    Top,
    Bottom,
    TopRight,
}

impl LegendPos {
    pub fn code(self) -> &'static str {
        match self {
            LegendPos::Right => "r",
            LegendPos::Left => "l",
            LegendPos::Top => "t",
            LegendPos::Bottom => "b",
            LegendPos::TopRight => "tr",
        }
    }

    pub fn parse(s: &str) -> Option<LegendPos> {
        [LegendPos::Right, LegendPos::Left, LegendPos::Top, LegendPos::Bottom, LegendPos::TopRight].into_iter().find(|p| p.code() == s)
    }
}

/// One cached value of a series.
#[derive(Clone, Debug, PartialEq)]
pub enum Pt {
    Num(f64),
    Str(String),
    None,
}

/// A series' name, categories or values: a formula naming cells (None for
/// literal data written into the chart), and the values the file cached.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Data {
    pub f: Option<String>,
    pub cache: Vec<Pt>,
    /// Cached as numbers (`numRef`/`numLit`) rather than text.
    pub num: bool,
    /// The number format the cache was written with (`numCache/formatCode`).
    pub fmt: Option<String>,
    /// Multi-level categories (`multiLvlStrRef`): kept, shown by their first level.
    pub multi: bool,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Series {
    pub name: Option<Data>,
    /// Categories; for scatter charts, the x values.
    pub cat: Option<Data>,
    /// Values; for scatter charts, the y values.
    pub val: Option<Data>,
}

/// A chart xlsx-base can draw and edit.
#[derive(Clone, Debug, PartialEq)]
pub struct ChartData {
    pub kind: Kind,
    pub grouping: Grouping,
    /// Lines with markers (line charts only).
    pub markers: bool,
    pub title: Option<String>,
    /// With no title set, Excel titles a one-series chart with the series name
    /// unless the title was deleted (`autoTitleDeleted`).
    pub auto_title: bool,
    pub legend: Option<LegendPos>,
    /// Axis titles: the category (or x) axis and the value (or y) axis.
    pub cat_title: Option<String>,
    pub val_title: Option<String>,
    pub series: Vec<Series>,
}

impl ChartData {
    /// The formulas of every series, for rewriting.
    fn formulas_mut(&mut self) -> impl Iterator<Item = &mut String> {
        self.series.iter_mut().flat_map(|s| [&mut s.name, &mut s.cat, &mut s.val]).filter_map(|d| d.as_mut().and_then(|d| d.f.as_mut()))
    }

    /// The title as Excel shows it.
    pub fn shown_title(&self, wb: &Workbook) -> Option<String> {
        self.title.clone().or_else(|| {
            (self.auto_title && self.series.len() == 1).then(|| self.series[0].name.as_ref().map(|d| texts(d, wb).join(" ")).unwrap_or_default())
        })
    }
}

#[derive(Clone, Debug, PartialEq)]
pub enum Body {
    Chart(ChartData),
    /// Something xlsx-base doesn't draw (a picture, a shape, another kind of chart): kept as it was.
    Opaque { label: String },
}

/// Where an object came from in the opened file: its drawing part and its
/// place among the drawing's anchors. Export uses it to keep the object's XML.
#[derive(Clone, Debug, PartialEq)]
pub struct Source {
    pub drawing: String,
    pub index: u32,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Chart {
    /// Unique in the workbook. Imported objects get `f{sheet}_{index}`; the
    /// grid makes up new ones, unlikely to clash between people.
    pub id: String,
    /// The object's name in the file (`Chart 1`), shown on placeholders.
    pub name: String,
    pub anchor: Anchor,
    pub body: Body,
    pub source: Option<Source>,
}

/// Every object on every sheet, in drawing order per sheet.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Charts {
    list: Vec<(u32, Chart)>,
}

impl Charts {
    pub fn all(&self) -> impl Iterator<Item = (u32, &Chart)> {
        self.list.iter().map(|(s, c)| (*s, c))
    }

    pub fn on(&self, sheet: u32) -> impl Iterator<Item = &Chart> {
        self.list.iter().filter(move |(s, _)| *s == sheet).map(|(_, c)| c)
    }

    pub fn get(&self, sheet: u32, id: &str) -> Option<&Chart> {
        self.on(sheet).find(|c| c.id == id)
    }

    fn get_mut(&mut self, sheet: u32, id: &str) -> Option<&mut Chart> {
        self.list.iter_mut().find(|(s, c)| *s == sheet && c.id == id).map(|(_, c)| c)
    }

    pub fn is_empty(&self) -> bool {
        self.list.is_empty()
    }

    pub fn add(&mut self, sheet: u32, chart: Chart) -> Result<(), String> {
        if self.list.iter().any(|(_, c)| c.id == chart.id) {
            return Err(format!("There's already a chart with id {}", chart.id));
        }
        self.list.push((sheet, chart));
        Ok(())
    }

    pub fn remove(&mut self, sheet: u32, id: &str) -> Option<Chart> {
        let i = self.list.iter().position(|(s, c)| *s == sheet && c.id == id)?;
        Some(self.list.remove(i).1)
    }

    /// Follow an insert or delete: objects on that sheet move, and series
    /// formulas on any sheet that read the moved cells are rewritten.
    pub fn restructure(&mut self, e: &StructEdit, resolve: &dyn Fn(&str) -> Option<u32>) {
        for (sheet, c) in &mut self.list {
            if *sheet == e.sheet {
                c.anchor = c.anchor.moved(e);
            }
            if let Body::Chart(d) = &mut c.body {
                for f in d.formulas_mut() {
                    *f = adjust_formula(f, *sheet, resolve, e);
                }
            }
        }
    }

    /// A sheet was renamed (`new`) or deleted (None): series formulas naming
    /// it follow the new name or become `#REF!`; a deleted sheet's objects go.
    pub fn sheet_renamed(&mut self, id: u32, old: &str, new: Option<&str>) {
        if new.is_none() {
            self.list.retain(|(s, _)| *s != id);
        }
        for (_, c) in &mut self.list {
            if let Body::Chart(d) = &mut c.body {
                for f in d.formulas_mut() {
                    *f = rename_in_formula(f, old, new);
                }
            }
        }
    }
}

/// Chart formulas have no `=`; the formula helpers expect one.
fn adjust_formula(f: &str, sheet: u32, resolve: &dyn Fn(&str) -> Option<u32>, e: &StructEdit) -> String {
    adjust_refs(&format!("={f}"), sheet, resolve, e)[1..].to_string()
}

fn rename_in_formula(f: &str, old: &str, new: Option<&str>) -> String {
    rewrite_sheet_refs(&format!("={f}"), old, new)[1..].to_string()
}

// ---- Live values ------------------------------------------------------------------

/// The cells a series formula names, in order (row by row within each area),
/// or None if it can't be resolved: another workbook (`[1]Sheet1!…`), a
/// missing sheet, `#REF!`, or something other than references.
pub fn cells_of(f: &str, wb: &Workbook) -> Option<Vec<(u32, u32, u32)>> {
    let f = f.trim();
    let inner = f.strip_prefix('(').and_then(|s| s.strip_suffix(')')).unwrap_or(f);
    let mut out = Vec::new();
    for item in split_top(inner, ',') {
        let (sheet, area) = split_sheet(item.trim())?;
        let id = wb.sheet_id(&sheet)?;
        let (a, b) = area.split_once(':').unwrap_or((area, area));
        let (a, b) = (parse_ref(a)?, parse_ref(b)?);
        let (r0, r1) = (a.row.min(b.row), a.row.max(b.row));
        let (c0, c1) = (a.col.min(b.col), a.col.max(b.col));
        // A whole column of a million cells isn't a chart xlsx-base can draw.
        if (r1 - r0 + 1) as u64 * (c1 - c0 + 1) as u64 > 100_000 {
            return None;
        }
        for r in r0..=r1 {
            for c in c0..=c1 {
                out.push((id, r, c));
            }
        }
    }
    (!out.is_empty()).then_some(out)
}

/// Split at `sep` outside quotes.
fn split_top(s: &str, sep: char) -> Vec<&str> {
    let mut out = Vec::new();
    let mut quoted = false;
    let mut start = 0;
    for (i, ch) in s.char_indices() {
        if ch == '\'' {
            quoted = !quoted;
        } else if ch == sep && !quoted {
            out.push(&s[start..i]);
            start = i + 1;
        }
    }
    out.push(&s[start..]);
    out
}

/// `'Q1 Sales'!$A$1:$A$4` → ("Q1 Sales", "$A$1:$A$4").
fn split_sheet(item: &str) -> Option<(String, &str)> {
    let bang = item.rfind('!')?;
    let (sheet, area) = (&item[..bang], &item[bang + 1..]);
    let name = match sheet.strip_prefix('\'').and_then(|s| s.strip_suffix('\'')) {
        Some(q) => q.replace("''", "'"),
        None => sheet.to_string(),
    };
    if name.starts_with('[') || name.is_empty() {
        return None;
    }
    Some((name, area))
}

/// A series part's values now: read from the cells when its formula
/// resolves, otherwise the file's cache. Text in a value range, empty cells
/// and errors are gaps, as Excel plots them.
pub fn values(d: &Data, wb: &Workbook) -> Vec<Pt> {
    let Some(cells) = d.f.as_deref().and_then(|f| cells_of(f, wb)) else { return d.cache.clone() };
    cells
        .iter()
        .map(|&(s, r, c)| match wb.value(s, r, c) {
            Value::Number(n) => Pt::Num(n),
            Value::Text(t) if !d.num || d.multi => Pt::Str(t),
            _ => Pt::None,
        })
        .collect()
}

/// A series part as text, cell by cell as shown (names and categories).
pub fn texts(d: &Data, wb: &Workbook) -> Vec<String> {
    match d.f.as_deref().and_then(|f| cells_of(f, wb)) {
        Some(cells) => cells.iter().map(|&(s, r, c)| wb.display(s, r, c).text).collect(),
        None => d
            .cache
            .iter()
            .map(|p| match p {
                Pt::Num(n) => crate::format::format_general(*n),
                Pt::Str(s) => s.clone(),
                Pt::None => String::new(),
            })
            .collect(),
    }
}

/// Whether categories read from the cells are all numbers (Excel then caches
/// them as numbers, with the first cell's number format), and that format.
pub fn numeric_cells(d: &Data, wb: &Workbook) -> Option<(bool, String)> {
    let cells = cells_of(d.f.as_deref()?, wb)?;
    let mut any = false;
    for &(s, r, c) in &cells {
        match wb.value(s, r, c) {
            Value::Number(_) => any = true,
            Value::Empty => {}
            _ => return Some((false, String::new())),
        }
    }
    let (s, r, c) = cells[0];
    Some((any, wb.format_code(s, r, c).to_string()))
}

// ---- Operations --------------------------------------------------------------------

/// Changes to a chart's properties; a field left as None isn't changed.
/// `Some(None)` clears an optional property (no title, no legend).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Props {
    pub kind: Option<Kind>,
    pub grouping: Option<Grouping>,
    pub markers: Option<bool>,
    pub title: Option<Option<String>>,
    pub auto_title: Option<bool>,
    pub legend: Option<Option<LegendPos>>,
    pub cat_title: Option<Option<String>>,
    pub val_title: Option<Option<String>>,
    pub series: Option<Vec<Series>>,
}

impl Props {
    fn is_empty(&self) -> bool {
        *self == Props::default()
    }

    fn apply(&self, d: &mut ChartData) {
        if let Some(k) = self.kind {
            d.kind = k;
        }
        if let Some(g) = self.grouping {
            d.grouping = g;
        }
        if let Some(m) = self.markers {
            d.markers = m;
        }
        if let Some(t) = &self.title {
            d.title = t.clone();
        }
        if let Some(a) = self.auto_title {
            d.auto_title = a;
        }
        if let Some(l) = self.legend {
            d.legend = l;
        }
        if let Some(t) = &self.cat_title {
            d.cat_title = t.clone();
        }
        if let Some(t) = &self.val_title {
            d.val_title = t.clone();
        }
        if let Some(s) = &self.series {
            d.series = s.clone();
        }
    }

    /// Without the fields `other` also sets (it lands later and wins).
    fn without(&self, other: &Props) -> Props {
        fn keep<T: Clone>(mine: &Option<T>, theirs: &Option<T>) -> Option<T> {
            if theirs.is_some() {
                None
            } else {
                mine.clone()
            }
        }
        Props {
            kind: keep(&self.kind, &other.kind),
            grouping: keep(&self.grouping, &other.grouping),
            markers: keep(&self.markers, &other.markers),
            title: keep(&self.title, &other.title),
            auto_title: keep(&self.auto_title, &other.auto_title),
            legend: keep(&self.legend, &other.legend),
            cat_title: keep(&self.cat_title, &other.cat_title),
            val_title: keep(&self.val_title, &other.val_title),
            series: keep(&self.series, &other.series),
        }
    }

    fn series_formulas_mut(&mut self) -> impl Iterator<Item = &mut String> {
        self.series.iter_mut().flatten().flat_map(|s| [&mut s.name, &mut s.cat, &mut s.val]).filter_map(|d| d.as_mut().and_then(|d| d.f.as_mut()))
    }
}

/// One change to a sheet's charts. Carried by `Op::Chart`.
#[derive(Clone, Debug, PartialEq)]
pub enum ChartOp {
    /// Add an object (a new chart, or one restored from a save or snapshot).
    Add { sheet: u32, chart: Chart },
    /// Change a chart's kind, titles, legend or series.
    Set { sheet: u32, id: String, props: Props },
    /// Move or resize.
    Move { sheet: u32, id: String, anchor: Anchor },
    Delete { sheet: u32, id: String },
}

impl ChartOp {
    pub fn sheet(&self) -> u32 {
        match self {
            ChartOp::Add { sheet, .. } | ChartOp::Set { sheet, .. } | ChartOp::Move { sheet, .. } | ChartOp::Delete { sheet, .. } => *sheet,
        }
    }

    fn id(&self) -> &str {
        match self {
            ChartOp::Add { chart, .. } => &chart.id,
            ChartOp::Set { id, .. } | ChartOp::Move { id, .. } | ChartOp::Delete { id, .. } => id,
        }
    }

    pub fn name(&self) -> &'static str {
        match self {
            ChartOp::Add { .. } => "add_chart",
            ChartOp::Set { .. } => "set_chart",
            ChartOp::Move { .. } => "move_chart",
            ChartOp::Delete { .. } => "delete_chart",
        }
    }

    pub fn apply(&self, wb: &mut Workbook) -> Result<(), String> {
        let charts = wb.charts_mut();
        match self {
            ChartOp::Add { sheet, chart } => charts.add(*sheet, chart.clone()),
            ChartOp::Set { sheet, id, props } => {
                let c = charts.get_mut(*sheet, id).ok_or_else(|| format!("No chart {id}"))?;
                match &mut c.body {
                    Body::Chart(d) => {
                        props.apply(d);
                        Ok(())
                    }
                    Body::Opaque { .. } => Err("xlsx-base can't change this kind of object".into()),
                }
            }
            ChartOp::Move { sheet, id, anchor } => {
                let c = charts.get_mut(*sheet, id).ok_or_else(|| format!("No chart {id}"))?;
                c.anchor = anchor.clone();
                Ok(())
            }
            ChartOp::Delete { sheet, id } => charts.remove(*sheet, id).map(|_| ()).ok_or_else(|| format!("No chart {id}")),
        }
    }

    /// This operation adjusted to apply after `over` (see `Op::transform`).
    pub fn transform(&self, over: &crate::ops::Op, self_first: bool, resolve: &dyn Fn(&str) -> Option<u32>) -> Result<Vec<ChartOp>, String> {
        use crate::ops::Op;
        let mut me = self.clone();
        match over {
            Op::Restructure(e) => {
                me.rewrite(&|f, sheet| adjust_formula(f, sheet, resolve, e));
                match &mut me {
                    ChartOp::Add { sheet, chart } if *sheet == e.sheet => chart.anchor = chart.anchor.moved(e),
                    ChartOp::Move { sheet, anchor, .. } if *sheet == e.sheet => *anchor = anchor.moved(e),
                    _ => {}
                }
            }
            Op::RenameSheet { from, name, .. } => me.rewrite(&|f, _| rename_in_formula(f, from, Some(name))),
            Op::DeleteSheet { id, name } => {
                if self.sheet() == *id {
                    return Ok(Vec::new());
                }
                me.rewrite(&|f, _| rename_in_formula(f, name, None));
            }
            Op::Chart(theirs) if theirs.sheet() == self.sheet() && theirs.id() == self.id() => match (self, theirs) {
                (ChartOp::Add { .. }, _) | (_, ChartOp::Add { .. }) => return Err(format!("Two charts were given the id {}; reload", self.id())),
                // A chart someone deleted takes later changes to it with it.
                (_, ChartOp::Delete { .. }) => return Ok(Vec::new()),
                (ChartOp::Set { sheet, id, props }, ChartOp::Set { props: p2, .. }) if self_first => {
                    let props = props.without(p2);
                    return Ok(if props.is_empty() { Vec::new() } else { vec![ChartOp::Set { sheet: *sheet, id: id.clone(), props }] });
                }
                (ChartOp::Move { .. }, ChartOp::Move { .. }) if self_first => return Ok(Vec::new()),
                _ => {}
            },
            _ => {}
        }
        Ok(vec![me])
    }

    /// Rewrite every series formula this operation carries; `f(formula, chart's sheet)`.
    fn rewrite(&mut self, f: &dyn Fn(&str, u32) -> String) {
        match self {
            ChartOp::Add { sheet, chart } => {
                if let Body::Chart(d) = &mut chart.body {
                    for x in d.formulas_mut() {
                        *x = f(x, *sheet);
                    }
                }
            }
            ChartOp::Set { sheet, props, .. } => {
                for x in props.series_formulas_mut() {
                    *x = f(x, *sheet);
                }
            }
            _ => {}
        }
    }

    pub fn to_json_fields(&self, o: &mut String) {
        o.push_str(&format!(",\"sheet\":{}", self.sheet()));
        match self {
            ChartOp::Add { chart, .. } => {
                o.push_str(",\"chart\":");
                o.push_str(&chart.to_json());
            }
            ChartOp::Set { id, props, .. } => {
                o.push_str(&format!(",\"id\":{},\"props\":", js(id)));
                o.push_str(&props_json(props));
            }
            ChartOp::Move { id, anchor, .. } => {
                o.push_str(&format!(",\"id\":{},\"anchor\":{}", js(id), anchor_json(anchor)));
            }
            ChartOp::Delete { id, .. } => o.push_str(&format!(",\"id\":{}", js(id))),
        }
    }

    /// Read the operation named `kind` (`add_chart`, …), or None if it isn't a chart operation.
    pub fn from_json(kind: &str, j: &Json) -> Option<Result<ChartOp, String>> {
        if !matches!(kind, "add_chart" | "set_chart" | "move_chart" | "delete_chart") {
            return None;
        }
        let read = || -> Result<ChartOp, String> {
            let sheet = uint(field(j, "sheet")?, "sheet")?;
            let id = || string(field(j, "id")?, "id");
            Ok(match kind {
                "add_chart" => ChartOp::Add { sheet, chart: Chart::from_json(field(j, "chart")?)? },
                "set_chart" => ChartOp::Set { sheet, id: id()?, props: props_of(field(j, "props")?)? },
                "move_chart" => ChartOp::Move { sheet, id: id()?, anchor: anchor_of(field(j, "anchor")?)? },
                _ => ChartOp::Delete { sheet, id: id()? },
            })
        };
        Some(read())
    }
}

/// What an insert or delete did to the charts, written out: series formulas
/// it rewrote (as `Set`) and anchors it moved (as `Move`). Like the formulas
/// in cells, these come out differently depending on which of two concurrent
/// edits lands first, so they're sent settled (see `Workbook::apply_settled`).
pub fn settled(before: &Charts, after: &Charts) -> Vec<ChartOp> {
    let mut out = Vec::new();
    for (sheet, now) in after.all() {
        let Some(was) = before.get(sheet, &now.id) else { continue };
        if let (Body::Chart(a), Body::Chart(b)) = (&was.body, &now.body) {
            if a.series != b.series {
                out.push(ChartOp::Set { sheet, id: now.id.clone(), props: Props { series: Some(b.series.clone()), ..Props::default() } });
            }
        }
        if was.anchor != now.anchor {
            out.push(ChartOp::Move { sheet, id: now.id.clone(), anchor: now.anchor.clone() });
        }
    }
    out
}

/// Operations that recreate every object (for a snapshot, or the grid's save).
pub fn snapshot(charts: &Charts) -> Vec<ChartOp> {
    charts.all().map(|(sheet, c)| ChartOp::Add { sheet, chart: c.clone() }).collect()
}

// ---- JSON ----------------------------------------------------------------------------

/// A string as JSON.
pub(crate) fn js(s: &str) -> String {
    let mut out = String::with_capacity(s.len() + 2);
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
    out
}

fn opt_js(s: &Option<String>) -> String {
    s.as_deref().map(js).unwrap_or_else(|| "null".into())
}

fn num_js(n: f64) -> String {
    if n.is_finite() {
        n.to_string()
    } else {
        "null".into()
    }
}

fn marker_json(m: &Marker) -> String {
    format!("[{},{},{},{}]", m.col, m.col_off, m.row, m.row_off)
}

pub fn anchor_json(a: &Anchor) -> String {
    match a {
        Anchor::Two { from, to, edit_as } => {
            let edit = match edit_as {
                None => String::new(),
                Some(EditAs::TwoCell) => ",\"edit\":\"twoCell\"".into(),
                Some(EditAs::OneCell) => ",\"edit\":\"oneCell\"".into(),
                Some(EditAs::Absolute) => ",\"edit\":\"absolute\"".into(),
            };
            format!("{{\"type\":\"two\",\"from\":{},\"to\":{}{edit}}}", marker_json(from), marker_json(to))
        }
        Anchor::One { from, cx, cy } => format!("{{\"type\":\"one\",\"from\":{},\"ext\":[{cx},{cy}]}}", marker_json(from)),
        Anchor::Abs { x, y, cx, cy } => format!("{{\"type\":\"abs\",\"pos\":[{x},{y}],\"ext\":[{cx},{cy}]}}"),
    }
}

fn data_json(d: &Option<Data>) -> String {
    let Some(d) = d else { return "null".into() };
    let cache: Vec<String> = d
        .cache
        .iter()
        .map(|p| match p {
            Pt::Num(n) => num_js(*n),
            Pt::Str(s) => js(s),
            Pt::None => "null".into(),
        })
        .collect();
    let mut o = format!("{{\"f\":{},\"num\":{},\"cache\":[{}]", opt_js(&d.f), d.num, cache.join(","));
    if let Some(f) = &d.fmt {
        o.push_str(&format!(",\"fmt\":{}", js(f)));
    }
    if d.multi {
        o.push_str(",\"multi\":true");
    }
    o.push('}');
    o
}

fn series_json(list: &[Series]) -> String {
    let items: Vec<String> =
        list.iter().map(|s| format!("{{\"name\":{},\"cat\":{},\"val\":{}}}", data_json(&s.name), data_json(&s.cat), data_json(&s.val))).collect();
    format!("[{}]", items.join(","))
}

fn props_json(p: &Props) -> String {
    let mut items: Vec<String> = Vec::new();
    if let Some(k) = p.kind {
        items.push(format!("\"kind\":\"{}\"", k.name()));
    }
    if let Some(g) = p.grouping {
        items.push(format!("\"grouping\":\"{}\"", g.name()));
    }
    if let Some(m) = p.markers {
        items.push(format!("\"markers\":{m}"));
    }
    if let Some(t) = &p.title {
        items.push(format!("\"title\":{}", opt_js(t)));
    }
    if let Some(a) = p.auto_title {
        items.push(format!("\"auto_title\":{a}"));
    }
    if let Some(l) = p.legend {
        items.push(format!("\"legend\":{}", l.map(|l| js(l.code())).unwrap_or_else(|| "null".into())));
    }
    if let Some(t) = &p.cat_title {
        items.push(format!("\"cat_title\":{}", opt_js(t)));
    }
    if let Some(t) = &p.val_title {
        items.push(format!("\"val_title\":{}", opt_js(t)));
    }
    if let Some(s) = &p.series {
        items.push(format!("\"series\":{}", series_json(s)));
    }
    format!("{{{}}}", items.join(","))
}

impl Chart {
    /// The object as JSON, as `add_chart` carries it.
    pub fn to_json(&self) -> String {
        let mut o = format!("{{\"id\":{},\"name\":{},\"anchor\":{}", js(&self.id), js(&self.name), anchor_json(&self.anchor));
        if let Some(s) = &self.source {
            o.push_str(&format!(",\"source\":{{\"drawing\":{},\"index\":{}}}", js(&s.drawing), s.index));
        }
        match &self.body {
            Body::Opaque { label } => o.push_str(&format!(",\"opaque\":{}", js(label))),
            Body::Chart(d) => {
                let all = Props {
                    kind: Some(d.kind),
                    grouping: Some(d.grouping),
                    markers: Some(d.markers),
                    title: Some(d.title.clone()),
                    auto_title: Some(d.auto_title),
                    legend: Some(d.legend),
                    cat_title: Some(d.cat_title.clone()),
                    val_title: Some(d.val_title.clone()),
                    series: Some(d.series.clone()),
                };
                let p = props_json(&all);
                o.push(',');
                o.push_str(&p[1..p.len() - 1]);
            }
        }
        o.push('}');
        o
    }

    pub fn from_json(j: &Json) -> Result<Chart, String> {
        let Json::Obj(_) = j else { return Err("A chart must be an object".into()) };
        let id = string(field(j, "id")?, "id")?;
        if id.is_empty() {
            return Err("A chart needs an id".into());
        }
        let name = match j.get("name") {
            None | Some(Json::Null) => String::new(),
            Some(v) => string(v, "name")?,
        };
        let anchor = anchor_of(field(j, "anchor")?)?;
        let source = match j.get("source") {
            None | Some(Json::Null) => None,
            Some(s) => Some(Source { drawing: string(field(s, "drawing")?, "drawing")?, index: uint(field(s, "index")?, "index")? }),
        };
        let body = match j.get("opaque") {
            Some(Json::Str(label)) => Body::Opaque { label: label.clone() },
            Some(Json::Null) | None => {
                let p = props_of(j)?;
                let mut d = ChartData {
                    kind: p.kind.ok_or("A chart needs a \"kind\"")?,
                    grouping: Grouping::Clustered,
                    markers: false,
                    title: None,
                    auto_title: true,
                    legend: Some(LegendPos::Right),
                    cat_title: None,
                    val_title: None,
                    series: Vec::new(),
                };
                p.apply(&mut d);
                Body::Chart(d)
            }
            Some(_) => return Err("\"opaque\" must be a label".into()),
        };
        Ok(Chart { id, name, anchor, body, source })
    }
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

fn int(v: &Json, what: &str) -> Result<i64, String> {
    match v {
        // EMU offsets and sizes fit easily in the 53 bits a JSON number holds exactly.
        Json::Num(n) if n.fract() == 0.0 && n.abs() < 9.0e15 => Ok(*n as i64),
        _ => Err(format!("\"{what}\" must be a whole number")),
    }
}

fn string(v: &Json, what: &str) -> Result<String, String> {
    match v {
        Json::Str(s) => Ok(s.clone()),
        _ => Err(format!("\"{what}\" must be a string")),
    }
}

fn nums(v: &Json, n: usize, what: &str) -> Result<Vec<i64>, String> {
    match v {
        Json::Arr(a) if a.len() == n => a.iter().map(|x| int(x, what)).collect(),
        _ => Err(format!("\"{what}\" must be {n} whole numbers")),
    }
}

fn marker_of(v: &Json) -> Result<Marker, String> {
    let n = nums(v, 4, "marker")?;
    let idx = |x: i64| u32::try_from(x).map_err(|_| "A marker's cell must be from 0".to_string());
    Ok(Marker { col: idx(n[0])?, col_off: n[1], row: idx(n[2])?, row_off: n[3] })
}

pub fn anchor_of(v: &Json) -> Result<Anchor, String> {
    let kind = string(field(v, "type")?, "type")?;
    match kind.as_str() {
        "two" => Ok(Anchor::Two {
            from: marker_of(field(v, "from")?)?,
            to: marker_of(field(v, "to")?)?,
            edit_as: match v.get("edit") {
                None | Some(Json::Null) => None,
                Some(Json::Str(s)) if s == "twoCell" => Some(EditAs::TwoCell),
                Some(Json::Str(s)) if s == "oneCell" => Some(EditAs::OneCell),
                Some(Json::Str(s)) if s == "absolute" => Some(EditAs::Absolute),
                Some(_) => return Err("\"edit\" must be twoCell, oneCell or absolute".into()),
            },
        }),
        "one" => {
            let e = nums(field(v, "ext")?, 2, "ext")?;
            Ok(Anchor::One { from: marker_of(field(v, "from")?)?, cx: e[0], cy: e[1] })
        }
        "abs" => {
            let p = nums(field(v, "pos")?, 2, "pos")?;
            let e = nums(field(v, "ext")?, 2, "ext")?;
            Ok(Anchor::Abs { x: p[0], y: p[1], cx: e[0], cy: e[1] })
        }
        _ => Err("An anchor's type is two, one or abs".into()),
    }
}

fn data_of(v: &Json) -> Result<Option<Data>, String> {
    if *v == Json::Null {
        return Ok(None);
    }
    let f = match v.get("f") {
        None | Some(Json::Null) => None,
        Some(x) => Some(string(x, "f")?),
    };
    let cache = match v.get("cache") {
        None | Some(Json::Null) => Vec::new(),
        Some(Json::Arr(items)) => items
            .iter()
            .map(|x| match x {
                Json::Num(n) => Ok(Pt::Num(*n)),
                Json::Str(s) => Ok(Pt::Str(s.clone())),
                Json::Null => Ok(Pt::None),
                _ => Err("A cached value is a number, text or null".to_string()),
            })
            .collect::<Result<_, _>>()?,
        Some(_) => return Err("\"cache\" must be an array".into()),
    };
    let flag = |k: &str| match v.get(k) {
        Some(Json::Bool(b)) => Ok(*b),
        None | Some(Json::Null) => Ok(false),
        _ => Err(format!("\"{k}\" must be true or false")),
    };
    let fmt = match v.get("fmt") {
        None | Some(Json::Null) => None,
        Some(x) => Some(string(x, "fmt")?),
    };
    Ok(Some(Data { f, cache, num: flag("num")?, fmt, multi: flag("multi")? }))
}

fn props_of(j: &Json) -> Result<Props, String> {
    let Json::Obj(_) = j else { return Err("\"props\" must be an object".into()) };
    let text = |k: &str| -> Result<Option<Option<String>>, String> {
        match j.get(k) {
            None => Ok(None),
            Some(Json::Null) => Ok(Some(None)),
            Some(v) => Ok(Some(Some(string(v, k)?))),
        }
    };
    let flag = |k: &str| -> Result<Option<bool>, String> {
        match j.get(k) {
            None => Ok(None),
            Some(Json::Bool(b)) => Ok(Some(*b)),
            Some(_) => Err(format!("\"{k}\" must be true or false")),
        }
    };
    Ok(Props {
        kind: match j.get("kind") {
            None => None,
            Some(Json::Str(s)) => Some(Kind::parse(s).ok_or_else(|| format!("Unknown chart kind \"{s}\""))?),
            Some(_) => return Err("\"kind\" must be a string".into()),
        },
        grouping: match j.get("grouping") {
            None => None,
            Some(Json::Str(s)) => Some(Grouping::parse(s).ok_or_else(|| format!("Unknown grouping \"{s}\""))?),
            Some(_) => return Err("\"grouping\" must be a string".into()),
        },
        markers: flag("markers")?,
        title: text("title")?,
        auto_title: flag("auto_title")?,
        legend: match j.get("legend") {
            None => None,
            Some(Json::Null) => Some(None),
            Some(Json::Str(s)) => Some(Some(LegendPos::parse(s).ok_or_else(|| format!("Unknown legend position \"{s}\""))?)),
            Some(_) => return Err("\"legend\" must be a position or null".into()),
        },
        cat_title: text("cat_title")?,
        val_title: text("val_title")?,
        series: match j.get("series") {
            None => None,
            Some(Json::Arr(items)) => Some(
                items
                    .iter()
                    .map(|s| {
                        let part = |k: &str| s.get(k).map(data_of).unwrap_or(Ok(None));
                        Ok(Series { name: part("name")?, cat: part("cat")?, val: part("val")? })
                    })
                    .collect::<Result<_, String>>()?,
            ),
            Some(_) => return Err("\"series\" must be an array".into()),
        },
    })
}

/// What the grid draws for each object on a sheet: the object as `add_chart`
/// carries it, plus `"view"`: the title as shown and each series' name,
/// category labels and values read live from the cells.
pub fn view_json(wb: &Workbook, sheet: u32) -> String {
    let items: Vec<String> = wb
        .charts()
        .on(sheet)
        .map(|c| {
            let mut o = c.to_json();
            o.pop();
            if let Body::Chart(d) = &c.body {
                let series: Vec<String> = d
                    .series
                    .iter()
                    .map(|s| {
                        let name = s.name.as_ref().map(|n| texts(n, wb).join(" ")).unwrap_or_default();
                        let vals: Vec<String> = s.val.as_ref().map(|v| values(v, wb)).unwrap_or_default().iter().map(pt_num).collect();
                        let cats: Vec<String> = s.cat.as_ref().map(|v| texts(v, wb)).unwrap_or_default().iter().map(|t| js(t)).collect();
                        let xs: Vec<String> = s.cat.as_ref().map(|v| values(v, wb)).unwrap_or_default().iter().map(pt_num).collect();
                        format!("{{\"name\":{},\"cats\":[{}],\"xs\":[{}],\"vals\":[{}]}}", js(&name), cats.join(","), xs.join(","), vals.join(","))
                    })
                    .collect();
                o.push_str(&format!(",\"view\":{{\"title\":{},\"series\":[{}]}}", opt_js(&d.shown_title(wb)), series.join(",")));
            }
            o.push('}');
            o
        })
        .collect();
    format!("[{}]", items.join(","))
}

fn pt_num(p: &Pt) -> String {
    match p {
        Pt::Num(n) => num_js(*n),
        _ => "null".into(),
    }
}
