//! Conditional formatting: rules that change how cells look depending on
//! their values, as Excel's `<conditionalFormatting>` elements (and the Excel
//! 2010 `x14:conditionalFormatting` entries in a sheet's `extLst`) describe.
//!
//! - **Model:** each sheet has an ordered list of [`Rule`]s; the first has the
//!   highest priority, as in Excel's "Manage rules" list. A rule names its
//!   ranges (`sqref`), its kind (cell value, formula, text, top 10, colour
//!   scale…), the formulas the file writes for it, the differential format
//!   ([`Dxf`]) it applies, and whether a match stops lower rules.
//! - **Evaluation:** [`Workbook::cond_looks`] works out what a block of cells
//!   (the visible ones) looks like: a merged [`Dxf`] overlay, colour scale
//!   fills, data bars and icons. Formulas are evaluated with
//!   `Workbook::eval_at`, relative to the top-left cell of the rule's first
//!   range, as Excel reads them. Rules that look at a whole range (top 10,
//!   average, duplicates, scales, bars, icons) keep statistics over it,
//!   updated cell by cell as values change (see [`Stats`]), so the cost of a
//!   redraw follows the visible cells and of an edit the changed ones.
//! - **Files:** [`read_sheet`] reads a sheet's rules (with `read_dxfs` for the
//!   formats in styles.xml); [`Exporter`] decides whether a sheet's rules
//!   changed and, if so, writes them back, reusing each unchanged rule's XML.
//!   Kinds xlsx-base doesn't model are kept as XML (`Kind::Other`) and move with
//!   their ranges.

use std::cell::RefCell;
use std::collections::{HashMap, HashSet};

use quick_xml::events::Event;
use quick_xml::Reader;

use crate::numfmt::NumFmt;
use crate::ops::Json;
use crate::parse::{adjust_refs, col_name, parse_ref, rewrite_sheet_refs, StructEdit};
use crate::style::{resolve_color, Edge, Theme};
use crate::value::{compare, Value};
use crate::workbook::{Area, Key, Workbook};

// ---- The model ---------------------------------------------------------------

/// A threshold in a colour scale, data bar or icon set (Excel's `cfvo`).
#[derive(Clone, Debug, PartialEq)]
pub struct Cfvo {
    /// `min`, `max`, `num`, `percent`, `percentile`, `formula`, or (Excel
    /// 2010 data bars) `autoMin` / `autoMax`.
    pub kind: String,
    /// A number or a formula (without `=`), for the kinds that take one.
    pub val: Option<String>,
    /// Icon sets: whether a value equal to the threshold reaches it (`>=`) or must pass it (`>`).
    pub gte: bool,
}

impl Cfvo {
    pub fn new(kind: &str, val: Option<&str>) -> Cfvo {
        Cfvo { kind: kind.into(), val: val.map(String::from), gte: true }
    }
}

#[derive(Clone, Debug, PartialEq)]
pub struct DataBar {
    pub cfvos: Vec<Cfvo>,
    pub color: String,
    /// Shortest and longest bar, in percent of the cell's width. Excel 2007
    /// bars run 10–90; Excel 2010 ones 0–100.
    pub min_len: u32,
    pub max_len: u32,
    pub show_value: bool,
    pub gradient: bool,
    pub border: Option<String>,
    pub neg_fill: Option<String>,
    pub neg_border: Option<String>,
    pub axis_color: Option<String>,
    /// `automatic`, `middle` or `none`.
    pub axis: String,
    /// `context`, `leftToRight` or `rightToLeft`.
    pub direction: String,
}

#[derive(Clone, Debug, PartialEq)]
pub struct IconSet {
    /// Excel's set name, e.g. `3TrafficLights1`, `5Arrows`, `3Stars` (2010).
    pub set: String,
    /// One threshold per icon, lowest first (the first is always reached).
    pub cfvos: Vec<Cfvo>,
    pub reverse: bool,
    pub show_value: bool,
    /// Excel 2010 custom icons: (set, index) per threshold, if not the set's own.
    pub custom: Vec<(String, u32)>,
}

#[derive(Clone, Debug, PartialEq)]
pub enum Kind {
    /// Compare the cell with the rule's formulas: `between`, `notBetween`,
    /// `equal`, `notEqual`, `greaterThan`, `lessThan`, `greaterThanOrEqual`, `lessThanOrEqual`.
    CellIs { op: String },
    /// The rule's formula is true for the cell.
    Expression,
    /// `containsText`, `notContains`, `beginsWith` or `endsWith`, ignoring case.
    Text { op: String, text: String },
    /// `containsBlanks` (or `notContainsBlanks` with `not`).
    Blanks { not: bool },
    /// `containsErrors` (or `notContainsErrors`).
    Errors { not: bool },
    /// `duplicateValues`, or `uniqueValues`.
    Duplicates { unique: bool },
    /// The top (or bottom) `rank` values, or `rank` percent of them.
    Top10 { bottom: bool, percent: bool, rank: u32 },
    /// Above (or below) the average, optionally by `std_dev` standard deviations.
    Average { below: bool, equal: bool, std_dev: u32 },
    /// Dates in a period around today: `today`, `yesterday`, `tomorrow`,
    /// `last7Days`, `thisWeek`, `lastWeek`, `nextWeek`, `thisMonth`, `lastMonth`, `nextMonth`.
    TimePeriod { period: String },
    /// Two or three thresholds with a colour each; cells between get a blend.
    ColorScale { cfvos: Vec<Cfvo>, colors: Vec<String> },
    DataBar(Box<DataBar>),
    IconSet(Box<IconSet>),
    /// A kind xlsx-base doesn't model, kept as the file wrote it (the `cfRule`
    /// element) so it survives export; it moves with its ranges.
    Other { xml: String },
}

/// What a matching rule does to a cell's look: Excel's differential format.
/// Unset parts leave the cell's own style (or a lower rule's) showing.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Dxf {
    pub bold: Option<bool>,
    pub italic: Option<bool>,
    pub underline: Option<bool>,
    pub strike: Option<bool>,
    /// Text colour as `#RRGGBB`.
    pub color: Option<String>,
    /// Solid fill as `#RRGGBB`.
    pub fill: Option<String>,
    /// Left, right, top, bottom.
    pub borders: [Option<Edge>; 4],
    /// A number format code.
    pub num_fmt: Option<String>,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Rule {
    /// The areas it applies to (`sqref`).
    pub ranges: Vec<Area>,
    pub kind: Kind,
    /// The formulas the file writes for the rule, without `=`, written for the
    /// top-left cell of the first range. For cell value rules they are the
    /// values compared with; for text, blanks, errors and dates they are
    /// derived from the kind (see `standard_formulas`).
    pub formulas: Vec<String>,
    pub format: Option<Dxf>,
    /// Stop If True: lower rules don't apply to a cell this one matches.
    pub stop: bool,
    /// Kept in the Excel 2010 extension (`x14`). For a data bar this means it
    /// has the extension's look (solid fill, negative bars, an axis); other
    /// rules live wholly there.
    pub x14: bool,
}

/// Every sheet's rules, plus statistics cached for whole-range rules.
#[derive(Default)]
pub struct CondFormats {
    sheets: HashMap<u32, Vec<Rule>>,
    /// Statistics by (sheet, rule index). Cleared for a sheet whose rules
    /// change, and wholly when rows or columns move.
    cache: RefCell<HashMap<(u32, usize), Stats>>,
}

impl Rule {
    /// The cell the rule's formulas are written for: the top-left of its first range.
    pub fn anchor(&self) -> (u32, u32) {
        self.ranges.first().map(|&(r0, c0, r1, c1)| (r0.min(r1), c0.min(c1))).unwrap_or((0, 0))
    }

    pub fn contains(&self, row: u32, col: u32) -> bool {
        self.ranges.iter().any(|&(r0, c0, r1, c1)| row >= r0 && row <= r1 && col >= c0 && col <= c1)
    }

    /// Whether the rule needs statistics over its whole range.
    fn whole_range(&self) -> bool {
        matches!(
            self.kind,
            Kind::Duplicates { .. } | Kind::Top10 { .. } | Kind::Average { .. } | Kind::ColorScale { .. } | Kind::DataBar(_) | Kind::IconSet(_)
        )
    }

    /// The formulas Excel writes for kinds whose formulas follow from the
    /// kind itself, for the rule's anchor; None for kinds whose formulas are
    /// the user's (cell value, expression) or that have none.
    pub fn standard_formulas(&self) -> Option<Vec<String>> {
        let (r, c) = self.anchor();
        let a = format!("{}{}", col_name(c), r + 1);
        let q = |t: &str| format!("\"{}\"", t.replace('"', "\"\""));
        Some(vec![match &self.kind {
            Kind::Text { op, text } => match op.as_str() {
                "notContains" => format!("ISERROR(SEARCH({},{a}))", q(text)),
                "beginsWith" => format!("LEFT({a},LEN({}))={}", q(text), q(text)),
                "endsWith" => format!("RIGHT({a},LEN({}))={}", q(text), q(text)),
                _ => format!("NOT(ISERROR(SEARCH({},{a})))", q(text)),
            },
            Kind::Blanks { not: false } => format!("LEN(TRIM({a}))=0"),
            Kind::Blanks { not: true } => format!("LEN(TRIM({a}))>0"),
            Kind::Errors { not: false } => format!("ISERROR({a})"),
            Kind::Errors { not: true } => format!("NOT(ISERROR({a}))"),
            Kind::TimePeriod { period } => time_formula(period, &a)?,
            _ => return None,
        }])
    }

    /// Fill in derived formulas (a rule made in the grid sends none) and
    /// keep ranges in order, so equal rules compare equal.
    pub fn normalized(mut self) -> Rule {
        for a in &mut self.ranges {
            *a = (a.0.min(a.2), a.1.min(a.3), a.0.max(a.2), a.1.max(a.3));
        }
        if self.formulas.is_empty() {
            if let Some(f) = self.standard_formulas() {
                self.formulas = f;
            }
        }
        self
    }
}

/// The formula Excel writes for a time period, for the cell `a`.
fn time_formula(period: &str, a: &str) -> Option<String> {
    Some(match period {
        "today" => format!("FLOOR({a},1)=TODAY()"),
        "yesterday" => format!("FLOOR({a},1)=TODAY()-1"),
        "tomorrow" => format!("FLOOR({a},1)=TODAY()+1"),
        "last7Days" => format!("AND(TODAY()-FLOOR({a},1)<=6,FLOOR({a},1)<=TODAY())"),
        "thisWeek" => format!("AND(TODAY()-ROUNDDOWN({a},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({a},0)-TODAY()<=7-WEEKDAY(TODAY()))"),
        "lastWeek" => format!("AND(TODAY()-ROUNDDOWN({a},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({a},0)<(WEEKDAY(TODAY())+7))"),
        "nextWeek" => format!("AND(ROUNDDOWN({a},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({a},0)-TODAY()<(15-WEEKDAY(TODAY())))"),
        "thisMonth" => format!("AND(MONTH({a})=MONTH(TODAY()),YEAR({a})=YEAR(TODAY()))"),
        "lastMonth" => format!("AND(MONTH({a})=MONTH(EDATE(TODAY(),0-1)),YEAR({a})=YEAR(EDATE(TODAY(),0-1)))"),
        "nextMonth" => format!("AND(MONTH({a})=MONTH(EDATE(TODAY(),0+1)),YEAR({a})=YEAR(EDATE(TODAY(),0+1)))"),
        _ => return None,
    })
}

// ---- Keeping rules per sheet ----------------------------------------------------

impl CondFormats {
    pub fn rules(&self, sheet: u32) -> &[Rule] {
        self.sheets.get(&sheet).map(Vec::as_slice).unwrap_or(&[])
    }

    pub fn set(&mut self, sheet: u32, rules: Vec<Rule>) {
        let rules: Vec<Rule> = rules.into_iter().map(Rule::normalized).filter(|r| !r.ranges.is_empty()).collect();
        if rules.is_empty() {
            self.sheets.remove(&sheet);
        } else {
            self.sheets.insert(sheet, rules);
        }
        self.cache.get_mut().retain(|k, _| k.0 != sheet);
    }

    /// Sheets that have rules.
    pub fn sheet_ids(&self) -> Vec<u32> {
        let mut v: Vec<u32> = self.sheets.keys().copied().collect();
        v.sort_unstable();
        v
    }

    /// Rows or columns moved on `e.sheet`: ranges move, grow and shrink (a
    /// rule whose ranges are all deleted goes), and formulas on any sheet
    /// that point at the moved cells are rewritten.
    pub fn restructure(&mut self, e: &StructEdit, resolve: &dyn Fn(&str) -> Option<u32>) {
        for (sheet, rules) in self.sheets.iter_mut() {
            *rules = moved_rules(rules, *sheet, e, resolve);
        }
        self.sheets.retain(|_, r| !r.is_empty());
        self.cache.get_mut().clear();
    }

    /// A sheet was renamed (`new`) or deleted (None): formulas naming it are rewritten.
    pub fn rename_sheet(&mut self, old: &str, new: Option<&str>) {
        for rules in self.sheets.values_mut() {
            *rules = renamed_rules(rules, old, new);
        }
    }

    pub fn remove_sheet(&mut self, id: u32) {
        self.sheets.remove(&id);
        self.cache.get_mut().retain(|k, _| k.0 != id);
    }

    /// Cells whose values may have changed: update the statistics that cover them.
    pub(crate) fn touched(&self, keys: &[Key], wb: &Workbook) {
        let mut cache = self.cache.borrow_mut();
        if cache.is_empty() || keys.is_empty() {
            return;
        }
        let mut dropped = Vec::new();
        for (id, stats) in cache.iter_mut() {
            let Some(rule) = self.sheets.get(&id.0).and_then(|r| r.get(id.1)) else {
                dropped.push(*id);
                continue;
            };
            let hits: Vec<&Key> = keys.iter().filter(|k| k.0 == id.0 && rule.contains(k.1, k.2)).collect();
            // A big change (a paste over the range) rebuilds faster than it updates.
            if hits.len() > 64 && hits.len() > stats.len() / 8 {
                dropped.push(*id);
                continue;
            }
            for k in hits {
                stats.update((k.1, k.2), crate::eval::Sheet::value(wb, k.0, k.1, k.2));
            }
        }
        for id in dropped {
            cache.remove(&id);
        }
    }
}

/// Rules after a row or column insert or delete. `sheet` is the rules' own sheet.
pub fn moved_rules(rules: &[Rule], sheet: u32, e: &StructEdit, resolve: &dyn Fn(&str) -> Option<u32>) -> Vec<Rule> {
    rules
        .iter()
        .filter_map(|rule| {
            let mut r = rule.clone();
            if sheet == e.sheet {
                r.ranges = rule.ranges.iter().filter_map(|&(r0, c0, r1, c1)| e.map_area(r0, c0, r1, c1)).collect();
                if r.ranges.is_empty() {
                    return None;
                }
            }
            r.formulas = rule.formulas.iter().map(|f| strip_eq(&adjust_refs(&format!("={f}"), sheet, resolve, e))).collect();
            r.kind = match &rule.kind {
                Kind::ColorScale { cfvos, colors } => Kind::ColorScale { cfvos: moved_cfvos(cfvos, sheet, e, resolve), colors: colors.clone() },
                Kind::DataBar(b) => Kind::DataBar(Box::new(DataBar { cfvos: moved_cfvos(&b.cfvos, sheet, e, resolve), ..(**b).clone() })),
                Kind::IconSet(s) => Kind::IconSet(Box::new(IconSet { cfvos: moved_cfvos(&s.cfvos, sheet, e, resolve), ..(**s).clone() })),
                k => k.clone(),
            };
            Some(r)
        })
        .collect()
}

fn moved_cfvos(cfvos: &[Cfvo], sheet: u32, e: &StructEdit, resolve: &dyn Fn(&str) -> Option<u32>) -> Vec<Cfvo> {
    cfvos
        .iter()
        .map(|v| Cfvo { val: v.val.as_ref().map(|f| if is_number(f) { f.clone() } else { strip_eq(&adjust_refs(&format!("={f}"), sheet, resolve, e)) }), ..v.clone() })
        .collect()
}

/// Rules after a sheet they may name is renamed (or deleted: None).
pub fn renamed_rules(rules: &[Rule], old: &str, new: Option<&str>) -> Vec<Rule> {
    let fix = |f: &String| strip_eq(&rewrite_sheet_refs(&format!("={f}"), old, new));
    let fix_cfvos = |v: &[Cfvo]| v.iter().map(|c| Cfvo { val: c.val.as_ref().map(fix), ..c.clone() }).collect::<Vec<_>>();
    rules
        .iter()
        .map(|rule| {
            let mut r = rule.clone();
            r.formulas = rule.formulas.iter().map(fix).collect();
            r.kind = match &rule.kind {
                Kind::ColorScale { cfvos, colors } => Kind::ColorScale { cfvos: fix_cfvos(cfvos), colors: colors.clone() },
                Kind::DataBar(b) => Kind::DataBar(Box::new(DataBar { cfvos: fix_cfvos(&b.cfvos), ..(**b).clone() })),
                Kind::IconSet(s) => Kind::IconSet(Box::new(IconSet { cfvos: fix_cfvos(&s.cfvos), ..(**s).clone() })),
                k => k.clone(),
            };
            r
        })
        .collect()
}

fn strip_eq(f: &str) -> String {
    f.strip_prefix('=').unwrap_or(f).to_string()
}

fn is_number(s: &str) -> bool {
    s.trim().parse::<f64>().is_ok_and(f64::is_finite)
}

// ---- JSON ----------------------------------------------------------------------
//
// A rule crosses the WebAssembly boundary and travels in operations as one
// object, e.g.
// `{"sqref":"A1:A10","type":"cellIs","op":"greaterThan","f":["5"],"fmt":{"fill":"#FFC7CE","color":"#9C0006"}}`.
// Common keys: `sqref`, `type` (Excel's cfRule type), `f` (formulas, which
// derived kinds may leave out), `fmt` (a format), `stop`, `x14`. Per type:
// cellIs `op`; text types (`containsText`, `notContainsText`, `beginsWith`,
// `endsWith`) `text`; top10 `rank`, `percent`, `bottom`; aboveAverage
// `below`, `equal`, `stdDev`; timePeriod `period`; colorScale `cfvo`,
// `colors`; dataBar `cfvo`, `color`, `minLength`, `maxLength`, `showValue`,
// `gradient`, `border`, `negColor`, `negBorder`, `axisColor`, `axis`,
// `direction`; iconSet `set`, `cfvo`, `reverse`, `showValue`, `icons`;
// other kinds `xml`. A cfvo is `{"t":"percent","v":"50","gte":false}`.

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

/// Builds one JSON object, key by key.
struct Obj(String);

impl Obj {
    fn new() -> Obj {
        Obj(String::from("{"))
    }
    fn key(&mut self, k: &str) -> &mut String {
        if self.0.len() > 1 {
            self.0.push(',');
        }
        push_str(&mut self.0, k);
        self.0.push(':');
        &mut self.0
    }
    fn str(&mut self, k: &str, v: &str) {
        push_str(self.key(k), v);
    }
    fn opt(&mut self, k: &str, v: &Option<String>) {
        if let Some(v) = v {
            self.str(k, v);
        }
    }
    fn raw(&mut self, k: &str, v: &str) {
        self.key(k).push_str(v);
    }
    fn flag(&mut self, k: &str, v: bool) {
        self.raw(k, if v { "true" } else { "false" });
    }
    fn done(mut self) -> String {
        self.0.push('}');
        self.0
    }
}

const SIDE_KEYS: [&str; 4] = ["bl", "br", "bt", "bb"];

impl Dxf {
    pub fn is_empty(&self) -> bool {
        *self == Dxf::default()
    }

    /// `{"b":1,"i":0,"color":"#9C0006","fill":"#FFC7CE","nf":"0.00","bb":"thin #FF0000"}`;
    /// 0 turns a font flag off, which a format can do too.
    pub fn to_json(&self) -> String {
        let mut o = Obj::new();
        for (k, v) in [("b", self.bold), ("i", self.italic), ("u", self.underline), ("s", self.strike)] {
            if let Some(v) = v {
                o.raw(k, if v { "1" } else { "0" });
            }
        }
        o.opt("color", &self.color);
        o.opt("fill", &self.fill);
        o.opt("nf", &self.num_fmt);
        for (i, e) in self.borders.iter().enumerate() {
            if let Some(e) = e {
                o.str(SIDE_KEYS[i], &match &e.color {
                    Some(c) => format!("{} {c}", e.style),
                    None => e.style.clone(),
                });
            }
        }
        o.done()
    }

    pub fn from_json(j: &Json) -> Result<Dxf, String> {
        let Json::Obj(items) = j else { return Err("A format must be an object".into()) };
        let mut d = Dxf::default();
        for (k, v) in items {
            let flag = || match v {
                Json::Num(n) => Ok(Some(*n != 0.0)),
                Json::Bool(b) => Ok(Some(*b)),
                Json::Null => Ok(None),
                _ => Err(format!("\"{k}\" must be 0 or 1")),
            };
            let text = || match v {
                Json::Str(s) if !s.is_empty() => Ok(Some(s.clone())),
                Json::Str(_) | Json::Null => Ok(None),
                _ => Err(format!("\"{k}\" must be a string")),
            };
            match k.as_str() {
                "b" => d.bold = flag()?,
                "i" => d.italic = flag()?,
                "u" => d.underline = flag()?,
                "s" => d.strike = flag()?,
                "color" => d.color = text()?.and_then(|c| hex(&c)),
                "fill" => d.fill = text()?.and_then(|c| hex(&c)),
                "nf" => d.num_fmt = text()?,
                k => {
                    if let Some(i) = SIDE_KEYS.iter().position(|s| *s == k) {
                        d.borders[i] = text()?.and_then(|v| {
                            let mut it = v.split_whitespace();
                            let style = it.next().filter(|s| *s != "none")?.to_string();
                            Some(Edge { style, color: it.next().and_then(hex) })
                        });
                    }
                }
            }
        }
        Ok(d)
    }
}

/// `#RRGGBB` in upper case, or None.
fn hex(v: &str) -> Option<String> {
    let h = v.trim().trim_start_matches('#');
    (h.len() == 6 && h.chars().all(|c| c.is_ascii_hexdigit())).then(|| format!("#{}", h.to_ascii_uppercase()))
}

fn area_text(&(r0, c0, r1, c1): &Area) -> String {
    if (r0, c0) == (r1, c1) {
        format!("{}{}", col_name(c0), r0 + 1)
    } else {
        format!("{}{}:{}{}", col_name(c0), r0 + 1, col_name(c1), r1 + 1)
    }
}

/// `A1:B5 D3` as areas; None if any part isn't a cell or area.
pub fn parse_sqref(s: &str) -> Option<Vec<Area>> {
    s.split_whitespace()
        .map(|item| {
            let (a, b) = item.split_once(':').unwrap_or((item, item));
            let (a, b) = (parse_ref(a)?, parse_ref(b)?);
            Some((a.row.min(b.row), a.col.min(b.col), a.row.max(b.row), a.col.max(b.col)))
        })
        .collect()
}

pub fn sqref_text(ranges: &[Area]) -> String {
    ranges.iter().map(area_text).collect::<Vec<_>>().join(" ")
}

fn cfvos_json(v: &[Cfvo]) -> String {
    let items: Vec<String> = v
        .iter()
        .map(|c| {
            let mut o = Obj::new();
            o.str("t", &c.kind);
            o.opt("v", &c.val);
            if !c.gte {
                o.flag("gte", false);
            }
            o.done()
        })
        .collect();
    format!("[{}]", items.join(","))
}

fn str_list(v: &[String]) -> String {
    let mut s = String::from("[");
    for (i, x) in v.iter().enumerate() {
        if i > 0 {
            s.push(',');
        }
        push_str(&mut s, x);
    }
    s.push(']');
    s
}

impl Rule {
    /// The Excel `type` attribute for the rule's kind.
    pub fn type_name(&self) -> &str {
        match &self.kind {
            Kind::CellIs { .. } => "cellIs",
            Kind::Expression => "expression",
            Kind::Text { op, .. } => match op.as_str() {
                "notContains" => "notContainsText",
                "beginsWith" => "beginsWith",
                "endsWith" => "endsWith",
                _ => "containsText",
            },
            Kind::Blanks { not: false } => "containsBlanks",
            Kind::Blanks { not: true } => "notContainsBlanks",
            Kind::Errors { not: false } => "containsErrors",
            Kind::Errors { not: true } => "notContainsErrors",
            Kind::Duplicates { unique: false } => "duplicateValues",
            Kind::Duplicates { unique: true } => "uniqueValues",
            Kind::Top10 { .. } => "top10",
            Kind::Average { .. } => "aboveAverage",
            Kind::TimePeriod { .. } => "timePeriod",
            Kind::ColorScale { .. } => "colorScale",
            Kind::DataBar(_) => "dataBar",
            Kind::IconSet(_) => "iconSet",
            Kind::Other { .. } => "other",
        }
    }

    pub fn to_json(&self) -> String {
        let mut o = Obj::new();
        o.str("sqref", &sqref_text(&self.ranges));
        o.str("type", self.type_name());
        if !self.formulas.is_empty() {
            o.raw("f", &str_list(&self.formulas));
        }
        if let Some(f) = &self.format {
            o.raw("fmt", &f.to_json());
        }
        if self.stop {
            o.flag("stop", true);
        }
        if self.x14 {
            o.flag("x14", true);
        }
        match &self.kind {
            Kind::CellIs { op } => o.str("op", op),
            Kind::Text { text, .. } => o.str("text", text),
            Kind::Top10 { bottom, percent, rank } => {
                o.raw("rank", &rank.to_string());
                o.flag("percent", *percent);
                o.flag("bottom", *bottom);
            }
            Kind::Average { below, equal, std_dev } => {
                o.flag("below", *below);
                o.flag("equal", *equal);
                o.raw("stdDev", &std_dev.to_string());
            }
            Kind::TimePeriod { period } => o.str("period", period),
            Kind::ColorScale { cfvos, colors } => {
                o.raw("cfvo", &cfvos_json(cfvos));
                o.raw("colors", &str_list(colors));
            }
            Kind::DataBar(b) => {
                o.raw("cfvo", &cfvos_json(&b.cfvos));
                o.str("color", &b.color);
                o.raw("minLength", &b.min_len.to_string());
                o.raw("maxLength", &b.max_len.to_string());
                o.flag("showValue", b.show_value);
                o.flag("gradient", b.gradient);
                o.opt("border", &b.border);
                o.opt("negColor", &b.neg_fill);
                o.opt("negBorder", &b.neg_border);
                o.opt("axisColor", &b.axis_color);
                o.str("axis", &b.axis);
                o.str("direction", &b.direction);
            }
            Kind::IconSet(s) => {
                o.str("set", &s.set);
                o.raw("cfvo", &cfvos_json(&s.cfvos));
                o.flag("reverse", s.reverse);
                o.flag("showValue", s.show_value);
                if !s.custom.is_empty() {
                    let items: Vec<String> = s.custom.iter().map(|(set, i)| {
                        let mut x = String::from("[");
                        push_str(&mut x, set);
                        x.push_str(&format!(",{i}]"));
                        x
                    }).collect();
                    o.raw("icons", &format!("[{}]", items.join(",")));
                }
            }
            Kind::Other { xml } => o.str("xml", xml),
            Kind::Expression | Kind::Blanks { .. } | Kind::Errors { .. } | Kind::Duplicates { .. } => {}
        }
        o.done()
    }

    pub fn from_json(j: &Json) -> Result<Rule, String> {
        let Json::Obj(_) = j else { return Err("A rule must be an object".into()) };
        let s = |k: &str| match j.get(k) {
            Some(Json::Str(s)) => Ok(s.clone()),
            _ => Err(format!("A rule needs \"{k}\" (a string)")),
        };
        let os = |k: &str| match j.get(k) {
            Some(Json::Str(s)) if !s.is_empty() => Ok(Some(s.clone())),
            None | Some(Json::Null) | Some(Json::Str(_)) => Ok(None),
            _ => Err(format!("\"{k}\" must be a string")),
        };
        let b = |k: &str, d: bool| match j.get(k) {
            None | Some(Json::Null) => Ok(d),
            Some(Json::Bool(v)) => Ok(*v),
            Some(Json::Num(n)) => Ok(*n != 0.0),
            _ => Err(format!("\"{k}\" must be true or false")),
        };
        let n = |k: &str, d: u32| match j.get(k) {
            None | Some(Json::Null) => Ok(d),
            Some(Json::Num(v)) if v.fract() == 0.0 && *v >= 0.0 && *v <= u32::MAX as f64 => Ok(*v as u32),
            _ => Err(format!("\"{k}\" must be a whole number")),
        };
        let strs = |k: &str| -> Result<Vec<String>, String> {
            match j.get(k) {
                None | Some(Json::Null) => Ok(Vec::new()),
                Some(Json::Arr(a)) => a
                    .iter()
                    .map(|x| match x {
                        Json::Str(s) => Ok(s.clone()),
                        _ => Err(format!("\"{k}\" must hold strings")),
                    })
                    .collect(),
                _ => Err(format!("\"{k}\" must be an array")),
            }
        };
        let cfvos = || -> Result<Vec<Cfvo>, String> {
            match j.get("cfvo") {
                Some(Json::Arr(a)) => a
                    .iter()
                    .map(|x| {
                        let kind = match x.get("t") {
                            Some(Json::Str(t)) => t.clone(),
                            _ => return Err("A cfvo needs \"t\"".to_string()),
                        };
                        let val = match x.get("v") {
                            Some(Json::Str(v)) => Some(v.clone()),
                            Some(Json::Num(v)) => Some(v.to_string()),
                            _ => None,
                        };
                        let gte = !matches!(x.get("gte"), Some(Json::Bool(false)));
                        Ok(Cfvo { kind, val, gte })
                    })
                    .collect(),
                _ => Err("A scale, bar or icon set needs \"cfvo\"".into()),
            }
        };
        let colors = |k: &str| -> Result<Option<String>, String> { Ok(os(k)?.and_then(|c| hex(&c))) };
        let ranges = parse_sqref(&s("sqref")?).ok_or("\"sqref\" must list cells or areas")?;
        let ty = s("type")?;
        let kind = match ty.as_str() {
            "cellIs" => Kind::CellIs { op: s("op")? },
            "expression" => Kind::Expression,
            "containsText" | "notContainsText" | "beginsWith" | "endsWith" => Kind::Text {
                op: match ty.as_str() {
                    "notContainsText" => "notContains",
                    "containsText" => "containsText",
                    t => t,
                }
                .to_string(),
                text: s("text")?,
            },
            "containsBlanks" => Kind::Blanks { not: false },
            "notContainsBlanks" => Kind::Blanks { not: true },
            "containsErrors" => Kind::Errors { not: false },
            "notContainsErrors" => Kind::Errors { not: true },
            "duplicateValues" => Kind::Duplicates { unique: false },
            "uniqueValues" => Kind::Duplicates { unique: true },
            "top10" => Kind::Top10 { bottom: b("bottom", false)?, percent: b("percent", false)?, rank: n("rank", 10)? },
            "aboveAverage" => Kind::Average { below: b("below", false)?, equal: b("equal", false)?, std_dev: n("stdDev", 0)? },
            "timePeriod" => Kind::TimePeriod { period: s("period")? },
            "colorScale" => {
                let cfvos = cfvos()?;
                let colors: Vec<String> = strs("colors")?.iter().filter_map(|c| hex(c)).collect();
                if !(2..=3).contains(&cfvos.len()) || colors.len() != cfvos.len() {
                    return Err("A colour scale has 2 or 3 thresholds, each with a colour".into());
                }
                Kind::ColorScale { cfvos, colors }
            }
            "dataBar" => {
                let cfvos = cfvos()?;
                if cfvos.len() != 2 {
                    return Err("A data bar has 2 thresholds".into());
                }
                Kind::DataBar(Box::new(DataBar {
                    cfvos,
                    color: colors("color")?.unwrap_or_else(|| "#638EC6".into()),
                    min_len: n("minLength", 10)?,
                    max_len: n("maxLength", 90)?,
                    show_value: b("showValue", true)?,
                    gradient: b("gradient", true)?,
                    border: colors("border")?,
                    neg_fill: colors("negColor")?,
                    neg_border: colors("negBorder")?,
                    axis_color: colors("axisColor")?,
                    axis: os("axis")?.unwrap_or_else(|| "automatic".into()),
                    direction: os("direction")?.unwrap_or_else(|| "context".into()),
                }))
            }
            "iconSet" => {
                let cfvos = cfvos()?;
                let set = os("set")?.unwrap_or_else(|| "3TrafficLights1".into());
                if cfvos.len() != icon_count(&set) {
                    return Err(format!("{set} needs {} thresholds", icon_count(&set)));
                }
                let custom = match j.get("icons") {
                    Some(Json::Arr(a)) => a
                        .iter()
                        .map(|x| match x {
                            Json::Arr(p) if p.len() == 2 => match (&p[0], &p[1]) {
                                (Json::Str(s), Json::Num(i)) => Ok((s.clone(), *i as u32)),
                                _ => Err("An icon is [\"set\", index]".to_string()),
                            },
                            _ => Err("An icon is [\"set\", index]".to_string()),
                        })
                        .collect::<Result<_, _>>()?,
                    _ => Vec::new(),
                };
                Kind::IconSet(Box::new(IconSet { set, cfvos, reverse: b("reverse", false)?, show_value: b("showValue", true)?, custom }))
            }
            "other" => Kind::Other { xml: s("xml")? },
            t => return Err(format!("Unknown rule type \"{t}\"")),
        };
        let format = match j.get("fmt") {
            None | Some(Json::Null) => None,
            Some(f) => Some(Dxf::from_json(f)?),
        };
        Ok(Rule { ranges, kind, formulas: strs("f")?, format, stop: b("stop", false)?, x14: b("x14", false)? }.normalized())
    }
}

/// How many icons a set has (Excel's names start with the count).
pub fn icon_count(set: &str) -> usize {
    match set.as_bytes().first() {
        Some(b'4') => 4,
        Some(b'5') => 5,
        _ => 3,
    }
}

pub fn rules_to_json(rules: &[Rule]) -> String {
    format!("[{}]", rules.iter().map(Rule::to_json).collect::<Vec<_>>().join(","))
}

pub fn rules_from_json(j: &Json) -> Result<Vec<Rule>, String> {
    match j {
        Json::Arr(items) => items.iter().map(Rule::from_json).collect(),
        _ => Err("Expected an array of rules".into()),
    }
}

// ---- A small XML tree ------------------------------------------------------------
//
// Conditional formats are small, nested and namespaced, so they are read
// into a tree rather than streamed. Names and attributes keep their prefixes
// and order, so an element can be written back as the file had it.

#[derive(Clone, Debug, PartialEq)]
pub(crate) struct Node {
    /// The qualified name, e.g. `cfRule` or `x14:cfRule`.
    pub name: String,
    /// Attributes in order, values unescaped.
    pub attrs: Vec<(String, String)>,
    pub children: Vec<Child>,
}

#[derive(Clone, Debug, PartialEq)]
pub(crate) enum Child {
    El(Node),
    /// Text, unescaped.
    Text(String),
}

fn local(name: &str) -> &str {
    name.rsplit(':').next().unwrap_or(name)
}

impl Node {
    pub fn local(&self) -> &str {
        local(&self.name)
    }
    pub fn attr(&self, k: &str) -> Option<&str> {
        self.attrs.iter().find(|(n, _)| local(n) == k && !n.starts_with("xmlns")).map(|(_, v)| v.as_str())
    }
    fn set_attr(&mut self, k: &str, v: &str) {
        match self.attrs.iter_mut().find(|(n, _)| n == k) {
            Some(a) => a.1 = v.to_string(),
            None => self.attrs.push((k.to_string(), v.to_string())),
        }
    }
    pub fn elements(&self) -> impl Iterator<Item = &Node> {
        self.children.iter().filter_map(|c| match c {
            Child::El(n) => Some(n),
            Child::Text(_) => None,
        })
    }
    fn child(&self, l: &str) -> Option<&Node> {
        self.elements().find(|n| n.local() == l)
    }
    pub fn text(&self) -> String {
        self.children.iter().filter_map(|c| if let Child::Text(t) = c { Some(t.as_str()) } else { None }).collect()
    }
    fn flag(&self, k: &str, default: bool) -> bool {
        match self.attr(k) {
            Some(v) => v == "1" || v == "true",
            None => default,
        }
    }

    pub fn write(&self, out: &mut String) {
        out.push('<');
        out.push_str(&self.name);
        for (k, v) in &self.attrs {
            out.push_str(&format!(" {k}=\"{}\"", esc(v, true)));
        }
        if self.children.is_empty() {
            out.push_str("/>");
            return;
        }
        out.push('>');
        for c in &self.children {
            match c {
                Child::El(n) => n.write(out),
                Child::Text(t) => out.push_str(&esc(t, false)),
            }
        }
        out.push_str(&format!("</{}>", self.name));
    }

    pub fn xml(&self) -> String {
        let mut s = String::new();
        self.write(&mut s);
        s
    }
}

fn esc(s: &str, attr: bool) -> String {
    let mut o = String::with_capacity(s.len());
    for ch in s.chars() {
        match ch {
            '&' => o.push_str("&amp;"),
            '<' => o.push_str("&lt;"),
            '>' => o.push_str("&gt;"),
            '"' if attr => o.push_str("&quot;"),
            '\n' if attr => o.push_str("&#10;"),
            c => o.push(c),
        }
    }
    o
}

/// Parse an XML fragment holding one element (and maybe whitespace around it).
pub(crate) fn parse_node(xml: &str) -> Result<Node, String> {
    let mut r = Reader::from_reader(xml.as_bytes());
    let mut stack: Vec<Node> = Vec::new();
    let open = |e: &quick_xml::events::BytesStart| -> Node {
        let name = e.name().as_ref().to_string();
        let attrs = e
            .attributes()
            .flatten()
            .map(|a| {
                let k = a.key.as_ref().to_string();
                let v = a.normalized_value(quick_xml::XmlVersion::Implicit1_0).map(|v| v.into_owned()).unwrap_or_default();
                (k, v)
            })
            .collect();
        Node { name, attrs, children: Vec::new() }
    };
    loop {
        let ev = r.read_event().map_err(|e| e.to_string())?;
        match &ev {
            Event::Start(e) => stack.push(open(e)),
            Event::Empty(e) => {
                let n = open(e);
                match stack.last_mut() {
                    Some(p) => p.children.push(Child::El(n)),
                    None => return Ok(n),
                }
            }
            Event::End(_) => {
                let n = stack.pop().ok_or("unbalanced XML")?;
                match stack.last_mut() {
                    Some(p) => p.children.push(Child::El(n)),
                    None => return Ok(n),
                }
            }
            Event::Text(_) | Event::GeneralRef(_) | Event::CData(_) => {
                if let Some(p) = stack.last_mut() {
                    let mut t = String::new();
                    crate::xlsx::push_text(&mut t, &ev);
                    match p.children.last_mut() {
                        Some(Child::Text(prev)) => prev.push_str(&t),
                        _ => p.children.push(Child::Text(t)),
                    }
                }
            }
            Event::Eof => return Err("no element".into()),
            _ => {}
        }
    }
}

// ---- Reading files ------------------------------------------------------------------

/// The `<dxfs>` entries of styles.xml, in order, with colours resolved.
pub fn read_dxfs(styles: &[u8], theme: &Theme) -> Result<Vec<Dxf>, String> {
    let s = std::str::from_utf8(styles).map_err(|_| "styles aren't UTF-8")?;
    let Some((open, close, kids)) = crate::style::children_of(s, "dxfs")? else { return Ok(Vec::new()) };
    let _ = (open, close);
    kids.iter().map(|k| parse_node(k).map(|n| dxf_of(&n, theme))).collect()
}

/// A colour element's value (`rgb`, `theme` + `tint`, `indexed`) as `#RRGGBB`.
fn color_of(n: &Node, theme: &Theme) -> Option<String> {
    // resolve_color reads quick-xml attributes; rebuild a start tag for it.
    let mut tag = quick_xml::events::BytesStart::new("color");
    for (k, v) in &n.attrs {
        tag.push_attribute((local(k), v.as_str()));
    }
    resolve_color(&tag, theme)
}

fn dxf_of(n: &Node, theme: &Theme) -> Dxf {
    let mut d = Dxf::default();
    let on = |e: &Node| e.attr("val").is_none_or(|v| v != "0" && v != "false" && v != "none");
    if let Some(font) = n.child("font") {
        for e in font.elements() {
            match e.local() {
                "b" => d.bold = Some(on(e)),
                "i" => d.italic = Some(on(e)),
                "u" => d.underline = Some(on(e)),
                "strike" => d.strike = Some(on(e)),
                "color" => d.color = color_of(e, theme),
                _ => {}
            }
        }
    }
    if let Some(nf) = n.child("numFmt") {
        d.num_fmt = nf.attr("formatCode").map(String::from).or_else(|| {
            nf.attr("numFmtId").and_then(|i| i.parse().ok()).and_then(crate::numfmt::builtin).map(String::from)
        });
    }
    if let Some(p) = n.child("fill").and_then(|f| f.child("patternFill")) {
        // In a differential format a solid fill's colour is its background
        // colour (Excel's quirk); fall back to the foreground for files that
        // write it the cell-style way.
        if p.attr("patternType").is_none_or(|t| t != "none") {
            d.fill = p.child("bgColor").and_then(|c| color_of(c, theme)).or_else(|| p.child("fgColor").and_then(|c| color_of(c, theme)));
        }
    }
    if let Some(b) = n.child("border") {
        for (i, side) in [["left", "start"], ["right", "end"], ["top", "top"], ["bottom", "bottom"]].iter().enumerate() {
            if let Some(e) = b.elements().find(|e| side.contains(&e.local())) {
                if let Some(st) = e.attr("style").filter(|s| *s != "none") {
                    d.borders[i] = Some(Edge { style: st.to_string(), color: e.child("color").and_then(|c| color_of(c, theme)) });
                }
            }
        }
    }
    d
}

fn cfvo_of(n: &Node) -> Cfvo {
    // Excel 2010 writes the value as a child `<xm:f>`.
    let val = n.attr("val").map(String::from).or_else(|| n.child("f").map(|f| f.text()));
    Cfvo { kind: n.attr("type").unwrap_or("num").to_string(), val: val.map(|v| clean(&v)), gte: n.flag("gte", true) }
}

fn clean(f: &str) -> String {
    strip_eq(&crate::xlsx::clean_formula(f))
}

/// A rule read from a file, with where it came from (for export to reuse).
#[derive(Clone, Debug)]
pub(crate) struct FileRule {
    pub rule: Rule,
    pub priority: i64,
    /// The `cfRule` element, if the rule is in the main part.
    pub main: Option<Node>,
    /// Its Excel 2010 element: the extension of a data bar, or a rule kept wholly there.
    pub ext: Option<Node>,
}

/// A sheet's rules, highest priority first. `xml` is the worksheet part.
pub fn read_sheet(xml: &[u8], dxfs: &[Dxf], theme: &Theme) -> Result<Vec<Rule>, String> {
    Ok(read_file_rules(xml, dxfs, theme)?.into_iter().map(|f| f.rule).collect())
}

pub(crate) fn read_file_rules(xml: &[u8], dxfs: &[Dxf], theme: &Theme) -> Result<Vec<FileRule>, String> {
    let s = std::str::from_utf8(xml).map_err(|_| "the sheet isn't UTF-8")?;
    if !s.contains("onditionalFormatting") {
        return Ok(Vec::new());
    }
    let (els, _) = crate::xlsx_write::tail_elements(s)?;
    let mut out: Vec<FileRule> = Vec::new();
    // Excel 2010 parts, by id, and rules kept wholly in the extension.
    let mut exts: HashMap<String, Node> = HashMap::new();
    let mut x14_rules: Vec<FileRule> = Vec::new();
    for el in &els {
        if el.name == "extLst" {
            let lst = parse_node(&s[el.start..el.end])?;
            for ext in lst.elements().filter(|e| e.attr("uri") == Some(X14_CF_URI)) {
                for cfs in ext.elements().filter(|e| e.local() == "conditionalFormattings") {
                    for cf in cfs.elements().filter(|e| e.local() == "conditionalFormatting") {
                        let ranges = cf.child("sqref").and_then(|q| parse_sqref(&q.text())).unwrap_or_default();
                        for r in cf.elements().filter(|e| e.local() == "cfRule") {
                            let linked = r.attr("priority").is_none() && r.attr("type") == Some("dataBar");
                            if linked {
                                if let Some(id) = r.attr("id") {
                                    exts.insert(id.to_string(), r.clone());
                                }
                                continue;
                            }
                            let priority = r.attr("priority").and_then(|p| p.parse().ok()).unwrap_or(i64::MAX);
                            let dxf = r.child("dxf").map(|d| dxf_of(d, theme));
                            let rule = rule_of(r, ranges.clone(), dxf, None, theme, true);
                            x14_rules.push(FileRule { rule, priority, main: None, ext: Some(r.clone()) });
                        }
                    }
                }
            }
        }
    }
    for el in els.iter().filter(|e| e.name == "conditionalFormatting") {
        let cf = parse_node(&s[el.start..el.end])?;
        let Some(ranges) = cf.attr("sqref").and_then(parse_sqref) else { continue };
        for r in cf.elements().filter(|e| e.local() == "cfRule") {
            let priority = r.attr("priority").and_then(|p| p.parse().ok()).unwrap_or(i64::MAX);
            let dxf = r.attr("dxfId").and_then(|i| i.parse::<usize>().ok()).and_then(|i| dxfs.get(i)).cloned();
            // A data bar's Excel 2010 look is linked by id from the rule's own extLst.
            let ext_id = r.child("extLst").into_iter().flat_map(|l| l.elements()).flat_map(|e| e.elements()).find(|e| e.local() == "id").map(|e| e.text());
            let ext = ext_id.and_then(|id| exts.get(&id).cloned());
            let rule = rule_of(r, ranges.clone(), dxf, ext.as_ref(), theme, false);
            out.push(FileRule { rule, priority, main: Some(r.clone()), ext });
        }
    }
    out.extend(x14_rules);
    // Excel applies rules by priority; equal priorities keep file order.
    out.sort_by_key(|f| f.priority);
    Ok(out)
}

pub(crate) const X14_CF_URI: &str = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}";
const X14_LINK_URI: &str = "{B025F937-C7B1-47D3-B67F-A62EFF666E3E}";
const X14_NS: &str = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main";
const XM_NS: &str = "http://schemas.microsoft.com/office/excel/2006/main";

/// The model of one `cfRule` (main or x14). `ext` is a data bar's linked extension.
fn rule_of(r: &Node, ranges: Vec<Area>, format: Option<Dxf>, ext: Option<&Node>, theme: &Theme, x14: bool) -> Rule {
    let ty = r.attr("type").unwrap_or("");
    // Rule formulas: `<formula>` in the main part, `<xm:f>` in the extension.
    let formulas: Vec<String> = r.elements().filter(|e| e.local() == "formula" || e.local() == "f").map(|e| clean(&e.text())).collect();
    let color = |n: Option<&Node>| n.and_then(|c| color_of(c, theme));
    let kind = match ty {
        "cellIs" => Kind::CellIs { op: r.attr("operator").unwrap_or("equal").to_string() },
        "expression" => Kind::Expression,
        "containsText" | "notContainsText" | "beginsWith" | "endsWith" => Kind::Text {
            op: match ty {
                "notContainsText" => "notContains",
                t => t,
            }
            .to_string(),
            text: r.attr("text").unwrap_or("").to_string(),
        },
        "containsBlanks" => Kind::Blanks { not: false },
        "notContainsBlanks" => Kind::Blanks { not: true },
        "containsErrors" => Kind::Errors { not: false },
        "notContainsErrors" => Kind::Errors { not: true },
        "duplicateValues" => Kind::Duplicates { unique: false },
        "uniqueValues" => Kind::Duplicates { unique: true },
        "top10" => Kind::Top10 {
            bottom: r.flag("bottom", false),
            percent: r.flag("percent", false),
            rank: r.attr("rank").and_then(|v| v.parse().ok()).unwrap_or(10),
        },
        "aboveAverage" => Kind::Average {
            below: !r.flag("aboveAverage", true),
            equal: r.flag("equalAverage", false),
            std_dev: r.attr("stdDev").and_then(|v| v.parse().ok()).unwrap_or(0),
        },
        "timePeriod" => Kind::TimePeriod { period: r.attr("timePeriod").unwrap_or("today").to_string() },
        "colorScale" => match r.child("colorScale") {
            Some(cs) => {
                let cfvos: Vec<Cfvo> = cs.elements().filter(|e| e.local() == "cfvo").map(cfvo_of).collect();
                let colors: Vec<String> = cs.elements().filter(|e| e.local() == "color").map(|c| color_of(c, theme).unwrap_or_else(|| "#FFFFFF".into())).collect();
                if (2..=3).contains(&cfvos.len()) && colors.len() == cfvos.len() {
                    Kind::ColorScale { cfvos, colors }
                } else {
                    Kind::Other { xml: r.xml() }
                }
            }
            None => Kind::Other { xml: r.xml() },
        },
        "dataBar" => {
            let main = r.child("dataBar");
            let x = ext.and_then(|e| e.child("dataBar")).or(if x14 { main } else { None });
            match main.or(x) {
                Some(m) => {
                    let src = x.unwrap_or(m);
                    let mut cfvos: Vec<Cfvo> = src.elements().filter(|e| e.local() == "cfvo").map(cfvo_of).collect();
                    if cfvos.len() != 2 {
                        cfvos = vec![Cfvo::new("min", None), Cfvo::new("max", None)];
                    }
                    let is14 = x.is_some();
                    let len = |k: &str, d: u32| src.attr(k).and_then(|v| v.parse().ok()).unwrap_or(d);
                    Kind::DataBar(Box::new(DataBar {
                        cfvos,
                        color: color(m.child("color")).or_else(|| color(src.child("fillColor"))).unwrap_or_else(|| "#638EC6".into()),
                        min_len: len("minLength", if is14 { 0 } else { 10 }),
                        max_len: len("maxLength", if is14 { 100 } else { 90 }),
                        show_value: m.flag("showValue", true),
                        gradient: if is14 { src.flag("gradient", true) } else { true },
                        border: if is14 && src.flag("border", false) { color(src.child("borderColor")) } else { None },
                        neg_fill: if is14 { color(src.child("negativeFillColor")) } else { None },
                        neg_border: if is14 && src.flag("border", false) { color(src.child("negativeBorderColor")) } else { None },
                        axis_color: if is14 { color(src.child("axisColor")) } else { None },
                        axis: if is14 { src.attr("axisPosition").unwrap_or("automatic").to_string() } else { "automatic".into() },
                        direction: if is14 { src.attr("direction").unwrap_or("context").to_string() } else { "context".into() },
                    }))
                }
                None => Kind::Other { xml: r.xml() },
            }
        }
        "iconSet" => match r.child("iconSet") {
            Some(is) => {
                let set = is.attr("iconSet").unwrap_or("3TrafficLights1").to_string();
                let cfvos: Vec<Cfvo> = is.elements().filter(|e| e.local() == "cfvo").map(cfvo_of).collect();
                let custom: Vec<(String, u32)> = is
                    .elements()
                    .filter(|e| e.local() == "cfIcon")
                    .map(|e| (e.attr("iconSet").unwrap_or("").to_string(), e.attr("iconId").and_then(|v| v.parse().ok()).unwrap_or(0)))
                    .collect();
                if cfvos.len() == icon_count(&set) {
                    Kind::IconSet(Box::new(IconSet { set, cfvos, reverse: is.flag("reverse", false), show_value: is.flag("showValue", true), custom }))
                } else {
                    Kind::Other { xml: r.xml() }
                }
            }
            None => Kind::Other { xml: r.xml() },
        },
        _ => Kind::Other { xml: r.xml() },
    };
    // A data bar with an extension takes the extension's look.
    let x14 = x14 || (ext.is_some() && matches!(kind, Kind::DataBar(_)));
    let formulas = if matches!(kind, Kind::Other { .. }) { Vec::new() } else { formulas };
    Rule { ranges, kind, formulas, format, stop: r.flag("stopIfTrue", false), x14 }.normalized()
}

// ---- Statistics over a rule's range ----------------------------------------------------

/// What whole-range rules need to know about their cells: the numbers
/// (sorted, for minimum, maximum, percentiles and top N; summed, for the
/// average and standard deviation) and, for duplicate rules, how often each
/// value occurs. Built once by scanning the range, then updated cell by cell
/// as values change, so an edit costs a lookup and a shift in a sorted list
/// rather than another scan.
/// Each cell's value key, and how many cells have each key.
type Dups = (HashMap<(u32, u32), String>, HashMap<String, u32>);
/// A colour scale's thresholds and their colours.
type ScalePoints = Vec<(f64, (u8, u8, u8))>;

#[derive(Default)]
pub(crate) struct Stats {
    nums: HashMap<(u32, u32), f64>,
    sorted: Vec<f64>,
    sum: f64,
    sumsq: f64,
    /// For duplicate and unique rules: each cell's value key and each key's count.
    dups: Option<Dups>,
}

/// Duplicate values compare text ignoring case and numbers by value; blanks
/// and errors are never duplicates.
fn dup_key(v: &Value) -> Option<String> {
    match v {
        Value::Number(n) => Some(format!("n{}", (n + 0.0).to_bits())),
        Value::Text(t) if !t.is_empty() => Some(format!("t{}", t.to_lowercase())),
        Value::Bool(b) => Some(format!("b{b}")),
        _ => None,
    }
}

impl Stats {
    /// Statistics over these cells, sorted once.
    fn of(cells: Vec<((u32, u32), Value)>, dups: bool) -> Stats {
        let mut st = Stats::default();
        for (at, v) in &cells {
            if let Value::Number(n) = v {
                st.nums.insert(*at, *n);
                st.sorted.push(*n);
                st.sum += n;
                st.sumsq += n * n;
            }
        }
        st.sorted.sort_unstable_by(f64::total_cmp);
        if dups {
            let mut keys = HashMap::new();
            let mut counts: HashMap<String, u32> = HashMap::new();
            for (at, v) in &cells {
                if let Some(k) = dup_key(v) {
                    *counts.entry(k.clone()).or_default() += 1;
                    keys.insert(*at, k);
                }
            }
            st.dups = Some((keys, counts));
        }
        st
    }

    fn len(&self) -> usize {
        self.nums.len() + self.dups.as_ref().map_or(0, |d| d.0.len())
    }

    fn update(&mut self, at: (u32, u32), v: Value) {
        if let Some(old) = self.nums.remove(&at) {
            if let Ok(i) = self.sorted.binary_search_by(|x| x.total_cmp(&old)) {
                self.sorted.remove(i);
            }
            self.sum -= old;
            self.sumsq -= old * old;
        }
        if let Value::Number(n) = v {
            let i = self.sorted.partition_point(|x| x.total_cmp(&n).is_lt());
            self.sorted.insert(i, n);
            self.nums.insert(at, n);
            self.sum += n;
            self.sumsq += n * n;
        }
        if let Some((keys, counts)) = &mut self.dups {
            if let Some(old) = keys.remove(&at) {
                if let Some(c) = counts.get_mut(&old) {
                    *c -= 1;
                    if *c == 0 {
                        counts.remove(&old);
                    }
                }
            }
            if let Some(k) = dup_key(&v) {
                *counts.entry(k.clone()).or_default() += 1;
                keys.insert(at, k);
            }
        }
    }

    fn min(&self) -> Option<f64> {
        self.sorted.first().copied()
    }
    fn max(&self) -> Option<f64> {
        self.sorted.last().copied()
    }

    /// Excel's PERCENTILE (inclusive), `p` in 0–100.
    fn percentile(&self, p: f64) -> Option<f64> {
        let n = self.sorted.len();
        if n == 0 {
            return None;
        }
        let rank = (p / 100.0).clamp(0.0, 1.0) * (n - 1) as f64;
        let (i, f) = (rank.floor() as usize, rank.fract());
        let a = self.sorted[i];
        Some(if i + 1 < n { a + f * (self.sorted[i + 1] - a) } else { a })
    }

    fn mean_sd(&self) -> Option<(f64, f64)> {
        let n = self.sorted.len() as f64;
        if n == 0.0 {
            return None;
        }
        let mean = self.sum / n;
        // Excel's standard deviation here is the sample one (STDEV), as
        // LibreOffice also takes it; worth confirming against Excel.
        let var = if n > 1.0 { ((self.sumsq - n * mean * mean) / (n - 1.0)).max(0.0) } else { 0.0 };
        Some((mean, var.sqrt()))
    }
}

impl Workbook {
    fn build_stats(&self, sheet: u32, rule: &Rule) -> Stats {
        let area: u64 = rule.ranges.iter().map(|&(r0, c0, r1, c1)| (r1 - r0 + 1) as u64 * (c1 - c0 + 1) as u64).sum();
        let mut cells: Vec<((u32, u32), Value)> = Vec::new();
        // Scan whichever is smaller: the range's cells, or the sheet's contents.
        if area <= self.cell_count() as u64 {
            for &(r0, c0, r1, c1) in &rule.ranges {
                for r in r0..=r1 {
                    for c in c0..=c1 {
                        if let Some(v) = crate::eval::Sheet::value_ref(self, sheet, r, c) {
                            cells.push(((r, c), v.clone()));
                        }
                    }
                }
            }
        } else {
            for (k, _) in self.inputs().filter(|(k, _)| k.0 == sheet && rule.contains(k.1, k.2)) {
                cells.push(((k.1, k.2), crate::eval::Sheet::value(self, k.0, k.1, k.2)));
            }
        }
        if rule.ranges.len() > 1 {
            // Overlapping areas count a cell once.
            let mut seen = HashSet::new();
            cells.retain(|(at, _)| seen.insert(*at));
        }
        Stats::of(cells, matches!(rule.kind, Kind::Duplicates { .. }))
    }

    /// The rules of a sheet.
    pub fn cond_formats(&self, sheet: u32) -> &[Rule] {
        self.cond.rules(sheet)
    }

    /// Replace a sheet's rules (highest priority first).
    pub fn set_cond_formats(&mut self, sheet: u32, rules: Vec<Rule>) {
        self.cond.set(sheet, rules);
    }
}

// ---- Evaluation ------------------------------------------------------------------------

/// A data bar in a cell: it covers `from`..`to` of the cell's width (0–1).
#[derive(Clone, Debug, PartialEq)]
pub struct Bar {
    pub from: f64,
    pub to: f64,
    pub color: String,
    pub negative: bool,
    /// Where the axis is drawn, if the bar has one (negative values in the range).
    pub axis: Option<f64>,
    pub axis_color: Option<String>,
    pub gradient: bool,
    pub border: Option<String>,
}

/// How conditional formats change one cell.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Look {
    /// Font, fill (a colour scale's too), borders and number format, merged
    /// from the matching rules: a higher rule's setting wins.
    pub dxf: Dxf,
    /// The cell's text through the format's number format, if it has one.
    pub text: Option<String>,
    pub bar: Option<Bar>,
    /// (icon set, index from the lowest).
    pub icon: Option<(String, u32)>,
    /// A data bar or icon set shows only the bar or icon.
    pub hide_value: bool,
}

impl Look {
    pub fn to_json(&self) -> String {
        let mut o = Obj::new();
        if !self.dxf.is_empty() {
            o.raw("fmt", &self.dxf.to_json());
        }
        o.opt("d", &self.text);
        if let Some(b) = &self.bar {
            let mut x = Obj::new();
            x.raw("from", &round4(b.from));
            x.raw("to", &round4(b.to));
            x.str("color", &b.color);
            if b.negative {
                x.flag("neg", true);
            }
            if let Some(a) = b.axis {
                x.raw("axis", &round4(a));
            }
            x.opt("axisColor", &b.axis_color);
            x.flag("gradient", b.gradient);
            x.opt("border", &b.border);
            o.raw("bar", &x.done());
        }
        if let Some((set, i)) = &self.icon {
            let mut s = String::from("[");
            push_str(&mut s, set);
            s.push_str(&format!(",{i}]"));
            o.raw("icon", &s);
        }
        if self.hide_value {
            o.flag("hide", true);
        }
        o.done()
    }
}

fn round4(v: f64) -> String {
    let r = (v * 10000.0).round() / 10000.0;
    r.to_string()
}

fn number(v: &Value) -> Option<f64> {
    match v {
        Value::Number(n) => Some(*n),
        _ => None,
    }
}

fn truthy(v: &Value) -> bool {
    match v {
        Value::Bool(b) => *b,
        Value::Number(n) => *n != 0.0,
        _ => false,
    }
}

/// What a rule needs worked out once per evaluation, before looking at cells.
enum Prep {
    None,
    /// Matches values at or past a threshold (top/bottom N, averages).
    Threshold { at: f64, above: bool, inclusive: bool },
    Scale { points: ScalePoints },
    Bar { lo: f64, hi: f64 },
    Icons { thresholds: Vec<(f64, bool)> },
    /// The rule can't apply (no numbers in its range, say).
    Never,
}

fn rgb(hex: &str) -> (u8, u8, u8) {
    let v = u32::from_str_radix(hex.trim_start_matches('#'), 16).unwrap_or(0);
    ((v >> 16) as u8, (v >> 8) as u8, v as u8)
}

fn blend(a: (u8, u8, u8), b: (u8, u8, u8), t: f64) -> String {
    let m = |x: u8, y: u8| (x as f64 + (y as f64 - x as f64) * t.clamp(0.0, 1.0)).round() as u8;
    format!("#{:02X}{:02X}{:02X}", m(a.0, b.0), m(a.1, b.1), m(a.2, b.2))
}

impl Workbook {
    /// A threshold's value. `None` when it can't be worked out (no numbers).
    fn cfvo_value(&self, sheet: u32, rule: &Rule, v: &Cfvo, st: &Stats) -> Option<f64> {
        let given = || -> Option<f64> {
            let f = v.val.as_deref()?;
            match f.trim().parse::<f64>() {
                Ok(n) => Some(n),
                Err(_) => number(&self.eval_at(sheet, rule.anchor(), rule.anchor(), f)),
            }
        };
        let (lo, hi) = (st.min(), st.max());
        match v.kind.as_str() {
            "min" => lo,
            "max" => hi,
            // Excel 2010 bars start at zero unless the range goes below it.
            "autoMin" => lo.map(|l| l.min(0.0)),
            "autoMax" => hi.map(|h| h.max(0.0)),
            "percent" => Some(lo? + (hi? - lo?) * given()? / 100.0),
            "percentile" => st.percentile(given()?),
            _ => given(),
        }
    }

    fn prepare(&self, sheet: u32, rule: &Rule, st: Option<&Stats>) -> Prep {
        let Some(st) = st else { return Prep::None };
        match &rule.kind {
            Kind::Top10 { bottom, percent, rank } => {
                let n = st.sorted.len();
                if n == 0 || *rank == 0 {
                    return Prep::Never;
                }
                let k = if *percent { ((n as f64 * *rank as f64 / 100.0).floor() as usize).max(1) } else { *rank as usize }.min(n);
                // Ties with the last value in count too, as in Excel.
                let at = if *bottom { st.sorted[k - 1] } else { st.sorted[n - k] };
                Prep::Threshold { at, above: !bottom, inclusive: true }
            }
            Kind::Average { below, equal, std_dev } => match st.mean_sd() {
                Some((mean, sd)) => {
                    let off = sd * *std_dev as f64;
                    Prep::Threshold { at: if *below { mean - off } else { mean + off }, above: !below, inclusive: *equal }
                }
                None => Prep::Never,
            },
            Kind::ColorScale { cfvos, colors } => {
                let pts: Option<ScalePoints> =
                    cfvos.iter().zip(colors).map(|(v, c)| self.cfvo_value(sheet, rule, v, st).map(|x| (x, rgb(c)))).collect();
                match pts {
                    Some(points) => Prep::Scale { points },
                    None => Prep::Never,
                }
            }
            Kind::DataBar(b) => match (self.cfvo_value(sheet, rule, &b.cfvos[0], st), self.cfvo_value(sheet, rule, &b.cfvos[1], st)) {
                (Some(lo), Some(hi)) => Prep::Bar { lo: lo.min(hi), hi: lo.max(hi) },
                _ => Prep::Never,
            },
            Kind::IconSet(s) => {
                let t: Option<Vec<(f64, bool)>> = s.cfvos.iter().map(|v| self.cfvo_value(sheet, rule, v, st).map(|x| (x, v.gte))).collect();
                match t {
                    Some(thresholds) => Prep::Icons { thresholds },
                    None => Prep::Never,
                }
            }
            _ => Prep::None,
        }
    }

    /// How conditional formats change the cells of `area` (first row, first
    /// column, last row, last column) on `sheet`: only cells some rule
    /// changes are listed. `today` is the date serial for time period rules
    /// (the engine has no clock); None leaves them unmatched.
    pub fn cond_looks(&self, sheet: u32, area: Area, today: Option<f64>) -> Vec<((u32, u32), Look)> {
        let rules = self.cond.rules(sheet);
        if rules.is_empty() {
            return Vec::new();
        }
        let (ar0, ac0, ar1, ac1) = area;
        let mut looks: HashMap<(u32, u32), Look> = HashMap::new();
        let mut stopped: HashSet<(u32, u32)> = HashSet::new();
        for (i, rule) in rules.iter().enumerate() {
            let parts: Vec<Area> = rule
                .ranges
                .iter()
                .filter_map(|&(r0, c0, r1, c1)| {
                    let (a, b, c, d) = (r0.max(ar0), c0.max(ac0), r1.min(ar1), c1.min(ac1));
                    (a <= c && b <= d).then_some((a, b, c, d))
                })
                .collect();
            if parts.is_empty() {
                continue;
            }
            let prep = if rule.whole_range() {
                let mut cache = self.cond.cache.borrow_mut();
                let st = cache.entry((sheet, i)).or_insert_with(|| self.build_stats(sheet, rule));
                let prep = self.prepare(sheet, rule, Some(st));
                if let Kind::Duplicates { unique } = rule.kind {
                    // Duplicate rules need the counts per cell: copy what this view needs.
                    let (keys, counts) = st.dups.as_ref().expect("duplicate stats");
                    let mut hits = HashSet::new();
                    for &(r0, c0, r1, c1) in &parts {
                        for r in r0..=r1 {
                            for c in c0..=c1 {
                                if let Some(k) = keys.get(&(r, c)) {
                                    if (counts.get(k).copied().unwrap_or(0) > 1) != unique {
                                        hits.insert((r, c));
                                    }
                                }
                            }
                        }
                    }
                    drop(cache);
                    self.apply_rule(sheet, rule, &parts, &mut looks, &mut stopped, |_, at| hits.contains(&at));
                    continue;
                }
                prep
            } else {
                Prep::None
            };
            if matches!(prep, Prep::Never) {
                continue;
            }
            match &rule.kind {
                Kind::ColorScale { .. } | Kind::DataBar(_) | Kind::IconSet(_) => {
                    for &(r0, c0, r1, c1) in &parts {
                        for r in r0..=r1 {
                            for c in c0..=c1 {
                                if stopped.contains(&(r, c)) {
                                    continue;
                                }
                                let Some(v) = number(&crate::eval::Sheet::value(self, sheet, r, c)) else { continue };
                                let look = looks.entry((r, c)).or_default();
                                self.decorate(rule, &prep, v, look);
                                if rule.stop {
                                    stopped.insert((r, c));
                                }
                            }
                        }
                    }
                }
                _ => {
                    let standard = rule.standard_formulas().is_some_and(|f| f == rule.formulas);
                    self.apply_rule(sheet, rule, &parts, &mut looks, &mut stopped, |v, at| self.matches(sheet, rule, &prep, standard, v, at, today));
                }
            }
        }
        let mut out: Vec<((u32, u32), Look)> = looks
            .into_iter()
            .filter(|(_, l)| *l != Look::default())
            .map(|(at, mut l)| {
                if let Some(code) = &l.dxf.num_fmt {
                    let v = crate::eval::Sheet::value(self, sheet, at.0, at.1);
                    if v != Value::Empty {
                        l.text = Some(NumFmt::parse(code).format(&v).text);
                    }
                }
                (at, l)
            })
            .collect();
        out.sort_by_key(|(at, _)| *at);
        out
    }

    /// Merge a highlighting rule's format into the cells it matches.
    fn apply_rule(
        &self,
        sheet: u32,
        rule: &Rule,
        parts: &[Area],
        looks: &mut HashMap<(u32, u32), Look>,
        stopped: &mut HashSet<(u32, u32)>,
        test: impl Fn(&Value, (u32, u32)) -> bool,
    ) {
        for &(r0, c0, r1, c1) in parts {
            for r in r0..=r1 {
                for c in c0..=c1 {
                    if stopped.contains(&(r, c)) {
                        continue;
                    }
                    let v = crate::eval::Sheet::value(self, sheet, r, c);
                    if !test(&v, (r, c)) {
                        continue;
                    }
                    if let Some(f) = &rule.format {
                        merge_dxf(&mut looks.entry((r, c)).or_default().dxf, f);
                    } else {
                        looks.entry((r, c)).or_default();
                    }
                    if rule.stop {
                        stopped.insert((r, c));
                    }
                }
            }
        }
    }

    #[allow(clippy::too_many_arguments)]
    fn matches(&self, sheet: u32, rule: &Rule, prep: &Prep, standard: bool, v: &Value, at: (u32, u32), today: Option<f64>) -> bool {
        let formula = |i: usize| rule.formulas.get(i).map(|f| self.eval_at(sheet, rule.anchor(), at, f));
        match &rule.kind {
            Kind::CellIs { op } => {
                if matches!(v, Value::Error(_)) {
                    return false;
                }
                let Some(a) = formula(0) else { return false };
                if matches!(a, Value::Error(_)) {
                    return false;
                }
                use std::cmp::Ordering::*;
                let o = compare(v, &a);
                match op.as_str() {
                    "between" | "notBetween" => {
                        let Some(b) = formula(1).filter(|b| !matches!(b, Value::Error(_))) else { return false };
                        let (lo, hi) = if compare(&a, &b) == Greater { (&b, &a) } else { (&a, &b) };
                        let inside = compare(v, lo) != Less && compare(v, hi) != Greater;
                        inside == (op == "between")
                    }
                    "equal" => o == Equal,
                    "notEqual" => o != Equal,
                    "greaterThan" => o == Greater,
                    "lessThan" => o == Less,
                    "greaterThanOrEqual" => o != Less,
                    "lessThanOrEqual" => o != Greater,
                    _ => false,
                }
            }
            Kind::Expression => formula(0).is_some_and(|x| truthy(&x)),
            Kind::Text { op, text } if standard => {
                let Ok(s) = v.to_text() else {
                    // SEARCH, LEFT and RIGHT of an error are errors.
                    return op == "notContains";
                };
                let (s, t) = (s.to_lowercase(), text.to_lowercase());
                match op.as_str() {
                    "notContains" => !s.contains(&t),
                    "beginsWith" => s.starts_with(&t),
                    "endsWith" => s.ends_with(&t),
                    _ => s.contains(&t),
                }
            }
            Kind::Text { .. } => formula(0).is_some_and(|x| truthy(&x)),
            Kind::Blanks { not } => match v {
                Value::Error(_) => false,
                Value::Empty => !not,
                Value::Text(t) => t.trim_matches(' ').is_empty() != *not,
                _ => *not,
            },
            Kind::Errors { not } => matches!(v, Value::Error(_)) != *not,
            Kind::TimePeriod { period } => {
                let (Some(t), Ok(n)) = (today, v.to_number()) else { return false };
                if matches!(v, Value::Text(_) | Value::Bool(_)) {
                    return false;
                }
                in_period(period, n.floor(), t.floor())
            }
            Kind::Top10 { .. } | Kind::Average { .. } => {
                let (Some(n), Prep::Threshold { at, above, inclusive }) = (number(v), prep) else { return false };
                match (above, inclusive) {
                    (true, true) => n >= *at,
                    (true, false) => n > *at,
                    (false, true) => n <= *at,
                    (false, false) => n < *at,
                }
            }
            _ => false,
        }
    }

    /// Colour scale, data bar or icon for a number.
    fn decorate(&self, rule: &Rule, prep: &Prep, v: f64, look: &mut Look) {
        match (&rule.kind, prep) {
            (Kind::ColorScale { .. }, Prep::Scale { points }) => {
                if look.dxf.fill.is_some() {
                    return;
                }
                let color = if v <= points[0].0 {
                    blend(points[0].1, points[0].1, 0.0)
                } else if v >= points[points.len() - 1].0 {
                    let p = points[points.len() - 1].1;
                    blend(p, p, 0.0)
                } else {
                    let seg = points.windows(2).find(|w| v <= w[1].0).unwrap_or(&points[points.len() - 2..]);
                    let span = seg[1].0 - seg[0].0;
                    blend(seg[0].1, seg[1].1, if span > 0.0 { (v - seg[0].0) / span } else { 1.0 })
                };
                look.dxf.fill = Some(color);
            }
            (Kind::DataBar(b), Prep::Bar { lo, hi }) => {
                if look.bar.is_some() {
                    return;
                }
                let (min_l, max_l) = (b.min_len.min(100) as f64 / 100.0, b.max_len.min(100) as f64 / 100.0);
                let axis_on = rule.x14 && b.axis != "none" && (*lo < 0.0 || b.axis == "middle");
                let negative = v < 0.0 && rule.x14;
                let (mut from, mut to, mut axis) = if axis_on {
                    let hi0 = hi.max(0.0);
                    let lo0 = lo.min(0.0);
                    let a = if b.axis == "middle" || hi0 == lo0 { 0.5 } else { -lo0 / (hi0 - lo0) };
                    if v >= 0.0 {
                        let f = if hi0 > 0.0 { (v / hi0).min(1.0) } else { 0.0 };
                        (a, a + f * (1.0 - a), Some(a))
                    } else {
                        let f = if lo0 < 0.0 { (v / lo0).min(1.0) } else { 0.0 };
                        (a - f * a, a, Some(a))
                    }
                } else {
                    let f = if hi > lo { ((v - lo) / (hi - lo)).clamp(0.0, 1.0) } else { 1.0 };
                    (0.0, min_l + f * (max_l - min_l), None)
                };
                if b.direction == "rightToLeft" {
                    (from, to) = (1.0 - to, 1.0 - from);
                    axis = axis.map(|a| 1.0 - a);
                }
                look.bar = Some(Bar {
                    from,
                    to,
                    color: if negative { b.neg_fill.clone().unwrap_or_else(|| "#FF0000".into()) } else { b.color.clone() },
                    negative,
                    axis,
                    axis_color: axis.map(|_| b.axis_color.clone().unwrap_or_else(|| "#000000".into())),
                    gradient: b.gradient,
                    border: if negative { b.neg_border.clone().or(b.border.clone()) } else { b.border.clone() },
                });
                if !b.show_value {
                    look.hide_value = true;
                }
            }
            (Kind::IconSet(s), Prep::Icons { thresholds }) => {
                if look.icon.is_some() {
                    return;
                }
                let mut i = 0;
                for (j, (t, gte)) in thresholds.iter().enumerate().skip(1) {
                    if if *gte { v >= *t } else { v > *t } {
                        i = j;
                    }
                }
                let n = thresholds.len();
                let i = if s.reverse { n - 1 - i } else { i };
                let icon = match s.custom.get(i) {
                    Some((set, _)) if set == "NoIcons" => None,
                    Some((set, id)) => Some((set.clone(), *id)),
                    None => Some((s.set.clone(), i as u32)),
                };
                look.icon = icon;
                if !s.show_value {
                    look.hide_value = true;
                }
            }
            _ => {}
        }
    }
}

/// Earlier (higher priority) settings win; `f` fills in what's still unset.
fn merge_dxf(into: &mut Dxf, f: &Dxf) {
    fn take<T: Clone>(a: &mut Option<T>, b: &Option<T>) {
        if a.is_none() {
            a.clone_from(b);
        }
    }
    take(&mut into.bold, &f.bold);
    take(&mut into.italic, &f.italic);
    take(&mut into.underline, &f.underline);
    take(&mut into.strike, &f.strike);
    take(&mut into.color, &f.color);
    take(&mut into.fill, &f.fill);
    take(&mut into.num_fmt, &f.num_fmt);
    for i in 0..4 {
        take(&mut into.borders[i], &f.borders[i]);
    }
}

/// Whether day serial `d` is in `period` around today `t`, as Excel's
/// formulas for the period say. Weeks run Sunday to Saturday.
fn in_period(period: &str, d: f64, t: f64) -> bool {
    // Excel's WEEKDAY: 1 for Sunday.
    let w = (crate::numfmt::weekday(t as i64) + 1) as f64;
    let month = |x: f64| {
        let (y, m, _) = crate::numfmt::serial_date(x as i64);
        y * 12 + m as i64
    };
    match period {
        "today" => d == t,
        "yesterday" => d == t - 1.0,
        "tomorrow" => d == t + 1.0,
        "last7Days" => t - d <= 6.0 && d <= t,
        "thisWeek" => t - d <= w - 1.0 && d - t <= 7.0 - w,
        "lastWeek" => t - d >= w && t - d < w + 7.0,
        "nextWeek" => d - t > 7.0 - w && d - t < 15.0 - w,
        "thisMonth" => month(d) == month(t),
        "lastMonth" => month(d) == month(t) - 1,
        "nextMonth" => month(d) == month(t) + 1,
        _ => false,
    }
}


// ---- Writing files -----------------------------------------------------------------------

/// Writes conditional formats back into a file being exported: decides which
/// sheets' rules changed, rewrites their elements, and collects the new
/// differential formats for styles.xml.
pub(crate) struct Exporter {
    /// The file's `<dxfs>`, so an unchanged format keeps its id.
    file_dxfs: Vec<Dxf>,
    theme: Theme,
    added: Vec<Dxf>,
    /// For new Excel 2010 ids.
    seed: u64,
}

/// A cfRule's formulas as the file writes them: no `=`, newer functions prefixed.
fn file_formula(f: &str) -> String {
    crate::parse::add_future_prefixes(f)
}

fn argb(hex: &str) -> String {
    format!("FF{}", hex.trim_start_matches('#'))
}

fn el(name: String, attrs: Vec<(&str, String)>, children: Vec<Child>) -> Node {
    Node { name, attrs: attrs.into_iter().map(|(k, v)| (k.to_string(), v)).collect(), children }
}

fn text_el(name: String, text: &str) -> Child {
    Child::El(Node { name, attrs: Vec::new(), children: vec![Child::Text(text.to_string())] })
}

impl Exporter {
    pub fn new(styles: Option<&[u8]>, theme: Theme) -> Result<Exporter, String> {
        let file_dxfs = match styles {
            Some(s) => read_dxfs(s, &theme)?,
            None => Vec::new(),
        };
        Ok(Exporter { file_dxfs, theme, added: Vec::new(), seed: 0x7A11_C0DE })
    }

    /// The file's rules for one sheet, moved through the log of inserts and
    /// deletes (`resolve` maps the file's sheet names to ids).
    pub fn file_rules(&self, xml: &[u8], sheet: u32, log: &[StructEdit], resolve: &dyn Fn(&str) -> Option<u32>) -> Result<Vec<FileRule>, String> {
        let mut rules = read_file_rules(xml, &self.file_dxfs, &self.theme)?;
        for e in log {
            rules = rules
                .into_iter()
                .filter_map(|mut f| {
                    let moved = moved_rules(std::slice::from_ref(&f.rule), sheet, e, resolve);
                    f.rule = moved.into_iter().next()?;
                    Some(f)
                })
                .collect();
        }
        Ok(rules)
    }

    /// Whether the sheet's conditional formats must be written: its rules
    /// differ from the file's, or rows or columns moved under rules whose
    /// Excel 2010 parts the generic adjustment doesn't reach.
    pub fn needs_rewrite(wb: &Workbook, sheet: u32, file: &[FileRule], moved: bool) -> bool {
        let mine = wb.cond_formats(sheet);
        mine.len() != file.len() || mine.iter().zip(file).any(|(a, b)| *a != b.rule) || (moved && file.iter().any(|f| f.ext.is_some() || has_cfvo_formula(&f.rule)))
    }

    pub fn styles_changed(&self) -> bool {
        !self.added.is_empty()
    }

    fn dxf_id(&mut self, d: &Dxf) -> usize {
        if let Some(i) = self.file_dxfs.iter().position(|x| x == d) {
            return i;
        }
        if let Some(i) = self.added.iter().position(|x| x == d) {
            return self.file_dxfs.len() + i;
        }
        self.added.push(d.clone());
        self.file_dxfs.len() + self.added.len() - 1
    }

    fn guid(&mut self) -> String {
        // Unique within the file is all Excel needs; a fixed sequence keeps exports reproducible.
        let mut next = || {
            self.seed = self.seed.wrapping_mul(6364136223846793005).wrapping_add(1442695040888963407);
            self.seed >> 16
        };
        let (a, b, c, d) = (next(), next(), next(), next());
        format!(
            "{{{:08X}-{:04X}-4{:03X}-{:04X}-{:012X}}}",
            a as u32,
            (b & 0xFFFF) as u16,
            (b >> 16) & 0xFFF,
            ((c & 0x3FFF) | 0x8000) as u16,
            d & 0xFFFF_FFFF_FFFF
        )
    }

    /// Rewrite the sheet's conditional formats (`xml` is the sheet as export
    /// has it so far): every main `<conditionalFormatting>`, and the Excel
    /// 2010 entries in its `extLst`. `file` are the file's rules, moved, so
    /// rules that didn't change keep their XML.
    pub fn sync(&mut self, xml: &str, wb: &Workbook, sheet: u32, file: &[FileRule]) -> Result<String, String> {
        let (_, p) = crate::xlsx_write::tail_elements(xml)?;
        let rules = wb.cond_formats(sheet);
        let mut used = vec![false; file.len()];
        // (sqref, main cfRule) and (sqref, x14 cfRule), in priority order.
        let mut main: Vec<(String, Node)> = Vec::new();
        let mut ext: Vec<(String, Node)> = Vec::new();
        for (i, rule) in rules.iter().enumerate() {
            let priority = (i + 1).to_string();
            let sqref = sqref_text(&rule.ranges);
            let reuse = file.iter().enumerate().position(|(j, f)| !used[j] && f.rule == *rule);
            if let Some(j) = reuse {
                used[j] = true;
                let f = &file[j];
                if let Some(m) = &f.main {
                    main.push((sqref.clone(), patched(m, rule, Some(&priority))));
                }
                if let Some(x) = &f.ext {
                    // A data bar's linked extension has no priority of its own.
                    let pr = f.main.is_none().then_some(priority.as_str());
                    ext.push((sqref.clone(), patched(x, rule, pr)));
                }
                continue;
            }
            let dxf_id = rule.format.as_ref().filter(|d| !d.is_empty()).map(|d| self.dxf_id(d).to_string());
            match (&rule.kind, rule.x14) {
                (Kind::DataBar(_), true) => {
                    let id = self.guid();
                    main.push((sqref.clone(), main_node(rule, &p, &priority, None, Some(&id))));
                    ext.push((sqref, x14_bar(rule, &id)));
                }
                (Kind::Other { xml }, true) => {
                    let mut n = parse_node(xml)?;
                    if n.attr("priority").is_some() {
                        n.set_attr("priority", &priority);
                    }
                    ext.push((sqref, n));
                }
                (Kind::Other { xml }, false) => {
                    let mut n = parse_node(xml)?;
                    n.set_attr("priority", &priority);
                    main.push((sqref, n));
                }
                (Kind::IconSet(_) | Kind::CellIs { .. } | Kind::Expression, true) => {
                    let id = self.guid();
                    let dxf = rule.format.as_ref().filter(|d| !d.is_empty()).map(|d| dxf_xml(d, &p, None));
                    ext.push((sqref, x14_rule(rule, &priority, &id, dxf)));
                }
                _ => main.push((sqref, main_node(rule, &p, &priority, dxf_id.as_deref(), None))),
            }
        }
        // One element per distinct sqref, in the order they first appear.
        let group = |items: Vec<(String, Node)>| -> Vec<(String, Vec<Node>)> {
            let mut out: Vec<(String, Vec<Node>)> = Vec::new();
            for (q, n) in items {
                match out.iter_mut().find(|(k, _)| *k == q) {
                    Some((_, v)) => v.push(n),
                    None => out.push((q, vec![n])),
                }
            }
            out
        };
        let mut body = String::new();
        for (q, nodes) in group(main) {
            body.push_str(&format!("<{p}conditionalFormatting sqref=\"{}\">", esc(&q, true)));
            for n in nodes {
                n.write(&mut body);
            }
            body.push_str(&format!("</{p}conditionalFormatting>"));
        }
        let out = crate::xlsx_write::put_tail_element(xml, "conditionalFormatting", &body)?;
        let mut x14 = String::new();
        for (q, nodes) in group(ext) {
            x14.push_str(&format!("<x14:conditionalFormatting xmlns:xm=\"{XM_NS}\">"));
            for n in nodes {
                n.write(&mut x14);
            }
            x14.push_str(&format!("<xm:sqref>{}</xm:sqref></x14:conditionalFormatting>", esc(&q, false)));
        }
        put_x14(&out, &x14, &p)
    }

    /// Add the new differential formats to styles.xml (after any other edits to it).
    pub fn finish_styles(&self, xml: String) -> Result<String, String> {
        if self.added.is_empty() {
            return Ok(xml);
        }
        let p = xml.find("styleSheet").and_then(|i| xml[..i].rfind('<').map(|o| xml[o + 1..i].to_string())).unwrap_or_default();
        // Custom number formats in dxfs need ids no other format uses.
        let mut next_fmt = xml
            .match_indices("numFmtId=\"")
            .filter_map(|(i, m)| xml[i + m.len()..].split('"').next()?.parse::<u32>().ok())
            .max()
            .unwrap_or(163)
            .max(163)
            + 1;
        let new: String = self
            .added
            .iter()
            .map(|d| {
                let id = d.num_fmt.as_ref().map(|code| match (0..=49).find(|i| crate::numfmt::builtin(*i) == Some(code.as_str())) {
                    Some(b) => b,
                    None => {
                        next_fmt += 1;
                        next_fmt - 1
                    }
                });
                dxf_xml(d, &p, id)
            })
            .collect();
        let total = self.file_dxfs.len() + self.added.len();
        match crate::style::children_of(&xml, "dxfs")? {
            Some(((o0, o1), close, _)) => {
                let open = &xml[o0..o1];
                if open.ends_with("/>") {
                    Ok(format!("{}<{p}dxfs count=\"{total}\">{new}</{p}dxfs>{}", &xml[..o0], &xml[o1..]))
                } else {
                    let tag = set_count(open, total);
                    Ok(format!("{}{tag}{}{new}{}", &xml[..o0], &xml[o1..close], &xml[close..]))
                }
            }
            None => {
                // dxfs come after cellStyles, before tableStyles, colors and extLst.
                let at = ["tableStyles", "colors", "extLst"]
                    .iter()
                    .filter_map(|n| xml.find(&format!("<{p}{n}")))
                    .min()
                    .or_else(|| xml.rfind(&format!("</{p}styleSheet")))
                    .ok_or("styles have no end")?;
                Ok(format!("{}<{p}dxfs count=\"{total}\">{new}</{p}dxfs>{}", &xml[..at], &xml[at..]))
            }
        }
    }
}

fn has_cfvo_formula(r: &Rule) -> bool {
    let any = |v: &[Cfvo]| v.iter().any(|c| c.val.as_deref().is_some_and(|f| !is_number(f)));
    match &r.kind {
        Kind::ColorScale { cfvos, .. } => any(cfvos),
        Kind::DataBar(b) => any(&b.cfvos),
        Kind::IconSet(s) => any(&s.cfvos),
        _ => false,
    }
}

fn set_count(tag: &str, n: usize) -> String {
    match tag.find(" count=\"") {
        Some(i) => {
            let start = i + " count=\"".len();
            let end = start + tag[start..].find('"').unwrap_or(0);
            format!("{}{n}{}", &tag[..start], &tag[end..])
        }
        None => format!("{} count=\"{n}\">", tag.trim_end_matches('>')),
    }
}

/// A file's cfRule (main or Excel 2010) with the rule's current priority,
/// formulas and threshold values written in: the rule is the file's, but its
/// formulas may have moved with inserted or deleted rows.
fn patched(n: &Node, rule: &Rule, priority: Option<&str>) -> Node {
    let mut n = n.clone();
    if let Some(p) = priority {
        n.set_attr("priority", p);
    }
    let mut fi = 0;
    for c in n.children.iter_mut() {
        if let Child::El(e) = c {
            if matches!(e.local(), "formula" | "f") {
                if let Some(f) = rule.formulas.get(fi) {
                    e.children = vec![Child::Text(file_formula(f))];
                }
                fi += 1;
            }
        }
    }
    let cfvos: &[Cfvo] = match &rule.kind {
        Kind::ColorScale { cfvos, .. } => cfvos,
        Kind::DataBar(b) => &b.cfvos,
        Kind::IconSet(s) => &s.cfvos,
        _ => &[],
    };
    for c in n.children.iter_mut() {
        let Child::El(holder) = c else { continue };
        if !matches!(holder.local(), "colorScale" | "dataBar" | "iconSet") {
            continue;
        }
        let mut vi = 0;
        for cc in holder.children.iter_mut() {
            let Child::El(v) = cc else { continue };
            if v.local() != "cfvo" {
                continue;
            }
            if let Some(Some(val)) = cfvos.get(vi).map(|c| c.val.as_ref()) {
                if v.attr("val").is_some() {
                    v.set_attr("val", &file_formula(val));
                } else {
                    for f in v.children.iter_mut() {
                        if let Child::El(f) = f {
                            if f.local() == "f" {
                                f.children = vec![Child::Text(file_formula(val))];
                            }
                        }
                    }
                }
            }
            vi += 1;
        }
    }
    n
}

fn cfvo_node(name: String, v: &Cfvo, x14: bool, icon: bool) -> Node {
    // Excel 2007 parts know no autoMin/autoMax: they read as min and max.
    let kind = match (x14, v.kind.as_str()) {
        (false, "autoMin") => "min",
        (false, "autoMax") => "max",
        (_, k) => k,
    };
    let mut attrs = vec![("type", kind.to_string())];
    let mut kids = Vec::new();
    if let Some(val) = &v.val {
        if x14 {
            kids.push(text_el("xm:f".into(), &file_formula(val)));
        } else {
            attrs.push(("val", file_formula(val)));
        }
    }
    if icon && !v.gte {
        attrs.push(("gte", "0".into()));
    }
    el(name, attrs, kids)
}

/// A rule in the main part, as Excel writes it.
fn main_node(rule: &Rule, p: &str, priority: &str, dxf_id: Option<&str>, ext_id: Option<&str>) -> Node {
    let mut attrs: Vec<(&str, String)> = vec![("type", rule.type_name().to_string())];
    if let Some(d) = dxf_id {
        attrs.push(("dxfId", d.to_string()));
    }
    attrs.push(("priority", priority.to_string()));
    if rule.stop {
        attrs.push(("stopIfTrue", "1".into()));
    }
    let mut kids: Vec<Child> = Vec::new();
    match &rule.kind {
        Kind::CellIs { op } => attrs.push(("operator", op.clone())),
        Kind::Text { op, text } => {
            attrs.push(("operator", op.clone()));
            attrs.push(("text", text.clone()));
        }
        Kind::Top10 { bottom, percent, rank } => {
            if *percent {
                attrs.push(("percent", "1".into()));
            }
            if *bottom {
                attrs.push(("bottom", "1".into()));
            }
            attrs.push(("rank", rank.to_string()));
        }
        Kind::Average { below, equal, std_dev } => {
            if *below {
                attrs.push(("aboveAverage", "0".into()));
            }
            if *equal {
                attrs.push(("equalAverage", "1".into()));
            }
            if *std_dev > 0 {
                attrs.push(("stdDev", std_dev.to_string()));
            }
        }
        Kind::TimePeriod { period } => attrs.push(("timePeriod", period.clone())),
        _ => {}
    }
    for f in &rule.formulas {
        kids.push(text_el(format!("{p}formula"), &file_formula(f)));
    }
    let color = |c: &str| Child::El(el(format!("{p}color"), vec![("rgb", argb(c))], Vec::new()));
    match &rule.kind {
        Kind::ColorScale { cfvos, colors } => {
            let mut k: Vec<Child> = cfvos.iter().map(|v| Child::El(cfvo_node(format!("{p}cfvo"), v, false, false))).collect();
            k.extend(colors.iter().map(|c| color(c)));
            kids.push(Child::El(el(format!("{p}colorScale"), Vec::new(), k)));
        }
        Kind::DataBar(b) => {
            let mut a = Vec::new();
            // The 2007 part keeps Excel 2007's lengths when the 2010 part carries the real ones.
            if !rule.x14 {
                if b.min_len != 10 {
                    a.push(("minLength", b.min_len.to_string()));
                }
                if b.max_len != 90 {
                    a.push(("maxLength", b.max_len.to_string()));
                }
            }
            if !b.show_value {
                a.push(("showValue", "0".into()));
            }
            let mut k: Vec<Child> = b.cfvos.iter().map(|v| Child::El(cfvo_node(format!("{p}cfvo"), v, false, false))).collect();
            k.push(color(&b.color));
            kids.push(Child::El(el(format!("{p}dataBar"), a, k)));
        }
        Kind::IconSet(s) => {
            let mut a = vec![("iconSet", s.set.clone())];
            if !s.show_value {
                a.push(("showValue", "0".into()));
            }
            if s.reverse {
                a.push(("reverse", "1".into()));
            }
            let k = s.cfvos.iter().map(|v| Child::El(cfvo_node(format!("{p}cfvo"), v, false, true))).collect();
            kids.push(Child::El(el(format!("{p}iconSet"), a, k)));
        }
        _ => {}
    }
    if let Some(id) = ext_id {
        let ext = el(
            format!("{p}ext"),
            vec![("uri", X14_LINK_URI.into()), ("xmlns:x14", X14_NS.into())],
            vec![text_el("x14:id".into(), id)],
        );
        kids.push(Child::El(el(format!("{p}extLst"), Vec::new(), vec![Child::El(ext)])));
    }
    el(format!("{p}cfRule"), attrs, kids)
}

/// A data bar's Excel 2010 part, linked to its main rule by `id`.
fn x14_bar(rule: &Rule, id: &str) -> Node {
    let Kind::DataBar(b) = &rule.kind else { unreachable!("a data bar") };
    let mut a: Vec<(&str, String)> = vec![("minLength", b.min_len.to_string()), ("maxLength", b.max_len.to_string())];
    if !b.gradient {
        a.push(("gradient", "0".into()));
    }
    if b.border.is_some() {
        a.push(("border", "1".into()));
    }
    if b.direction != "context" {
        a.push(("direction", b.direction.clone()));
    }
    if b.neg_fill.is_some() {
        a.push(("negativeBarColorSameAsPositive", "0".into()));
    }
    if b.border.is_some() {
        a.push(("negativeBarBorderColorSameAsPositive", if b.neg_border.is_some() { "0" } else { "1" }.into()));
    }
    if b.axis != "automatic" {
        a.push(("axisPosition", b.axis.clone()));
    }
    let color = |n: &str, c: &str| Child::El(el(format!("x14:{n}"), vec![("rgb", argb(c))], Vec::new()));
    let mut k: Vec<Child> = b.cfvos.iter().map(|v| Child::El(cfvo_node("x14:cfvo".into(), v, true, false))).collect();
    if let Some(c) = &b.border {
        k.push(color("borderColor", c));
    }
    if let Some(c) = &b.neg_fill {
        k.push(color("negativeFillColor", c));
    }
    if let Some(c) = &b.neg_border {
        k.push(color("negativeBorderColor", c));
    }
    if let Some(c) = &b.axis_color {
        k.push(color("axisColor", c));
    }
    el("x14:cfRule".into(), vec![("type", "dataBar".into()), ("id", id.into())], vec![Child::El(el("x14:dataBar".into(), a, k))])
}

/// A rule kept wholly in the Excel 2010 part (an icon set, or a formula rule).
fn x14_rule(rule: &Rule, priority: &str, id: &str, dxf: Option<String>) -> Node {
    let mut a: Vec<(&str, String)> = vec![("type", rule.type_name().to_string()), ("priority", priority.into())];
    if rule.stop {
        a.push(("stopIfTrue", "1".into()));
    }
    if let Kind::CellIs { op } = &rule.kind {
        a.push(("operator", op.clone()));
    }
    a.push(("id", id.into()));
    let mut k: Vec<Child> = rule.formulas.iter().map(|f| text_el("xm:f".into(), &file_formula(f))).collect();
    if let Kind::IconSet(s) = &rule.kind {
        let mut ia = vec![("iconSet", s.set.clone())];
        if !s.show_value {
            ia.push(("showValue", "0".into()));
        }
        if s.reverse {
            ia.push(("reverse", "1".into()));
        }
        if !s.custom.is_empty() {
            ia.push(("custom", "1".into()));
        }
        let mut ik: Vec<Child> = s.cfvos.iter().map(|v| Child::El(cfvo_node("x14:cfvo".into(), v, true, true))).collect();
        ik.extend(s.custom.iter().map(|(set, i)| Child::El(el("x14:cfIcon".into(), vec![("iconSet", set.clone()), ("iconId", i.to_string())], Vec::new()))));
        k.push(Child::El(el("x14:iconSet".into(), ia, ik)));
    }
    if let Some(d) = dxf {
        if let Ok(mut n) = parse_node(&d) {
            n.name = "x14:dxf".into();
            k.push(Child::El(n));
        }
    }
    el("x14:cfRule".into(), a, k)
}

/// A `<dxf>`; `fmt_id` is the id for its number format, if it has one.
fn dxf_xml(d: &Dxf, p: &str, fmt_id: Option<u32>) -> String {
    let mut s = format!("<{p}dxf>");
    let flag = |name: &str, v: Option<bool>| match v {
        Some(true) => format!("<{p}{name}/>"),
        Some(false) => format!("<{p}{name} val=\"0\"/>"),
        None => String::new(),
    };
    let font = [flag("b", d.bold), flag("i", d.italic), flag("strike", d.strike), match d.underline {
        Some(true) => format!("<{p}u/>"),
        Some(false) => format!("<{p}u val=\"none\"/>"),
        None => String::new(),
    }]
    .concat()
        + &d.color.as_ref().map(|c| format!("<{p}color rgb=\"{}\"/>", argb(c))).unwrap_or_default();
    if !font.is_empty() {
        s.push_str(&format!("<{p}font>{font}</{p}font>"));
    }
    if let Some(code) = &d.num_fmt {
        s.push_str(&format!("<{p}numFmt numFmtId=\"{}\" formatCode=\"{}\"/>", fmt_id.unwrap_or(0), esc(code, true)));
    }
    if let Some(f) = &d.fill {
        s.push_str(&format!("<{p}fill><{p}patternFill><{p}bgColor rgb=\"{}\"/></{p}patternFill></{p}fill>", argb(f)));
    }
    if d.borders.iter().any(Option::is_some) {
        s.push_str(&format!("<{p}border>"));
        for (i, side) in ["left", "right", "top", "bottom"].iter().enumerate() {
            if let Some(e) = &d.borders[i] {
                match &e.color {
                    Some(c) => s.push_str(&format!("<{p}{side} style=\"{}\"><{p}color rgb=\"{}\"/></{p}{side}>", esc(&e.style, true), argb(c))),
                    None => s.push_str(&format!("<{p}{side} style=\"{}\"><{p}color auto=\"1\"/></{p}{side}>", esc(&e.style, true))),
                }
            }
        }
        s.push_str(&format!("</{p}border>"));
    }
    s.push_str(&format!("</{p}dxf>"));
    s
}

/// Put the Excel 2010 conditional formats (`groups`, zero or more
/// `x14:conditionalFormatting` elements) into the sheet's `extLst`, keeping
/// its other extensions; an `extLst` left empty goes.
fn put_x14(xml: &str, groups: &str, p: &str) -> Result<String, String> {
    let (els, _) = crate::xlsx_write::tail_elements(xml)?;
    let existing = els.iter().find(|e| e.name == "extLst");
    let ext_xml = format!(
        "<{p}ext uri=\"{X14_CF_URI}\" xmlns:x14=\"{X14_NS}\"><x14:conditionalFormattings>{groups}</x14:conditionalFormattings></{p}ext>"
    );
    let Some(span) = existing else {
        if groups.is_empty() {
            return Ok(xml.to_string());
        }
        return crate::xlsx_write::put_tail_element(xml, "extLst", &format!("<{p}extLst>{ext_xml}</{p}extLst>"));
    };
    let mut lst = parse_node(&xml[span.start..span.end])?;
    let at = lst.children.iter().position(|c| matches!(c, Child::El(e) if e.local() == "ext" && e.attr("uri") == Some(X14_CF_URI)));
    if at.is_none() && groups.is_empty() {
        return Ok(xml.to_string());
    }
    match (at, groups.is_empty()) {
        (Some(i), true) => {
            lst.children.remove(i);
        }
        (Some(i), false) => lst.children[i] = Child::El(parse_node(&ext_xml)?),
        (None, _) => {
            // Excel lists the conditional formats' extension first.
            lst.children.insert(0, Child::El(parse_node(&ext_xml)?));
        }
    }
    let replacement = if lst.elements().next().is_none() { String::new() } else { lst.xml() };
    crate::xlsx_write::put_tail_element(xml, "extLst", &replacement)
}
