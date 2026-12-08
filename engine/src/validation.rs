//! Data validation: the rules a sheet sets on what may be typed into its
//! cells, the dropdown lists they offer, and the alerts they raise.
//!
//! A rule applies to a list of areas (its `sqref`) and has a type (list,
//! whole number, decimal, date, time, text length, custom formula, or none,
//! which only shows an input message), an operator and up to two formulas.
//! As in Excel, the formulas are written for the top-left cell of the first
//! area and mean the same relative to every other cell, like a formula copied
//! across the range.
//!
//! Rules come from `<dataValidations>` in the sheet part, and from Excel
//! 2010's extension list (`x14:dataValidations` inside `<extLst>`), where
//! Excel writes rules whose formulas name other sheets (a dropdown listing
//! another sheet's cells), so Excel 2007 doesn't choke on them. Rules keep
//! which of the two they came from, and attributes xlsx-base doesn't model are
//! kept as written. Export rewrites only a sheet whose rules changed, and
//! keeps the XML of each rule that didn't (see `sync_xml`).
//!
//! The workbook's defined names are read too, because lists often name their
//! items' range (`=Fruits`). xlsx-base doesn't edit names; they move with
//! inserted and deleted rows and columns, and export leaves workbook.xml's
//! names to `xlsx_write`, which adjusts them the same way.
//!
//! Checking happens before an edit is sent (an entry the rule rejects is never
//! made), so it needs no operation. Changing the rules is `Op::SetValidations`.

use std::collections::HashMap;

use quick_xml::events::{BytesStart, Event};
use quick_xml::Reader;

use crate::eval::{eval, Sheet};
use crate::numfmt::{short_date, NumFmt};
use crate::ops::{Json, Op};
use crate::parse::{add_future_prefixes, adjust_refs_body, col_name, parse_formula_in, rewrite_sheet_refs, shift_formula, Expr, StructEdit};
use crate::value::{literal, parse_typed, Value};
use crate::workbook::{Area, Workbook};
use crate::xlsx::{attr, parse_area, push_text};

/// Types as the file names them. "none" checks nothing (a rule only for its input message).
pub const KINDS: [&str; 8] = ["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"];
pub const OPERATORS: [&str; 8] =
    ["between", "notBetween", "equal", "notEqual", "greaterThan", "lessThan", "greaterThanOrEqual", "lessThanOrEqual"];
pub const ERROR_STYLES: [&str; 3] = ["stop", "warning", "information"];

/// Excel's own text when a rule gives no error message.
pub const DEFAULT_MESSAGE: &str = "This value doesn't match the data validation restrictions defined for this cell.";

/// Most items a dropdown lists from a range (Excel's own limit).
const MAX_ITEMS: usize = 32_767;

/// The extension list entry Excel 2010 uses for validations.
const EXT_URI: &str = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}";

#[derive(Clone, Debug, PartialEq)]
pub struct Rule {
    /// The areas it applies to; the first area's top-left cell is where its formulas are written for.
    pub sqref: Vec<Area>,
    /// One of `KINDS`.
    pub kind: String,
    /// One of `OPERATORS` (ignored by list, custom and none).
    pub operator: String,
    /// Formulas as the file stores them: no `=`, a typed list as one string
    /// literal (`"Red,Green"`), a date as its serial number.
    pub formula1: String,
    pub formula2: String,
    /// "Ignore blank": an empty entry is always accepted.
    pub allow_blank: bool,
    /// Whether a list shows its dropdown arrow. The file stores the opposite
    /// (`showDropDown="1"` *hides* it), a well-known quirk of the format.
    pub dropdown: bool,
    pub show_input: bool,
    /// Without this, Excel accepts anything: the rule only lists or prompts.
    pub show_error: bool,
    /// One of `ERROR_STYLES`.
    pub error_style: String,
    pub error_title: String,
    pub error: String,
    pub prompt_title: String,
    pub prompt: String,
    /// Attributes xlsx-base doesn't model (`imeMode`, `xr:uid`…), as written in the
    /// file (` imeMode="off"`), so they're written back unchanged.
    pub extra: String,
    /// Read from (and written back to) Excel 2010's extension list.
    pub ext: bool,
}

impl Default for Rule {
    fn default() -> Self {
        Rule {
            sqref: Vec::new(),
            kind: "none".into(),
            operator: "between".into(),
            formula1: String::new(),
            formula2: String::new(),
            allow_blank: false,
            dropdown: true,
            show_input: false,
            show_error: false,
            error_style: "stop".into(),
            error_title: String::new(),
            error: String::new(),
            prompt_title: String::new(),
            prompt: String::new(),
            extra: String::new(),
            ext: false,
        }
    }
}

/// A defined name from the file: `sheet` is set for one scoped to a sheet.
#[derive(Clone, Debug, PartialEq)]
pub struct Name {
    pub name: String,
    pub sheet: Option<u32>,
    /// Without `=`, as workbook.xml stores it.
    pub formula: String,
}

/// What an entry the rule rejects shows.
#[derive(Clone, Debug, PartialEq)]
pub struct Alert {
    /// One of `ERROR_STYLES`.
    pub style: String,
    /// "" when the rule gives none (the grid says "xlsx-base", as Excel says "Microsoft Excel").
    pub title: String,
    pub message: String,
}

/// Each sheet's rules, and the workbook's defined names.
#[derive(Clone, Debug, Default)]
pub struct Validations {
    rules: HashMap<u32, Vec<Rule>>,
    names: Vec<Name>,
}

fn area_text(&(r0, c0, r1, c1): &Area) -> String {
    let a = format!("{}{}", col_name(c0), r0 + 1);
    if (r0, c0) == (r1, c1) {
        a
    } else {
        format!("{a}:{}{}", col_name(c1), r1 + 1)
    }
}

/// Areas as a sheet's `sqref` writes them: `A1:A10 C3`.
pub fn sqref_text(list: &[Area]) -> String {
    list.iter().map(area_text).collect::<Vec<_>>().join(" ")
}

/// A `sqref`'s areas, corners ordered; None if any item isn't a cell or area.
pub fn parse_sqref(s: &str) -> Option<Vec<Area>> {
    s.split_whitespace()
        .map(|item| parse_area(item).map(|(r0, c0, r1, c1)| (r0.min(r1), c0.min(c1), r0.max(r1), c0.max(c1))))
        .collect()
}

fn contains(a: &Area, row: u32, col: u32) -> bool {
    row >= a.0 && row <= a.2 && col >= a.1 && col <= a.3
}

impl Rule {
    pub fn covers(&self, row: u32, col: u32) -> bool {
        self.sqref.iter().any(|a| contains(a, row, col))
    }

    /// The cell its formulas are written for.
    fn anchor(&self) -> (u32, u32) {
        self.sqref.first().map_or((0, 0), |a| (a.0, a.1))
    }

    /// The rule after an insert or delete: its areas move, grow and shrink
    /// like merged cells' (only on its own sheet), and its formulas' references
    /// move as a cell's would (on any sheet). None once all its cells are gone.
    pub fn moved(&self, sheet: u32, e: &StructEdit, resolve: &dyn Fn(&str) -> Option<u32>) -> Option<Rule> {
        let mut r = self.clone();
        if sheet == e.sheet {
            r.sqref = self.sqref.iter().filter_map(|a| e.map_area(a.0, a.1, a.2, a.3)).collect();
            if r.sqref.is_empty() {
                return None;
            }
        }
        r.formula1 = adjust_refs_body(&self.formula1, sheet, resolve, e);
        r.formula2 = adjust_refs_body(&self.formula2, sheet, resolve, e);
        Some(r)
    }

    /// The rule with references to sheet `old` renamed (or, with None, made #REF!).
    pub fn renamed(&self, old: &str, new: Option<&str>) -> Rule {
        let f = |s: &str| if s.is_empty() { String::new() } else { rewrite_sheet_refs(&format!("={s}"), old, new)[1..].to_string() };
        Rule { formula1: f(&self.formula1), formula2: f(&self.formula2), ..self.clone() }
    }
}

// ---- The workbook's view of validation ------------------------------------------

/// A cell's would-be value in place of its own, so a custom formula reading
/// the cell sees what's being typed (as Excel's check does).
struct Overlay<'a> {
    wb: &'a Workbook,
    key: (u32, u32, u32),
    value: Value,
}

impl Sheet for Overlay<'_> {
    fn value(&self, s: u32, r: u32, c: u32) -> Value {
        if (s, r, c) == self.key {
            self.value.clone()
        } else {
            self.wb.value(s, r, c)
        }
    }

    fn value_ref(&self, s: u32, r: u32, c: u32) -> Option<&Value> {
        if (s, r, c) == self.key {
            (!matches!(self.value, Value::Empty)).then_some(&self.value)
        } else {
            self.wb.value_ref(s, r, c)
        }
    }
}

/// Is the text a bare name (`Fruits`, `Sheet_Items`), not a reference or formula?
fn is_bare_name(s: &str) -> bool {
    let s = s.trim();
    s.chars().next().is_some_and(|c| c.is_alphabetic() || c == '_' || c == '\\')
        && s.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.' || c == '\\')
        && crate::parse::parse_ref(s).is_none()
}

impl Workbook {
    /// A sheet's rules, in the file's order.
    pub fn validations(&self, sheet: u32) -> &[Rule] {
        self.validation.rules.get(&sheet).map(Vec::as_slice).unwrap_or(&[])
    }

    /// Replace a sheet's rules. Areas are put corner-first and clipped to
    /// nothing outside the sheet; rules left with no cells go.
    pub fn set_validations(&mut self, sheet: u32, rules: Vec<Rule>) {
        let rules: Vec<Rule> = rules
            .into_iter()
            .map(|mut r| {
                r.sqref = r.sqref.iter().map(|&(r0, c0, r1, c1)| (r0.min(r1), c0.min(c1), r0.max(r1), c0.max(c1))).collect();
                r
            })
            .filter(|r| !r.sqref.is_empty())
            .collect();
        if rules.is_empty() {
            self.validation.rules.remove(&sheet);
        } else {
            self.validation.rules.insert(sheet, rules);
        }
    }

    /// Sheets that have rules, by id.
    pub fn sheets_with_validations(&self) -> Vec<u32> {
        let mut ids: Vec<u32> = self.validation.rules.keys().copied().collect();
        ids.sort_unstable();
        ids
    }

    pub fn defined_names(&self) -> &[Name] {
        &self.validation.names
    }

    /// Replace the defined names. Formulas that use names are read again,
    /// so they calculate with the new ones: the changed cells come back.
    pub fn set_defined_names(&mut self, names: Vec<Name>) -> Vec<(crate::workbook::Key, crate::value::Value)> {
        self.validation.names = names;
        self.refresh_named()
    }

    /// The rule for a cell. Excel allows one per cell; with overlapping rules
    /// (a damaged file), the first wins, as in Excel.
    pub fn validation_at(&self, sheet: u32, row: u32, col: u32) -> Option<&Rule> {
        self.validations(sheet).iter().find(|r| r.covers(row, col))
    }

    /// The input message to show while the cell is selected: (title, text).
    pub fn prompt_at(&self, sheet: u32, row: u32, col: u32) -> Option<(&str, &str)> {
        let r = self.validation_at(sheet, row, col)?;
        (r.show_input && !(r.prompt_title.is_empty() && r.prompt.is_empty())).then_some((r.prompt_title.as_str(), r.prompt.as_str()))
    }

    /// The items a list rule offers in the cell's dropdown, as they show; None
    /// if the cell has no list or the rule hides its arrow.
    pub fn dropdown_at(&self, sheet: u32, row: u32, col: u32) -> Option<Vec<String>> {
        let r = self.validation_at(sheet, row, col)?;
        (r.kind == "list" && r.dropdown).then(|| self.list_items(sheet, r, (row, col)).into_iter().map(|(_, text)| text).collect())
    }

    /// A defined name's formula, preferring one scoped to `sheet`.
    pub(crate) fn name_formula(&self, sheet: u32, name: &str) -> Option<&str> {
        let names = &self.validation.names;
        let same = |n: &&Name| n.name.eq_ignore_ascii_case(name.trim());
        names.iter().filter(same).find(|n| n.sheet == Some(sheet)).or_else(|| names.iter().filter(same).find(|n| n.sheet.is_none())).map(|n| n.formula.as_str())
    }

    /// A formula with a bare defined name replaced by what it stands for
    /// (names naming names are followed a few steps).
    fn expand_name(&self, sheet: u32, body: &str) -> String {
        let mut text = body.trim().to_string();
        for _ in 0..4 {
            if !is_bare_name(&text) {
                break;
            }
            match self.name_formula(sheet, &text) {
                Some(f) => text = f.trim().trim_start_matches('=').to_string(),
                None => break,
            }
        }
        text
    }

    /// A rule's formula, parsed as if copied from the rule's anchor to `at`.
    fn rule_expr(&self, sheet: u32, rule: &Rule, at: (u32, u32), body: &str) -> Expr {
        let text = format!("={}", self.expand_name(sheet, body));
        let (a0, a1) = rule.anchor();
        let shifted = shift_formula(&text, at.0 as i64 - a0 as i64, at.1 as i64 - a1 as i64);
        let resolve = |n: &str| self.sheet_id(n);
        parse_formula_in(&shifted[1..], sheet, &resolve)
    }

    /// A list's items as (value, text shown): a typed list's entries, or a
    /// range's cells (row by row, blanks included, as Excel lists them).
    /// A formula that isn't a range or a list (an OFFSET, say) lists nothing.
    pub fn list_items(&self, sheet: u32, rule: &Rule, at: (u32, u32)) -> Vec<(Value, String)> {
        match self.rule_expr(sheet, rule, at, &rule.formula1) {
            // Excel trims the spaces after each comma ("Yes, No").
            Expr::Text(s) => s.split(',').map(|i| i.trim_start()).map(|i| (literal(i), i.to_string())).collect(),
            Expr::Ref(r) => vec![(self.value(r.sheet, r.row, r.col), self.display(r.sheet, r.row, r.col).text)],
            Expr::Range(a, b) => {
                let mut out = Vec::new();
                'rows: for row in a.row..=b.row {
                    for col in a.col..=b.col {
                        if out.len() >= MAX_ITEMS {
                            break 'rows;
                        }
                        out.push((self.value(a.sheet, row, col), self.display(a.sheet, row, col).text));
                    }
                }
                out
            }
            _ => Vec::new(),
        }
    }

    /// Check an entry about to be typed into a cell: None if the cell's rule
    /// accepts it (or there's no rule, or it raises no alerts), else the alert
    /// to show. A formula is checked by its result, as in Excel.
    pub fn check_entry(&self, sheet: u32, row: u32, col: u32, input: &str) -> Option<Alert> {
        let rule = self.validation_at(sheet, row, col)?;
        if !rule.show_error || rule.kind == "none" {
            return None;
        }
        let value = if input.starts_with('=') && input.len() > 1 { self.eval_at(sheet, (row, col), (row, col), input) } else { literal(input) };
        if self.accepts(sheet, row, col, rule, &value) {
            return None;
        }
        Some(Alert {
            style: rule.error_style.clone(),
            title: rule.error_title.clone(),
            message: if rule.error.is_empty() { DEFAULT_MESSAGE.to_string() } else { rule.error.clone() },
        })
    }

    /// Cells in an area holding something their rule rejects ("Circle invalid
    /// data"). Empty cells aren't circled.
    pub fn invalid_cells(&self, sheet: u32, area: Area) -> Vec<(u32, u32)> {
        let mut out = Vec::new();
        for rule in self.validations(sheet) {
            if rule.kind == "none" {
                continue;
            }
            for a in &rule.sqref {
                let (r0, c0, r1, c1) = (a.0.max(area.0), a.1.max(area.1), a.2.min(area.2), a.3.min(area.3));
                if r0 > r1 || c0 > c1 {
                    continue;
                }
                for row in r0..=r1 {
                    for col in c0..=c1 {
                        let v = self.value(sheet, row, col);
                        // Only the first rule covering a cell applies.
                        let first = self.validation_at(sheet, row, col).is_some_and(|f| std::ptr::eq(f, rule));
                        if !matches!(v, Value::Empty) && first && !self.accepts(sheet, row, col, rule, &v) {
                            out.push((row, col));
                        }
                    }
                }
            }
        }
        out.sort_unstable();
        out.dedup();
        out
    }

    fn accepts(&self, sheet: u32, row: u32, col: u32, rule: &Rule, value: &Value) -> bool {
        let blank = match value {
            Value::Empty => true,
            Value::Text(t) => t.is_empty(),
            _ => false,
        };
        if blank {
            return rule.allow_blank;
        }
        let ov = Overlay { wb: self, key: (sheet, row, col), value: value.clone() };
        let at = (row, col);
        let num = |body: &str| -> Option<f64> {
            if body.trim().is_empty() {
                return None;
            }
            eval(&self.rule_expr(sheet, rule, at, body), &ov).to_number().ok()
        };
        let bounded = |v: f64| -> bool {
            let Some(a) = num(&rule.formula1) else { return false };
            let b = num(&rule.formula2);
            match rule.operator.as_str() {
                "between" => b.is_some_and(|b| v >= a && v <= b),
                "notBetween" => b.is_some_and(|b| v < a || v > b),
                "equal" => v == a,
                "notEqual" => v != a,
                "greaterThan" => v > a,
                "lessThan" => v < a,
                "greaterThanOrEqual" => v >= a,
                "lessThanOrEqual" => v <= a,
                _ => false,
            }
        };
        match rule.kind.as_str() {
            "whole" => matches!(value, Value::Number(n) if n.fract() == 0.0 && bounded(*n)),
            "decimal" | "date" | "time" => matches!(value, Value::Number(n) if bounded(*n)),
            "textLength" => match value.to_text() {
                Ok(t) => bounded(t.chars().count() as f64),
                Err(_) => false,
            },
            // Text matches ignoring case, numbers (and dates) by value.
            "list" => self.list_items(sheet, rule, at).iter().any(|(item, _)| match (item, value) {
                (Value::Number(a), Value::Number(b)) => a == b,
                (Value::Text(a), Value::Text(b)) => a.to_lowercase() == b.to_lowercase(),
                (a, b) => a == b,
            }),
            "custom" => match eval(&self.rule_expr(sheet, rule, at, &rule.formula1), &ov) {
                Value::Bool(b) => b,
                Value::Number(n) => n != 0.0,
                _ => false,
            },
            _ => true,
        }
    }
}

// ---- Keeping rules in step with the workbook ----------------------------------

/// After an insert or delete (from `Workbook::restructure`).
pub(crate) fn on_restructure(wb: &mut Workbook, e: &StructEdit) {
    let mut v = std::mem::take(&mut wb.validation);
    {
        let resolve = |n: &str| wb.sheet_id(n);
        for (&sheet, rules) in v.rules.iter_mut() {
            *rules = rules.iter().filter_map(|r| r.moved(sheet, e, &resolve)).collect();
        }
        v.rules.retain(|_, r| !r.is_empty());
        for n in v.names.iter_mut() {
            // A name's references are qualified, so the "current" sheet doesn't matter.
            n.formula = adjust_refs_body(&n.formula, n.sheet.unwrap_or(u32::MAX), &resolve, e);
        }
    }
    wb.validation = v;
}

/// After a sheet is renamed from `old` to `new`.
pub(crate) fn on_rename(wb: &mut Workbook, old: &str, new: &str) {
    rewrite_refs(wb, old, Some(new));
}

/// As a sheet goes: its rules and names go with it, and references to it elsewhere become #REF!.
pub(crate) fn on_delete_sheet(wb: &mut Workbook, id: u32, name: &str) {
    wb.validation.rules.remove(&id);
    wb.validation.names.retain(|n| n.sheet != Some(id));
    rewrite_refs(wb, name, None);
}

fn rewrite_refs(wb: &mut Workbook, old: &str, new: Option<&str>) {
    for rules in wb.validation.rules.values_mut() {
        *rules = rules.iter().map(|r| r.renamed(old, new)).collect();
    }
    for n in wb.validation.names.iter_mut() {
        n.formula = rewrite_sheet_refs(&format!("={}", n.formula), old, new)[1..].to_string();
    }
}

// ---- Operations ---------------------------------------------------------------

/// The operations that rebuild every sheet's rules and the names (for a snapshot).
pub fn snapshot_ops(wb: &Workbook) -> Vec<Op> {
    let mut ops = Vec::new();
    if !wb.defined_names().is_empty() {
        ops.push(Op::RestoreNames { names: wb.defined_names().to_vec() });
    }
    for s in wb.sheets() {
        let rules = wb.validations(s.id);
        if !rules.is_empty() {
            ops.push(Op::SetValidations { sheet: s.id, rules: rules.to_vec() });
        }
    }
    ops
}

/// Every sheet's rules, before an insert or delete is settled.
pub(crate) fn before_restructure(wb: &Workbook) -> HashMap<u32, Vec<Rule>> {
    wb.validation.rules.clone()
}

/// The rules an insert or delete changed, as operations stating them. Like
/// rewritten formulas, rules at the edge of the lines moved come out
/// differently depending on what lands first, so they're sent explicitly.
pub(crate) fn settle_restructure(before: &HashMap<u32, Vec<Rule>>, wb: &Workbook) -> Vec<Op> {
    let mut ids: Vec<u32> = before.keys().chain(wb.validation.rules.keys()).copied().collect();
    ids.sort_unstable();
    ids.dedup();
    ids.into_iter()
        .filter(|id| before.get(id).map(Vec::as_slice).unwrap_or(&[]) != wb.validations(*id) && wb.sheets().iter().any(|s| s.id == *id))
        .map(|id| Op::SetValidations { sheet: id, rules: wb.validations(id).to_vec() })
        .collect()
}

/// How `SetValidations` and `RestoreNames` move over others' operations (and
/// how others move over them); None leaves it to `Op::transform`.
pub(crate) fn transform(me: &Op, over: &Op, self_first: bool, resolve: &dyn Fn(&str) -> Option<u32>) -> Option<Result<Vec<Op>, String>> {
    if matches!(over, Op::RestoreNames { .. }) {
        return Some(Err("The workbook was replaced; reload it".into()));
    }
    if matches!(me, Op::RestoreNames { .. }) {
        return Some(Ok(vec![me.clone()]));
    }
    let Op::SetValidations { sheet, rules } = me else { return None };
    // An empty list is a real "no rules" (it clears the sheet's), so it's kept.
    let with = |rules: Vec<Rule>| Some(Ok(vec![Op::SetValidations { sheet: *sheet, rules }]));
    match over {
        Op::DeleteSheet { id, .. } if id == sheet => Some(Ok(Vec::new())),
        Op::DeleteSheet { name, .. } => with(rules.iter().map(|r| r.renamed(name, None)).collect()),
        Op::RenameSheet { from, name, .. } => with(rules.iter().map(|r| r.renamed(from, Some(name))).collect()),
        Op::Restructure(e) => with(rules.iter().filter_map(|r| r.moved(*sheet, e, resolve)).collect()),
        // Two people setting one sheet's rules: the later wins.
        Op::SetValidations { sheet: s2, .. } if s2 == sheet && self_first => Some(Ok(Vec::new())),
        _ => None,
    }
}

// ---- JSON ---------------------------------------------------------------------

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

/// A rule as JSON: `{"sqref":"A1:A9","type":"list","operator":"between","formula1":"\"a,b\"",…}`.
pub fn rule_json(r: &Rule) -> String {
    let mut o = String::from("{\"sqref\":");
    push_str(&mut o, &sqref_text(&r.sqref));
    for (k, v) in [("type", &r.kind), ("operator", &r.operator), ("formula1", &r.formula1), ("formula2", &r.formula2), ("errorStyle", &r.error_style)] {
        o.push_str(&format!(",\"{k}\":"));
        push_str(&mut o, v);
    }
    for (k, v) in [("allowBlank", r.allow_blank), ("dropdown", r.dropdown), ("showInputMessage", r.show_input), ("showErrorMessage", r.show_error)] {
        o.push_str(&format!(",\"{k}\":{v}"));
    }
    for (k, v) in [("errorTitle", &r.error_title), ("error", &r.error), ("promptTitle", &r.prompt_title), ("prompt", &r.prompt)] {
        o.push_str(&format!(",\"{k}\":"));
        push_str(&mut o, v);
    }
    if !r.extra.is_empty() {
        o.push_str(",\"extra\":");
        push_str(&mut o, &r.extra);
    }
    if r.ext {
        o.push_str(",\"ext\":true");
    }
    o.push('}');
    o
}

pub fn rules_json(rules: &[Rule]) -> String {
    format!("[{}]", rules.iter().map(rule_json).collect::<Vec<_>>().join(","))
}

/// Read a rule. `sqref` and `type` are required; the rest default as in the file format.
pub fn rule_from_json(j: &Json) -> Result<Rule, String> {
    let Json::Obj(_) = j else { return Err("A validation rule must be an object".into()) };
    let text = |k: &str, default: &str| -> Result<String, String> {
        match j.get(k) {
            None | Some(Json::Null) => Ok(default.to_string()),
            Some(Json::Str(s)) => Ok(s.clone()),
            _ => Err(format!("\"{k}\" must be a string")),
        }
    };
    let flag = |k: &str, default: bool| -> Result<bool, String> {
        match j.get(k) {
            None | Some(Json::Null) => Ok(default),
            Some(Json::Bool(b)) => Ok(*b),
            _ => Err(format!("\"{k}\" must be true or false")),
        }
    };
    let one_of = |k: &str, v: String, list: &[&str]| -> Result<String, String> {
        if list.contains(&v.as_str()) {
            Ok(v)
        } else {
            Err(format!("\"{k}\" must be one of {}", list.join(", ")))
        }
    };
    let sqref = match j.get("sqref") {
        Some(Json::Str(s)) => parse_sqref(s).ok_or_else(|| format!("\"sqref\" isn't a list of cells: {s}"))?,
        _ => return Err("A validation rule needs \"sqref\"".into()),
    };
    let kind = match j.get("type") {
        Some(Json::Str(s)) => one_of("type", s.clone(), &KINDS)?,
        _ => return Err("A validation rule needs \"type\"".into()),
    };
    Ok(Rule {
        sqref,
        kind,
        operator: one_of("operator", text("operator", "between")?, &OPERATORS)?,
        formula1: text("formula1", "")?,
        formula2: text("formula2", "")?,
        allow_blank: flag("allowBlank", false)?,
        dropdown: flag("dropdown", true)?,
        show_input: flag("showInputMessage", false)?,
        show_error: flag("showErrorMessage", false)?,
        error_style: one_of("errorStyle", text("errorStyle", "stop")?, &ERROR_STYLES)?,
        error_title: text("errorTitle", "")?,
        error: text("error", "")?,
        prompt_title: text("promptTitle", "")?,
        prompt: text("prompt", "")?,
        extra: text("extra", "")?,
        ext: flag("ext", false)?,
    })
}

pub fn rules_from_json(j: &Json) -> Result<Vec<Rule>, String> {
    match j {
        Json::Arr(items) => items.iter().map(rule_from_json).collect(),
        _ => Err("\"rules\" must be an array".into()),
    }
}

/// Names as JSON: `[["Fruits",null,"Lists!$A$1:$A$5"],["Local",0,"$B$1"]]`.
pub fn names_json(names: &[Name]) -> String {
    let mut o = String::from("[");
    for (i, n) in names.iter().enumerate() {
        if i > 0 {
            o.push(',');
        }
        o.push('[');
        push_str(&mut o, &n.name);
        match n.sheet {
            Some(s) => o.push_str(&format!(",{s},")),
            None => o.push_str(",null,"),
        }
        push_str(&mut o, &n.formula);
        o.push(']');
    }
    o.push(']');
    o
}

pub fn names_from_json(j: &Json) -> Result<Vec<Name>, String> {
    let Json::Arr(items) = j else { return Err("\"names\" must be an array".into()) };
    items
        .iter()
        .map(|item| match item {
            Json::Arr(a) if a.len() == 3 => {
                let (Json::Str(name), Json::Str(formula)) = (&a[0], &a[2]) else { return Err("A name is [\"name\", sheet or null, \"formula\"]".to_string()) };
                let sheet = match &a[1] {
                    Json::Null => None,
                    Json::Num(n) if n.fract() == 0.0 && *n >= 0.0 && *n <= u32::MAX as f64 => Some(*n as u32),
                    _ => return Err("A name's sheet is a whole number or null".to_string()),
                };
                Ok(Name { name: name.clone(), sheet, formula: formula.clone() })
            }
            _ => Err("A name is [\"name\", sheet or null, \"formula\"]".to_string()),
        })
        .collect()
}

// ---- What the dialog shows and takes ----------------------------------------------

/// The formula to store for what was typed in the dialog's Source, Minimum,
/// Maximum or Value box, as Excel's dialog does: `=…` is a formula; a list's
/// text is its comma-separated items; dates and times are stored as serials.
pub fn formula_from_entry(kind: &str, text: &str) -> Result<String, String> {
    let t = text.trim();
    if let Some(f) = t.strip_prefix('=') {
        return Ok(f.trim().to_string());
    }
    if t.is_empty() {
        return Ok(String::new());
    }
    match kind {
        "list" => Ok(format!("\"{}\"", t.replace('"', "\"\""))),
        "custom" => Ok(t.to_string()),
        "whole" | "decimal" | "textLength" | "date" | "time" => match parse_typed(t) {
            Some((n, _)) => Ok(number_text(n)),
            None => Err(match kind {
                "date" => format!("\"{t}\" isn't a date"),
                "time" => format!("\"{t}\" isn't a time"),
                _ => format!("\"{t}\" isn't a number"),
            }),
        },
        _ => Ok(t.to_string()),
    }
}

fn number_text(n: f64) -> String {
    // Shortest text that reads back to the same number, never an exponent.
    let s = n.to_string();
    s.strip_suffix(".0").map(str::to_string).unwrap_or(s)
}

/// What the dialog shows for a stored formula: the reverse of `formula_from_entry`.
pub fn entry_from_formula(kind: &str, formula: &str) -> String {
    if formula.is_empty() {
        return String::new();
    }
    let number = formula.trim().parse::<f64>().ok().filter(|n| n.is_finite());
    match (kind, number) {
        ("list", _) => match crate::parse::parse_formula(formula) {
            Expr::Text(s) => s,
            _ => format!("={formula}"),
        },
        ("date", Some(n)) => NumFmt::parse(&short_date()).format(&Value::Number(n)).text,
        ("time", Some(n)) => NumFmt::parse("h:mm:ss").format(&Value::Number(n)).text,
        ("whole" | "decimal" | "textLength", Some(_)) => formula.trim().to_string(),
        _ => format!("={formula}"),
    }
}

// ---- Reading the file ---------------------------------------------------------

fn yes(v: &str) -> bool {
    matches!(v, "1" | "true")
}

fn rule_from_tag(e: &BytesStart, ext: bool) -> Rule {
    let mut r = Rule { ext, ..Rule::default() };
    for a in e.attributes().flatten() {
        let key: &str = a.key.as_ref();
        let value = a.normalized_value(quick_xml::XmlVersion::Implicit1_0).map(|v| v.into_owned()).unwrap_or_default();
        match key {
            "type" if KINDS.contains(&value.as_str()) => r.kind = value,
            "operator" if OPERATORS.contains(&value.as_str()) => r.operator = value,
            "errorStyle" if ERROR_STYLES.contains(&value.as_str()) => r.error_style = value,
            "allowBlank" => r.allow_blank = yes(&value),
            // Inverted in the file: 1 hides the arrow.
            "showDropDown" => r.dropdown = !yes(&value),
            "showInputMessage" => r.show_input = yes(&value),
            "showErrorMessage" => r.show_error = yes(&value),
            "errorTitle" => r.error_title = value,
            "error" => r.error = value,
            "promptTitle" => r.prompt_title = value,
            "prompt" => r.prompt = value,
            "sqref" if !ext => r.sqref = parse_sqref(&value).unwrap_or_default(),
            _ => r.extra.push_str(&format!(" {key}=\"{}\"", a.value)),
        }
    }
    r
}

/// One rule as found in a sheet part, with where its XML is.
struct Found {
    rule: Rule,
    start: usize,
    end: usize,
}

/// Where a sheet's validation XML is.
#[derive(Default)]
struct Layout {
    found: Vec<Found>,
    /// `<dataValidations>`: (start, end of its start tag, end), and its element prefix.
    main: Option<(usize, usize, usize)>,
    main_prefix: String,
    /// The `<ext>` holding x14 validations, and its `<x14:dataValidations>` (start, end of its start tag, end).
    ext: Option<(usize, usize)>,
    ext_list: Option<(usize, usize)>,
    /// How many `<ext>` children the `<extLst>` has, and its span.
    ext_children: usize,
    ext_lst: Option<(usize, usize)>,
    x14: String,
    xm: String,
}

fn prefix_of(tag: &[u8]) -> String {
    let name = tag.split(|b| b.is_ascii_whitespace() || *b == b'>' || *b == b'/').next().unwrap_or(b"");
    let name = String::from_utf8_lossy(name);
    name.find(':').map(|i| name[..=i].to_string()).unwrap_or_default()
}

fn layout(xml: &[u8]) -> Result<Layout, String> {
    let mut r = Reader::from_reader(xml);
    let mut out = Layout { x14: "x14:".into(), xm: "xm:".into(), ..Layout::default() };
    let mut cur: Option<Found> = None;
    let mut field: Option<char> = None;
    let mut buf = String::new();
    let mut in_lst = false;
    let mut ext_open: Option<(usize, bool)> = None; // start, holds validations
    let mut list_open: Option<(usize, usize)> = None;
    let mut main_open: Option<(usize, usize)> = None;
    let mut lst_open = 0usize;
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(ev, Event::Empty(_));
                let local = e.local_name();
                match local.as_ref() {
                    // Cells can be most of the file: skip them unparsed.
                    "sheetData" if !empty => {
                        r.read_to_end(e.name()).map_err(|e| e.to_string())?;
                    }
                    "extLst" => {
                        in_lst = !empty;
                        lst_open = before;
                        if empty {
                            out.ext_lst = Some((before, after));
                        }
                    }
                    "ext" if in_lst => {
                        out.ext_children += 1;
                        let ours = attr(e, "uri").as_deref() == Some(EXT_URI);
                        if !empty {
                            ext_open = Some((before, ours));
                        }
                    }
                    "dataValidations" if in_lst => {
                        out.x14 = prefix_of(&xml[before + 1..after]);
                        if empty {
                            out.ext_list = Some((before, after));
                        } else {
                            list_open = Some((before, after));
                        }
                    }
                    "dataValidations" => {
                        out.main_prefix = prefix_of(&xml[before + 1..after]);
                        if empty {
                            out.main = Some((before, after, after));
                        } else {
                            main_open = Some((before, after));
                        }
                    }
                    "dataValidation" => {
                        let rule = rule_from_tag(e, in_lst);
                        let f = Found { rule, start: before, end: after };
                        if empty {
                            if !f.rule.sqref.is_empty() {
                                out.found.push(f);
                            }
                        } else {
                            cur = Some(f);
                        }
                    }
                    "formula1" | "formula2" | "sqref" if cur.is_some() && !empty => {
                        field = local.as_ref().chars().last();
                        if local.as_ref() == "sqref" {
                            out.xm = prefix_of(&xml[before + 1..after]);
                        }
                        buf.clear();
                    }
                    "f" if cur.is_some() => out.xm = prefix_of(&xml[before + 1..after]),
                    _ => {}
                }
            }
            Event::Text(_) | Event::CData(_) | Event::GeneralRef(_) if field.is_some() => push_text(&mut buf, &ev),
            Event::End(e) => match e.local_name().as_ref() {
                "formula1" | "formula2" | "sqref" if field.is_some() => {
                    if let Some(c) = cur.as_mut() {
                        let text = buf.trim().to_string();
                        match field {
                            Some('1') => c.rule.formula1 = text,
                            Some('2') => c.rule.formula2 = text,
                            _ => c.rule.sqref = parse_sqref(&text).unwrap_or_default(),
                        }
                    }
                    field = None;
                }
                "dataValidation" => {
                    if let Some(mut f) = cur.take() {
                        f.end = after;
                        if !f.rule.sqref.is_empty() {
                            out.found.push(f);
                        }
                    }
                }
                "dataValidations" if in_lst => out.ext_list = list_open.take().map(|(s, _)| (s, after)),
                "dataValidations" => out.main = main_open.take().map(|(s, o)| (s, o, after)),
                "ext" if in_lst => {
                    if let Some((s, true)) = ext_open.take() {
                        out.ext = Some((s, after));
                    }
                }
                "extLst" => {
                    in_lst = false;
                    out.ext_lst = Some((lst_open, after));
                }
                _ => {}
            },
            Event::Eof => break,
            _ => {}
        }
    }
    Ok(out)
}

/// A sheet part's rules: `<dataValidations>` first, then the x14 ones.
pub fn read_sheet(xml: &[u8]) -> Result<Vec<Rule>, String> {
    let mut found = layout(xml)?.found;
    found.sort_by_key(|f| f.rule.ext);
    Ok(found.into_iter().map(|f| f.rule).collect())
}

/// workbook.xml's defined names. `local` maps a `localSheetId` (an index into
/// the workbook's sheet list) to a sheet id; names scoped to a sheet xlsx-base
/// doesn't import are skipped, and so are Excel's built-in ones (print
/// areas, filter ranges: `_xlnm.`).
pub fn read_names(xml: &[u8], local: &dyn Fn(usize) -> Option<u32>) -> Result<Vec<Name>, String> {
    let mut r = Reader::from_reader(xml);
    let mut out = Vec::new();
    let mut open: Option<(String, Option<Option<u32>>)> = None;
    let mut buf = String::new();
    loop {
        let ev = r.read_event().map_err(|e| e.to_string())?;
        match &ev {
            Event::Start(e) if e.local_name().as_ref() == "definedName" => {
                let name = attr(e, "name").unwrap_or_default();
                let sheet = match attr(e, "localSheetId").and_then(|v| v.parse::<usize>().ok()) {
                    Some(i) => local(i).map(Some),
                    None => Some(None),
                };
                buf.clear();
                open = Some((name, sheet));
            }
            Event::End(e) if e.local_name().as_ref() == "definedName" => {
                if let Some((name, Some(sheet))) = open.take() {
                    if !name.starts_with("_xlnm.") && !name.is_empty() {
                        out.push(Name { name, sheet, formula: buf.trim().to_string() });
                    }
                }
            }
            ev if open.is_some() => push_text(&mut buf, ev),
            Event::Eof => return Ok(out),
            _ => {}
        }
    }
}

// ---- Writing the file ---------------------------------------------------------

fn esc_text(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;")
}

/// For attribute values: line breaks as character references, or XML would
/// read them back as spaces.
fn esc_attr(s: &str) -> String {
    esc_text(s).replace('"', "&quot;").replace('\n', "&#10;").replace('\r', "&#13;").replace('\t', "&#9;")
}

/// A rule's attributes in the order Excel writes them, defaults left out.
fn rule_attrs(r: &Rule) -> String {
    let mut a = String::new();
    if r.kind != "none" {
        a.push_str(&format!(" type=\"{}\"", r.kind));
    }
    if r.error_style != "stop" {
        a.push_str(&format!(" errorStyle=\"{}\"", r.error_style));
    }
    if r.operator != "between" && !matches!(r.kind.as_str(), "list" | "custom" | "none") {
        a.push_str(&format!(" operator=\"{}\"", r.operator));
    }
    for (k, v) in [("allowBlank", r.allow_blank), ("showDropDown", !r.dropdown), ("showInputMessage", r.show_input), ("showErrorMessage", r.show_error)] {
        if v {
            a.push_str(&format!(" {k}=\"1\""));
        }
    }
    for (k, v) in [("errorTitle", &r.error_title), ("error", &r.error), ("promptTitle", &r.prompt_title), ("prompt", &r.prompt)] {
        if !v.is_empty() {
            a.push_str(&format!(" {k}=\"{}\"", esc_attr(v)));
        }
    }
    a
}

fn main_rule_xml(r: &Rule, p: &str) -> String {
    let mut x = format!("<{p}dataValidation{} sqref=\"{}\"{}", rule_attrs(r), sqref_text(&r.sqref), r.extra);
    if r.formula1.is_empty() && r.formula2.is_empty() {
        x.push_str("/>");
        return x;
    }
    x.push('>');
    for (tag, f) in [("formula1", &r.formula1), ("formula2", &r.formula2)] {
        if !f.is_empty() {
            x.push_str(&format!("<{p}{tag}>{}</{p}{tag}>", esc_text(&add_future_prefixes(f))));
        }
    }
    x.push_str(&format!("</{p}dataValidation>"));
    x
}

fn ext_rule_xml(r: &Rule, x14: &str, xm: &str) -> String {
    let mut x = format!("<{x14}dataValidation{}{}>", rule_attrs(r), r.extra);
    for (tag, f) in [("formula1", &r.formula1), ("formula2", &r.formula2)] {
        if !f.is_empty() {
            x.push_str(&format!("<{x14}{tag}><{xm}f>{}</{xm}f></{x14}{tag}>", esc_text(&add_future_prefixes(f))));
        }
    }
    x.push_str(&format!("<{xm}sqref>{}</{xm}sqref></{x14}dataValidation>", sqref_text(&r.sqref)));
    x
}

fn set_count(tag: &str, n: usize) -> String {
    let needle = " count=\"";
    match tag.find(needle) {
        Some(i) => {
            let v = i + needle.len();
            let close = tag[v..].find('"').map_or(tag.len(), |j| v + j);
            format!("{}{n}{}", &tag[..v], &tag[close..])
        }
        None => {
            let end = tag.trim_end_matches('>').trim_end_matches('/').len();
            format!("{} count=\"{n}\"{}", &tag[..end], &tag[end..])
        }
    }
}

fn splice(s: &str, mut edits: Vec<(usize, usize, String)>) -> String {
    edits.sort_by_key(|e| e.0);
    let mut out = String::with_capacity(s.len());
    let mut last = 0;
    for (a, b, t) in edits {
        out.push_str(&s[last..a]);
        out.push_str(&t);
        last = b;
    }
    out.push_str(&s[last..]);
    out
}

/// Each rule's XML: the file's own where the rule is unchanged, new otherwise.
fn rules_xml(want: &[&Rule], found: &[&Found], xml: &str, new: impl Fn(&Rule) -> String) -> String {
    let mut used = vec![false; found.len()];
    want.iter()
        .map(|r| match found.iter().enumerate().find(|(i, f)| !used[*i] && f.rule == **r) {
            Some((i, f)) => {
                used[i] = true;
                xml[f.start..f.end].to_string()
            }
            None => new(r),
        })
        .collect()
}

/// Bring a sheet part's validation XML in line with the workbook's rules for
/// that sheet. If they already match, the XML is returned as it was;
/// otherwise `<dataValidations>` (and the x14 extension, for rules read from
/// there) is rewritten, keeping each unchanged rule's XML and the container's
/// other attributes, added where the schema puts it, or removed.
pub(crate) fn sync_xml(xml: &str, wb: &Workbook, sheet: u32) -> Result<String, String> {
    let lay = layout(xml.as_bytes())?;
    let mine = wb.validations(sheet);
    let mut file: Vec<&Rule> = lay.found.iter().map(|f| &f.rule).collect();
    file.sort_by_key(|r| r.ext);
    let mut sorted: Vec<&Rule> = mine.iter().collect();
    sorted.sort_by_key(|r| r.ext);
    if file == sorted {
        return Ok(xml.to_string());
    }
    // Rules marked ext go back to the extension only if the file still has it.
    let has_ext = lay.ext.is_some() && lay.ext_list.is_some();
    let main_want: Vec<&Rule> = mine.iter().filter(|r| !r.ext || !has_ext).collect();
    let ext_want: Vec<&Rule> = mine.iter().filter(|r| r.ext && has_ext).collect();
    let main_found: Vec<&Found> = lay.found.iter().filter(|f| !f.rule.ext).collect();
    let ext_found: Vec<&Found> = lay.found.iter().filter(|f| f.rule.ext).collect();

    // The extension first: it comes after everything else, so the main
    // element's edits don't move it, but do both by position in one splice.
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let ext_same = ext_want.len() == ext_found.len() && ext_want.iter().zip(&ext_found).all(|(a, b)| **a == b.rule);
    if has_ext && !ext_same {
        let (ls, le) = lay.ext_list.expect("ext list");
        if ext_want.is_empty() {
            // Nothing left in Excel 2010's entry: it goes, and the list too if it held only that.
            let (es, ee) = lay.ext.expect("ext");
            match lay.ext_lst {
                Some(span) if lay.ext_children == 1 => edits.push((span.0, span.1, String::new())),
                _ => edits.push((es, ee, String::new())),
            }
        } else {
            let open_end = ls + xml[ls..le].find('>').map_or(0, |i| i + 1);
            let open = xml[ls..open_end].trim_end_matches("/>").trim_end_matches('>').to_string() + ">";
            let body = rules_xml(&ext_want, &ext_found, xml, |r| ext_rule_xml(r, &lay.x14, &lay.xm));
            edits.push((ls, le, format!("{}{body}</{}dataValidations>", set_count(&open, ext_want.len()), lay.x14)));
        }
    }
    let main_same = main_want.len() == main_found.len() && main_want.iter().zip(&main_found).all(|(a, b)| **a == b.rule);
    if main_same {
        return Ok(splice(xml, edits));
    }
    let p = if lay.main.is_some() {
        lay.main_prefix.clone()
    } else {
        crate::xlsx_write::tail_elements(xml)?.1
    };
    let element = if main_want.is_empty() {
        String::new()
    } else {
        let open = match lay.main {
            Some((s, o, _)) => xml[s..o].trim_end_matches("/>").trim_end_matches('>').to_string() + ">",
            None => format!("<{p}dataValidations>"),
        };
        let body = rules_xml(&main_want, &main_found, xml, |r| main_rule_xml(r, &p));
        format!("{}{body}</{p}dataValidations>", set_count(&open, main_want.len()))
    };
    match lay.main {
        Some((s, _, e)) => {
            edits.push((s, e, element));
            Ok(splice(xml, edits))
        }
        None => {
            // Placing a new element: apply the extension's edits first (they're later in the file).
            let xml = splice(xml, edits);
            crate::xlsx_write::put_tail_element(&xml, "dataValidations", &element)
        }
    }
}

/// The file's sheets (by id) whose rules differ from the workbook's, among
/// those that wouldn't be rewritten anyway for inserts and deletes in `log`.
pub(crate) fn changed_sheets(
    zip: &crate::zip::Zip,
    paths: &[&str],
    wb: &Workbook,
    log: &[StructEdit],
) -> Result<Vec<u32>, String> {
    let mut out = Vec::new();
    for (i, path) in paths.iter().enumerate() {
        let id = i as u32;
        if !wb.sheets().iter().any(|s| s.id == id) {
            continue;
        }
        // A sheet with its own inserts or deletes is rewritten anyway (and
        // `sync_xml` compares what that leaves); any other keeps its XML as it
        // is, so compare with that, even where another sheet's edits moved
        // what its formulas name.
        if log.iter().any(|e| e.sheet == id) {
            continue;
        }
        let rules = read_sheet(&zip.read(path)?)?;
        let mut a: Vec<&Rule> = rules.iter().collect();
        let mut b: Vec<&Rule> = wb.validations(id).iter().collect();
        a.sort_by_key(|r| r.ext);
        b.sort_by_key(|r| r.ext);
        if a != b {
            out.push(id);
        }
    }
    Ok(out)
}

// ---- WebAssembly ----------------------------------------------------------------

mod wasm {
    //! The grid's calls, beside the rest in `ffi`: JSON in and out.
    use super::*;
    use crate::ffi::{set_out, with_book};

    unsafe fn text<'a>(ptr: *const u8, len: usize) -> std::borrow::Cow<'a, str> {
        String::from_utf8_lossy(std::slice::from_raw_parts(ptr, len))
    }

    fn fail(e: String) -> u32 {
        set_out(e.into_bytes());
        0
    }

    /// A sheet's rules as a JSON array (see `rule_json`).
    #[no_mangle]
    pub extern "C" fn validation_rules(sheet: u32) -> u32 {
        let json = with_book(|b| rules_json(b.validations(sheet)));
        set_out(json.into_bytes())
    }

    /// Replace a sheet's rules (a JSON array), as `Op::SetValidations` does. Returns 1, or 0 with the error.
    ///
    /// # Safety
    /// `ptr` must point to `len` readable bytes.
    #[no_mangle]
    pub unsafe extern "C" fn set_validation_rules(sheet: u32, ptr: *const u8, len: usize) -> u32 {
        let rules = match Json::parse(&text(ptr, len)).and_then(|j| rules_from_json(&j)) {
            Ok(r) => r,
            Err(e) => return fail(e),
        };
        match with_book(|b| b.apply(&Op::SetValidations { sheet, rules })) {
            Ok(_) => {
                set_out(Vec::new());
                1
            }
            Err(e) => fail(e),
        }
    }

    /// What the grid shows for a selected cell: `null`, or
    /// `{"index":i,"prompt":["title","text"]|null,"list":…}` where list is
    /// null (no dropdown), or with `items` nonzero the items shown, else
    /// `true` (so following the selection doesn't build long lists).
    #[no_mangle]
    pub extern "C" fn validation_at(sheet: u32, row: u32, col: u32, items: u32) -> u32 {
        let json = with_book(|b| {
            let Some(i) = b.validations(sheet).iter().position(|r| r.covers(row, col)) else { return "null".to_string() };
            let mut o = format!("{{\"index\":{i},\"prompt\":");
            match b.prompt_at(sheet, row, col) {
                Some((t, x)) => {
                    o.push('[');
                    push_str(&mut o, t);
                    o.push(',');
                    push_str(&mut o, x);
                    o.push(']');
                }
                None => o.push_str("null"),
            }
            o.push_str(",\"list\":");
            let shows = b.validation_at(sheet, row, col).is_some_and(|r| r.kind == "list" && r.dropdown);
            match b.dropdown_at(sheet, row, col).filter(|_| items != 0) {
                None if shows && items == 0 => o.push_str("true"),
                Some(items) => {
                    o.push('[');
                    for (i, it) in items.iter().enumerate() {
                        if i > 0 {
                            o.push(',');
                        }
                        push_str(&mut o, it);
                    }
                    o.push(']');
                }
                None => o.push_str("null"),
            }
            o.push('}');
            o
        });
        set_out(json.into_bytes())
    }

    /// Check what's about to be typed into a cell: output `null` if it's
    /// accepted, else `{"style":"stop","title":"…","message":"…"}`.
    ///
    /// # Safety
    /// `ptr` must point to `len` readable bytes.
    #[no_mangle]
    pub unsafe extern "C" fn validation_check(sheet: u32, row: u32, col: u32, ptr: *const u8, len: usize) -> u32 {
        let input = text(ptr, len);
        let json = with_book(|b| match b.check_entry(sheet, row, col, &input) {
            None => "null".to_string(),
            Some(a) => {
                let mut o = String::from("{\"style\":");
                push_str(&mut o, &a.style);
                o.push_str(",\"title\":");
                push_str(&mut o, &a.title);
                o.push_str(",\"message\":");
                push_str(&mut o, &a.message);
                o.push('}');
                o
            }
        });
        set_out(json.into_bytes())
    }

    /// Cells in an area holding what their rule rejects: `[[row,col],…]`.
    #[no_mangle]
    pub extern "C" fn validation_invalid(sheet: u32, r0: u32, c0: u32, r1: u32, c1: u32) -> u32 {
        let cells = with_book(|b| b.invalid_cells(sheet, (r0, c0, r1, c1)));
        let items: Vec<String> = cells.iter().map(|(r, c)| format!("[{r},{c}]")).collect();
        set_out(format!("[{}]", items.join(",")).into_bytes())
    }

    /// Every sheet's rules and the defined names, to save with the sheets:
    /// `{"rules":[[sheet,[…]],…],"names":[…]}`.
    #[no_mangle]
    pub extern "C" fn validation_state() -> u32 {
        let json = with_book(|b| {
            let rules: Vec<String> = b.sheets_with_validations().into_iter().map(|id| format!("[{id},{}]", rules_json(b.validations(id)))).collect();
            format!("{{\"rules\":[{}],\"names\":{}}}", rules.join(","), names_json(b.defined_names()))
        });
        set_out(json.into_bytes())
    }

    /// Restore what `validation_state` gave. Returns 1, or 0 with the error.
    ///
    /// # Safety
    /// `ptr` must point to `len` readable bytes.
    #[no_mangle]
    pub unsafe extern "C" fn restore_validation_state(ptr: *const u8, len: usize) -> u32 {
        let parsed = Json::parse(&text(ptr, len)).and_then(|j| {
            let names = match j.get("names") {
                Some(n) => names_from_json(n)?,
                None => Vec::new(),
            };
            let mut sheets = Vec::new();
            if let Some(Json::Arr(items)) = j.get("rules") {
                for item in items {
                    match item {
                        Json::Arr(a) if a.len() == 2 => match &a[0] {
                            Json::Num(n) if n.fract() == 0.0 && *n >= 0.0 => sheets.push((*n as u32, rules_from_json(&a[1])?)),
                            _ => return Err("A sheet id must be a whole number".to_string()),
                        },
                        _ => return Err("Rules are saved as [sheet, [rules]]".to_string()),
                    }
                }
            }
            Ok((names, sheets))
        });
        match parsed {
            Ok((names, sheets)) => {
                with_book(|b| {
                    let _ = b.set_defined_names(names);
                    for (id, rules) in sheets {
                        b.set_validations(id, rules);
                    }
                });
                set_out(Vec::new());
                1
            }
            Err(e) => fail(e),
        }
    }

    /// For the dialog. Input `type\ntext`: the formula to store (see
    /// `formula_from_entry`). Returns 1, or 0 with why the text won't do.
    ///
    /// # Safety
    /// `ptr` must point to `len` readable bytes.
    #[no_mangle]
    pub unsafe extern "C" fn validation_formula(ptr: *const u8, len: usize) -> u32 {
        let t = text(ptr, len);
        let (kind, entry) = t.split_once('\n').unwrap_or((&t, ""));
        match formula_from_entry(kind, entry) {
            Ok(f) => {
                set_out(f.into_bytes());
                1
            }
            Err(e) => fail(e),
        }
    }

    /// For the dialog. Input `type\nformula`: the text to show for it.
    ///
    /// # Safety
    /// `ptr` must point to `len` readable bytes.
    #[no_mangle]
    pub unsafe extern "C" fn validation_entry(ptr: *const u8, len: usize) -> u32 {
        let t = text(ptr, len);
        let (kind, formula) = t.split_once('\n').unwrap_or((&t, ""));
        set_out(entry_from_formula(kind, formula).into_bytes())
    }
}
