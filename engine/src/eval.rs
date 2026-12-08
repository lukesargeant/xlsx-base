//! Evaluating expressions: operators and built-in functions, with Excel's coercion rules.

use std::cmp::Ordering;

use crate::numfmt::{date_serial, days_in_month, serial_date, NumFmt};
use crate::parse::{BinOp, CellRef, Expr, MAX_COLS, MAX_ROWS};
use crate::value::{compare, parse_number, ErrorKind, Value};

/// Read access to computed cell values, by sheet id.
pub trait Sheet {
    fn value(&self, sheet: u32, row: u32, col: u32) -> Value;
    /// The value without copying it; `None` for an empty cell.
    fn value_ref(&self, sheet: u32, row: u32, col: u32) -> Option<&Value>;
    /// The date and time now, as a serial (TODAY, NOW). The engine has no
    /// clock of its own; the grid sets it.
    fn now(&self) -> f64 {
        0.0
    }
    /// The cell whose formula is being evaluated (ROW(), INDIRECT("A1")).
    fn current(&self) -> Option<(u32, u32, u32)> {
        None
    }
    /// A sheet's id by name, for INDIRECT.
    fn sheet_named(&self, _name: &str) -> Option<u32> {
        None
    }
    /// Whether a row is hidden by hand, and whether a filter hides it (SUBTOTAL).
    fn row_hidden(&self, _sheet: u32, _row: u32) -> (bool, bool) {
        (false, false)
    }
    /// How many rows and columns, counted from A1, may hold values on any
    /// sheet. Whole columns and rows (`A:A`, `1:1`) are read only that far:
    /// everything past it is empty. The same for every sheet, so two whole
    /// columns always pair up element by element.
    fn extent(&self) -> (u32, u32) {
        (MAX_ROWS, MAX_COLS)
    }
    /// Whether a cell's formula is a SUBTOTAL, which SUBTOTAL leaves out.
    fn is_subtotal(&self, _sheet: u32, _row: u32, _col: u32) -> bool {
        false
    }
}

/// The cells an expression refers to, if it is a reference: a cell, a range,
/// or OFFSET or INDIRECT (references worked out while calculating).
pub(crate) fn reference(e: &Expr, s: &dyn Sheet) -> Option<Result<(CellRef, CellRef), ErrorKind>> {
    match e {
        Expr::Range(a, b) => Some(Ok((*a, clip(*a, *b, s)))),
        Expr::Ref(a) => Some(Ok((*a, *a))),
        Expr::Call(name, args) if name == "OFFSET" || name == "INDIRECT" => Some(more::reference_call(name, args, s)),
        _ => None,
    }
}

/// A whole column or row cut short where the workbook's cells end; any other
/// range unchanged. Returns the new bottom-right corner.
fn clip(a: CellRef, b: CellRef, s: &dyn Sheet) -> CellRef {
    let (rows, cols) = s.extent();
    let mut b = b;
    if a.row == 0 && b.row == MAX_ROWS - 1 {
        b.row = rows.clamp(1, MAX_ROWS) - 1;
    }
    if a.col == 0 && b.col == MAX_COLS - 1 {
        b.col = cols.clamp(1, MAX_COLS) - 1;
    }
    b
}

/// Whether an expression could produce several values (it holds a range), so
/// it's worth evaluating as an array inside an aggregate: `SUM(A1:A3*B1:B3)`.
fn holds_range(e: &Expr) -> bool {
    match e {
        Expr::Range(..) | Expr::Array(..) => true,
        Expr::Call(name, _) if name == "OFFSET" || name == "INDIRECT" => true,
        Expr::Neg(x) | Expr::Percent(x) => holds_range(x),
        Expr::Bin(_, a, b) => holds_range(a) || holds_range(b),
        Expr::Call(name, args) if name == "IF" || name.starts_with("IS") || name == "NOT" || name == "ABS" || name == "LEN" => args.iter().any(holds_range),
        Expr::Call(name, args) => array_criteria(name, args).is_some(),
        _ => false,
    }
}

/// For COUNTIF and its kin given an array constant as a condition
/// (`COUNTIFS(A:A, {"red","blue"})`), that argument's position: Excel counts
/// once per element and the result is an array, which SUM then adds up.
fn array_criteria(name: &str, args: &[Expr]) -> Option<usize> {
    let is_criterion = |i: usize| match name {
        "COUNTIF" | "SUMIF" | "AVERAGEIF" => i == 1,
        "COUNTIFS" => i % 2 == 1,
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => i >= 2 && i.is_multiple_of(2),
        _ => false,
    };
    let mut found = (0..args.len()).filter(|&i| is_criterion(i) && matches!(args[i], Expr::Array(..)));
    let first = found.next()?;
    // With two arrays Excel pairs them up element by element; not handled.
    found.next().is_none().then_some(first)
}

/// Evaluate an expression element by element (Excel's array evaluation):
/// ranges give their cells, operators apply pairwise (a single value pairs
/// with every element), and IF and simple one-argument functions apply per
/// element. Returns the values with their shape.
pub(crate) fn eval_array(e: &Expr, s: &dyn Sheet) -> Result<(Vec<Value>, usize, usize), ErrorKind> {
    if let Some(r) = reference(e, s) {
        let (a, b) = r?;
        return match cells(a, b, s) {
            Arg::Cells { vals, rows, cols } => Ok((vals, rows, cols)),
            Arg::Scalar(v) => Ok((vec![v], 1, 1)),
        };
    }
    let pair = |x: (Vec<Value>, usize, usize), y: (Vec<Value>, usize, usize), f: &dyn Fn(Value, Value) -> Value| -> Result<(Vec<Value>, usize, usize), ErrorKind> {
        let (rows, cols) = match ((x.1, x.2), (y.1, y.2)) {
            (a, b) if a == b => a,
            ((1, 1), b) => b,
            (a, (1, 1)) => a,
            // Excel pads mismatched arrays with #N/A; summing them then fails anyway.
            _ => return Err(ErrorKind::NA),
        };
        let at = |v: &(Vec<Value>, usize, usize), i: usize| if v.0.len() == 1 { v.0[0].clone() } else { v.0[i].clone() };
        Ok(((0..rows * cols).map(|i| f(at(&x, i), at(&y, i))).collect(), rows, cols))
    };
    // A blank cell in arithmetic is 0, as in a formula.
    let num_or_zero = |v: Value| if matches!(v, Value::Empty) { Value::Number(0.0) } else { v };
    match e {
        Expr::Array(vals, cols) => Ok((vals.clone(), vals.len() / cols, *cols)),
        Expr::Bin(op, a, b) => pair(eval_array(a, s)?, eval_array(b, s)?, &|x, y| binary(*op, num_or_zero(x), num_or_zero(y))),
        Expr::Neg(x) => {
            let (v, r, c) = eval_array(x, s)?;
            Ok((v.into_iter().map(|v| match num_or_zero(v).to_number() { Ok(n) => Value::Number(-n), Err(e) => Value::Error(e) }).collect(), r, c))
        }
        Expr::Percent(x) => {
            let (v, r, c) = eval_array(x, s)?;
            Ok((v.into_iter().map(|v| match num_or_zero(v).to_number() { Ok(n) => Value::Number(n / 100.0), Err(e) => Value::Error(e) }).collect(), r, c))
        }
        Expr::Call(name, args) if name == "IF" && (2..=3).contains(&args.len()) && holds_range(&args[0]) => {
            let cond = eval_array(&args[0], s)?;
            let yes = eval_array(&args[1], s)?;
            let no = match args.get(2) {
                Some(x) => eval_array(x, s)?,
                None => (vec![Value::Bool(false)], 1, 1),
            };
            let picked = pair(cond, yes, &|c, y| match c.to_bool() {
                Ok(true) => y,
                Ok(false) => Value::Empty, // marked; filled from `no` below
                Err(e) => Value::Error(e),
            })?;
            let (cond, ..) = eval_array(&args[0], s)?;
            let cond_at = |i: usize| if cond.len() == 1 { cond[0].clone() } else { cond[i].clone() };
            let (vals, r, c) = picked;
            let no_at = |i: usize| if no.0.len() == 1 { no.0[0].clone() } else { no.0.get(i).cloned().unwrap_or(Value::Error(ErrorKind::NA)) };
            let vals = vals.into_iter().enumerate().map(|(i, v)| if matches!(cond_at(i).to_bool(), Ok(false)) { no_at(i) } else { v }).collect();
            Ok((vals, r, c))
        }
        Expr::Call(name, args) if array_criteria(name, args).is_some() => {
            let at = array_criteria(name, args).unwrap_or_default();
            let Expr::Array(vals, cols) = &args[at] else { return Ok((vec![eval(e, s)], 1, 1)) };
            let mut each = args.clone();
            let out = vals
                .iter()
                .map(|v| {
                    each[at] = value_expr(v.clone());
                    call(name, &each, s)
                })
                .collect();
            Ok((out, vals.len() / cols, *cols))
        }
        Expr::Call(name, args) if args.len() == 1 && holds_range(&args[0]) && (name.starts_with("IS") || name == "NOT" || name == "ABS" || name == "LEN") => {
            let (v, r, c) = eval_array(&args[0], s)?;
            let one = |v: Value| call(name, &[value_expr(v)], s);
            Ok((v.into_iter().map(one).collect(), r, c))
        }
        _ => Ok((vec![eval(e, s)], 1, 1)),
    }
}

/// A value as an expression, to call a function on one element of an array.
fn value_expr(v: Value) -> Expr {
    match v {
        Value::Number(n) => Expr::Number(n),
        Value::Text(t) => Expr::Text(t),
        Value::Bool(b) => Expr::Bool(b),
        Value::Error(e) => Expr::Error(e),
        Value::Empty => Expr::Missing,
    }
}

pub fn eval(e: &Expr, s: &dyn Sheet) -> Value {
    match eval_inner(e, s) {
        Value::Number(n) if !n.is_finite() => Value::Error(ErrorKind::Num),
        v => v,
    }
}

macro_rules! num {
    ($v:expr) => {
        match $v.to_number() {
            Ok(n) => n,
            Err(e) => return Value::Error(e),
        }
    };
}

macro_rules! text {
    ($v:expr) => {
        match $v.to_text() {
            Ok(t) => t,
            Err(e) => return Value::Error(e),
        }
    };
}

fn eval_inner(e: &Expr, s: &dyn Sheet) -> Value {
    match e {
        Expr::Number(n) => Value::Number(*n),
        Expr::Text(t) => Value::Text(t.clone()),
        Expr::Bool(b) => Value::Bool(*b),
        Expr::Error(k) => Value::Error(*k),
        Expr::Missing => Value::Empty,
        Expr::Ref(r) => s.value(r.sheet, r.row, r.col),
        Expr::Range(a, b) => intersect(*a, *b, s),
        Expr::Name(_) => Value::Error(ErrorKind::Name),
        // In one cell an array constant shows its first value, as in Excel.
        Expr::Array(vals, _) => vals.first().cloned().unwrap_or(Value::Error(ErrorKind::Value)),
        Expr::Neg(x) => Value::Number(-num!(eval(x, s))),
        Expr::Percent(x) => Value::Number(num!(eval(x, s)) / 100.0),
        Expr::Bin(op, a, b) => binary(*op, eval(a, s), eval(b, s)),
        Expr::Call(name, args) => call(name, args, s),
    }
}

/// A range where one value is wanted (`=A1:A9*2`, `=B:B&"x"`): the cell in
/// the formula's own row (of a column) or column (of a row), else #VALUE!.
/// This is Excel's implicit intersection, which is what every formula saved
/// before dynamic arrays means; Excel 365 shows such formulas as `=@A1:A9*2`.
/// A formula typed here gets the same, where Excel 365 would spill.
fn intersect(a: CellRef, b: CellRef, s: &dyn Sheet) -> Value {
    let Some((_, row, col)) = s.current() else { return Value::Error(ErrorKind::Value) };
    let r = if a.row == b.row { Some(a.row) } else { (a.row..=b.row).contains(&row).then_some(row) };
    let c = if a.col == b.col { Some(a.col) } else { (a.col..=b.col).contains(&col).then_some(col) };
    match (r, c) {
        (Some(r), Some(c)) => s.value(a.sheet, r, c),
        _ => Value::Error(ErrorKind::Value),
    }
}

fn binary(op: BinOp, a: Value, b: Value) -> Value {
    if let Value::Error(e) = a {
        return Value::Error(e);
    }
    if let Value::Error(e) = b {
        return Value::Error(e);
    }
    match op {
        BinOp::Add | BinOp::Sub | BinOp::Mul | BinOp::Div | BinOp::Pow => {
            let x = num!(a);
            let y = num!(b);
            Value::Number(match op {
                BinOp::Add => x + y,
                BinOp::Sub => x - y,
                BinOp::Mul => x * y,
                BinOp::Div => {
                    if y == 0.0 {
                        return Value::Error(ErrorKind::Div0);
                    }
                    x / y
                }
                _ => {
                    if x == 0.0 && y == 0.0 {
                        return Value::Error(ErrorKind::Num);
                    }
                    x.powf(y)
                }
            })
        }
        BinOp::Concat => Value::Text(text!(a) + &text!(b)),
        _ => {
            let o = compare(&a, &b);
            Value::Bool(match op {
                BinOp::Eq => o == Ordering::Equal,
                BinOp::Ne => o != Ordering::Equal,
                BinOp::Lt => o == Ordering::Less,
                BinOp::Le => o != Ordering::Greater,
                BinOp::Gt => o == Ordering::Greater,
                _ => o != Ordering::Less,
            })
        }
    }
}

/// A function argument: a direct value, or cells read from a reference or range.
enum Arg {
    Scalar(Value),
    Cells { vals: Vec<Value>, rows: usize, cols: usize },
}

fn cells(a: CellRef, b: CellRef, s: &dyn Sheet) -> Arg {
    let rows = (b.row - a.row + 1) as usize;
    let cols = (b.col - a.col + 1) as usize;
    let mut vals = Vec::with_capacity(rows * cols);
    for r in a.row..=b.row {
        for c in a.col..=b.col {
            vals.push(s.value(a.sheet, r, c));
        }
    }
    Arg::Cells { vals, rows, cols }
}

fn arg(e: &Expr, s: &dyn Sheet) -> Arg {
    match reference(e, s) {
        // A single reference behaves like a one-cell range: SUM(A1) ignores text in A1.
        Some(Ok((a, b))) => cells(a, b, s),
        Some(Err(k)) => Arg::Scalar(Value::Error(k)),
        // An expression over ranges is an array: SUM(A1:A3*B1:B3).
        None if holds_range(e) => match eval_array(e, s) {
            Ok((vals, rows, cols)) => Arg::Cells { vals, rows, cols },
            Err(k) => Arg::Scalar(Value::Error(k)),
        },
        None => Arg::Scalar(eval(e, s)),
    }
}

/// Numbers for SUM-style functions. Cells: only numbers count, errors propagate.
/// Direct values are coerced, so SUM("3", TRUE) is 4.
fn numbers(args: &[Expr], s: &dyn Sheet) -> Result<Vec<f64>, ErrorKind> {
    let mut out = Vec::new();
    for a in args {
        // Read ranges in place rather than copying every cell.
        let span = match a {
            Expr::Range(x, y) => Some((*x, clip(*x, *y, s))),
            Expr::Ref(x) => Some((*x, *x)),
            _ => match reference(a, s) {
                Some(r) => Some(r?),
                None => None,
            },
        };
        if let Some((x, y)) = span {
            for r in x.row..=y.row {
                for c in x.col..=y.col {
                    match s.value_ref(x.sheet, r, c) {
                        Some(Value::Number(n)) => out.push(*n),
                        Some(Value::Error(e)) => return Err(*e),
                        _ => {}
                    }
                }
            }
            continue;
        }
        match arg(a, s) {
            Arg::Cells { vals, .. } => {
                for v in vals {
                    match v {
                        Value::Number(n) => out.push(n),
                        Value::Error(e) => return Err(e),
                        _ => {}
                    }
                }
            }
            Arg::Scalar(Value::Empty) => {}
            Arg::Scalar(v) => out.push(v.to_number()?),
        }
    }
    Ok(out)
}

fn want(args: &[Expr], min: usize, max: usize) -> Result<(), ErrorKind> {
    if args.len() < min || args.len() > max {
        Err(ErrorKind::Value)
    } else {
        Ok(())
    }
}

/// Round at 15 significant digits first, as Excel does, so ROUND(2.675, 2) is 2.68.
fn excel_digits(x: f64) -> f64 {
    format!("{:.14e}", x).parse().unwrap_or(x)
}

fn round_with(x: f64, digits: f64, f: fn(f64) -> f64) -> f64 {
    let p = 10f64.powi(digits.trunc() as i32);
    f(excel_digits(x * p)) / p
}

/// Whether xlsx-base has a function by this (upper-case) name. A function xlsx-base
/// lacks evaluates to #NAME?, as an unknown one does in Excel.
///
/// Found by calling it rather than from a list, so a function added to
/// `call_inner` counts at once: with blank arguments a known function returns
/// a value or some other error, and only the fallback arm gives #NAME?.
pub fn is_function(name: &str) -> bool {
    struct Blank;
    impl Sheet for Blank {
        fn value(&self, _: u32, _: u32, _: u32) -> Value {
            Value::Empty
        }
        fn value_ref(&self, _: u32, _: u32, _: u32) -> Option<&Value> {
            None
        }
    }
    // Enough arguments for any function that indexes them directly.
    const ARGS: [Expr; 4] = [Expr::Missing, Expr::Missing, Expr::Missing, Expr::Missing];
    !matches!(call_inner(name, &ARGS, &Blank), Err(ErrorKind::Name))
}

fn call(name: &str, args: &[Expr], s: &dyn Sheet) -> Value {
    match call_inner(name, args, s) {
        Ok(v) => v,
        Err(e) => Value::Error(e),
    }
}

fn call_inner(name: &str, args: &[Expr], s: &dyn Sheet) -> Result<Value, ErrorKind> {
    let ev = |i: usize| -> Value { args.get(i).map(|e| eval(e, s)).unwrap_or(Value::Empty) };
    let n_at = |i: usize| -> Result<f64, ErrorKind> { ev(i).to_number() };
    let t_at = |i: usize| -> Result<String, ErrorKind> { ev(i).to_text() };
    let num = |n: f64| -> Result<Value, ErrorKind> { Ok(Value::Number(n)) };

    match name {
        "SUM" => num(numbers(args, s)?.iter().sum()),
        // With no numbers at all, 0 (not the empty product, 1), as in Excel.
        "PRODUCT" => {
            let v = numbers(args, s)?;
            num(if v.is_empty() { 0.0 } else { v.iter().product() })
        }
        "AVERAGE" => {
            let v = numbers(args, s)?;
            if v.is_empty() {
                return Err(ErrorKind::Div0);
            }
            num(v.iter().sum::<f64>() / v.len() as f64)
        }
        "MIN" => num(numbers(args, s)?.into_iter().reduce(f64::min).unwrap_or(0.0)),
        "MAX" => num(numbers(args, s)?.into_iter().reduce(f64::max).unwrap_or(0.0)),
        "COUNT" => {
            let mut n = 0;
            for a in args {
                match arg(a, s) {
                    Arg::Cells { vals, .. } => n += vals.iter().filter(|v| matches!(v, Value::Number(_))).count(),
                    Arg::Scalar(v) => {
                        if v.to_number().is_ok() && !matches!(v, Value::Empty) {
                            n += 1
                        }
                    }
                }
            }
            num(n as f64)
        }
        "COUNTA" => {
            let mut n = 0;
            for a in args {
                match (a, arg(a, s)) {
                    (_, Arg::Cells { vals, .. }) => n += vals.iter().filter(|v| !matches!(v, Value::Empty)).count(),
                    (Expr::Missing, _) => {}
                    _ => n += 1,
                }
            }
            num(n as f64)
        }
        "COUNTBLANK" => {
            want(args, 1, 1)?;
            match arg(&args[0], s) {
                Arg::Cells { vals, .. } => num(vals
                    .iter()
                    .filter(|v| match v {
                        Value::Empty => true,
                        Value::Text(t) => t.is_empty(),
                        _ => false,
                    })
                    .count() as f64),
                Arg::Scalar(_) => Err(ErrorKind::Value),
            }
        }
        "IF" => {
            want(args, 2, 3)?;
            if ev(0).to_bool()? {
                Ok(ev(1))
            } else if args.len() == 3 {
                Ok(ev(2))
            } else {
                Ok(Value::Bool(false))
            }
        }
        "IFERROR" => {
            want(args, 2, 2)?;
            match ev(0) {
                Value::Error(_) => Ok(ev(1)),
                v => Ok(v),
            }
        }
        "AND" | "OR" => {
            let mut seen = false;
            let mut acc = name == "AND";
            for a in args {
                let vals = match arg(a, s) {
                    // In cells, text and blanks are skipped.
                    Arg::Cells { vals, .. } => vals
                        .into_iter()
                        .filter(|v| matches!(v, Value::Number(_) | Value::Bool(_) | Value::Error(_)))
                        .collect(),
                    Arg::Scalar(v) => vec![v],
                };
                for v in vals {
                    let b = v.to_bool()?;
                    seen = true;
                    acc = if name == "AND" { acc && b } else { acc || b };
                }
            }
            if !seen {
                return Err(ErrorKind::Value);
            }
            Ok(Value::Bool(acc))
        }
        "NOT" => {
            want(args, 1, 1)?;
            Ok(Value::Bool(!ev(0).to_bool()?))
        }
        "TRUE" => Ok(Value::Bool(true)),
        "FALSE" => Ok(Value::Bool(false)),
        "PI" => num(std::f64::consts::PI),
        "NA" => Err(ErrorKind::NA),
        "ABS" => {
            want(args, 1, 1)?;
            num(n_at(0)?.abs())
        }
        "SQRT" => {
            want(args, 1, 1)?;
            let x = n_at(0)?;
            if x < 0.0 {
                return Err(ErrorKind::Num);
            }
            num(x.sqrt())
        }
        "INT" => {
            want(args, 1, 1)?;
            num(n_at(0)?.floor())
        }
        "MOD" => {
            want(args, 2, 2)?;
            let (x, y) = (n_at(0)?, n_at(1)?);
            if y == 0.0 {
                return Err(ErrorKind::Div0);
            }
            // Excel's MOD takes the sign of the divisor.
            num(x - y * (x / y).floor())
        }
        "POWER" => {
            want(args, 2, 2)?;
            let (x, y) = (n_at(0)?, n_at(1)?);
            if x == 0.0 && y == 0.0 {
                return Err(ErrorKind::Num);
            }
            num(x.powf(y))
        }
        "ROUND" | "ROUNDUP" | "ROUNDDOWN" => {
            want(args, 1, 2)?;
            let x = n_at(0)?;
            let d = if args.len() > 1 { n_at(1)? } else { 0.0 };
            let f: fn(f64) -> f64 = match name {
                // f64::round rounds halves away from zero, like Excel.
                "ROUND" => f64::round,
                "ROUNDUP" => |v: f64| v.signum() * v.abs().ceil(),
                _ => f64::trunc,
            };
            num(round_with(x, d, f))
        }
        "LEN" => {
            want(args, 1, 1)?;
            num(t_at(0)?.chars().count() as f64)
        }
        "UPPER" => {
            want(args, 1, 1)?;
            Ok(Value::Text(t_at(0)?.to_uppercase()))
        }
        "LOWER" => {
            want(args, 1, 1)?;
            Ok(Value::Text(t_at(0)?.to_lowercase()))
        }
        "TRIM" => {
            want(args, 1, 1)?;
            Ok(Value::Text(t_at(0)?.split(' ').filter(|w| !w.is_empty()).collect::<Vec<_>>().join(" ")))
        }
        "LEFT" | "RIGHT" => {
            want(args, 1, 2)?;
            let t = t_at(0)?;
            let n = if args.len() > 1 { n_at(1)? } else { 1.0 };
            if n < 0.0 {
                return Err(ErrorKind::Value);
            }
            let chars: Vec<char> = t.chars().collect();
            let n = (n as usize).min(chars.len());
            let slice = if name == "LEFT" { &chars[..n] } else { &chars[chars.len() - n..] };
            Ok(Value::Text(slice.iter().collect()))
        }
        "MID" => {
            want(args, 3, 3)?;
            let t: Vec<char> = t_at(0)?.chars().collect();
            let (start, n) = (n_at(1)?, n_at(2)?);
            if start < 1.0 || n < 0.0 {
                return Err(ErrorKind::Value);
            }
            let from = (start as usize - 1).min(t.len());
            let to = (from + n as usize).min(t.len());
            Ok(Value::Text(t[from..to].iter().collect()))
        }
        "CONCATENATE" => {
            let mut out = String::new();
            for i in 0..args.len() {
                out += &t_at(i)?;
            }
            Ok(Value::Text(out))
        }
        "CONCAT" => {
            let mut out = String::new();
            for a in args {
                match arg(a, s) {
                    Arg::Cells { vals, .. } => {
                        for v in vals {
                            out += &v.to_text()?;
                        }
                    }
                    Arg::Scalar(v) => out += &v.to_text()?,
                }
            }
            Ok(Value::Text(out))
        }
        "ISBLANK" => {
            want(args, 1, 1)?;
            Ok(Value::Bool(matches!(ev(0), Value::Empty)))
        }
        "ISNUMBER" => {
            want(args, 1, 1)?;
            Ok(Value::Bool(matches!(ev(0), Value::Number(_))))
        }
        "ISTEXT" => {
            want(args, 1, 1)?;
            Ok(Value::Bool(matches!(ev(0), Value::Text(_))))
        }
        "ISERROR" => {
            want(args, 1, 1)?;
            Ok(Value::Bool(matches!(ev(0), Value::Error(_))))
        }
        "COUNTIF" | "SUMIF" | "AVERAGEIF" => {
            let max = if name == "COUNTIF" { 2 } else { 3 };
            want(args, 2, max)?;
            let Arg::Cells { vals: test, rows, cols } = arg(&args[0], s) else {
                return Err(ErrorKind::Value);
            };
            let crit = Criteria::new(&ev(1));
            // SUMIF's sum range starts at its own top-left and takes the test range's shape.
            let sums: Vec<Value> = match args.get(2).map(|e| reference(e, s)) {
                Some(Some(r)) => {
                    let (a, _) = r?;
                    let b = CellRef { sheet: a.sheet, row: a.row + rows as u32 - 1, col: a.col + cols as u32 - 1 };
                    match cells(a, b, s) {
                        Arg::Cells { vals, .. } => vals,
                        Arg::Scalar(_) => unreachable!(),
                    }
                }
                Some(None) => return Err(ErrorKind::Value),
                None => test.clone(),
            };
            let mut count = 0usize;
            let mut total = 0.0;
            for (i, v) in test.iter().enumerate() {
                if crit.matches(v) {
                    count += 1;
                    match &sums[i] {
                        Value::Number(n) => total += n,
                        Value::Error(e) if name != "COUNTIF" => return Err(*e),
                        _ => {}
                    }
                }
            }
            match name {
                "COUNTIF" => num(count as f64),
                "SUMIF" => num(total),
                _ => {
                    let n = test
                        .iter()
                        .zip(&sums)
                        .filter(|(t, v)| crit.matches(t) && matches!(v, Value::Number(_)))
                        .count();
                    if n == 0 {
                        return Err(ErrorKind::Div0);
                    }
                    num(total / n as f64)
                }
            }
        }
        "VLOOKUP" => {
            want(args, 3, 4)?;
            let needle = ev(0);
            if let Value::Error(e) = needle {
                return Err(e);
            }
            let Arg::Cells { vals, rows, cols } = arg(&args[1], s) else {
                return Err(ErrorKind::Value);
            };
            let idx = n_at(2)?.trunc();
            if idx < 1.0 {
                return Err(ErrorKind::Value);
            }
            if idx as usize > cols {
                return Err(ErrorKind::Ref);
            }
            let approx = if args.len() == 4 { ev(3).to_bool()? } else { true };
            let same_type = |v: &Value| std::mem::discriminant(v) == std::mem::discriminant(&needle);
            let mut hit = None;
            for r in 0..rows {
                let key = &vals[r * cols];
                if matches!(key, Value::Empty) || !same_type(key) {
                    continue;
                }
                let o = compare(key, &needle);
                if approx {
                    // Assumes the first column is sorted ascending, as Excel does.
                    if o == Ordering::Greater {
                        break;
                    }
                    hit = Some(r);
                } else if o == Ordering::Equal {
                    hit = Some(r);
                    break;
                }
            }
            match hit {
                Some(r) => Ok(match &vals[r * cols + idx as usize - 1] {
                    Value::Empty => Value::Number(0.0),
                    v => v.clone(),
                }),
                None => Err(ErrorKind::NA),
            }
        }
        "IFNA" => {
            want(args, 2, 2)?;
            match ev(0) {
                Value::Error(ErrorKind::NA) => Ok(ev(1)),
                v => Ok(v),
            }
        }
        // Dates are serial days in the 1900 system (see numfmt.rs).
        "DATE" => {
            want(args, 3, 3)?;
            let (y, m, d) = (n_at(0)?.trunc(), n_at(1)?.trunc(), n_at(2)?.trunc());
            if !(0.0..10_000.0).contains(&y) {
                return Err(ErrorKind::Num);
            }
            // Years 0–1899 are offsets from 1900: DATE(26,1,1) is 1926-01-01.
            let y = if y < 1900.0 { y + 1900.0 } else { y };
            num(checked_day(make_date(y as i64, m as i64, d as i64))?)
        }
        "YEAR" | "MONTH" | "DAY" => {
            want(args, 1, 1)?;
            let (y, m, d) = serial_date(day_of(ev(0))?);
            num(match name {
                "YEAR" => y as f64,
                "MONTH" => m as f64,
                _ => d as f64,
            })
        }
        "EDATE" | "EOMONTH" => {
            want(args, 2, 2)?;
            let (y, m, d) = serial_date(day_of(ev(0))?);
            let total = y * 12 + m as i64 - 1 + n_at(1)?.trunc() as i64;
            let (y, m) = (total.div_euclid(12), total.rem_euclid(12) as u32 + 1);
            let last = days_in_month(y, m);
            // EDATE keeps the day of the month, clamped to the target month's length.
            let d = if name == "EDATE" { d.min(last) } else { last };
            num(checked_day(date_serial(y, m, d))?)
        }
        "WEEKDAY" => {
            want(args, 1, 2)?;
            let n = day_of(ev(0))?;
            let kind = opt_num(args, 1, 1.0, &n_at)?.trunc() as i64;
            let sun0 = crate::numfmt::weekday(n);
            // The weekday counted as 1 (0 = Sunday), and whether counting starts at 0.
            let (first, zero_based) = match kind {
                1 | 17 => (0, false),
                2 | 11 => (1, false),
                3 => (1, true),
                12..=16 => (kind - 10, false),
                _ => return Err(ErrorKind::Num),
            };
            let w = (sun0 - first).rem_euclid(7);
            num((if zero_based { w } else { w + 1 }) as f64)
        }
        "DATEDIF" => {
            want(args, 3, 3)?;
            let (a, b) = (day_of(ev(0))?, day_of(ev(1))?);
            if a > b {
                return Err(ErrorKind::Num);
            }
            let unit = t_at(2)?.to_ascii_uppercase();
            let ((y1, m1, d1), (y2, m2, d2)) = (serial_date(a), serial_date(b));
            let months = (y2 - y1) * 12 + m2 as i64 - m1 as i64 - i64::from(d2 < d1);
            num(match unit.as_str() {
                "Y" => (months / 12) as f64,
                "M" => months as f64,
                "D" => (b - a) as f64,
                "YM" => (months % 12) as f64,
                // Excel counts from the start's day in the month before the end,
                // overflowing short months, so 31 Jan → 1 Mar gives -2 (as Excel does).
                "MD" if d2 >= d1 => (d2 - d1) as f64,
                "MD" => b as f64 - make_date(y2, m2 as i64 - 1, d1 as i64),
                "YD" => {
                    let mut from = make_date(y2, m1 as i64, d1 as i64);
                    if from > b as f64 {
                        from = make_date(y2 - 1, m1 as i64, d1 as i64);
                    }
                    b as f64 - from
                }
                _ => return Err(ErrorKind::Num),
            })
        }
        "TEXT" => {
            want(args, 2, 2)?;
            let v = match ev(0) {
                Value::Error(e) => return Err(e),
                // Numeric text is formatted as the number it reads as: TEXT("3","0.00") is 3.00.
                Value::Text(t) => parse_number(&t).map(Value::Number).unwrap_or(Value::Text(t)),
                Value::Empty => Value::Number(0.0),
                // TRUE and FALSE are formatted as text: TEXT(TRUE, ";;;-@-") is -TRUE-.
                Value::Bool(b) => Value::Text(if b { "TRUE" } else { "FALSE" }.into()),
                v => v,
            };
            let code = t_at(1)?;
            // An empty format shows nothing (NumFmt reads "" as General).
            if code.is_empty() {
                return Ok(Value::Text(String::new()));
            }
            Ok(Value::Text(NumFmt::parse(&code).format(&v).text))
        }
        "VALUE" => {
            want(args, 1, 1)?;
            match ev(0) {
                Value::Number(n) => num(n),
                Value::Empty => num(0.0),
                // Reads what typing would: "$1,234", "12%", "11/17/2026", "1:30 PM".
                Value::Text(t) => num(parse_number(&t).ok_or(ErrorKind::Value)?),
                Value::Bool(_) => Err(ErrorKind::Value),
                Value::Error(e) => Err(e),
            }
        }
        "SUBSTITUTE" => {
            want(args, 3, 4)?;
            let (t, old, new) = (t_at(0)?, t_at(1)?, t_at(2)?);
            if old.is_empty() {
                return Ok(Value::Text(t));
            }
            if args.len() < 4 {
                return Ok(Value::Text(t.replace(&old, &new)));
            }
            let nth = n_at(3)?.trunc();
            if nth < 1.0 {
                return Err(ErrorKind::Value);
            }
            Ok(Value::Text(match t.match_indices(&old).nth(nth as usize - 1) {
                Some((at, _)) => format!("{}{}{}", &t[..at], new, &t[at + old.len()..]),
                None => t,
            }))
        }
        "FIND" | "SEARCH" => {
            want(args, 2, 3)?;
            let (needle, hay) = (t_at(0)?, t_at(1)?);
            let start = opt_num(args, 2, 1.0, &n_at)?.trunc();
            let hay: Vec<char> = if name == "FIND" { hay.chars().collect() } else { lower_chars(&hay) };
            if start < 1.0 || start > hay.len() as f64 {
                return Err(ErrorKind::Value);
            }
            let from = start as usize - 1;
            let hit = if name == "FIND" {
                // Case-sensitive, no wildcards.
                let n: Vec<char> = needle.chars().collect();
                (from..=hay.len().saturating_sub(n.len())).find(|&i| hay[i..].starts_with(&n))
            } else {
                // Case-insensitive, with ? * ~ wildcards matching from each position.
                let toks = wild_tokens(&lower_chars(&needle));
                (from..hay.len()).find(|&i| wild_dp(&toks, &hay[i..]).contains(&true))
            };
            hit.map(|i| Value::Number(i as f64 + 1.0)).ok_or(ErrorKind::Value)
        }
        "INDEX" => {
            want(args, 2, 3)?;
            let area = Area::of(&args[0], s)?;
            let (rows, cols) = area.size();
            let r = n_at(1)?.trunc();
            let c = if args.len() == 3 { Some(n_at(2)?.trunc()) } else { None };
            // With one index, a one-row area is indexed by column.
            let (r, c) = match c {
                Some(c) => (r, c),
                None if rows == 1 => (1.0, r),
                None if cols == 1 => (r, 1.0),
                None => (r, 0.0),
            };
            if r < 0.0 || c < 0.0 {
                return Err(ErrorKind::Value);
            }
            // 0 means the whole row or column; fine when that is one cell.
            let r = if r == 0.0 && rows == 1 { 1.0 } else { r };
            let c = if c == 0.0 && cols == 1 { 1.0 } else { c };
            if r > rows as f64 || c > cols as f64 {
                return Err(ErrorKind::Ref);
            }
            if r == 0.0 || c == 0.0 {
                // A whole row or column would spill, which isn't supported yet.
                return Err(ErrorKind::Value);
            }
            Ok(area.get(s, r as u32 - 1, c as u32 - 1).cloned().unwrap_or(Value::Empty))
        }
        "MATCH" => {
            want(args, 2, 3)?;
            let needle = ev(0);
            if let Value::Error(e) = needle {
                return Err(e);
            }
            let area = Area::of(&args[1], s)?;
            if !area.is_line() {
                return Err(ErrorKind::NA);
            }
            let kind = opt_num(args, 2, 1.0, &n_at)?;
            let how = if kind > 0.0 {
                Find::SortedAsc
            } else if kind < 0.0 {
                Find::SortedDesc
            } else {
                Find::Wild
            };
            let hit = lookup(&area, s, &needle, how, false).ok_or(ErrorKind::NA)?;
            num(hit as f64 + 1.0)
        }
        "XLOOKUP" => {
            want(args, 3, 6)?;
            let needle = ev(0);
            if let Value::Error(e) = needle {
                return Err(e);
            }
            let look = Area::of(&args[1], s)?;
            let ret = Area::of(&args[2], s)?;
            let ((lr, lc), (rr, rc)) = (look.size(), ret.size());
            if !look.is_line() {
                return Err(ErrorKind::Value);
            }
            // The result must line up with the lookup array. Several columns
            // (or rows) would spill in Excel; this cell shows the first.
            let lines_up = if lc == 1 { rr == lr } else { rc == lc };
            if !lines_up {
                return Err(ErrorKind::Value);
            }
            let pick = |i: u32| if lc == 1 { ret.get(s, i, 0) } else { ret.get(s, 0, i) };
            let how = match opt_num(args, 4, 0.0, &n_at)?.trunc() as i64 {
                0 => Find::Exact,
                -1 => Find::Smaller,
                1 => Find::Larger,
                2 => Find::Wild,
                _ => return Err(ErrorKind::Value),
            };
            let found = match opt_num(args, 5, 1.0, &n_at)?.trunc() as i64 {
                1 => lookup(&look, s, &needle, how, false),
                -1 => lookup(&look, s, &needle, how, true),
                // Binary search, as Excel does it: on unsorted data it finds
                // what Excel finds, not what a scan would.
                2 => bisect(&look, s, &needle, how, false),
                -2 => bisect(&look, s, &needle, how, true),
                _ => return Err(ErrorKind::Value),
            };
            match found {
                Some(i) => Ok(pick(i).cloned().unwrap_or(Value::Empty)),
                None if matches!(args.get(3), Some(e) if *e != Expr::Missing) => Ok(ev(3)),
                None => Err(ErrorKind::NA),
            }
        }
        _ => more::call(name, args, s),
    }
}

#[path = "eval_more.rs"]
mod more;

/// A COUNTIF-style condition such as `5`, `">=10"`, `"<>done"` or `"app*"`.
struct Criteria {
    op: &'static str,
    val: Value,
}

impl Criteria {
    fn new(v: &Value) -> Self {
        let Value::Text(t) = v else {
            return Criteria { op: "=", val: v.clone() };
        };
        let (op, rest) = ["<=", ">=", "<>", "<", ">", "="]
            .iter()
            .find_map(|op| t.strip_prefix(op).map(|r| (*op, r)))
            .unwrap_or(("=", t.as_str()));
        let val = if let Some(n) = parse_number(rest) {
            Value::Number(n)
        } else if let Some(e) = ErrorKind::parse(rest) {
            // "#N/A" counts cells holding that error.
            Value::Error(e)
        } else {
            match rest.to_ascii_uppercase().as_str() {
                "TRUE" => Value::Bool(true),
                "FALSE" => Value::Bool(false),
                _ => Value::Text(rest.to_string()),
            }
        };
        Criteria { op, val }
    }

    fn matches(&self, cell: &Value) -> bool {
        let cell = match (cell, &self.val) {
            // "5" in a cell matches the criterion 5.
            (Value::Text(t), Value::Number(_)) => match parse_number(t) {
                Some(n) => Value::Number(n),
                None => return self.op == "<>",
            },
            (c, _) => c.clone(),
        };
        let same = std::mem::discriminant(&cell) == std::mem::discriminant(&self.val);
        match (self.op, &cell, &self.val) {
            ("=", Value::Empty, Value::Text(p)) => p.is_empty(),
            ("<>", Value::Empty, Value::Text(p)) => !p.is_empty(),
            ("=", Value::Text(c), Value::Text(p)) => wildcard(p, c),
            ("<>", Value::Text(c), Value::Text(p)) => !wildcard(p, c),
            ("<>", _, _) if !same => true,
            (_, _, _) if !same => false,
            // Errors only equal the same error; they don't order.
            ("=", Value::Error(a), Value::Error(b)) => a == b,
            ("<>", Value::Error(a), Value::Error(b)) => a != b,
            (_, Value::Error(_), _) => false,
            (op, c, p) => {
                let o = compare(c, p);
                match op {
                    "=" => o == Ordering::Equal,
                    "<>" => o != Ordering::Equal,
                    "<" => o == Ordering::Less,
                    "<=" => o != Ordering::Greater,
                    ">" => o == Ordering::Greater,
                    _ => o != Ordering::Less,
                }
            }
        }
    }
}

/// Case-insensitive match with Excel wildcards: `*`, `?`, and `~` to escape.
fn wildcard(pattern: &str, text: &str) -> bool {
    let toks = wild_tokens(&lower_chars(pattern));
    let t = lower_chars(text);
    wild_dp(&toks, &t)[t.len()]
}

/// Lowercased one char per char, so positions still line up with the original.
fn lower_chars(s: &str) -> Vec<char> {
    s.chars().map(|c| c.to_lowercase().next().unwrap_or(c)).collect()
}

/// A wildcard pattern as (char, is_literal) pairs; `~` escapes the next char.
fn wild_tokens(p: &[char]) -> Vec<(char, bool)> {
    let mut tokens = Vec::with_capacity(p.len());
    let mut i = 0;
    while i < p.len() {
        if p[i] == '~' && i + 1 < p.len() {
            tokens.push((p[i + 1], true));
            i += 2;
        } else {
            tokens.push((p[i], false));
            i += 1;
        }
    }
    tokens
}

/// dp[j]: whether the whole pattern matches the first j chars of `t`.
fn wild_dp(tokens: &[(char, bool)], t: &[char]) -> Vec<bool> {
    let mut dp = vec![false; t.len() + 1];
    dp[0] = true;
    for &(c, lit) in tokens {
        let mut next = vec![false; t.len() + 1];
        if c == '*' && !lit {
            let mut any = false;
            for j in 0..=t.len() {
                any |= dp[j];
                next[j] = any;
            }
        } else {
            for j in 1..=t.len() {
                next[j] = dp[j - 1] && ((c == '?' && !lit) || t[j - 1] == c);
            }
        }
        dp = next;
    }
    dp
}

/// An optional numeric argument; left out or left blank (`f(a,,b)`) means `default`.
fn opt_num(args: &[Expr], i: usize, default: f64, n_at: &dyn Fn(usize) -> Result<f64, ErrorKind>) -> Result<f64, ErrorKind> {
    match args.get(i) {
        None | Some(Expr::Missing) => Ok(default),
        Some(_) => n_at(i),
    }
}

/// Largest serial Excel accepts as a date: 9999-12-31.
const MAX_DAY: f64 = 2_958_465.0;

/// A date argument as a whole serial day; negative or past 9999 is #NUM!.
fn day_of(v: Value) -> Result<i64, ErrorKind> {
    let n = v.to_number()?;
    if !(0.0..MAX_DAY + 1.0).contains(&n) {
        return Err(ErrorKind::Num);
    }
    Ok(n.floor() as i64)
}

fn checked_day(n: f64) -> Result<f64, ErrorKind> {
    if (0.0..=MAX_DAY).contains(&n) {
        Ok(n)
    } else {
        Err(ErrorKind::Num)
    }
}

/// A serial day from parts that may overflow, as DATE allows: month 13 is
/// January of the next year, day 0 the last day of the previous month.
fn make_date(y: i64, m: i64, d: i64) -> f64 {
    let total = y * 12 + m - 1;
    date_serial(total.div_euclid(12), total.rem_euclid(12) as u32 + 1, 1) + (d - 1) as f64
}

/// A function's array argument. Ranges are read in place through the sheet
/// rather than copied, so a lookup over 100k rows allocates nothing.
enum Area {
    Cells { at: CellRef, rows: u32, cols: u32 },
    One(Value),
    /// Computed values (an array expression), row by row.
    Vals { vals: Vec<Value>, rows: u32, cols: u32 },
}

impl Area {
    fn of(e: &Expr, s: &dyn Sheet) -> Result<Area, ErrorKind> {
        Ok(match e {
            Expr::Range(a, b) => Area::Cells { at: *a, rows: b.row - a.row + 1, cols: b.col - a.col + 1 },
            Expr::Ref(a) => Area::Cells { at: *a, rows: 1, cols: 1 },
            _ => match reference(e, s) {
                Some(r) => {
                    let (a, b) = r?;
                    Area::Cells { at: a, rows: b.row - a.row + 1, cols: b.col - a.col + 1 }
                }
                // MATCH(1, (A1:A9="x")*(B1:B9="y"), 0): an array to look through.
                None if holds_range(e) => {
                    let (vals, rows, cols) = eval_array(e, s)?;
                    Area::Vals { vals, rows: rows as u32, cols: cols as u32 }
                }
                None => match eval(e, s) {
                    Value::Error(e) => return Err(e),
                    v => Area::One(v),
                },
            },
        })
    }

    fn size(&self) -> (u32, u32) {
        match self {
            Area::Cells { rows, cols, .. } | Area::Vals { rows, cols, .. } => (*rows, *cols),
            Area::One(_) => (1, 1),
        }
    }

    fn is_line(&self) -> bool {
        let (r, c) = self.size();
        r == 1 || c == 1
    }

    /// The cell at (r, c), zero-based; `None` when it is empty.
    fn get<'a>(&'a self, s: &'a dyn Sheet, r: u32, c: u32) -> Option<&'a Value> {
        match self {
            Area::Cells { at, .. } => s.value_ref(at.sheet, at.row + r, at.col + c),
            Area::One(v) => Some(v),
            Area::Vals { vals, cols, .. } => vals.get((r * cols + c) as usize).filter(|v| !matches!(v, Value::Empty)),
        }
    }

    /// The i-th cell along a one-row or one-column area.
    fn nth<'a>(&'a self, s: &'a dyn Sheet, i: u32) -> Option<&'a Value> {
        if self.size().1 == 1 {
            self.get(s, i, 0)
        } else {
            self.get(s, 0, i)
        }
    }
}

#[derive(Clone, Copy, PartialEq)]
enum Find {
    /// Equal, ignoring case.
    Exact,
    /// Equal, with wildcards when looking up text.
    Wild,
    /// Exact, else the largest smaller value (XLOOKUP match mode -1).
    Smaller,
    /// Exact, else the smallest larger value (XLOOKUP match mode 1).
    Larger,
    /// MATCH type 1: assumes ascending order and stops at the first larger value.
    SortedAsc,
    /// MATCH type -1: assumes descending order and stops at the first smaller value.
    SortedDesc,
}

/// XLOOKUP's binary search over an area assumed sorted ascending (or
/// descending): halving by Excel's ordering of all values (numbers, then
/// text, then TRUE and FALSE), remembering the nearest candidate on the side
/// `how` asks for. Wildcards aren't used in a binary search.
fn bisect(area: &Area, s: &dyn Sheet, needle: &Value, how: Find, descending: bool) -> Option<u32> {
    let (r, c) = area.size();
    let n = r.max(c) as i64;
    let (mut lo, mut hi) = (0i64, n - 1);
    let mut best = None;
    while lo <= hi {
        let mid = (lo + hi) / 2;
        let v = area.nth(s, mid as u32).cloned().unwrap_or(Value::Empty);
        let o = compare(&v, needle);
        match o {
            Ordering::Equal => return Some(mid as u32),
            Ordering::Less if how == Find::Smaller => best = Some(mid as u32),
            Ordering::Greater if how == Find::Larger => best = Some(mid as u32),
            _ => {}
        }
        // Onward toward the needle: later if this is before it in the order.
        if (o == Ordering::Less) != descending {
            lo = mid + 1;
        } else {
            hi = mid - 1;
        }
    }
    best
}

/// Position of `needle` along a one-row or one-column area. Only values of
/// the needle's type take part (a number never matches "5"), and blanks are skipped.
fn lookup(area: &Area, s: &dyn Sheet, needle: &Value, how: Find, reverse: bool) -> Option<u32> {
    let (r, c) = area.size();
    let mut n = r.max(c);
    // Past the last cell in use there's nothing to find (a whole column).
    if let Area::Cells { at, .. } = area {
        let (rows, cols) = s.extent();
        n = n.min(if c == 1 { rows.saturating_sub(at.row) } else { cols.saturating_sub(at.col) });
    }
    let kind = std::mem::discriminant(needle);
    let mut best: Option<(u32, &Value)> = None;
    for k in 0..n {
        let i = if reverse { n - 1 - k } else { k };
        let Some(v) = area.nth(s, i) else { continue };
        if std::mem::discriminant(v) != kind {
            continue;
        }
        let o = compare(v, needle);
        match how {
            Find::Exact if o == Ordering::Equal => return Some(i),
            Find::Wild => {
                let hit = match (v, needle) {
                    (Value::Text(t), Value::Text(p)) => wildcard(p, t),
                    _ => o == Ordering::Equal,
                };
                if hit {
                    return Some(i);
                }
            }
            Find::Smaller | Find::Larger => {
                if o == Ordering::Equal {
                    return Some(i);
                }
                let want = if how == Find::Smaller { Ordering::Less } else { Ordering::Greater };
                // Strictly better only, so ties go to the first found in search order.
                if o == want && best.is_none_or(|(_, b)| compare(v, b) == want.reverse()) {
                    best = Some((i, v));
                }
            }
            Find::SortedAsc if o == Ordering::Greater => break,
            Find::SortedDesc if o == Ordering::Less => break,
            Find::SortedAsc | Find::SortedDesc => best = Some((i, v)),
            Find::Exact => {}
        }
    }
    best.map(|(i, _)| i)
}
