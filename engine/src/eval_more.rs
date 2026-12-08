//! More of Excel's functions: the conditional sums and counts with several
//! conditions, SUMPRODUCT, lookups and choices, statistics, rounding, text,
//! working days and finance. A child of `eval`, so it shares its argument
//! helpers; `eval::call_inner` falls through to `call` here, and an unknown
//! name still ends in #NAME?.

use std::cmp::Ordering;

use super::{arg, day_of, eval, numbers, reference, want, Arg, Criteria, Sheet};
use crate::parse::CellRef;
use crate::parse::Expr;
use crate::value::{compare, ErrorKind, Value};

type R = Result<Value, ErrorKind>;

fn num(n: f64) -> R {
    if n.is_finite() {
        Ok(Value::Number(n))
    } else {
        Err(ErrorKind::Num)
    }
}

/// A range argument's cells, row by row, with its shape. A single value is a 1×1 range.
fn grid(e: &Expr, s: &dyn Sheet) -> (Vec<Value>, usize, usize) {
    match arg(e, s) {
        Arg::Cells { vals, rows, cols } => (vals, rows, cols),
        Arg::Scalar(v) => (vec![v], 1, 1),
    }
}

/// The cells that meet every (range, criterion) pair from `args[from..]`,
/// as flags over the shared shape `(rows, cols)`. Ranges of another shape are #VALUE!.
fn meets(args: &[Expr], from: usize, shape: (usize, usize), s: &dyn Sheet) -> Result<Vec<bool>, ErrorKind> {
    if from >= args.len() || !(args.len() - from).is_multiple_of(2) {
        return Err(ErrorKind::Value);
    }
    let mut ok = vec![true; shape.0 * shape.1];
    for pair in args[from..].chunks(2) {
        let Arg::Cells { vals, rows, cols } = arg(&pair[0], s) else {
            return Err(ErrorKind::Value);
        };
        if (rows, cols) != shape {
            return Err(ErrorKind::Value);
        }
        let crit = Criteria::new(&eval(&pair[1], s));
        for (i, v) in vals.iter().enumerate() {
            ok[i] = ok[i] && crit.matches(v);
        }
    }
    Ok(ok)
}

/// Numbers from arguments for statistics: like SUM's (cells: numbers only).
fn stats(args: &[Expr], s: &dyn Sheet) -> Result<Vec<f64>, ErrorKind> {
    numbers(args, s)
}

fn variance(v: &[f64], sample: bool) -> Result<f64, ErrorKind> {
    let n = v.len() as f64;
    if v.is_empty() || (sample && v.len() < 2) {
        return Err(ErrorKind::Div0);
    }
    let mean = v.iter().sum::<f64>() / n;
    let ss: f64 = v.iter().map(|x| (x - mean).powi(2)).sum();
    Ok(ss / if sample { n - 1.0 } else { n })
}

/// Round half away from zero, as Excel's ROUND does.
fn round_half_away(x: f64) -> f64 {
    let r = x.abs().round();
    if x < 0.0 {
        -r
    } else {
        r
    }
}

/// Excel's working days: Monday to Friday, less any holidays.
fn is_workday(day: i64, holidays: &[i64]) -> bool {
    let w = crate::numfmt::weekday(day); // 0 = Sunday
    w != 0 && w != 6 && !holidays.contains(&day)
}

fn holidays(args: &[Expr], i: usize, s: &dyn Sheet) -> Result<Vec<i64>, ErrorKind> {
    let Some(e) = args.get(i) else { return Ok(Vec::new()) };
    let (vals, ..) = grid(e, s);
    let mut out = Vec::new();
    for v in vals {
        match v {
            Value::Empty => {}
            Value::Error(e) => return Err(e),
            v => out.push(day_of(v)?),
        }
    }
    Ok(out)
}

/// Present value factor helpers for PMT, FV and PV, with Excel's `type` (0: end, 1: start of period).
fn annuity(rate: f64, nper: f64, typ: f64) -> (f64, f64) {
    // Growth over the term, and the factor that turns a payment into the same future value.
    if rate == 0.0 {
        (1.0, nper)
    } else {
        let g = (1.0 + rate).powf(nper);
        (g, (1.0 + rate * typ) * (g - 1.0) / rate)
    }
}

pub(super) fn call(name: &str, args: &[Expr], s: &dyn Sheet) -> R {
    let ev = |i: usize| -> Value { args.get(i).map(|e| eval(e, s)).unwrap_or(Value::Empty) };
    let n_at = |i: usize| -> Result<f64, ErrorKind> { ev(i).to_number() };
    let t_at = |i: usize| -> Result<String, ErrorKind> { ev(i).to_text() };
    let opt = |i: usize, d: f64| -> Result<f64, ErrorKind> {
        match args.get(i) {
            None | Some(Expr::Missing) => Ok(d),
            Some(_) => n_at(i),
        }
    };

    match name {
        // ---- Conditional sums and counts
        "SUMPRODUCT" => {
            if args.is_empty() {
                return Err(ErrorKind::Value);
            }
            let grids: Vec<_> = args.iter().map(|a| grid(a, s)).collect();
            let shape = (grids[0].1, grids[0].2);
            if grids.iter().any(|g| (g.1, g.2) != shape) {
                return Err(ErrorKind::Value);
            }
            let mut total = 0.0;
            for i in 0..shape.0 * shape.1 {
                let mut p = 1.0;
                for g in &grids {
                    p *= match &g.0[i] {
                        Value::Number(n) => *n,
                        Value::Error(e) => return Err(*e),
                        // Text, logicals and blanks count as 0, as in Excel.
                        _ => 0.0,
                    };
                }
                total += p;
            }
            num(total)
        }
        "COUNTIFS" => {
            let Arg::Cells { rows, cols, .. } = arg(args.first().ok_or(ErrorKind::Value)?, s) else {
                return Err(ErrorKind::Value);
            };
            num(meets(args, 0, (rows, cols), s)?.iter().filter(|b| **b).count() as f64)
        }
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => {
            let Arg::Cells { vals, rows, cols } = arg(args.first().ok_or(ErrorKind::Value)?, s) else {
                return Err(ErrorKind::Value);
            };
            let ok = meets(args, 1, (rows, cols), s)?;
            let mut picked = Vec::new();
            for (v, ok) in vals.iter().zip(ok) {
                if !ok {
                    continue;
                }
                match v {
                    Value::Number(n) => picked.push(*n),
                    Value::Error(e) => return Err(*e),
                    _ => {}
                }
            }
            match name {
                "SUMIFS" => num(picked.iter().sum()),
                "AVERAGEIFS" if picked.is_empty() => Err(ErrorKind::Div0),
                "AVERAGEIFS" => num(picked.iter().sum::<f64>() / picked.len() as f64),
                // MAXIFS and MINIFS give 0 when nothing qualifies.
                "MAXIFS" => num(picked.into_iter().reduce(f64::max).unwrap_or(0.0)),
                _ => num(picked.into_iter().reduce(f64::min).unwrap_or(0.0)),
            }
        }

        // ---- Lookups and choices
        "HLOOKUP" => {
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
            if idx as usize > rows {
                return Err(ErrorKind::Ref);
            }
            let approx = if args.len() == 4 { ev(3).to_bool()? } else { true };
            let same = |v: &Value| std::mem::discriminant(v) == std::mem::discriminant(&needle);
            let mut hit = None;
            // The first row holds the keys.
            for (c, key) in vals.iter().enumerate().take(cols) {
                if matches!(key, Value::Empty) || !same(key) {
                    continue;
                }
                let o = compare(key, &needle);
                if approx {
                    if o == Ordering::Greater {
                        break;
                    }
                    hit = Some(c);
                } else if o == Ordering::Equal {
                    hit = Some(c);
                    break;
                }
            }
            match hit {
                Some(c) => Ok(match &vals[(idx as usize - 1) * cols + c] {
                    Value::Empty => Value::Number(0.0),
                    v => v.clone(),
                }),
                None => Err(ErrorKind::NA),
            }
        }
        "CHOOSE" => {
            if args.len() < 2 {
                return Err(ErrorKind::Value);
            }
            let i = n_at(0)?.trunc();
            if i < 1.0 || i as usize >= args.len() {
                return Err(ErrorKind::Value);
            }
            Ok(ev(i as usize))
        }
        "IFS" => {
            if args.is_empty() || !args.len().is_multiple_of(2) {
                return Err(ErrorKind::Value);
            }
            for i in (0..args.len()).step_by(2) {
                if ev(i).to_bool()? {
                    return Ok(ev(i + 1));
                }
            }
            Err(ErrorKind::NA)
        }
        "SWITCH" => {
            if args.len() < 3 {
                return Err(ErrorKind::Value);
            }
            let v = ev(0);
            if let Value::Error(e) = v {
                return Err(e);
            }
            let pairs = (args.len() - 1) / 2;
            for p in 0..pairs {
                let case = ev(1 + 2 * p);
                if std::mem::discriminant(&case) == std::mem::discriminant(&v) && compare(&case, &v) == Ordering::Equal {
                    return Ok(ev(2 + 2 * p));
                }
            }
            if (args.len() - 1) % 2 == 1 {
                Ok(ev(args.len() - 1))
            } else {
                Err(ErrorKind::NA)
            }
        }
        "ROWS" | "COLUMNS" => {
            want(args, 1, 1)?;
            let (a, b) = match &args[0] {
                // As written, not cut short where the cells end: ROWS(A:A) is 1048576.
                Expr::Range(a, b) => (*a, *b),
                _ => match reference(&args[0], s) {
                    Some(r) => r?,
                    None => {
                        // An array expression: its shape.
                    let (_, rows, cols) = grid(&args[0], s);
                        return num(if name == "ROWS" { rows } else { cols } as f64);
                    }
                },
            };
            num(if name == "ROWS" { b.row - a.row + 1 } else { b.col - a.col + 1 } as f64)
        }

        // ---- Statistics
        "LARGE" | "SMALL" => {
            want(args, 2, 2)?;
            let mut v = stats(&args[..1], s)?;
            let k = n_at(1)?.ceil();
            if k < 1.0 || k as usize > v.len() {
                return Err(ErrorKind::Num);
            }
            v.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
            let k = k as usize;
            num(if name == "SMALL" { v[k - 1] } else { v[v.len() - k] })
        }
        "MEDIAN" => {
            let mut v = stats(args, s)?;
            if v.is_empty() {
                return Err(ErrorKind::Num);
            }
            v.sort_by(|a, b| a.partial_cmp(b).unwrap_or(Ordering::Equal));
            let m = v.len() / 2;
            num(if v.len() % 2 == 1 { v[m] } else { (v[m - 1] + v[m]) / 2.0 })
        }
        "STDEV" | "STDEV.S" | "STDEVP" | "STDEV.P" | "VAR" | "VAR.S" | "VARP" | "VAR.P" => {
            let sample = matches!(name, "STDEV" | "STDEV.S" | "VAR" | "VAR.S");
            let v = variance(&stats(args, s)?, sample)?;
            num(if name.starts_with("STDEV") { v.sqrt() } else { v })
        }
        "RANK" | "RANK.EQ" => {
            want(args, 2, 3)?;
            let x = n_at(0)?;
            let v = stats(&args[1..2], s)?;
            if !v.contains(&x) {
                return Err(ErrorKind::NA);
            }
            let ascending = opt(2, 0.0)? != 0.0;
            num(1.0 + v.iter().filter(|y| if ascending { **y < x } else { **y > x }).count() as f64)
        }

        // ---- Rounding and arithmetic
        "CEILING" | "FLOOR" => {
            want(args, 2, 2)?;
            let (x, sig) = (n_at(0)?, n_at(1)?);
            if sig == 0.0 {
                // Rounding down to a multiple of 0 divides by it; up gives 0.
                return if name == "FLOOR" && x != 0.0 { Err(ErrorKind::Div0) } else { num(0.0) };
            }
            if x > 0.0 && sig < 0.0 {
                return Err(ErrorKind::Num);
            }
            let q = super::excel_digits(x / sig);
            num(if name == "CEILING" { q.ceil() } else { q.floor() } * sig)
        }
        "CEILING.MATH" | "FLOOR.MATH" => {
            want(args, 1, 3)?;
            let x = n_at(0)?;
            let sig = opt(1, 1.0)?.abs();
            if sig == 0.0 {
                return num(0.0);
            }
            let away = opt(2, 0.0)? != 0.0 && x < 0.0;
            let q = super::excel_digits(x / sig);
            // Up means towards +∞ for CEILING.MATH; a mode flips negative numbers to away from zero.
            let up = (name == "CEILING.MATH") != away;
            num(if up { q.ceil() } else { q.floor() } * sig)
        }
        "MROUND" => {
            want(args, 2, 2)?;
            let (x, m) = (n_at(0)?, n_at(1)?);
            if m == 0.0 {
                return num(0.0);
            }
            if x * m < 0.0 {
                return Err(ErrorKind::Num);
            }
            num(round_half_away(super::excel_digits(x / m)) * m)
        }
        "TRUNC" => {
            want(args, 1, 2)?;
            let p = 10f64.powi(opt(1, 0.0)?.trunc() as i32);
            num((n_at(0)? * p).trunc() / p)
        }
        "SIGN" => {
            want(args, 1, 1)?;
            let x = n_at(0)?;
            num(if x > 0.0 {
                1.0
            } else if x < 0.0 {
                -1.0
            } else {
                0.0
            })
        }
        "EXP" => {
            want(args, 1, 1)?;
            num(n_at(0)?.exp())
        }
        "LN" | "LOG10" | "LOG" => {
            want(args, 1, if name == "LOG" { 2 } else { 1 })?;
            let x = n_at(0)?;
            let base = if name == "LOG" { opt(1, 10.0)? } else { 10.0 };
            if x <= 0.0 || (name == "LOG" && (base <= 0.0 || base == 1.0)) {
                // An impossible number or base is #NUM! before base 1 divides by zero.
                return Err(if name == "LOG" && x > 0.0 && base == 1.0 { ErrorKind::Div0 } else { ErrorKind::Num });
            }
            num(if name == "LN" { x.ln() } else { x.ln() / base.ln() })
        }
        "EVEN" | "ODD" => {
            want(args, 1, 1)?;
            let x = n_at(0)?;
            let a = x.abs().ceil();
            let r = if name == "EVEN" {
                if a % 2.0 == 0.0 {
                    a
                } else {
                    a + 1.0
                }
            } else if a % 2.0 == 1.0 {
                a
            } else {
                a + 1.0
            };
            num(if x < 0.0 { -r } else { r })
        }
        "QUOTIENT" => {
            want(args, 2, 2)?;
            let d = n_at(1)?;
            if d == 0.0 {
                return Err(ErrorKind::Div0);
            }
            num((n_at(0)? / d).trunc())
        }

        // ---- Text
        "FIND" => {
            want(args, 2, 3)?;
            let (needle, hay) = (t_at(0)?, t_at(1)?);
            let start = opt(2, 1.0)?.trunc();
            let chars: Vec<char> = hay.chars().collect();
            if start < 1.0 || start as usize > chars.len() + 1 {
                return Err(ErrorKind::Value);
            }
            let from: String = chars[start as usize - 1..].iter().collect();
            match from.find(&needle) {
                Some(b) => num((start as usize + from[..b].chars().count()) as f64),
                None => Err(ErrorKind::Value),
            }
        }
        "REPT" => {
            want(args, 2, 2)?;
            let n = n_at(1)?.trunc();
            let t = t_at(0)?;
            if n < 0.0 || t.chars().count() as f64 * n > 32767.0 {
                return Err(ErrorKind::Value);
            }
            Ok(Value::Text(t.repeat(n as usize)))
        }
        "PROPER" => {
            want(args, 1, 1)?;
            // A letter after a letter is lower case; any other letter starts a word.
            let mut prev = false;
            let out: String = t_at(0)?
                .chars()
                .map(|c| {
                    let r = if prev { c.to_lowercase().collect::<String>() } else { c.to_uppercase().collect() };
                    prev = c.is_alphabetic();
                    r
                })
                .collect();
            Ok(Value::Text(out))
        }
        "EXACT" => {
            want(args, 2, 2)?;
            Ok(Value::Bool(t_at(0)? == t_at(1)?))
        }
        "TEXTJOIN" => {
            if args.len() < 3 {
                return Err(ErrorKind::Value);
            }
            let sep = t_at(0)?;
            let skip = ev(1).to_bool()?;
            let mut parts = Vec::new();
            for a in &args[2..] {
                let (vals, ..) = grid(a, s);
                for v in vals {
                    if let Value::Error(e) = v {
                        return Err(e);
                    }
                    let t = v.to_text()?;
                    if !(skip && t.is_empty()) {
                        parts.push(t);
                    }
                }
            }
            Ok(Value::Text(parts.join(&sep)))
        }
        "CHAR" => {
            want(args, 1, 1)?;
            let n = n_at(0)?.trunc();
            if !(1.0..=255.0).contains(&n) {
                return Err(ErrorKind::Value);
            }
            Ok(Value::Text(char::from_u32(n as u32).map(String::from).unwrap_or_default()))
        }
        "CODE" => {
            want(args, 1, 1)?;
            match t_at(0)?.chars().next() {
                Some(c) => num(c as u32 as f64),
                None => Err(ErrorKind::Value),
            }
        }
        "CLEAN" => {
            want(args, 1, 1)?;
            Ok(Value::Text(t_at(0)?.chars().filter(|c| *c as u32 >= 32).collect()))
        }

        // ---- Information
        "ISERR" => {
            want(args, 1, 1)?;
            Ok(Value::Bool(matches!(ev(0), Value::Error(e) if e != ErrorKind::NA)))
        }
        "ISLOGICAL" => {
            want(args, 1, 1)?;
            Ok(Value::Bool(matches!(ev(0), Value::Bool(_))))
        }
        "ISNONTEXT" => {
            want(args, 1, 1)?;
            Ok(Value::Bool(!matches!(ev(0), Value::Text(_))))
        }
        "ISEVEN" | "ISODD" => {
            want(args, 1, 1)?;
            let odd = n_at(0)?.trunc().abs() % 2.0 == 1.0;
            Ok(Value::Bool(odd == (name == "ISODD")))
        }
        "N" => {
            want(args, 1, 1)?;
            num(match ev(0) {
                Value::Number(n) => n,
                Value::Bool(b) => b as u8 as f64,
                Value::Error(e) => return Err(e),
                _ => 0.0,
            })
        }
        "XOR" => {
            let mut acc = false;
            let mut any = false;
            for a in args {
                for v in grid(a, s).0 {
                    match v {
                        Value::Error(e) => return Err(e),
                        Value::Bool(b) => {
                            acc ^= b;
                            any = true
                        }
                        Value::Number(n) => {
                            acc ^= n != 0.0;
                            any = true
                        }
                        _ => {}
                    }
                }
            }
            if !any {
                return Err(ErrorKind::Value);
            }
            Ok(Value::Bool(acc))
        }

        // ---- Dates
        "DAYS" => {
            want(args, 2, 2)?;
            num((day_of(ev(0))? - day_of(ev(1))?) as f64)
        }
        "NETWORKDAYS" => {
            want(args, 2, 3)?;
            let (a, b) = (day_of(ev(0))?, day_of(ev(1))?);
            let hol = holidays(args, 2, s)?;
            let (lo, hi, sign) = if a <= b { (a, b, 1.0) } else { (b, a, -1.0) };
            num(sign * (lo..=hi).filter(|d| is_workday(*d, &hol)).count() as f64)
        }
        "WORKDAY" => {
            want(args, 2, 3)?;
            let mut d = day_of(ev(0))?;
            let mut n = n_at(1)?.trunc() as i64;
            let hol = holidays(args, 2, s)?;
            let step = n.signum();
            while n != 0 {
                d += step;
                if is_workday(d, &hol) {
                    n -= step;
                }
            }
            super::checked_day(d as f64).map(Value::Number)
        }

        // ---- Finance (Excel's sign convention: money paid out is negative)
        "PMT" => {
            want(args, 3, 5)?;
            let (rate, nper, pv) = (n_at(0)?, n_at(1)?, n_at(2)?);
            let (fv, typ) = (opt(3, 0.0)?, opt(4, 0.0)?);
            if nper == 0.0 {
                return Err(ErrorKind::Num);
            }
            let (g, f) = annuity(rate, nper, typ);
            num(-(pv * g + fv) / f)
        }
        "FV" => {
            want(args, 3, 5)?;
            let (rate, nper, pmt) = (n_at(0)?, n_at(1)?, n_at(2)?);
            let (pv, typ) = (opt(3, 0.0)?, opt(4, 0.0)?);
            let (g, f) = annuity(rate, nper, typ);
            num(-(pv * g + pmt * f))
        }
        "PV" => {
            want(args, 3, 5)?;
            let (rate, nper, pmt) = (n_at(0)?, n_at(1)?, n_at(2)?);
            let (fv, typ) = (opt(3, 0.0)?, opt(4, 0.0)?);
            let (g, f) = annuity(rate, nper, typ);
            num(-(fv + pmt * f) / g)
        }
        "NPV" => {
            if args.len() < 2 {
                return Err(ErrorKind::Value);
            }
            let rate = n_at(0)?;
            let flows = stats(&args[1..], s)?;
            num(flows.iter().enumerate().map(|(i, v)| v / (1.0 + rate).powi(i as i32 + 1)).sum())
        }
        "IRR" => {
            want(args, 1, 2)?;
            let flows = stats(&args[..1], s)?;
            if !(flows.iter().any(|v| *v > 0.0) && flows.iter().any(|v| *v < 0.0)) {
                return Err(ErrorKind::Num);
            }
            // Newton's method from the guess, as Excel uses; 50 steps is plenty.
            let mut r = opt(1, 0.1)?;
            for _ in 0..50 {
                let (mut f, mut df) = (0.0, 0.0);
                for (i, v) in flows.iter().enumerate() {
                    let t = i as f64;
                    f += v / (1.0 + r).powf(t);
                    df -= t * v / (1.0 + r).powf(t + 1.0);
                }
                if df == 0.0 {
                    break;
                }
                let next = r - f / df;
                if (next - r).abs() < 1e-10 {
                    return num(next);
                }
                r = next;
            }
            Err(ErrorKind::Num)
        }
        // ---- References worked out while calculating (volatile, as in Excel)
        "OFFSET" | "INDIRECT" => {
            let (a, b) = reference_call(name, args, s)?;
            if a != b {
                // A range where one value is wanted: Excel 365 would spill it.
                return Err(ErrorKind::Value);
            }
            Ok(s.value(a.sheet, a.row, a.col))
        }
        "ROW" | "COLUMN" => {
            want(args, 0, 1)?;
            let (row, col) = match args.first() {
                Some(e) => match reference(e, s) {
                    Some(r) => {
                        let (a, _) = r?;
                        (a.row, a.col)
                    }
                    None => return Err(ErrorKind::Value),
                },
                None => {
                    let (_, r, c) = s.current().ok_or(ErrorKind::Value)?;
                    (r, c)
                }
            };
            num((if name == "ROW" { row } else { col } + 1) as f64)
        }
        "TODAY" | "NOW" => {
            want(args, 0, 0)?;
            let now = s.now();
            num(if name == "TODAY" { now.floor() } else { now })
        }

        // ---- SUBTOTAL: leaves out other subtotals and filtered rows; 101–111 also hidden rows
        "SUBTOTAL" => {
            if args.len() < 2 {
                return Err(ErrorKind::Value);
            }
            let code = n_at(0)?.trunc() as i64;
            let skip_hidden = code > 100;
            let f = if skip_hidden { code - 100 } else { code };
            let mut vals: Vec<Value> = Vec::new();
            for e in &args[1..] {
                let (a, b) = match reference(e, s) {
                    Some(r) => r?,
                    None => return Err(ErrorKind::Value),
                };
                for r in a.row..=b.row {
                    let (hidden, filtered) = s.row_hidden(a.sheet, r);
                    if filtered || (skip_hidden && hidden) {
                        continue;
                    }
                    for c in a.col..=b.col {
                        if !s.is_subtotal(a.sheet, r, c) {
                            vals.push(s.value(a.sheet, r, c));
                        }
                    }
                }
            }
            let mut nums = Vec::new();
            for v in &vals {
                match v {
                    Value::Number(n) => nums.push(*n),
                    Value::Error(e) if f != 2 && f != 3 => return Err(*e),
                    _ => {}
                }
            }
            match f {
                1 if nums.is_empty() => Err(ErrorKind::Div0),
                1 => num(nums.iter().sum::<f64>() / nums.len() as f64),
                2 => num(nums.len() as f64),
                3 => num(vals.iter().filter(|v| !matches!(v, Value::Empty)).count() as f64),
                4 => num(nums.into_iter().reduce(f64::max).unwrap_or(0.0)),
                5 => num(nums.into_iter().reduce(f64::min).unwrap_or(0.0)),
                6 => num(nums.iter().product()),
                7 => num(variance(&nums, true)?.sqrt()),
                8 => num(variance(&nums, false)?.sqrt()),
                9 => num(nums.iter().sum()),
                10 => num(variance(&nums, true)?),
                11 => num(variance(&nums, false)?),
                _ => Err(ErrorKind::Value),
            }
        }
        _ => Err(ErrorKind::Name),
    }
}

/// The cells OFFSET or INDIRECT refer to.
///
/// OFFSET(reference, rows, cols, [height], [width]) moves a reference and
/// optionally resizes it; off the sheet it's #REF!. INDIRECT(text, [a1])
/// reads a reference written as text (`"B2"`, `"Data!A1:A9"`, or R1C1 such
/// as `"R2C3"` with a1 FALSE), on the formula's own sheet unless it names one.
pub(super) fn reference_call(name: &str, args: &[Expr], s: &dyn Sheet) -> Result<(CellRef, CellRef), ErrorKind> {
    let n_at = |i: usize| -> Result<f64, ErrorKind> { args.get(i).map(|e| eval(e, s)).unwrap_or(Value::Empty).to_number() };
    let given = |i: usize| matches!(args.get(i), Some(e) if *e != Expr::Missing);
    if name == "OFFSET" {
        if !(3..=5).contains(&args.len()) {
            return Err(ErrorKind::Value);
        }
        let (a, b) = reference(&args[0], s).ok_or(ErrorKind::Value)??;
        let rows = n_at(1)?.trunc() as i64;
        let cols = n_at(2)?.trunc() as i64;
        let height = if given(3) { n_at(3)?.trunc() as i64 } else { (b.row - a.row + 1) as i64 };
        let width = if given(4) { n_at(4)?.trunc() as i64 } else { (b.col - a.col + 1) as i64 };
        if height < 1 || width < 1 {
            return Err(ErrorKind::Ref);
        }
        let (r0, c0) = (a.row as i64 + rows, a.col as i64 + cols);
        let (r1, c1) = (r0 + height - 1, c0 + width - 1);
        if r0 < 0 || c0 < 0 || r1 >= crate::parse::MAX_ROWS as i64 || c1 >= crate::parse::MAX_COLS as i64 {
            return Err(ErrorKind::Ref);
        }
        let at = |r: i64, c: i64| CellRef { sheet: a.sheet, row: r as u32, col: c as u32 };
        return Ok((at(r0, c0), at(r1, c1)));
    }
    // INDIRECT
    if !(1..=2).contains(&args.len()) {
        return Err(ErrorKind::Value);
    }
    let text = eval(&args[0], s).to_text()?;
    let a1 = if given(1) { eval(&args[1], s).to_bool()? } else { true };
    let current = s.current().map_or(0, |k| k.0);
    let text = if a1 { text } else { r1c1_to_a1(&text).ok_or(ErrorKind::Ref)? };
    let resolve = |n: &str| s.sheet_named(n);
    match crate::parse::parse_formula_in(text.trim(), current, &resolve) {
        Expr::Ref(r) => Ok((r, r)),
        Expr::Range(a, b) => Ok((a, b)),
        _ => Err(ErrorKind::Ref),
    }
}

/// An absolute R1C1 reference (`R2C3`, `Data!R1C1:R5C2`) in A1 style.
fn r1c1_to_a1(t: &str) -> Option<String> {
    let (sheet, body) = match t.rsplit_once('!') {
        Some((s, b)) => (format!("{s}!"), b),
        None => (String::new(), t),
    };
    let one = |p: &str| -> Option<String> {
        let p = p.trim().to_ascii_uppercase();
        let rest = p.strip_prefix('R')?;
        let (r, c) = rest.split_once('C')?;
        let (r, c): (u32, u32) = (r.parse().ok()?, c.parse().ok()?);
        (r >= 1 && c >= 1).then(|| format!("{}{}", crate::parse::col_name(c - 1), r))
    };
    let parts: Option<Vec<String>> = body.split(':').map(one).collect();
    Some(format!("{sheet}{}", parts?.join(":")))
}
