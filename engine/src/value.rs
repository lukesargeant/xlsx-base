use std::cmp::Ordering;

use crate::format::{format_general, number_text};

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum ErrorKind {
    Null,
    Div0,
    Value,
    Ref,
    Name,
    Num,
    NA,
    /// Circular reference. Excel shows 0 plus a warning; we show an error instead.
    Circ,
    /// The formula could not be parsed.
    Parse,
}

impl ErrorKind {
    pub fn as_str(self) -> &'static str {
        match self {
            ErrorKind::Null => "#NULL!",
            ErrorKind::Div0 => "#DIV/0!",
            ErrorKind::Value => "#VALUE!",
            ErrorKind::Ref => "#REF!",
            ErrorKind::Name => "#NAME?",
            ErrorKind::Num => "#NUM!",
            ErrorKind::NA => "#N/A",
            ErrorKind::Circ => "#CIRC!",
            ErrorKind::Parse => "#ERROR!",
        }
    }

    pub fn parse(s: &str) -> Option<Self> {
        Some(match s.to_ascii_uppercase().as_str() {
            "#NULL!" => ErrorKind::Null,
            "#DIV/0!" => ErrorKind::Div0,
            "#VALUE!" => ErrorKind::Value,
            "#REF!" => ErrorKind::Ref,
            "#NAME?" => ErrorKind::Name,
            "#NUM!" => ErrorKind::Num,
            "#N/A" => ErrorKind::NA,
            _ => return None,
        })
    }
}

#[derive(Clone, Debug, PartialEq)]
pub enum Value {
    Empty,
    Number(f64),
    Text(String),
    Bool(bool),
    Error(ErrorKind),
}

impl Value {
    pub fn to_number(&self) -> Result<f64, ErrorKind> {
        match self {
            Value::Empty => Ok(0.0),
            Value::Number(n) => Ok(*n),
            Value::Bool(b) => Ok(if *b { 1.0 } else { 0.0 }),
            Value::Text(s) => parse_number(s).ok_or(ErrorKind::Value),
            Value::Error(e) => Err(*e),
        }
    }

    pub fn to_text(&self) -> Result<String, ErrorKind> {
        match self {
            Value::Empty => Ok(String::new()),
            Value::Number(n) => Ok(number_text(*n)),
            Value::Text(s) => Ok(s.clone()),
            Value::Bool(b) => Ok(bool_text(*b).to_string()),
            Value::Error(e) => Err(*e),
        }
    }

    pub fn to_bool(&self) -> Result<bool, ErrorKind> {
        match self {
            Value::Empty => Ok(false),
            Value::Number(n) => Ok(*n != 0.0),
            Value::Bool(b) => Ok(*b),
            Value::Text(s) => match s.to_ascii_uppercase().as_str() {
                "TRUE" => Ok(true),
                "FALSE" => Ok(false),
                _ => Err(ErrorKind::Value),
            },
            Value::Error(e) => Err(*e),
        }
    }

    /// What the cell shows.
    pub fn display(&self) -> String {
        match self {
            Value::Empty => String::new(),
            Value::Number(n) => format_general(*n),
            Value::Text(s) => s.clone(),
            Value::Bool(b) => bool_text(*b).to_string(),
            Value::Error(e) => e.as_str().to_string(),
        }
    }

    pub fn kind(&self) -> &'static str {
        match self {
            Value::Empty => "",
            Value::Number(_) => "n",
            Value::Text(_) => "t",
            Value::Bool(_) => "b",
            Value::Error(_) => "e",
        }
    }
}

pub fn bool_text(b: bool) -> &'static str {
    if b {
        "TRUE"
    } else {
        "FALSE"
    }
}

/// Parse text the way Excel reads a typed number, date or time.
pub fn parse_number(s: &str) -> Option<f64> {
    parse_typed(s).map(|(n, _)| n)
}

/// Parse a typed number, date or time, with the format Excel would give the
/// cell for it: `12.5%` is 0.125 shown as `0.00%`, `$1,234` is 1234 as
/// `$#,##0`, `11/17/2026` is serial 46343 as `m/d/yyyy`.
pub fn parse_typed(s: &str) -> Option<(f64, Option<&'static str>)> {
    let t = s.trim();
    if t.is_empty() {
        return None;
    }
    if let Some(r) = parse_date_time(t) {
        return Some(r);
    }
    if let Some(body) = t.strip_suffix('%') {
        let (n, decimals, _) = parse_plain(body.trim_end())?;
        return Some((n / 100.0, Some(if decimals { "0.00%" } else { "0%" })));
    }
    let (neg, rest) = match t.strip_prefix('-') {
        Some(r) => (true, r.trim_start()),
        None => (false, t),
    };
    if let Some(amount) = rest.strip_prefix('$') {
        let (neg2, amount) = match amount.trim_start().strip_prefix('-') {
            Some(a) => (true, a),
            None => (false, amount.trim_start()),
        };
        if amount.starts_with(['+', '-']) {
            return None;
        }
        let (n, decimals, _) = parse_plain(amount)?;
        let sign = if neg ^ neg2 { -1.0 } else { 1.0 };
        return Some((sign * n, Some(if decimals { "$#,##0.00" } else { "$#,##0" })));
    }
    let (n, decimals, grouped) = parse_plain(t)?;
    let fmt = match (grouped, decimals) {
        (true, true) => Some("#,##0.00"),
        (true, false) => Some("#,##0"),
        _ => None,
    };
    Some((n, fmt))
}

/// A plain decimal, optionally signed, with an exponent or `1,234` grouping.
/// Returns (value, has decimals, has grouping).
fn parse_plain(s: &str) -> Option<(f64, bool, bool)> {
    if s.is_empty() {
        return None;
    }
    // Rust also accepts "inf" and "nan"; Excel doesn't.
    if !s.bytes().all(|b| b.is_ascii_digit() || matches!(b, b'.' | b'-' | b'+' | b'e' | b'E' | b',')) {
        return None;
    }
    let grouped = s.contains(',');
    let clean: String = if grouped {
        let unsigned = s.trim_start_matches(['+', '-']);
        let int = unsigned.split('.').next().unwrap_or("");
        let groups: Vec<&str> = int.split(',').collect();
        let ok = (1..=3).contains(&groups[0].len())
            && groups[0].bytes().all(|b| b.is_ascii_digit())
            && groups[1..].iter().all(|g| g.len() == 3 && g.bytes().all(|b| b.is_ascii_digit()));
        if !ok {
            return None;
        }
        s.replace(',', "")
    } else {
        s.to_string()
    };
    let n: f64 = clean.parse().ok()?;
    if !n.is_finite() {
        return None;
    }
    Some((n, clean.contains('.'), grouped))
}

/// `2026-11-17`, `11/17/2026` (`17/11/2026` where the short date is day
/// first), `11/17/26`, `14:30`, `2:30 PM`, or a date then a time.
fn parse_date_time(t: &str) -> Option<(f64, Option<&'static str>)> {
    let (date_part, time_part) = match t.split_once([' ', 'T']) {
        Some((d, rest)) if d.contains(['-', '/']) => (Some(d), Some(rest.trim())),
        _ if t.contains(':') => (None, Some(t)),
        _ => (Some(t), None),
    };
    let date = match date_part {
        Some(d) => Some(parse_date(d)?),
        None => None,
    };
    let time = match time_part {
        Some(tp) => Some(parse_time(tp)?),
        None => None,
    };
    match (date, time) {
        (Some((serial, iso)), None) => Some((serial, Some(if iso { "yyyy-mm-dd" } else { "m/d/yyyy" }))),
        (Some((serial, iso)), Some((frac, _))) => {
            Some((serial + frac, Some(if iso { "yyyy-mm-dd h:mm" } else { "m/d/yyyy h:mm" })))
        }
        (None, Some((frac, fmt))) => Some((frac, Some(fmt))),
        (None, None) => None,
    }
}

/// (serial, written as ISO).
fn parse_date(d: &str) -> Option<(f64, bool)> {
    let num = |s: &str| -> Option<i64> {
        if s.is_empty() || s.len() > 4 || !s.bytes().all(|b| b.is_ascii_digit()) {
            None
        } else {
            s.parse().ok()
        }
    };
    let (y, m, day, iso) = if let [y, m, dd] = d.split('-').collect::<Vec<_>>()[..] {
        if y.len() != 4 {
            return None;
        }
        (num(y)?, num(m)?, num(dd)?, true)
    } else if let [a, b, c] = d.split('/').collect::<Vec<_>>()[..] {
        use crate::numfmt::DateOrder;
        // Excel reads a typed date in the order of the system's short date, so
        // 3/2/2026 is 2 March in the US and 3 February in the UK. A four-digit
        // year first is year-month-day anywhere.
        let (m, dd, y) = match crate::numfmt::date_order() {
            _ if a.len() == 4 => (b, c, a),
            DateOrder::Mdy => (a, b, c),
            DateOrder::Dmy => (b, a, c),
            DateOrder::Ymd => (b, c, a),
        };
        let year = match y.len() {
            4 => num(y)?,
            // Excel's two-digit-year window: 00-29 is 2000s, 30-99 is 1900s.
            2 => {
                let yy = num(y)?;
                if yy < 30 {
                    2000 + yy
                } else {
                    1900 + yy
                }
            }
            _ => return None,
        };
        (year, num(m)?, num(dd)?, false)
    } else {
        return None;
    };
    if !(1900..=9999).contains(&y) || !(1..=12).contains(&m) {
        return None;
    }
    if day < 1 || day > crate::numfmt::days_in_month(y, m as u32) as i64 {
        return None;
    }
    Some((crate::numfmt::date_serial(y, m as u32, day as u32), iso))
}

/// (fraction of a day, format).
fn parse_time(tp: &str) -> Option<(f64, &'static str)> {
    let upper = tp.to_ascii_uppercase();
    let (clock, meridian) = if let Some(c) = upper.strip_suffix("AM").or_else(|| upper.strip_suffix('A')) {
        (c.trim_end().to_string(), Some(false))
    } else if let Some(c) = upper.strip_suffix("PM").or_else(|| upper.strip_suffix('P')) {
        (c.trim_end().to_string(), Some(true))
    } else {
        (upper.clone(), None)
    };
    let parts: Vec<&str> = clock.split(':').collect();
    if !(2..=3).contains(&parts.len()) || parts.iter().any(|p| p.is_empty() || !p.bytes().all(|b| b.is_ascii_digit())) {
        return None;
    }
    let mut h: u32 = parts[0].parse().ok()?;
    let mi: u32 = parts[1].parse().ok()?;
    let s: u32 = if parts.len() == 3 { parts[2].parse().ok()? } else { 0 };
    if mi > 59 || s > 59 {
        return None;
    }
    match meridian {
        Some(pm) => {
            if !(1..=12).contains(&h) {
                return None;
            }
            h = h % 12 + if pm { 12 } else { 0 };
        }
        None if h > 23 => return None,
        None => {}
    }
    let fmt = match (meridian.is_some(), parts.len() == 3) {
        (true, true) => "h:mm:ss AM/PM",
        (true, false) => "h:mm AM/PM",
        (false, true) => "h:mm:ss",
        (false, false) => "h:mm",
    };
    Some(((h * 3600 + mi * 60 + s) as f64 / 86_400.0, fmt))
}

/// What a typed (non-formula) entry becomes.
pub fn literal(input: &str) -> Value {
    literal_with_format(input).0
}

/// A typed entry's value, and the format Excel would apply because of how it
/// was typed (a %, $, thousands separators, a date or time).
pub fn literal_with_format(input: &str) -> (Value, Option<&'static str>) {
    if let Some(rest) = input.strip_prefix('\'') {
        return (Value::Text(rest.to_string()), None);
    }
    match input.trim().to_ascii_uppercase().as_str() {
        "TRUE" => return (Value::Bool(true), None),
        "FALSE" => return (Value::Bool(false), None),
        _ => {}
    }
    if let Some((n, fmt)) = parse_typed(input) {
        return (Value::Number(n), fmt);
    }
    if let Some(e) = ErrorKind::parse(input.trim()) {
        return (Value::Error(e), None);
    }
    (Value::Text(input.to_string()), None)
}

/// Excel's comparison order: numbers < text < booleans; text compares case-insensitively.
/// An empty cell takes the other side's type (0, "" or FALSE).
pub fn compare(a: &Value, b: &Value) -> Ordering {
    let a2 = empty_as(a, b);
    let b2 = empty_as(b, a);
    match (&a2, &b2) {
        (Value::Number(x), Value::Number(y)) => x.partial_cmp(y).unwrap_or(Ordering::Equal),
        (Value::Text(x), Value::Text(y)) => x.to_lowercase().cmp(&y.to_lowercase()),
        (Value::Bool(x), Value::Bool(y)) => x.cmp(y),
        _ => type_rank(&a2).cmp(&type_rank(&b2)),
    }
}

fn empty_as(v: &Value, other: &Value) -> Value {
    match v {
        Value::Empty => match other {
            Value::Text(_) => Value::Text(String::new()),
            Value::Bool(_) => Value::Bool(false),
            _ => Value::Number(0.0),
        },
        v => v.clone(),
    }
}

fn type_rank(v: &Value) -> u8 {
    match v {
        Value::Number(_) | Value::Empty => 0,
        Value::Text(_) => 1,
        Value::Bool(_) => 2,
        Value::Error(_) => 3,
    }
}
