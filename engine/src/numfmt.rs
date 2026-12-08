//! Excel number format codes: `#,##0.00`, `0%`, `$#,##0;[Red]($#,##0)`,
//! `m/d/yyyy h:mm`, `# ?/?`, `0.00E+00`, `@` and so on.
//!
//! A code has up to four `;`-separated sections: positive, negative, zero,
//! text. Each section is tokenized once ([`NumFmt::parse`]) and rendered per
//! value. Dates are serial day numbers in Excel's 1900 date system, including
//! its deliberate bug that treats 1900 as a leap year (serial 60 is
//! 1900-02-29), which every spreadsheet copies for compatibility; or, for a
//! workbook that says so, in the 1904 system (serial 0 is 1904-01-01).

use crate::format::format_general;
use crate::value::Value;

#[derive(Clone, Debug, PartialEq)]
enum Tok {
    Lit(String),
    /// A digit placeholder: b'0', b'#' or b'?'.
    Digit(u8),
    Point,
    Comma,
    Percent,
    /// `E+`, `e-`: scientific notation, shown in the case written.
    Exp { plus: bool, upper: bool },
    Slash,
    At,
    General,
    Year(usize),
    Month(usize),
    Minute(usize),
    Day(usize),
    Hour(usize),
    Second(usize),
    /// Fractional seconds after `ss`: the number of `0`s in `ss.000`.
    SubSecond(usize),
    /// `AM/PM` (always upper case) or `A/P` (in the case written).
    AmPm { long: bool, lower: bool },
    /// `[h]`, `[mm]`, `[ss]`: elapsed time, not wrapped at a day, padded to
    /// as many digits as letters.
    Elapsed(char, usize),
}

#[derive(Clone, Copy, Debug, PartialEq)]
enum Cmp {
    Lt,
    Le,
    Gt,
    Ge,
    Eq,
    Ne,
}

#[derive(Clone, Debug)]
struct Section {
    toks: Vec<Tok>,
    color: Option<&'static str>,
    cond: Option<(Cmp, f64)>,
    is_date: bool,
}

/// A parsed format code.
#[derive(Clone, Debug)]
pub struct NumFmt {
    sections: Vec<Section>,
    general: bool,
}

/// A value as displayed: its text and, if the format names one, a color.
#[derive(Clone, Debug, PartialEq)]
pub struct Formatted {
    pub text: String,
    pub color: Option<&'static str>,
}

impl Formatted {
    fn plain(text: String) -> Self {
        Formatted { text, color: None }
    }
}

const COLORS: [(&str, &str); 8] = [
    ("black", "black"),
    ("blue", "blue"),
    ("cyan", "cyan"),
    ("green", "green"),
    ("magenta", "magenta"),
    ("red", "red"),
    ("white", "white"),
    ("yellow", "yellow"),
];

impl NumFmt {
    pub fn parse(code: &str) -> NumFmt {
        let trimmed = code.trim();
        if trimmed.is_empty() || trimmed.eq_ignore_ascii_case("general") {
            return NumFmt { sections: Vec::new(), general: true };
        }
        let sections = split_sections(code).into_iter().take(4).map(|s| parse_section(&s)).collect();
        NumFmt { sections, general: false }
    }

    pub fn is_general(&self) -> bool {
        self.general
    }

    /// Whether this format shows dates or times.
    pub fn is_date(&self) -> bool {
        self.sections.first().is_some_and(|s| s.is_date)
    }

    pub fn format(&self, v: &Value) -> Formatted {
        match v {
            Value::Number(n) => self.format_number(*n),
            Value::Text(t) => self.format_text(t),
            v => Formatted::plain(v.display()),
        }
    }

    fn format_text(&self, t: &str) -> Formatted {
        let section = match self.sections.len() {
            4 => Some(&self.sections[3]),
            1 if self.sections[0].toks.contains(&Tok::At) => Some(&self.sections[0]),
            _ => None,
        };
        let Some(sec) = section else { return Formatted::plain(t.to_string()) };
        let mut out = String::new();
        for tok in &sec.toks {
            match tok {
                Tok::At => out.push_str(t),
                Tok::Lit(s) => out.push_str(s),
                _ => {}
            }
        }
        Formatted { text: out, color: sec.color }
    }

    fn format_number(&self, n: f64) -> Formatted {
        if self.general || self.sections.is_empty() {
            return Formatted::plain(format_general(n));
        }
        // A lone conditional section the number doesn't meet: General, as in Excel.
        if let [Section { cond: Some((op, x)), .. }] = self.sections.as_slice() {
            if !compare(*op, n, *x) {
                return Formatted::plain(format_general(n));
            }
        }
        let (sec, value, auto_minus) = self.pick(n);
        let mut text = if sec.is_date {
            render_date(value, &sec.toks)
        } else if sec.toks.iter().all(|t| matches!(t, Tok::Lit(_) | Tok::General | Tok::At))
            && sec.toks.contains(&Tok::General)
        {
            let mut s = String::new();
            for t in &sec.toks {
                match t {
                    Tok::Lit(l) => s.push_str(l),
                    Tok::General => s.push_str(&format_general(value)),
                    _ => {}
                }
            }
            s
        } else {
            render_number(value, &sec.toks)
        };
        if auto_minus && !text.is_empty() {
            text.insert(0, '-');
        }
        Formatted { text, color: sec.color }
    }

    /// Choose a section for a number, and say whether a minus sign must be added.
    fn pick(&self, n: f64) -> (&Section, f64, bool) {
        let s = &self.sections;
        if s[0].cond.is_some() {
            // Conditional sections: first match wins; the last section catches the rest.
            for sec in s.iter().take(2) {
                if let Some((op, x)) = sec.cond {
                    if compare(op, n, x) {
                        return (sec, n.abs(), n < 0.0 && !sec.is_date);
                    }
                }
            }
            let last = s.get(2).or(s.get(1)).unwrap_or(&s[0]);
            return (last, n.abs(), n < 0.0);
        }
        match s.len() {
            1 => (&s[0], if s[0].is_date { n } else { n.abs() }, n < 0.0 && !s[0].is_date),
            2 => {
                if n < 0.0 {
                    (&s[1], n.abs(), false)
                } else {
                    (&s[0], n, false)
                }
            }
            _ => {
                if n > 0.0 {
                    (&s[0], n, false)
                } else if n < 0.0 {
                    (&s[1], n.abs(), false)
                } else {
                    (&s[2], 0.0, false)
                }
            }
        }
    }
}

fn compare(op: Cmp, a: f64, b: f64) -> bool {
    match op {
        Cmp::Lt => a < b,
        Cmp::Le => a <= b,
        Cmp::Gt => a > b,
        Cmp::Ge => a >= b,
        Cmp::Eq => a == b,
        Cmp::Ne => a != b,
    }
}

// ---- Parsing -----------------------------------------------------------

fn split_sections(code: &str) -> Vec<String> {
    let mut out = vec![String::new()];
    let mut chars = code.chars().peekable();
    let (mut quoted, mut bracket) = (false, false);
    while let Some(c) = chars.next() {
        let cur = out.last_mut().expect("section");
        match c {
            '"' if !bracket => {
                quoted = !quoted;
                cur.push(c);
            }
            '\\' if !quoted && !bracket => {
                cur.push(c);
                if let Some(n) = chars.next() {
                    cur.push(n);
                }
            }
            '[' if !quoted => {
                bracket = true;
                cur.push(c);
            }
            ']' if !quoted => {
                bracket = false;
                cur.push(c);
            }
            ';' if !quoted && !bracket => out.push(String::new()),
            c => cur.push(c),
        }
    }
    out
}

fn parse_section(src: &str) -> Section {
    let chars: Vec<char> = src.chars().collect();
    let mut toks = Vec::new();
    let mut color = None;
    let mut cond = None;
    let mut i = 0;
    let lower = |c: char| c.to_ascii_lowercase();
    let run = |i: usize, ch: char| chars[i..].iter().take_while(|c| lower(**c) == ch).count();

    while i < chars.len() {
        let c = chars[i];
        match c {
            '"' => {
                let end = chars[i + 1..].iter().position(|c| *c == '"').map(|p| i + 1 + p).unwrap_or(chars.len());
                toks.push(Tok::Lit(chars[i + 1..end].iter().collect()));
                i = end + 1;
            }
            '\\' => {
                if let Some(n) = chars.get(i + 1) {
                    toks.push(Tok::Lit(n.to_string()));
                }
                i += 2;
            }
            // `_x` leaves the width of x as a space; `*x` repeats x to fill the cell.
            '_' => {
                toks.push(Tok::Lit(" ".into()));
                i += 2;
            }
            '*' => i += 2,
            '[' => {
                let end = chars[i + 1..].iter().position(|c| *c == ']').map(|p| i + 1 + p).unwrap_or(chars.len());
                let inner: String = chars[i + 1..end].iter().collect();
                bracket(&inner, &mut toks, &mut color, &mut cond);
                i = end + 1;
            }
            '0' | '#' | '?' => {
                toks.push(Tok::Digit(c as u8));
                i += 1;
            }
            '.' => {
                // `ss.00`: fractional seconds.
                let zeros = chars[i + 1..].iter().take_while(|c| **c == '0').count();
                if zeros > 0 && matches!(last_time_tok(&toks), Some(Tok::Second(_)) | Some(Tok::Elapsed('s', _))) {
                    toks.push(Tok::SubSecond(zeros));
                    i += 1 + zeros;
                } else {
                    toks.push(Tok::Point);
                    i += 1;
                }
            }
            ',' => {
                toks.push(Tok::Comma);
                i += 1;
            }
            '%' => {
                toks.push(Tok::Percent);
                i += 1;
            }
            '/' => {
                toks.push(Tok::Slash);
                i += 1;
            }
            '@' => {
                toks.push(Tok::At);
                i += 1;
            }
            'E' | 'e' if matches!(chars.get(i + 1), Some('+') | Some('-')) => {
                toks.push(Tok::Exp { plus: chars[i + 1] == '+', upper: c == 'E' });
                i += 2;
            }
            _ => {
                let rest: String = chars[i..].iter().collect::<String>().to_ascii_lowercase();
                if rest.starts_with("general") {
                    toks.push(Tok::General);
                    i += 7;
                } else if rest.starts_with("am/pm") {
                    toks.push(Tok::AmPm { long: true, lower: false });
                    i += 5;
                } else if rest.starts_with("a/p") {
                    toks.push(Tok::AmPm { long: false, lower: c == 'a' });
                    i += 3;
                } else {
                    let n = run(i, lower(c));
                    let tok = match lower(c) {
                        'y' => Some(Tok::Year(n)),
                        'm' => Some(Tok::Month(n)),
                        'd' => Some(Tok::Day(n)),
                        'h' => Some(Tok::Hour(n)),
                        's' => Some(Tok::Second(n)),
                        _ => None,
                    };
                    match tok {
                        Some(t) => {
                            toks.push(t);
                            i += n;
                        }
                        None => {
                            toks.push(Tok::Lit(c.to_string()));
                            i += 1;
                        }
                    }
                }
            }
        }
    }

    let is_date = toks.iter().any(|t| {
        matches!(
            t,
            Tok::Year(_) | Tok::Month(_) | Tok::Day(_) | Tok::Hour(_) | Tok::Second(_) | Tok::Elapsed(..) | Tok::AmPm { .. }
        )
    });
    if is_date {
        resolve_minutes(&mut toks);
        // In dates, number punctuation is just text.
        for t in toks.iter_mut() {
            let lit = match t {
                Tok::Point => ".",
                Tok::Comma => ",",
                Tok::Slash => "/",
                Tok::Percent => "%",
                Tok::Digit(b) => {
                    *t = Tok::Lit((*b as char).to_string());
                    continue;
                }
                _ => continue,
            };
            *t = Tok::Lit(lit.into());
        }
    }
    Section { toks, color, cond, is_date }
}

fn last_time_tok(toks: &[Tok]) -> Option<&Tok> {
    toks.iter().rev().find(|t| !matches!(t, Tok::Lit(_)))
}

fn bracket(inner: &str, toks: &mut Vec<Tok>, color: &mut Option<&'static str>, cond: &mut Option<(Cmp, f64)>) {
    let lower = inner.to_ascii_lowercase();
    if let Some((_, c)) = COLORS.iter().find(|(name, _)| *name == lower) {
        *color = Some(c);
    } else if let Some(cur) = inner.strip_prefix('$') {
        // [$€-407]: a currency symbol, then a locale id.
        let symbol = cur.split('-').next().unwrap_or("");
        if !symbol.is_empty() {
            toks.push(Tok::Lit(symbol.to_string()));
        }
    } else if !lower.is_empty() && lower.chars().all(|c| c == 'h') {
        toks.push(Tok::Elapsed('h', lower.len()));
    } else if !lower.is_empty() && lower.chars().all(|c| c == 'm') {
        toks.push(Tok::Elapsed('m', lower.len()));
    } else if !lower.is_empty() && lower.chars().all(|c| c == 's') {
        toks.push(Tok::Elapsed('s', lower.len()));
    } else {
        for (op, cmp) in [("<=", Cmp::Le), (">=", Cmp::Ge), ("<>", Cmp::Ne), ("<", Cmp::Lt), (">", Cmp::Gt), ("=", Cmp::Eq)] {
            if let Some(n) = inner.strip_prefix(op).and_then(|x| x.trim().parse::<f64>().ok()) {
                *cond = Some((cmp, n));
                return;
            }
        }
        // Anything else ([DBNum1], [$-409] locales…) doesn't change our output.
    }
}

/// `m` means minutes right after an hour or a second (`s:m`), or right
/// before a second; after a second and before a day or year, it's a month.
fn resolve_minutes(toks: &mut [Tok]) {
    // Neighbours are the date and time parts; literals and punctuation (`/` is still a Slash here) don't count.
    let time_idx: Vec<usize> = (0..toks.len())
        .filter(|&i| {
            matches!(toks[i], Tok::Year(_) | Tok::Month(_) | Tok::Day(_) | Tok::Hour(_) | Tok::Second(_) | Tok::Elapsed(..) | Tok::AmPm { .. })
        })
        .collect();
    for (k, &i) in time_idx.iter().enumerate() {
        if let Tok::Month(n) = toks[i] {
            if n > 2 {
                continue;
            }
            let prev = |p: fn(&Tok) -> bool| k > 0 && p(&toks[time_idx[k - 1]]);
            let next = |p: fn(&Tok) -> bool| time_idx.get(k + 1).is_some_and(|&j| p(&toks[j]));
            let after_hour = prev(|t| matches!(t, Tok::Hour(_) | Tok::Elapsed('h', _)));
            let after_second = prev(|t| matches!(t, Tok::Second(_) | Tok::Elapsed('s', _))) && !next(|t| matches!(t, Tok::Day(_) | Tok::Year(_)));
            let before_second = next(|t| matches!(t, Tok::Second(_) | Tok::Elapsed('s', _)));
            if after_hour || after_second || before_second {
                toks[i] = Tok::Minute(n);
            }
        }
    }
}

// ---- Numbers -----------------------------------------------------------

/// Round as Excel shows numbers: to 15 significant digits first, then to
/// `decimals` places, halves away from zero. Returns the digits of
/// `|v| * 10^decimals` as an integer string.
fn scaled_digits(v: f64, decimals: usize) -> String {
    let fifteen = |x: f64| format!("{:.14e}", x).parse::<f64>().unwrap_or(x);
    let scaled = fifteen(fifteen(v.abs()) * 10f64.powi(decimals as i32)).round();
    format!("{:.0}", scaled)
}

fn render_number(mut v: f64, toks: &[Tok]) -> String {
    if toks.contains(&Tok::Slash) && toks.iter().any(|t| matches!(t, Tok::Digit(_))) {
        return render_fraction(v, toks);
    }
    // A comma before any digit placeholder (`,0`) is just a comma.
    let first = toks.iter().position(|t| matches!(t, Tok::Digit(_))).unwrap_or(toks.len());
    let owned: Vec<Tok>;
    let toks = if toks[..first].contains(&Tok::Comma) {
        owned = toks.iter().enumerate().map(|(i, t)| if i < first && *t == Tok::Comma { Tok::Lit(",".into()) } else { t.clone() }).collect();
        &owned[..]
    } else {
        toks
    };
    let exp_at = toks.iter().position(|t| matches!(t, Tok::Exp { .. }));
    let body_end = exp_at.unwrap_or(toks.len());
    let point_at = toks[..body_end].iter().position(|t| *t == Tok::Point);
    let int_end = point_at.unwrap_or(body_end);

    // Commas between integer digits group thousands; commas after the number's
    // last digit placeholder (`#,##0,` or `0.0,,`), or after the integer
    // part's last one (`0,.0`), each divide by 1000.
    let first_int_digit = toks[..int_end].iter().position(|t| matches!(t, Tok::Digit(_)));
    let last_int_digit = toks[..int_end].iter().rposition(|t| matches!(t, Tok::Digit(_)));
    let last_digit = toks[..body_end].iter().rposition(|t| matches!(t, Tok::Digit(_)));
    let mut thousands = false;
    let mut scale = 0;
    for (i, t) in toks[..body_end].iter().enumerate() {
        if *t != Tok::Comma {
            continue;
        }
        if matches!(last_digit, Some(l) if i > l) || matches!(last_int_digit, Some(l) if i > l && i < int_end) {
            scale += 1;
        } else if matches!((first_int_digit, last_int_digit), (Some(f), Some(l)) if i > f && i < l) {
            thousands = true;
        }
    }
    v /= 1000f64.powi(scale);
    v *= 100f64.powi(toks.iter().filter(|t| **t == Tok::Percent).count() as i32);

    let decimals = point_at.map_or(0, |p| toks[p + 1..body_end].iter().filter(|t| matches!(t, Tok::Digit(_))).count());
    let int_placeholders = toks[..int_end].iter().filter(|t| matches!(t, Tok::Digit(_))).count();

    let mut exponent = 0i32;
    if let Some(e) = exp_at {
        if v != 0.0 {
            let engineering = int_placeholders > 1 && toks[..int_end].contains(&Tok::Digit(b'#'));
            let mag = v.log10().floor() as i32;
            exponent = if engineering {
                mag.div_euclid(int_placeholders as i32) * int_placeholders as i32
            } else {
                mag - (int_placeholders.max(1) as i32 - 1)
            };
            let mut m = v / 10f64.powi(exponent);
            // Rounding can carry the mantissa up a power of ten (9.999 → 10.00).
            let limit = 10f64.powi(if engineering { int_placeholders as i32 } else { int_placeholders.max(1) as i32 });
            let shown: f64 = scaled_digits(m, decimals).parse::<f64>().unwrap_or(0.0) / 10f64.powi(decimals as i32);
            if shown >= limit {
                let step = if engineering { int_placeholders as i32 } else { 1 };
                exponent += step;
                m = v / 10f64.powi(exponent);
            }
            v = m;
        }
        let _ = e;
    }

    let digits = scaled_digits(v, decimals);
    let (int_digits, frac_digits) = if decimals > 0 {
        let padded = format!("{:0>width$}", digits, width = decimals + 1);
        let (a, b) = padded.split_at(padded.len() - decimals);
        (a.to_string(), b.to_string())
    } else {
        (digits, String::new())
    };
    let int_digits = if int_digits.trim_start_matches('0').is_empty() { String::new() } else { int_digits };

    let mut out = render_int(&toks[..int_end], &int_digits, thousands);
    if let Some(p) = point_at {
        out.push_str(&render_frac(&toks[p..body_end], &frac_digits));
    }
    if let Some(e) = exp_at {
        let Tok::Exp { plus, upper } = toks[e] else { unreachable!() };
        out.push(if upper { 'E' } else { 'e' });
        if exponent < 0 {
            out.push('-');
        } else if plus {
            out.push('+');
        }
        let width = toks[e + 1..].iter().filter(|t| matches!(t, Tok::Digit(_))).count();
        out.push_str(&format!("{:0>width$}", exponent.abs(), width = width));
        for t in &toks[e + 1..] {
            if let Tok::Lit(s) = t {
                out.push_str(s);
            }
        }
    }
    out
}

/// Fill integer placeholders right to left. The leftmost placeholder takes any
/// digits left over; `0` pads with zeros, `?` with spaces, `#` with nothing.
fn render_int(toks: &[Tok], digits: &str, thousands: bool) -> String {
    let mut digits: Vec<char> = digits.chars().collect();
    let leftmost = toks.iter().position(|t| matches!(t, Tok::Digit(_)));
    let mut pieces: Vec<String> = Vec::new();
    let mut emitted = 0usize;
    let mut push_digit = |pieces: &mut Vec<String>, d: char| {
        if thousands && emitted > 0 && emitted.is_multiple_of(3) {
            pieces.push(",".into());
        }
        pieces.push(d.to_string());
        emitted += 1;
    };
    for (i, t) in toks.iter().enumerate().rev() {
        match t {
            Tok::Digit(kind) => {
                if Some(i) == leftmost {
                    if digits.is_empty() {
                        match kind {
                            b'0' => push_digit(&mut pieces, '0'),
                            b'?' => pieces.push(" ".into()),
                            _ => {}
                        }
                    }
                    while let Some(d) = digits.pop() {
                        push_digit(&mut pieces, d);
                    }
                } else if let Some(d) = digits.pop() {
                    push_digit(&mut pieces, d);
                } else {
                    match kind {
                        b'0' => push_digit(&mut pieces, '0'),
                        b'?' => pieces.push(" ".into()),
                        _ => {}
                    }
                }
            }
            Tok::Lit(s) => pieces.push(s.clone()),
            Tok::Percent => pieces.push("%".into()),
            _ => {}
        }
    }
    pieces.reverse();
    pieces.concat()
}

/// Decimal places left to right. Trailing zeros under `#` vanish and under `?` become spaces.
fn render_frac(toks: &[Tok], digits: &str) -> String {
    let digits: Vec<char> = digits.chars().collect();
    let places: Vec<usize> = (0..toks.len()).filter(|&i| matches!(toks[i], Tok::Digit(_))).collect();
    let mut keep = places.len();
    while keep > 0 {
        let Tok::Digit(kind) = toks[places[keep - 1]] else { break };
        if kind == b'0' || digits.get(keep - 1) != Some(&'0') {
            break;
        }
        keep -= 1;
    }
    let mut out = String::new();
    let mut k = 0;
    for t in toks {
        match t {
            Tok::Point => out.push('.'),
            Tok::Digit(kind) => {
                if k < keep {
                    out.push(*digits.get(k).unwrap_or(&'0'));
                } else if *kind == b'?' {
                    out.push(' ');
                }
                k += 1;
            }
            Tok::Lit(s) => out.push_str(s),
            Tok::Percent => out.push('%'),
            _ => {}
        }
    }
    out
}

/// `# ?/?`, `?/8`, `# ??/??`: a whole part (if the format has one) and the
/// closest fraction with the denominator's number of digits, or a fixed one.
fn render_fraction(v: f64, toks: &[Tok]) -> String {
    let slash = toks.iter().position(|t| *t == Tok::Slash).expect("slash");
    // Numerator: the digit run just before the slash.
    let mut num_start = slash;
    while num_start > 0 && matches!(toks[num_start - 1], Tok::Digit(_)) {
        num_start -= 1;
    }
    let whole_toks = &toks[..num_start];
    let has_whole = whole_toks.iter().any(|t| matches!(t, Tok::Digit(_)));
    let num_width = slash - num_start;
    let after = &toks[slash + 1..];
    let den_digits = after.iter().take_while(|t| matches!(t, Tok::Digit(_))).count();
    let fixed: Option<u64> = if den_digits == 0 {
        let s: String = after
            .iter()
            .map_while(|t| match t {
                Tok::Lit(s) if s.chars().all(|c| c.is_ascii_digit()) => Some(s.clone()),
                _ => None,
            })
            .collect();
        s.parse().ok().filter(|d| *d > 0)
    } else {
        None
    };

    let (mut whole, frac) = if has_whole { (v.trunc(), v.fract()) } else { (0.0, v) };
    let (mut n, d) = match fixed {
        Some(d) => ((frac * d as f64).round() as u64, d),
        None => {
            let max_d = 10u64.pow(den_digits.max(1) as u32) - 1;
            let mut best = (frac.round() as u64, 1u64);
            let mut err = (frac - best.0 as f64).abs();
            for d in 1..=max_d {
                let n = (frac * d as f64).round();
                let e = (frac - n / d as f64).abs();
                if e < err - 1e-12 {
                    best = (n as u64, d);
                    err = e;
                }
            }
            best
        }
    };
    if has_whole && n == d {
        whole += 1.0;
        n = 0;
    }

    let mut out = if has_whole {
        let digits = if whole == 0.0 { String::new() } else { format!("{:.0}", whole) };
        render_int(whole_toks, &digits, false)
    } else {
        String::new()
    };
    let den_width = den_digits.max(fixed.map_or(0, |d| d.to_string().len()));
    if n == 0 && has_whole {
        // Nothing left over: blanks where the fraction would be.
        out.push_str(&" ".repeat(num_width + 1 + den_width));
    } else {
        out.push_str(&format!("{:>w$}/", n, w = num_width));
        let den = d.to_string();
        out.push_str(&format!("{:<w$}", den, w = den_width));
    }
    for t in after.iter().skip(if fixed.is_some() { 1 } else { den_digits }) {
        if let Tok::Lit(s) = t {
            out.push_str(s);
        }
    }
    out
}

// ---- Dates -------------------------------------------------------------

const MONTHS: [&str; 12] =
    ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"];
const DAYS: [&str; 7] = ["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"];
/// Largest serial Excel shows as a date: 9999-12-31.
const MAX_SERIAL: f64 = 2_958_465.999_999;

/// Days since 1970-01-01 to (year, month, day). Howard Hinnant's algorithm.
fn civil_from_days(z: i64) -> (i64, u32, u32) {
    let z = z + 719_468;
    let era = z.div_euclid(146_097);
    let doe = z.rem_euclid(146_097);
    let yoe = (doe - doe / 1460 + doe / 36_524 - doe / 146_096) / 365;
    let doy = doe - (365 * yoe + yoe / 4 - yoe / 100);
    let mp = (5 * doy + 2) / 153;
    let d = (doy - (153 * mp + 2) / 5 + 1) as u32;
    let m = if mp < 10 { mp + 3 } else { mp - 9 } as u32;
    (yoe + era * 400 + i64::from(m <= 2), m, d)
}

fn days_from_civil(y: i64, m: u32, d: u32) -> i64 {
    let y = if m <= 2 { y - 1 } else { y };
    let era = y.div_euclid(400);
    let yoe = y.rem_euclid(400);
    let mp = (m as i64 + 9) % 12;
    let doy = (153 * mp + 2) / 5 + d as i64 - 1;
    let doe = yoe * 365 + yoe / 4 - yoe / 100 + doy;
    era * 146_097 + doe - 719_468
}

/// 1899-12-30, from which serials count for dates from 1900-03-01 on.
fn epoch() -> i64 {
    days_from_civil(1899, 12, 30)
}

thread_local! {
    /// Whether the open workbook counts days from 1904-01-01 (old Mac Excel's
    /// date system, a workbook setting) rather than 1900. One workbook is open
    /// at a time; `Workbook::set_date1904` keeps this in step with it.
    static DATE1904: std::cell::Cell<bool> = const { std::cell::Cell::new(false) };
}

/// Days between the two systems' serials for the same date.
pub const DAYS_1900_TO_1904: f64 = 1462.0;

pub(crate) fn set_date1904(on: bool) {
    DATE1904.with(|d| d.set(on));
}

pub fn date1904() -> bool {
    DATE1904.with(|d| d.get())
}

/// Excel serial day for a date, in the open workbook's date system.
pub fn date_serial(y: i64, m: u32, d: u32) -> f64 {
    if date1904() {
        return (days_from_civil(y, m, d) - days_from_civil(1904, 1, 1)) as f64;
    }
    let s = days_from_civil(y, m, d) - epoch();
    (if s < 61 { s - 1 } else { s }) as f64
}

/// The day of the week of a serial day, 0 for Sunday. In the 1900 system
/// serial 1 is a Sunday, the phantom 1900-02-29 making everything before
/// March 1900 one day off from reality; 1904-01-01 (serial 0) was a Friday.
pub fn weekday(day: i64) -> i64 {
    (day + if date1904() { 5 } else { 6 }).rem_euclid(7)
}

/// (year, month, day) for an Excel serial day, including the phantom 1900-02-29.
pub fn serial_date(day: i64) -> (i64, u32, u32) {
    if date1904() {
        return civil_from_days(days_from_civil(1904, 1, 1) + day);
    }
    match day {
        60 => (1900, 2, 29),
        0 => (1900, 1, 0),
        d if d < 60 => civil_from_days(epoch() + d + 1),
        d => civil_from_days(epoch() + d),
    }
}

pub fn days_in_month(y: i64, m: u32) -> u32 {
    match m {
        2 if (y % 4 == 0 && y % 100 != 0) || y % 400 == 0 => 29,
        2 => 28,
        4 | 6 | 9 | 11 => 30,
        _ => 31,
    }
}

fn render_date(v: f64, toks: &[Tok]) -> String {
    let elapsed = |u: char| toks.iter().find_map(|t| matches!(t, Tok::Elapsed(c, _) if *c == u).then_some(()));
    // A negative duration keeps its sign; a negative date can't be shown.
    if v < 0.0 && toks.iter().any(|t| matches!(t, Tok::Elapsed(..))) {
        return format!("-{}", render_date(-v, toks));
    }
    if !(0.0..=MAX_SERIAL).contains(&v) {
        return "#".repeat(11);
    }
    let sub = toks.iter().find_map(|t| if let Tok::SubSecond(n) = t { Some(*n) } else { None }).unwrap_or(0);
    // Round to the smallest unit shown (whole seconds unless fractions are).
    let unit = 10f64.powi(sub as i32);
    let total = (v * 86_400.0 * unit).round();
    let day = (total / (86_400.0 * unit)).floor();
    let in_day = total - day * 86_400.0 * unit;
    let secs_in_day = (in_day / unit).floor() as i64;
    let frac_units = (in_day - secs_in_day as f64 * unit).round() as i64;
    let (h, mi, s) = (secs_in_day / 3600, secs_in_day / 60 % 60, secs_in_day % 60);
    let (y, mo, d) = serial_date(day as i64);
    let weekday = weekday(day as i64) as usize;
    let twelve = toks.iter().any(|t| matches!(t, Tok::AmPm { .. }));
    let total_secs = (total / unit).floor() as i64;

    let mut out = String::new();
    for t in toks {
        match t {
            Tok::Lit(s) => out.push_str(s),
            Tok::Year(n) => {
                if *n <= 2 {
                    out.push_str(&format!("{:02}", y.rem_euclid(100)));
                } else {
                    out.push_str(&format!("{:04}", y));
                }
            }
            Tok::Month(n) => match n {
                1 => out.push_str(&mo.to_string()),
                2 => out.push_str(&format!("{mo:02}")),
                3 => out.push_str(&MONTHS[mo as usize - 1][..3]),
                5 => out.push_str(&MONTHS[mo as usize - 1][..1]),
                _ => out.push_str(MONTHS[mo as usize - 1]),
            },
            Tok::Day(n) => match n {
                1 => out.push_str(&d.to_string()),
                2 => out.push_str(&format!("{d:02}")),
                3 => out.push_str(&DAYS[weekday][..3]),
                _ => out.push_str(DAYS[weekday]),
            },
            // Beside `[h]`, a plain `h` counts elapsed hours too (and so on), as in Excel.
            Tok::Hour(n) if elapsed('h').is_some() => out.push_str(&pad(total_secs / 3600, (*n).min(2))),
            Tok::Minute(n) if elapsed('m').is_some() => out.push_str(&pad(total_secs / 60, (*n).min(2))),
            Tok::Second(n) if elapsed('s').is_some() => out.push_str(&pad(total_secs, (*n).min(2))),
            Tok::Hour(n) => {
                let hh = if twelve { (h + 11) % 12 + 1 } else { h };
                out.push_str(&if *n >= 2 { format!("{hh:02}") } else { hh.to_string() });
            }
            Tok::Minute(n) => out.push_str(&if *n >= 2 { format!("{mi:02}") } else { mi.to_string() }),
            Tok::Second(n) => out.push_str(&if *n >= 2 { format!("{s:02}") } else { s.to_string() }),
            Tok::SubSecond(n) => out.push_str(&format!(".{:0>w$}", frac_units, w = *n)),
            Tok::AmPm { long, lower } => {
                let pm = h >= 12;
                out.push_str(match (long, pm, lower) {
                    (true, false, _) => "AM",
                    (true, true, _) => "PM",
                    (false, false, false) => "A",
                    (false, true, false) => "P",
                    (false, false, true) => "a",
                    (false, true, true) => "p",
                });
            }
            Tok::Elapsed('h', n) => out.push_str(&pad(total_secs / 3600, *n)),
            Tok::Elapsed('m', n) => out.push_str(&pad(total_secs / 60, *n)),
            Tok::Elapsed(_, n) => out.push_str(&pad(total_secs, *n)),
            Tok::General => out.push_str(&format_general(v)),
            _ => {}
        }
    }
    out
}

/// A count with at least `width` digits.
fn pad(n: i64, width: usize) -> String {
    format!("{n:0>width$}")
}

/// The format codes Excel builds in, by `numFmtId` (en-US).
pub fn builtin(id: u32) -> Option<&'static str> {
    Some(match id {
        0 => "General",
        1 => "0",
        2 => "0.00",
        3 => "#,##0",
        4 => "#,##0.00",
        5 => "$#,##0_);($#,##0)",
        6 => "$#,##0_);[Red]($#,##0)",
        7 => "$#,##0.00_);($#,##0.00)",
        8 => "$#,##0.00_);[Red]($#,##0.00)",
        9 => "0%",
        10 => "0.00%",
        11 => "0.00E+00",
        12 => "# ?/?",
        13 => "# ??/??",
        14 => "m/d/yyyy",
        15 => "d-mmm-yy",
        16 => "d-mmm",
        17 => "mmm-yy",
        18 => "h:mm AM/PM",
        19 => "h:mm:ss AM/PM",
        20 => "h:mm",
        21 => "h:mm:ss",
        22 => "m/d/yyyy h:mm",
        37 => "#,##0 ;(#,##0)",
        38 => "#,##0 ;[Red](#,##0)",
        39 => "#,##0.00;(#,##0.00)",
        40 => "#,##0.00;[Red](#,##0.00)",
        45 => "mm:ss",
        46 => "[h]:mm:ss",
        47 => "mmss.0",
        48 => "##0.0E+0",
        49 => "@",
        _ => return None,
    })
}

// ---- The viewer's short date ----------------------------------------------

/// The order a short date puts its parts in.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum DateOrder {
    /// 11/17/2026 (United States).
    Mdy,
    /// 17/11/2026 (United Kingdom and most of the world).
    Dmy,
    /// 2026/11/17 (Japan, China, Korea, Sweden…).
    Ymd,
}

/// Built-in formats 14 and 22 don't name an order: Excel shows them with the
/// operating system's short date, so one file shows 11/17/2026 in New York
/// and 17/11/2026 in London. These say which of the two a code is.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum SystemDate {
    /// Built-in 14, the short date.
    Date,
    /// Built-in 22, the short date and a 24-hour time.
    DateTime,
}

impl SystemDate {
    /// Whether a cell's format code is one of these. Codes are stored as
    /// built-in 14 and 22's US spelling (what import reads them as, what typed
    /// dates get, and what export maps back to the ids). Like Excel for the
    /// US, which saves a custom `m/d/yyyy` as built-in 14, that spelling always
    /// means the system's date. `TEXT(A1, "m/d/yyyy")` is a different matter:
    /// a format typed into a formula means exactly what it says.
    pub fn of(code: &str) -> Option<SystemDate> {
        if Some(code) == builtin(14) {
            Some(SystemDate::Date)
        } else if Some(code) == builtin(22) {
            Some(SystemDate::DateTime)
        } else {
            None
        }
    }

    /// The value as this format shows it on the viewer's system.
    pub fn format(self, v: &Value) -> Formatted {
        SYSTEM.with(|s| {
            let s = s.borrow();
            match self {
                SystemDate::Date => s.date.format(v),
                SystemDate::DateTime => s.date_time.format(v),
            }
        })
    }
}

struct SystemDates {
    code: String,
    order: DateOrder,
    date: NumFmt,
    date_time: NumFmt,
}

impl SystemDates {
    fn new(code: &str, order: DateOrder) -> Self {
        SystemDates {
            code: code.to_string(),
            order,
            date: NumFmt::parse(code),
            // Excel's 22 is the short date and then `h:mm`, whatever the locale.
            date_time: NumFmt::parse(&format!("{code} h:mm")),
        }
    }
}

thread_local! {
    /// Set once by the browser at startup (WebAssembly is single-threaded);
    /// each test thread has its own, starting as Excel's US default.
    static SYSTEM: std::cell::RefCell<SystemDates> = std::cell::RefCell::new(SystemDates::new("m/d/yyyy", DateOrder::Mdy));
}

/// Use `code` (such as `dd/mm/yyyy`) as the viewer's short date: built-in
/// formats 14 and 22 show through it, and typed dates are read in its order.
/// Returns false, changing nothing, unless it's a date code with a day, a
/// month and a year.
pub fn set_short_date(code: &str) -> bool {
    let Some(order) = date_order_of(code) else { return false };
    SYSTEM.with(|s| *s.borrow_mut() = SystemDates::new(code, order));
    true
}

/// The viewer's short date code.
pub fn short_date() -> String {
    SYSTEM.with(|s| s.borrow().code.clone())
}

/// The order typed dates are read in.
pub fn date_order() -> DateOrder {
    SYSTEM.with(|s| s.borrow().order)
}

/// The order of day, month and year in a date code, if it has exactly one of
/// each and nothing but date parts and literals.
fn date_order_of(code: &str) -> Option<DateOrder> {
    let f = NumFmt::parse(code);
    if f.general || f.sections.len() != 1 || !f.is_date() {
        return None;
    }
    let mut seen = Vec::new();
    for t in &f.sections[0].toks {
        match t {
            Tok::Day(n) if *n <= 2 => seen.push('d'),
            Tok::Month(n) if *n <= 2 => seen.push('m'),
            Tok::Year(_) => seen.push('y'),
            Tok::Lit(_) | Tok::Slash => {}
            _ => return None,
        }
    }
    match seen[..] {
        ['m', 'd', 'y'] => Some(DateOrder::Mdy),
        ['d', 'm', 'y'] => Some(DateOrder::Dmy),
        ['y', 'm', 'd'] => Some(DateOrder::Ymd),
        _ => None,
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    fn f(v: f64, code: &str) -> String {
        NumFmt::parse(code).format(&Value::Number(v)).text
    }

    #[test]
    fn codes_from_excel_files_that_used_to_show_differently() {
        let pi_days = 271_433.0 / 86_400.0; // 75:23:53 elapsed
        assert_eq!(f(pi_days, "[hh]:mm:ss"), "75:23:53");
        assert_eq!(f(0.0854629629629, "[hh]:mm:ss.0"), "02:03:04.0");
        assert_eq!(f(0.0, "[mm]:ss"), "00:00");
        assert_eq!(f(pi_days, "[h]\" [yes, \"h\"]\""), "75 [yes, 75]");
        assert_eq!(f(pi_days, "s:m\" @ hour \"[hh]"), "53:23 @ hour 75");
        assert_eq!(f(-0.0854629629629, "[h]:mm:ss"), "-2:03:04");
        assert_eq!(f(0.6, "h a/p"), "2 p");
        assert_eq!(f(0.6, "h A/P"), "2 P");
        assert_eq!(f(0.6, "h am/pm"), "2 PM");
        // A month after seconds when a date follows: `ss mm/dd`.
        assert_eq!(f(45000.5, "hh:mm:ss mm/dd"), "12:00:00 03/15");
        // A lone condition the number fails: General.
        assert_eq!(f(10.0, "[<10]#\" Wow\""), "10");
        assert_eq!(f(9.0, "[<10]#\" Wow\""), "9 Wow");
        assert_eq!(f(123456.789, "0.0e+0"), "1.2e+5");
        assert_eq!(f(123456.789, "##0.0E+0"), "123.5E+3");
        assert_eq!(f(1234567.0, ",0"), ",1234567");
        assert_eq!(f(1234567.0, "0,.0"), "1234.6");
        assert_eq!(f(1234567.0, "0.0,,\"M\""), "1.2M");
    }

    #[test]
    fn dates_counting_from_1904() {
        set_date1904(true);
        let shown = [f(0.0, "yyyy-mm-dd dddd"), f(1462.0, "d mmm yyyy"), f(35000.75, "yyyy-mm-dd hh:mm")];
        let serial = date_serial(1904, 1, 2);
        set_date1904(false);
        assert_eq!(shown, ["1904-01-01 Friday", "2 Jan 1908", "1999-10-29 18:00"]);
        assert_eq!(serial, 1.0);
    }

    #[test]
    fn decimals_thousands_and_percent() {
        assert_eq!(f(1234.567, "#,##0.00"), "1,234.57");
        assert_eq!(f(1234567.891, "#,##0"), "1,234,568");
        assert_eq!(f(1.005, "0.00"), "1.01"); // 15-digit rounding, as Excel
        assert_eq!(f(0.5, "0%"), "50%");
        assert_eq!(f(0.125, "0.0%"), "12.5%");
        assert_eq!(f(5.0, "000"), "005");
        assert_eq!(f(0.5, "#.00"), ".50");
        assert_eq!(f(5.0, "#.#"), "5.");
        assert_eq!(f(1.5, "0.0#"), "1.5");
        assert_eq!(f(1.25, "0.0#"), "1.25");
        assert_eq!(f(1.5, "0.??"), "1.5 ");
        assert_eq!(f(0.0, "#,##0"), "0");
        assert_eq!(f(-7.0, "0"), "-7");
    }

    #[test]
    fn scaling_by_trailing_commas() {
        assert_eq!(f(1234567.0, "#,##0,"), "1,235");
        assert_eq!(f(1234567.0, "0.0,,\"M\""), "1.2M");
    }

    #[test]
    fn sections_colors_and_literals() {
        let accounting = "#,##0.00;[Red](#,##0.00)";
        assert_eq!(f(-1234.5, accounting), "(1,234.50)");
        assert_eq!(NumFmt::parse(accounting).format(&Value::Number(-1.0)).color, Some("red"));
        assert_eq!(NumFmt::parse(accounting).format(&Value::Number(1.0)).color, None);
        assert_eq!(f(0.0, "#,##0;-#,##0;\"zero\""), "zero");
        assert_eq!(f(5.0, "0\\ \"kg\""), "5 kg");
        assert_eq!(f(5.0, "#,##0_)"), "5 ");
        assert_eq!(f(5551234.0, "000-0000"), "555-1234");
        assert_eq!(f(1234.567, "[$€-407]#,##0.00"), "€1,234.57");
        assert_eq!(f(1234.5, "$#,##0.00_);($#,##0.00)"), "$1,234.50 ");
        assert_eq!(f(-1234.5, "$#,##0.00_);($#,##0.00)"), "($1,234.50)");
        assert_eq!(f(1500.0, "[>=1000]0.0,\"K\";0"), "1.5K");
        assert_eq!(f(500.0, "[>=1000]0.0,\"K\";0"), "500");
        assert_eq!(f(3.0, "0;;"), "3");
        assert_eq!(f(0.0, "0;;"), "");
    }

    #[test]
    fn scientific() {
        assert_eq!(f(12345.678, "0.00E+00"), "1.23E+04");
        assert_eq!(f(0.000123, "0.00E+00"), "1.23E-04");
        assert_eq!(f(9.999, "0.00E+00"), "1.00E+01");
        assert_eq!(f(12345.0, "##0.0E+0"), "12.3E+3");
    }

    #[test]
    fn fractions() {
        assert_eq!(f(1.5, "# ?/?"), "1 1/2");
        assert_eq!(f(0.75, "# ?/?").trim(), "3/4");
        assert_eq!(f(2.0, "# ?/?").trim(), "2");
        assert_eq!(f(0.3333, "# ??/??").trim(), "1/3");
        assert_eq!(f(1.375, "# ?/8"), "1 3/8");
        assert_eq!(f(1.5, "?/?"), "3/2");
    }

    #[test]
    fn dates_and_times() {
        let d = 46343.0; // 2026-11-17, a Tuesday
        assert_eq!(f(d, "yyyy-mm-dd"), "2026-11-17");
        assert_eq!(f(d, "m/d/yyyy"), "11/17/2026");
        assert_eq!(f(d, "d-mmm-yy"), "17-Nov-26");
        assert_eq!(f(d, "dddd, mmmm d, yyyy"), "Tuesday, November 17, 2026");
        assert_eq!(f(d, "mmmmm"), "N");
        assert_eq!(f(1.0, "yyyy-mm-dd"), "1900-01-01");
        assert_eq!(f(60.0, "yyyy-mm-dd"), "1900-02-29"); // Excel's phantom leap day
        assert_eq!(f(61.0, "yyyy-mm-dd"), "1900-03-01");
        assert_eq!(f(0.5, "h:mm AM/PM"), "12:00 PM");
        assert_eq!(f(0.0, "h:mm AM/PM"), "12:00 AM");
        assert_eq!(f(0.75, "h:mm"), "18:00");
        assert_eq!(f(1.25, "[h]:mm"), "30:00");
        assert_eq!(f(1.0 / 86_400.0, "h:mm:ss"), "0:00:01");
        assert_eq!(f(d + 14.5 / 24.0, "m/d/yyyy h:mm"), "11/17/2026 14:30");
        assert_eq!(f(0.5 + 0.25 / 86_400.0, "hh:mm:ss.00"), "12:00:00.25");
        assert_eq!(f(-1.0, "m/d/yyyy"), "###########");
    }

    #[test]
    fn date_serials_round_trip() {
        assert_eq!(date_serial(2026, 11, 17), 46343.0);
        assert_eq!(date_serial(1900, 1, 1), 1.0);
        assert_eq!(date_serial(1900, 3, 1), 61.0);
        for s in [1, 59, 61, 365, 46343, 2_958_465] {
            let (y, m, d) = serial_date(s);
            assert_eq!(date_serial(y, m, d), s as f64, "serial {s}");
        }
    }

    #[test]
    fn text_and_general() {
        let t = |s: &str, code: &str| NumFmt::parse(code).format(&Value::Text(s.into())).text;
        assert_eq!(t("abc", "@"), "abc");
        assert_eq!(t("abc", "0;0;0;\"[\"@\"]\""), "[abc]");
        assert_eq!(t("abc", "0.00"), "abc");
        assert_eq!(f(1234.5, "General"), "1234.5");
        assert_eq!(f(-3.0, "General;(General)"), "(3)");
        assert_eq!(NumFmt::parse("0.00").format(&Value::Bool(true)).text, "TRUE");
    }
}
