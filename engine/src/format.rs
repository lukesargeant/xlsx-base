//! Excel's "General" number format, as shown in a default-width column:
//! at most 11 characters, switching to scientific notation for very large
//! or very small numbers.

const MAX_CHARS: usize = 11;

pub fn format_general(n: f64) -> String {
    if n == 0.0 || !n.is_finite() {
        return "0".into();
    }
    let a = n.abs();
    if a >= 1e11 {
        return format_sci(n);
    }
    for decimals in (0..=10).rev() {
        let s = trim_zeros(&format!("{:.*}", decimals, n));
        if s == "0" || s == "-0" {
            // Rounded away entirely: only scientific can show it.
            break;
        }
        if s.trim_start_matches('-').len() <= MAX_CHARS {
            // Below 0.0001, Excel prefers scientific once fixed notation loses digits.
            if a < 1e-4 && s.parse::<f64>().ok() != Some(n) {
                break;
            }
            return s;
        }
    }
    format_sci(n)
}

fn format_sci(n: f64) -> String {
    let mut exp = n.abs().log10().floor() as i32;
    let mut mant = n / 10f64.powi(exp);
    mant = (mant * 1e5).round() / 1e5;
    if mant.abs() >= 10.0 {
        mant /= 10.0;
        exp += 1;
    }
    let m = trim_zeros(&format!("{:.5}", mant));
    format!("{}E{}{:02}", m, if exp < 0 { '-' } else { '+' }, exp.abs())
}

fn trim_zeros(s: &str) -> String {
    if s.contains('.') {
        s.trim_end_matches('0').trim_end_matches('.').to_string()
    } else {
        s.to_string()
    }
}

/// A number turned into text by a formula (`=1/3&""`, `LEN`, `LEFT`), which
/// Excel writes with up to 15 significant digits rather than the 11
/// characters a default-width cell shows: `=1/3&""` is "0.333333333333333".
pub fn number_text(n: f64) -> String {
    if n == 0.0 || !n.is_finite() {
        return "0".into();
    }
    // Round to 15 significant digits once, then lay the digits out.
    let sci = format!("{:.14e}", n);
    let (mant, exp) = sci.split_once('e').unwrap_or((&sci, "0"));
    let exp: i32 = exp.parse().unwrap_or(0);
    // Fixed notation while Excel keeps it: 15 integer digits, and down to 1E-5.
    // (The small-number cut-off is not yet checked against Excel.)
    if (-5..15).contains(&exp) {
        let rounded: f64 = sci.parse().unwrap_or(n);
        let decimals = (14 - exp).max(0) as usize;
        return trim_zeros(&format!("{:.*}", decimals, rounded));
    }
    let m = trim_zeros(mant);
    format!("{}E{}{:02}", m, if exp < 0 { '-' } else { '+' }, exp.abs())
}
