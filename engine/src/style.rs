//! Cell styles: fonts, fills, borders and alignment.
//!
//! A `Style` is what a cell looks like, apart from its number format (kept
//! separately, see `numfmt`). Fields left at their defaults mean "as the
//! workbook's Normal style": the default font, no fill, no borders, general
//! alignment. Colors are resolved to `#RRGGBB` for display; files keep their
//! own color references (theme colors, tints, palette indexes) untouched
//! unless a person changes that color.
//!
//! Styles cross the WebAssembly boundary as a small flat JSON object, e.g.
//! `{"b":1,"sz":14,"color":"#C00000","fill":"#FFFF00","h":"center","bb":"thin"}`;
//! `{}` is the default.

use std::collections::HashMap;

use quick_xml::events::Event;
use quick_xml::Reader;

use crate::xlsx::attr;

/// One side of a cell's border: Excel's line style name (`thin`, `medium`,
/// `thick`, `dashed`, `dotted`, `double`, `hair`, …) and its color, if not automatic.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Edge {
    pub style: String,
    pub color: Option<String>,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct Style {
    pub bold: bool,
    pub italic: bool,
    pub underline: bool,
    pub strike: bool,
    /// Font size in points, if not the default.
    pub size: Option<f64>,
    /// Font name, if not the default.
    pub font: Option<String>,
    /// Text color as `#RRGGBB`, if not automatic.
    pub color: Option<String>,
    /// Solid fill as `#RRGGBB`.
    pub fill: Option<String>,
    /// Excel's horizontal alignment (`left`, `center`, `right`, `justify`, …), if not general.
    pub h_align: Option<String>,
    /// `top` or `center`, if not Excel's default (bottom).
    pub v_align: Option<String>,
    pub wrap: bool,
    /// Left, right, top, bottom.
    pub borders: [Option<Edge>; 4],
}

const SIDES: [&str; 4] = ["left", "right", "top", "bottom"];
const SIDE_KEYS: [&str; 4] = ["bl", "br", "bt", "bb"];

impl Style {
    pub fn is_default(&self) -> bool {
        *self == Style::default()
    }

    /// The font-related parts, which share one `<font>` in a file.
    pub fn font_part(&self) -> (bool, bool, bool, bool, Option<f64>, Option<&str>, Option<&str>) {
        (self.bold, self.italic, self.underline, self.strike, self.size, self.font.as_deref(), self.color.as_deref())
    }

    pub fn to_json(&self) -> String {
        let mut parts: Vec<String> = Vec::new();
        let mut flag = |k: &str, v: bool| {
            if v {
                parts.push(format!("\"{k}\":1"));
            }
        };
        flag("b", self.bold);
        flag("i", self.italic);
        flag("u", self.underline);
        flag("s", self.strike);
        flag("wrap", self.wrap);
        if let Some(sz) = self.size {
            parts.push(format!("\"sz\":{sz}"));
        }
        let mut text = |k: &str, v: &Option<String>| {
            if let Some(v) = v {
                parts.push(format!("\"{k}\":{}", json_string(v)));
            }
        };
        text("font", &self.font);
        text("color", &self.color);
        text("fill", &self.fill);
        text("h", &self.h_align);
        text("v", &self.v_align);
        for (i, side) in self.borders.iter().enumerate() {
            if let Some(e) = side {
                let v = match &e.color {
                    Some(c) => format!("{} {c}", e.style),
                    None => e.style.clone(),
                };
                parts.push(format!("\"{}\":{}", SIDE_KEYS[i], json_string(&v)));
            }
        }
        // A fixed key order, so equal styles have equal JSON.
        parts.sort();
        format!("{{{}}}", parts.join(","))
    }

    /// Read the flat JSON object `to_json` writes. Unknown keys are ignored.
    pub fn from_json(s: &str) -> Result<Style, String> {
        let mut st = Style::default();
        for (k, v) in parse_flat_json(s)? {
            let yes = || v == "1" || v == "true";
            match k.as_str() {
                "b" => st.bold = yes(),
                "i" => st.italic = yes(),
                "u" => st.underline = yes(),
                "s" => st.strike = yes(),
                "wrap" => st.wrap = yes(),
                "sz" => st.size = v.parse::<f64>().ok().filter(|n| n.is_finite() && *n > 0.0),
                "font" => st.font = Some(v).filter(|v| !v.is_empty()),
                "color" => st.color = normal_hex(&v),
                "fill" => st.fill = normal_hex(&v),
                "h" => st.h_align = known(&v, H_ALIGNS).filter(|v| *v != "general"),
                "v" => st.v_align = known(&v, V_ALIGNS).filter(|v| *v != "bottom"),
                k => {
                    if let Some(i) = SIDE_KEYS.iter().position(|s| *s == k) {
                        let mut it = v.split_whitespace();
                        st.borders[i] = it.next().filter(|s| *s != "none").and_then(|s| known(s, EDGE_STYLES)).map(|style| Edge {
                            style,
                            color: it.next().and_then(normal_hex),
                        });
                    }
                }
            }
        }
        Ok(st)
    }
}

/// The schema's values for alignment and border styles (ST_HorizontalAlignment,
/// ST_VerticalAlignment, ST_BorderStyle). Anything else, from a file or from
/// another person's edit, is dropped: these strings end up in the grid's CSS.
const H_ALIGNS: &[&str] = &["general", "left", "center", "right", "fill", "justify", "centerContinuous", "distributed"];
const V_ALIGNS: &[&str] = &["top", "center", "bottom", "justify", "distributed"];
const EDGE_STYLES: &[&str] = &[
    "thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot", "mediumDashDot", "dashDotDot",
    "mediumDashDotDot", "slantDashDot",
];

fn known(v: &str, set: &[&str]) -> Option<String> {
    set.contains(&v).then(|| v.to_string())
}

/// `#rrggbb` in upper case, or None if it isn't a color.
fn normal_hex(v: &str) -> Option<String> {
    let h = v.trim().trim_start_matches('#');
    (h.len() == 6 && h.chars().all(|c| c.is_ascii_hexdigit())).then(|| format!("#{}", h.to_ascii_uppercase()))
}

fn json_string(s: &str) -> String {
    let mut out = String::from("\"");
    for ch in s.chars() {
        match ch {
            '"' => out.push_str("\\\""),
            '\\' => out.push_str("\\\\"),
            c if (c as u32) < 0x20 => out.push_str(&format!("\\u{:04x}", c as u32)),
            c => out.push(c),
        }
    }
    out.push('"');
    out
}

/// Parse `{"key": "text" | number | true/false, …}` into (key, value as text) pairs.
fn parse_flat_json(s: &str) -> Result<Vec<(String, String)>, String> {
    let b: Vec<char> = s.trim().chars().collect();
    let bad = || "a style isn't a flat JSON object".to_string();
    if b.first() != Some(&'{') || b.last() != Some(&'}') {
        return Err(bad());
    }
    let mut i = 1;
    let mut out = Vec::new();
    let skip = |i: &mut usize| {
        while *i < b.len() && b[*i].is_whitespace() {
            *i += 1;
        }
    };
    let string = |i: &mut usize| -> Result<String, String> {
        if b.get(*i) != Some(&'"') {
            return Err(bad());
        }
        *i += 1;
        let mut v = String::new();
        while *i < b.len() && b[*i] != '"' {
            if b[*i] == '\\' {
                *i += 1;
                match b.get(*i) {
                    Some('u') => {
                        let hex: String = b.get(*i + 1..*i + 5).ok_or_else(bad)?.iter().collect();
                        v.push(char::from_u32(u32::from_str_radix(&hex, 16).map_err(|_| bad())?).ok_or_else(bad)?);
                        *i += 4;
                    }
                    Some('n') => v.push('\n'),
                    Some('t') => v.push('\t'),
                    Some(c) => v.push(*c),
                    None => return Err(bad()),
                }
            } else {
                v.push(b[*i]);
            }
            *i += 1;
        }
        *i += 1;
        Ok(v)
    };
    loop {
        skip(&mut i);
        if i >= b.len() - 1 {
            break;
        }
        let k = string(&mut i)?;
        skip(&mut i);
        if b.get(i) != Some(&':') {
            return Err(bad());
        }
        i += 1;
        skip(&mut i);
        let v = if b.get(i) == Some(&'"') {
            string(&mut i)?
        } else {
            let start = i;
            while i < b.len() && !matches!(b[i], ',' | '}') && !b[i].is_whitespace() {
                i += 1;
            }
            b[start..i].iter().collect()
        };
        out.push((k, v));
        skip(&mut i);
        if b.get(i) == Some(&',') {
            i += 1;
        }
    }
    Ok(out)
}

// ---- Colors ------------------------------------------------------------------

/// Excel's legacy palette, by `indexed` color number.
const INDEXED: [u32; 64] = [
    0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00, 0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x000000, 0xFFFFFF, 0xFF0000, 0x00FF00,
    0x0000FF, 0xFFFF00, 0xFF00FF, 0x00FFFF, 0x800000, 0x008000, 0x000080, 0x808000, 0x800080, 0x008080, 0xC0C0C0, 0x808080,
    0x9999FF, 0x993366, 0xFFFFCC, 0xCCFFFF, 0x660066, 0xFF8080, 0x0066CC, 0xCCCCFF, 0x000080, 0xFF00FF, 0xFFFF00, 0x00FFFF,
    0x800080, 0x800000, 0x008080, 0x0000FF, 0x00CCFF, 0xCCFFFF, 0xCCFFCC, 0xFFFF99, 0x99CCFF, 0xFF99CC, 0xCC99FF, 0xFFCC99,
    0x3366FF, 0x33CCCC, 0x99CC00, 0xFFCC00, 0xFF9900, 0xFF6600, 0x666699, 0x969696, 0x003366, 0x339966, 0x003300, 0x333300,
    0x993300, 0x993366, 0x333399, 0x333333,
];

/// The theme's twelve colors, in the order Excel numbers them: light 1,
/// dark 1, light 2, dark 2, accents 1–6, hyperlink, followed hyperlink.
/// (The theme part lists dark before light; Excel swaps each pair.)
#[derive(Clone, Debug)]
pub struct Theme(pub Vec<u32>);

impl Default for Theme {
    /// Office's default theme.
    fn default() -> Self {
        Theme(vec![
            0xFFFFFF, 0x000000, 0xE7E6E6, 0x44546A, 0x4472C4, 0xED7D31, 0xA5A5A5, 0xFFC000, 0x5B9BD5, 0x70AD47, 0x0563C1,
            0x954F72,
        ])
    }
}

impl Theme {
    pub fn parse(xml: &[u8]) -> Result<Theme, String> {
        let mut r = Reader::from_reader(xml);
        let names = ["dk1", "lt1", "dk2", "lt2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
        let mut found: HashMap<String, u32> = HashMap::new();
        let mut current: Option<String> = None;
        let mut in_scheme = false;
        loop {
            match r.read_event().map_err(|e| e.to_string())? {
                Event::Start(e) | Event::Empty(e) => {
                    let name = e.local_name().as_ref().to_string();
                    if name == "clrScheme" {
                        in_scheme = true;
                    } else if in_scheme && names.contains(&name.as_str()) {
                        current = Some(name);
                    } else if let Some(c) = &current {
                        let v = match name.as_str() {
                            "srgbClr" => attr(&e, "val"),
                            "sysClr" => attr(&e, "lastClr"),
                            _ => None,
                        };
                        if let Some(v) = v.and_then(|v| u32::from_str_radix(&v, 16).ok()) {
                            found.insert(c.clone(), v);
                        }
                    }
                }
                Event::End(e) => {
                    let name = e.local_name().as_ref().to_string();
                    if name == "clrScheme" {
                        break;
                    }
                    if current.as_deref() == Some(name.as_str()) {
                        current = None;
                    }
                }
                Event::Eof => break,
                _ => {}
            }
        }
        let default = Theme::default();
        let order = ["lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"];
        Ok(Theme(order.iter().enumerate().map(|(i, n)| found.get(*n).copied().unwrap_or(default.0[i])).collect()))
    }
}

/// A color element's attributes (`rgb`, `theme` + `tint`, `indexed`, `auto`) as `#RRGGBB`, or None for automatic.
pub fn resolve_color(e: &quick_xml::events::BytesStart, theme: &Theme) -> Option<String> {
    let base = if let Some(rgb) = attr(e, "rgb") {
        // ARGB; the alpha is ignored, as Excel does.
        u32::from_str_radix(&rgb[rgb.len().saturating_sub(6)..], 16).ok()?
    } else if let Some(t) = attr(e, "theme").and_then(|v| v.parse::<usize>().ok()) {
        *theme.0.get(t)?
    } else {
        // 64 and 65 are the system's automatic foreground and background, so no color of their own.
        let i = attr(e, "indexed").and_then(|v| v.parse::<usize>().ok())?;
        *INDEXED.get(i)?
    };
    let tint = attr(e, "tint").and_then(|v| v.parse::<f64>().ok()).unwrap_or(0.0);
    Some(format!("#{:06X}", apply_tint(base, tint)))
}

/// Excel's tint: lighten (positive) or darken (negative) the lightness.
/// Office does this in Windows' integer HLS (0–240 scale) and rounds the new
/// lightness down; anything finer comes out a step or two off Excel's own
/// swatches (accent 1 darker 25% is #305496, not #2F5597).
fn apply_tint(rgb: u32, tint: f64) -> u32 {
    if tint == 0.0 {
        return rgb;
    }
    let (h, l, s) = rgb_to_hls(rgb);
    let (l, max) = (l as f64, HLS as f64);
    let l = if tint < 0.0 { l * (1.0 + tint) } else { l * (1.0 - tint) + (max - max * (1.0 - tint)) };
    hls_to_rgb(h, l.floor().clamp(0.0, HLS as f64) as i64, s)
}

const HLS: i64 = 240;
const RGB: i64 = 255;

/// Windows' ColorRGBToHLS, in integers.
fn rgb_to_hls(rgb: u32) -> (i64, i64, i64) {
    let (r, g, b) = (((rgb >> 16) & 255) as i64, ((rgb >> 8) & 255) as i64, (rgb & 255) as i64);
    let (max, min) = (r.max(g).max(b), r.min(g).min(b));
    let l = ((max + min) * HLS + RGB) / (2 * RGB);
    if max == min {
        return (HLS * 2 / 3, l, 0);
    }
    let s = if l <= HLS / 2 {
        ((max - min) * HLS + (max + min) / 2) / (max + min)
    } else {
        ((max - min) * HLS + (2 * RGB - max - min) / 2) / (2 * RGB - max - min)
    };
    let d = |c: i64| ((max - c) * (HLS / 6) + (max - min) / 2) / (max - min);
    let h = if r == max {
        d(b) - d(g)
    } else if g == max {
        HLS / 3 + d(r) - d(b)
    } else {
        2 * HLS / 3 + d(g) - d(r)
    };
    (h.rem_euclid(HLS), l, s)
}

/// Windows' ColorHLSToRGB, in integers.
fn hls_to_rgb(h: i64, l: i64, s: i64) -> u32 {
    if s == 0 {
        let v = (l * RGB / HLS) as u32;
        return (v << 16) | (v << 8) | v;
    }
    let m2 = if l <= HLS / 2 { (l * (HLS + s) + HLS / 2) / HLS } else { l + s - (l * s + HLS / 2) / HLS };
    let m1 = 2 * l - m2;
    let hue = |h: i64| {
        let h = h.rem_euclid(HLS);
        if h < HLS / 6 {
            m1 + ((m2 - m1) * h + HLS / 12) / (HLS / 6)
        } else if h < HLS / 2 {
            m2
        } else if h < HLS * 2 / 3 {
            m1 + ((m2 - m1) * (HLS * 2 / 3 - h) + HLS / 12) / (HLS / 6)
        } else {
            m1
        }
    };
    let c = |v: i64| ((v * RGB + HLS / 2) / HLS).clamp(0, 255) as u32;
    (c(hue(h + HLS / 3)) << 16) | (c(hue(h)) << 8) | c(hue(h - HLS / 3))
}

// ---- Reading styles.xml ----------------------------------------------------------

/// A `<font>`'s parts, read from a file.
#[derive(Clone, Debug, Default, PartialEq)]
struct FontRead {
    bold: bool,
    italic: bool,
    underline: bool,
    strike: bool,
    size: Option<f64>,
    name: Option<String>,
    color: Option<String>,
    /// The color element as written, to tell "same as the default font" apart.
    color_raw: Option<String>,
}

/// Every `cellXfs` entry's look, by style index, as `Style`s relative to the
/// workbook's default font (fonts[0]).
pub fn xf_styles(xml: &[u8], theme: &Theme) -> Result<Vec<Style>, String> {
    let s = std::str::from_utf8(xml).map_err(|_| "styles aren't UTF-8")?;
    let mut r = Reader::from_reader(xml);
    let mut fonts: Vec<FontRead> = Vec::new();
    let mut fills: Vec<Option<String>> = Vec::new();
    let mut borders: Vec<[Option<Edge>; 4]> = Vec::new();
    // (fontId, fillId, borderId, horizontal, vertical, wrap)
    type Xf = (usize, usize, usize, Option<String>, Option<String>, bool);
    let mut xfs: Vec<Xf> = Vec::new();
    #[derive(PartialEq, Clone, Copy)]
    enum In {
        None,
        Fonts,
        Fills,
        Borders,
        CellXfs,
        Other,
    }
    let mut section = In::None;
    let mut font = FontRead::default();
    let mut fill: Option<String> = None;
    let mut pattern_solid = false;
    let mut border: [Option<Edge>; 4] = Default::default();
    let mut side: Option<usize> = None;
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(e) | Event::Empty(e) => {
                let empty = matches!(ev, Event::Empty(_));
                let name = e.local_name().as_ref().to_string();
                match (section, name.as_str()) {
                    (_, "fonts") => section = In::Fonts,
                    (_, "fills") => section = In::Fills,
                    (_, "borders") => section = In::Borders,
                    (_, "cellXfs") => section = In::CellXfs,
                    (_, "cellStyleXfs" | "dxfs" | "cellStyles" | "colors" | "extLst" | "tableStyles") => section = In::Other,
                    (In::Fonts, "font") => {
                        font = FontRead::default();
                        if empty {
                            fonts.push(font.clone());
                        }
                    }
                    (In::Fonts, n) => {
                        let on = || attr(e, "val").is_none_or(|v| v != "0" && v != "false" && v != "none");
                        match n {
                            "b" => font.bold = on(),
                            "i" => font.italic = on(),
                            "u" => font.underline = on(),
                            "strike" => font.strike = on(),
                            "sz" => font.size = attr(e, "val").and_then(|v| v.parse().ok()),
                            "name" => font.name = attr(e, "val"),
                            "color" => {
                                font.color = resolve_color(e, theme);
                                font.color_raw = Some(s[before..after].to_string());
                            }
                            _ => {}
                        }
                    }
                    (In::Fills, "fill") => {
                        fill = None;
                        pattern_solid = false;
                        if empty {
                            fills.push(None);
                        }
                    }
                    (In::Fills, "patternFill") => {
                        // Patterns other than solid are drawn as their foreground color.
                        pattern_solid = attr(e, "patternType").is_some_and(|p| p != "none");
                    }
                    (In::Fills, "fgColor") if pattern_solid => fill = resolve_color(e, theme),
                    (In::Borders, "border") => {
                        border = Default::default();
                        if empty {
                            borders.push(Default::default());
                        }
                    }
                    (In::Borders, n) if SIDES.contains(&n) => {
                        let i = SIDES.iter().position(|x| *x == n).expect("side");
                        side = None;
                        if let Some(st) = attr(e, "style").filter(|v| v != "none").and_then(|v| known(&v, EDGE_STYLES)) {
                            border[i] = Some(Edge { style: st, color: None });
                            if !empty {
                                side = Some(i);
                            }
                        }
                    }
                    (In::Borders, "color") => {
                        if let Some(i) = side {
                            if let Some(edge) = border[i].as_mut() {
                                edge.color = resolve_color(e, theme);
                            }
                        }
                    }
                    (In::CellXfs, "xf") => {
                        let n = |a: &str| attr(e, a).and_then(|v| v.parse::<usize>().ok()).unwrap_or(0);
                        xfs.push((n("fontId"), n("fillId"), n("borderId"), None, None, false));
                    }
                    (In::CellXfs, "alignment") => {
                        if let Some(x) = xfs.last_mut() {
                            x.3 = attr(e, "horizontal").filter(|v| v != "general");
                            x.4 = attr(e, "vertical").filter(|v| v != "bottom");
                            x.5 = matches!(attr(e, "wrapText").as_deref(), Some("1" | "true"));
                        }
                    }
                    _ => {}
                }
            }
            Event::End(e) => {
                let name = e.local_name().as_ref().to_string();
                match (section, name.as_str()) {
                    (In::Fonts, "font") => fonts.push(font.clone()),
                    (In::Fills, "fill") => fills.push(fill.take()),
                    (In::Borders, "border") => borders.push(std::mem::take(&mut border)),
                    (In::Borders, n) if SIDES.contains(&n) => side = None,
                    (_, "fonts" | "fills" | "borders" | "cellXfs" | "cellStyleXfs" | "dxfs" | "cellStyles" | "colors" | "extLst" | "tableStyles") => {
                        section = In::None
                    }
                    _ => {}
                }
            }
            Event::Eof => break,
            _ => {}
        }
    }
    let default = fonts.first().cloned().unwrap_or_default();
    Ok(xfs
        .into_iter()
        .map(|(fo, fi, bo, h, v, wrap)| {
            let f = fonts.get(fo).cloned().unwrap_or_default();
            Style {
                bold: f.bold,
                italic: f.italic,
                underline: f.underline,
                strike: f.strike,
                size: f.size.filter(|s| Some(*s) != default.size),
                font: f.name.clone().filter(|n| Some(n) != default.name.as_ref()),
                // A color written exactly as the default font's is "automatic" here too.
                color: if f.color_raw == default.color_raw { None } else { f.color.clone() },
                fill: fills.get(fi).cloned().flatten(),
                // Only the schema's values: these reach the grid's HTML, and a file could say anything.
                h_align: h.and_then(|h| known(&h, H_ALIGNS)),
                v_align: v.and_then(|v| known(&v, V_ALIGNS)),
                wrap,
                borders: borders.get(bo).cloned().unwrap_or_default(),
            }
        })
        .collect())
}

// ---- Writing styles.xml ------------------------------------------------------

/// Direct children of the first `<container>` element: the container's start
/// tag span, where its end tag starts, and each child's XML. None if absent.
pub(crate) type Children = ((usize, usize), usize, Vec<String>);

pub(crate) fn children_of(xml: &str, container: &str) -> Result<Option<Children>, String> {
    let mut r = Reader::from_reader(xml.as_bytes());
    let mut open: Option<(usize, usize)> = None;
    let mut depth = 0usize;
    let mut start = 0usize;
    let mut kids = Vec::new();
    loop {
        let before = r.buffer_position() as usize;
        let ev = r.read_event().map_err(|e| e.to_string())?;
        let after = r.buffer_position() as usize;
        match &ev {
            Event::Start(e) if open.is_none() && e.local_name().as_ref() == container => {
                open = Some((before, after));
            }
            Event::Empty(e) if open.is_none() && e.local_name().as_ref() == container => {
                return Ok(Some(((before, after), before, kids)));
            }
            Event::Start(_) if open.is_some() => {
                if depth == 0 {
                    start = before;
                }
                depth += 1;
            }
            Event::Empty(_) if open.is_some() && depth == 0 => kids.push(xml[before..after].to_string()),
            Event::End(e) if open.is_some() => {
                if depth == 0 && e.local_name().as_ref() == container {
                    return Ok(Some((open.expect("open"), before, kids)));
                }
                depth = depth.saturating_sub(1);
                if depth == 0 {
                    kids.push(xml[start..after].to_string());
                }
            }
            Event::Eof => return Ok(None),
            _ => {}
        }
    }
}

/// An element's name with its prefix (`font`, `x:font`).
fn tag_name(el: &str) -> &str {
    el.trim_start_matches('<').split(|c: char| c.is_whitespace() || c == '>' || c == '/').next().unwrap_or("")
}

fn local(name: &str) -> &str {
    name.rsplit(':').next().unwrap_or(name)
}

/// `<x:name>` → `x:`.
fn prefix_of(el: &str) -> String {
    let n = tag_name(el);
    n.rsplit_once(':').map(|(p, _)| format!("{p}:")).unwrap_or_default()
}

/// Split an element into its start tag (attributes kept, as `<name attrs`) and its children's XML.
fn split_element(el: &str) -> Result<(String, Vec<String>), String> {
    let name = tag_name(el).to_string();
    let head_end = el.find('>').ok_or("bad element")?;
    let head = el[..head_end].trim_end_matches('/').trim_end().to_string();
    if el[..=head_end].ends_with("/>") {
        return Ok((head, Vec::new()));
    }
    let inner = &el[head_end + 1..el.len() - format!("</{name}>").len()];
    let wrapped = format!("<w>{inner}</w>");
    let kids = children_of(&wrapped, "w")?.map(|c| c.2).unwrap_or_default();
    Ok((head, kids))
}

fn hex_argb(c: &str) -> String {
    format!("FF{}", c.trim_start_matches('#'))
}

/// A font like `xml` (one `<font>` from a file) but showing `to`'s font parts
/// where they differ from `from` (what `xml` shows). Everything else in the
/// font, such as a theme color left alone, stays as written.
pub(crate) fn edit_font(xml: &str, from: &Style, to: &Style, default_name: Option<&str>) -> Result<String, String> {
    let p = prefix_of(xml);
    let (head, kids) = split_element(xml)?;
    let mut kids: Vec<(String, String)> = kids.into_iter().map(|k| (local(tag_name(&k)).to_string(), k)).collect();
    let mut put = |name: &str, el: Option<String>| {
        kids.retain(|(n, _)| n != name);
        if let Some(el) = el {
            kids.push((name.to_string(), el));
        }
    };
    for (name, was, now) in [("b", from.bold, to.bold), ("i", from.italic, to.italic), ("strike", from.strike, to.strike), ("u", from.underline, to.underline)] {
        if was != now {
            put(name, now.then(|| format!("<{p}{name}/>")));
        }
    }
    if from.size != to.size {
        put("sz", to.size.map(|s| format!(r#"<{p}sz val="{s}"/>"#)));
    }
    if from.color != to.color {
        put("color", to.color.as_ref().map(|c| format!(r#"<{p}color rgb="{}"/>"#, hex_argb(c))));
    }
    if from.font != to.font {
        // A named font replaces the theme's; the family and scheme described the old one.
        put("family", None);
        put("scheme", None);
        put("charset", None);
        let name = to.font.as_deref().or(default_name);
        put("name", name.map(|n| format!(r#"<{p}name val="{}"/>"#, xml_attr(n))));
    }
    const ORDER: [&str; 15] = ["b", "i", "strike", "condense", "extend", "outline", "shadow", "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme"];
    let rank = |n: &str| ORDER.iter().position(|o| *o == n).unwrap_or(ORDER.len());
    kids.sort_by_key(|(n, _)| rank(n));
    let name = tag_name(xml);
    Ok(format!("{head}>{}</{name}>", kids.into_iter().map(|(_, k)| k).collect::<String>()))
}

/// A solid fill of `color`, in the file's prefix.
pub(crate) fn solid_fill(p: &str, color: &str) -> String {
    format!(r#"<{p}fill><{p}patternFill patternType="solid"><{p}fgColor rgb="{}"/><{p}bgColor indexed="64"/></{p}patternFill></{p}fill>"#, hex_argb(color))
}

/// A border like `xml` (or a blank one) but with `to`'s sides where they
/// differ from `from`'s. Diagonals and other parts stay as written.
pub(crate) fn edit_border(xml: Option<&str>, p: &str, from: &Style, to: &Style) -> Result<String, String> {
    let blank = format!("<{p}border/>");
    let xml = xml.unwrap_or(&blank);
    let (head, kids) = split_element(xml)?;
    let p = prefix_of(xml);
    let find = |name: &str| kids.iter().find(|k| local(tag_name(k)) == name).cloned();
    let mut out = String::new();
    for (i, side) in SIDES.iter().enumerate() {
        let el = if from.borders[i] == to.borders[i] {
            find(side)
        } else {
            to.borders[i].as_ref().map(|e| {
                let color = match &e.color {
                    Some(c) => format!(r#"<{p}color rgb="{}"/>"#, hex_argb(c)),
                    None => format!(r#"<{p}color indexed="64"/>"#),
                };
                format!(r#"<{p}{side} style="{}">{color}</{p}{side}>"#, xml_attr(&e.style))
            })
        };
        out.push_str(&el.unwrap_or_else(|| format!("<{p}{side}/>")));
    }
    out.push_str(&find("diagonal").unwrap_or_else(|| format!("<{p}diagonal/>")));
    for extra in ["vertical", "horizontal"] {
        if let Some(e) = find(extra) {
            out.push_str(&e);
        }
    }
    Ok(format!("{head}>{out}</{}>", tag_name(xml)))
}

/// An `<xf>` with `to`'s alignment, keeping its other alignment settings (indent, rotation).
pub(crate) fn edit_alignment(xf: &str, to: &Style) -> Result<String, String> {
    let p = prefix_of(xf);
    let (head, kids) = split_element(xf)?;
    let old = kids.iter().find(|k| local(tag_name(k)) == "alignment").cloned();
    let mut attrs: Vec<(String, String)> = Vec::new();
    if let Some(a) = &old {
        let mut r = Reader::from_reader(a.as_bytes());
        if let Ok(Event::Empty(e) | Event::Start(e)) = r.read_event() {
            for at in e.attributes().flatten() {
                let k: &str = at.key.as_ref();
                attrs.push((k.to_string(), at.value.to_string()));
            }
        }
    }
    // Settings keep their places; new ones go at the end.
    let wanted = [
        ("horizontal", to.h_align.as_deref().map(xml_attr)),
        ("vertical", to.v_align.as_deref().map(xml_attr)),
        ("wrapText", to.wrap.then(|| "1".to_string())),
    ];
    let mut out: Vec<(String, String)> = Vec::new();
    for (k, v) in attrs {
        match wanted.iter().find(|(n, _)| *n == k) {
            Some((_, Some(nv))) => out.push((k, nv.clone())),
            Some((_, None)) => {}
            None => out.push((k, v)),
        }
    }
    for (k, v) in &wanted {
        if let Some(v) = v {
            if !out.iter().any(|(n, _)| n == k) {
                out.push((k.to_string(), v.clone()));
            }
        }
    }
    let attrs = out;
    let mut rest: Vec<String> = kids.into_iter().filter(|k| local(tag_name(k)) != "alignment").collect();
    if !attrs.is_empty() {
        let a: String = attrs.iter().map(|(k, v)| format!(r#" {k}="{v}""#)).collect();
        // Alignment comes first among an xf's children.
        rest.insert(0, format!("<{p}alignment{a}/>"));
    }
    let name = tag_name(xf);
    Ok(if rest.is_empty() { format!("{head}/>") } else { format!("{head}>{}</{name}>", rest.concat()) })
}

fn xml_attr(s: &str) -> String {
    s.replace('&', "&amp;").replace('<', "&lt;").replace('"', "&quot;")
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn json_round_trips_and_has_one_spelling() {
        let mut s = Style { bold: true, size: Some(14.0), color: Some("#C00000".into()), h_align: Some("center".into()), ..Default::default() };
        s.borders[3] = Some(Edge { style: "thin".into(), color: None });
        s.borders[0] = Some(Edge { style: "double".into(), color: Some("#0000FF".into()) });
        let j = s.to_json();
        assert_eq!(j, r##"{"b":1,"bb":"thin","bl":"double #0000FF","color":"#C00000","h":"center","sz":14}"##);
        assert_eq!(Style::from_json(&j).unwrap(), s);
        assert_eq!(Style::default().to_json(), "{}");
        assert!(Style::from_json("{}").unwrap().is_default());
        assert_eq!(Style::from_json(r#"{ "color": "c00000", "h": "general" }"#).unwrap().color.as_deref(), Some("#C00000"));
        assert!(Style::from_json("[1]").is_err());
    }

    #[test]
    fn tints_lighten_and_darken_as_excel_does() {
        // Excel's own "Blue, Accent 1" column, read back from Excel for Mac.
        assert_eq!(apply_tint(0x4472C4, -0.249977111117893), 0x305496);
        assert_eq!(apply_tint(0x4472C4, -0.499984740745262), 0x203764);
        assert_eq!(apply_tint(0x4472C4, 0.799_981_688_894_314_4), 0xD9E1F2);
        assert_eq!(apply_tint(0x4472C4, 0.599_993_896_298_104_9), 0xB4C6E7);
        assert_eq!(apply_tint(0x4472C4, 0.399_975_585_192_419_2), 0x8EA9DB);
        assert_eq!(apply_tint(0xFFFFFF, -0.0499893185216834), 0xF2F2F2);
    }
}
