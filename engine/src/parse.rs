//! Formula tokenizer and parser.
//!
//! Operator precedence follows Excel, highest first:
//! range `:`, negation, `%`, `^`, `* /`, `+ -`, `&`, comparisons.
//! Two Excel quirks matter for fidelity: negation binds tighter than `^`
//! (`=-2^2` is 4) and `^` is left-associative (`=2^3^2` is 64).

use crate::value::ErrorKind;

pub const MAX_ROWS: u32 = 1_048_576;
pub const MAX_COLS: u32 = 16_384;

/// A cell position, zero-based (A1 is row 0, col 0), on a sheet by its id.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub struct CellRef {
    pub sheet: u32,
    pub row: u32,
    pub col: u32,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum BinOp {
    Add,
    Sub,
    Mul,
    Div,
    Pow,
    Concat,
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
}

#[derive(Clone, Debug, PartialEq)]
pub enum Expr {
    Number(f64),
    Text(String),
    Bool(bool),
    Error(ErrorKind),
    /// An argument left blank, as in `IF(A1,,2)`.
    Missing,
    Ref(CellRef),
    /// Normalized so the first corner is top-left.
    Range(CellRef, CellRef),
    Neg(Box<Expr>),
    Percent(Box<Expr>),
    Bin(BinOp, Box<Expr>, Box<Expr>),
    Call(String, Vec<Expr>),
    /// An unknown name; evaluates to #NAME?.
    Name(String),
    /// An array constant, `{1,2;3,4}`: values row by row, and the column count.
    Array(Vec<crate::value::Value>, usize),
}

/// A reference as written, with its `$` anchors.
#[derive(Clone, Copy, Debug, PartialEq)]
pub struct RefTok {
    pub col: u32,
    pub row: u32,
    pub abs_col: bool,
    pub abs_row: bool,
    /// Half of a whole-column (`A:C`) or whole-row (`1:3`) reference, which is
    /// written without its row or column. The missing part spans the sheet.
    pub whole: Option<Axis>,
}

#[derive(Clone, Debug, PartialEq)]
enum Tok {
    Num(f64),
    Str(String),
    Ident(String),
    Ref(RefTok),
    /// A sheet prefix: `Sheet2!` or `'Q1 Sales'!`, holding the name as written (unquoted).
    Sheet(String),
    Err(ErrorKind),
    Op(&'static str),
    LParen,
    RParen,
    Comma,
    Colon,
    LBrace,
    RBrace,
    /// `;`, which separates rows in an array constant.
    Semi,
}

struct Spanned {
    tok: Tok,
    start: usize,
    end: usize,
}

fn tokenize(src: &str) -> Result<Vec<Spanned>, ()> {
    let b = src.as_bytes();
    let mut i = 0;
    let mut out = Vec::new();
    while i < b.len() {
        let c = b[i];
        if c.is_ascii_whitespace() {
            i += 1;
            continue;
        }
        let start = i;
        if let Some((a, colon, b, end)) = whole_span(src, i) {
            out.push(Spanned { tok: Tok::Ref(a), start, end: colon });
            out.push(Spanned { tok: Tok::Colon, start: colon, end: colon + 1 });
            out.push(Spanned { tok: Tok::Ref(b), start: colon + 1, end });
            i = end;
            continue;
        }
        let tok = match c {
            b'0'..=b'9' | b'.' => {
                let mut j = i;
                while j < b.len() && (b[j].is_ascii_digit() || b[j] == b'.') {
                    j += 1;
                }
                if j < b.len() && (b[j] == b'e' || b[j] == b'E') {
                    let mut k = j + 1;
                    if k < b.len() && (b[k] == b'+' || b[k] == b'-') {
                        k += 1;
                    }
                    if k < b.len() && b[k].is_ascii_digit() {
                        while k < b.len() && b[k].is_ascii_digit() {
                            k += 1;
                        }
                        j = k;
                    }
                }
                let n: f64 = src[i..j].parse().map_err(|_| ())?;
                i = j;
                Tok::Num(n)
            }
            b'"' => {
                let mut s = String::new();
                let mut j = i + 1;
                loop {
                    if j >= b.len() {
                        return Err(());
                    }
                    if b[j] == b'"' {
                        if j + 1 < b.len() && b[j + 1] == b'"' {
                            s.push('"');
                            j += 2;
                            continue;
                        }
                        j += 1;
                        break;
                    }
                    let ch = src[j..].chars().next().ok_or(())?;
                    s.push(ch);
                    j += ch.len_utf8();
                }
                i = j;
                Tok::Str(s)
            }
            b'#' => {
                let mut j = i + 1;
                while j < b.len() && (b[j].is_ascii_alphanumeric() || matches!(b[j], b'/' | b'!' | b'?')) {
                    j += 1;
                }
                let e = ErrorKind::parse(&src[i..j]).ok_or(())?;
                i = j;
                Tok::Err(e)
            }
            b'\'' => {
                // A quoted sheet name: 'Q1 Sales'!A1, with '' for a quote inside.
                let mut name = String::new();
                let mut j = i + 1;
                loop {
                    if j >= b.len() {
                        return Err(());
                    }
                    if b[j] == b'\'' {
                        if b.get(j + 1) == Some(&b'\'') {
                            name.push('\'');
                            j += 2;
                            continue;
                        }
                        j += 1;
                        break;
                    }
                    let ch = src[j..].chars().next().ok_or(())?;
                    name.push(ch);
                    j += ch.len_utf8();
                }
                if b.get(j) != Some(&b'!') {
                    return Err(());
                }
                i = j + 1;
                Tok::Sheet(name)
            }
            b'(' => {
                i += 1;
                Tok::LParen
            }
            b'{' => {
                i += 1;
                Tok::LBrace
            }
            b'}' => {
                i += 1;
                Tok::RBrace
            }
            b';' => {
                i += 1;
                Tok::Semi
            }
            b')' => {
                i += 1;
                Tok::RParen
            }
            b',' => {
                i += 1;
                Tok::Comma
            }
            b':' => {
                i += 1;
                Tok::Colon
            }
            b'<' => {
                let next = b.get(i + 1).copied();
                if next == Some(b'=') {
                    i += 2;
                    Tok::Op("<=")
                } else if next == Some(b'>') {
                    i += 2;
                    Tok::Op("<>")
                } else {
                    i += 1;
                    Tok::Op("<")
                }
            }
            b'>' => {
                if b.get(i + 1) == Some(&b'=') {
                    i += 2;
                    Tok::Op(">=")
                } else {
                    i += 1;
                    Tok::Op(">")
                }
            }
            b'+' | b'-' | b'*' | b'/' | b'^' | b'&' | b'%' | b'=' => {
                i += 1;
                Tok::Op(match c {
                    b'+' => "+",
                    b'-' => "-",
                    b'*' => "*",
                    b'/' => "/",
                    b'^' => "^",
                    b'&' => "&",
                    b'%' => "%",
                    _ => "=",
                })
            }
            c if c.is_ascii_alphabetic() || c == b'$' || c == b'_' => {
                let mut j = i;
                while j < b.len() && (b[j].is_ascii_alphanumeric() || matches!(b[j], b'$' | b'_' | b'.')) {
                    j += 1;
                }
                let word = &src[i..j];
                if b.get(j) == Some(&b'!') {
                    i = j + 1;
                    out.push(Spanned { tok: Tok::Sheet(word.to_string()), start, end: i });
                    continue;
                }
                let mut k = j;
                while k < b.len() && b[k].is_ascii_whitespace() {
                    k += 1;
                }
                let is_call = k < b.len() && b[k] == b'(';
                i = j;
                if is_call {
                    Tok::Ident(word.to_ascii_uppercase())
                } else if let Some(r) = parse_ref(word) {
                    Tok::Ref(r)
                } else {
                    Tok::Ident(word.to_ascii_uppercase())
                }
            }
            _ => return Err(()),
        };
        out.push(Spanned { tok, start, end: i });
    }
    Ok(out)
}

/// A whole-column (`A:C`, `$A:$A`) or whole-row (`1:3`, `$2:$2`) reference
/// starting at byte `i`: its two halves, where the colon is, and where it ends.
/// The halves are full references reaching the sheet's first and last row (or
/// column), so everything downstream treats them as an ordinary range.
fn whole_span(src: &str, i: usize) -> Option<(RefTok, usize, RefTok, usize)> {
    let b = src.as_bytes();
    // One half: an optional `$`, then letters (a column) or digits (a row).
    let half = |at: usize| -> Option<(bool, &str, usize)> {
        let abs = b.get(at) == Some(&b'$');
        let from = at + abs as usize;
        let letters = b.get(from)?.is_ascii_alphabetic();
        let mut j = from;
        while j < b.len() && if letters { b[j].is_ascii_alphabetic() } else { b[j].is_ascii_digit() } {
            j += 1;
        }
        (j > from).then_some((abs, &src[from..j], j))
    };
    let (abs1, w1, colon) = half(i)?;
    if b.get(colon) != Some(&b':') {
        return None;
    }
    let (abs2, w2, end) = half(colon + 1)?;
    // Followed by more of a word (`A:A1`, `A:Sheet`) it's something else.
    if b.get(end).is_some_and(|c| c.is_ascii_alphanumeric() || matches!(c, b'_' | b'.' | b'(' | b'!' | b'$')) {
        return None;
    }
    let is_col = |w: &str| w.as_bytes()[0].is_ascii_alphabetic();
    if is_col(w1) != is_col(w2) {
        return None;
    }
    if is_col(w1) {
        let col = |w: &str| -> Option<u32> {
            if w.len() > 3 {
                return None;
            }
            let n = w.bytes().fold(0u32, |n, ch| n * 26 + (ch.to_ascii_uppercase() - b'A' + 1) as u32);
            (n <= MAX_COLS).then(|| n - 1)
        };
        let whole = Some(Axis::Cols);
        let a = RefTok { col: col(w1)?, row: 0, abs_col: abs1, abs_row: true, whole };
        let z = RefTok { col: col(w2)?, row: MAX_ROWS - 1, abs_col: abs2, abs_row: true, whole };
        Some((a, colon, z, end))
    } else {
        let row = |w: &str| -> Option<u32> { w.parse::<u32>().ok().filter(|r| (1..=MAX_ROWS).contains(r)).map(|r| r - 1) };
        let whole = Some(Axis::Rows);
        let a = RefTok { col: 0, row: row(w1)?, abs_col: true, abs_row: abs1, whole };
        let z = RefTok { col: MAX_COLS - 1, row: row(w2)?, abs_col: true, abs_row: abs2, whole };
        Some((a, colon, z, end))
    }
}

/// Parse `A1`, `$B$7`, `aa10` and so on.
pub fn parse_ref(w: &str) -> Option<RefTok> {
    let b = w.as_bytes();
    let mut i = 0;
    let abs_col = b.first() == Some(&b'$');
    if abs_col {
        i += 1;
    }
    let cs = i;
    while i < b.len() && b[i].is_ascii_alphabetic() {
        i += 1;
    }
    if i == cs || i - cs > 3 {
        return None;
    }
    let col_s = &w[cs..i];
    let abs_row = b.get(i) == Some(&b'$');
    if abs_row {
        i += 1;
    }
    let rs = i;
    while i < b.len() && b[i].is_ascii_digit() {
        i += 1;
    }
    if i == rs || i != b.len() {
        return None;
    }
    let row: u32 = w[rs..i].parse().ok()?;
    if row == 0 || row > MAX_ROWS {
        return None;
    }
    let mut col: u32 = 0;
    for ch in col_s.bytes() {
        col = col * 26 + (ch.to_ascii_uppercase() - b'A' + 1) as u32;
    }
    if col > MAX_COLS {
        return None;
    }
    Some(RefTok { col: col - 1, row: row - 1, abs_col, abs_row, whole: None })
}

/// Zero-based column index to letters: 0 → A, 26 → AA.
pub fn col_name(c: u32) -> String {
    let mut n = c + 1;
    let mut s = Vec::new();
    while n > 0 {
        let m = (n - 1) % 26;
        s.push(b'A' + m as u8);
        n = (n - 1) / 26;
    }
    s.reverse();
    String::from_utf8(s).unwrap_or_default()
}

fn ref_text(r: &RefTok) -> String {
    let anchor = |abs: bool| if abs { "$" } else { "" };
    match r.whole {
        Some(Axis::Cols) => return format!("{}{}", anchor(r.abs_col), col_name(r.col)),
        Some(Axis::Rows) => return format!("{}{}", anchor(r.abs_row), r.row + 1),
        None => {}
    }
    format!(
        "{}{}{}{}",
        if r.abs_col { "$" } else { "" },
        col_name(r.col),
        if r.abs_row { "$" } else { "" },
        r.row + 1
    )
}

/// Deeper nesting than this is rejected as #ERROR! rather than risking the stack.
/// Excel itself allows 64 levels of nested functions.
const MAX_DEPTH: u32 = 256;

struct Parser<'a> {
    toks: Vec<Tok>,
    pos: usize,
    depth: u32,
    /// The sheet unqualified references point at.
    current: u32,
    /// Sheet name to id; None means no such sheet.
    resolve: &'a dyn Fn(&str) -> Option<u32>,
    /// Sheet ids in tab order, for 3-D references (`Jan:Dec!B5`).
    tabs: Tabs<'a>,
}

/// Sheet ids in tab order, asked for only when a formula has a 3-D reference.
pub type Tabs<'a> = &'a dyn Fn() -> Vec<u32>;

/// What a 3-D reference becomes: a call to this, with one range per sheet.
/// A function's arguments are flattened (`SUM(Jan:Mar!B5)` is
/// `SUM(Jan!B5,Feb!B5,Mar!B5)`, which is what Excel means by it); anywhere
/// else no function has this name, so it shows an error. Names can't start
/// with a digit, so nobody can type it.
pub const SHEETS_3D: &str = "3D";

impl Parser<'_> {
    fn peek(&self) -> Option<&Tok> {
        self.toks.get(self.pos)
    }

    fn next(&mut self) -> Option<Tok> {
        let t = self.toks.get(self.pos).cloned();
        self.pos += 1;
        t
    }

    fn expr(&mut self, min_bp: u8) -> Result<Expr, ()> {
        self.depth += 1;
        if self.depth > MAX_DEPTH {
            return Err(());
        }
        let result = self.expr_inner(min_bp);
        self.depth -= 1;
        result
    }

    fn expr_inner(&mut self, min_bp: u8) -> Result<Expr, ()> {
        let mut lhs = self.prefix()?;
        loop {
            let (op, bp) = match self.peek() {
                Some(Tok::Op("%")) => {
                    self.pos += 1;
                    lhs = Expr::Percent(Box::new(lhs));
                    continue;
                }
                Some(Tok::Op(s)) => match *s {
                    "=" => (BinOp::Eq, 1),
                    "<>" => (BinOp::Ne, 1),
                    "<" => (BinOp::Lt, 1),
                    "<=" => (BinOp::Le, 1),
                    ">" => (BinOp::Gt, 1),
                    ">=" => (BinOp::Ge, 1),
                    "&" => (BinOp::Concat, 2),
                    "+" => (BinOp::Add, 3),
                    "-" => (BinOp::Sub, 3),
                    "*" => (BinOp::Mul, 4),
                    "/" => (BinOp::Div, 4),
                    "^" => (BinOp::Pow, 5),
                    _ => return Err(()),
                },
                _ => break,
            };
            if bp < min_bp {
                break;
            }
            self.pos += 1;
            // bp + 1 on the right makes every binary operator left-associative.
            let rhs = self.expr(bp + 1)?;
            lhs = Expr::Bin(op, Box::new(lhs), Box::new(rhs));
        }
        Ok(lhs)
    }

    fn prefix(&mut self) -> Result<Expr, ()> {
        match self.next().ok_or(())? {
            // Negation binds tighter than ^, so =-2^2 is 4, as in Excel.
            Tok::Op("-") => Ok(Expr::Neg(Box::new(self.expr(6)?))),
            Tok::Op("+") => self.expr(6),
            Tok::Num(n) => Ok(Expr::Number(n)),
            Tok::Str(s) => Ok(Expr::Text(s)),
            Tok::Err(e) => Ok(Expr::Error(e)),
            Tok::LParen => {
                let e = self.expr(0)?;
                match self.next() {
                    Some(Tok::RParen) => Ok(e),
                    _ => Err(()),
                }
            }
            Tok::LBrace => self.array(),
            // `Jan:Mar!B5`: the first sheet's name, a colon, then the last's.
            Tok::Ident(first) if self.peek() == Some(&Tok::Colon) && matches!(self.toks.get(self.pos + 1), Some(Tok::Sheet(_))) => {
                let Some(Tok::Sheet(last)) = self.toks.get(self.pos + 1).cloned() else { return Err(()) };
                self.pos += 2;
                self.three_d(&first, &last)
            }
            // `'Jan 1:Mar 1'!B5`, quoted as a whole.
            Tok::Sheet(name) if (self.resolve)(&name).is_none() && name.contains(':') => {
                let (first, last) = name.split_once(':').ok_or(())?;
                self.three_d(first, last)
            }
            // A sheet in another workbook (`'[Book2.xlsx]Data'!A1`): not
            // something xlsx-base can read, so the file's result is shown.
            Tok::Sheet(name) if name.starts_with('[') => {
                let Some(Tok::Ref(a)) = self.next() else { return Err(()) };
                self.reference(0, a)?;
                Ok(Expr::Error(ErrorKind::Parse))
            }
            Tok::Sheet(name) => {
                let sheet = (self.resolve)(&name);
                let Some(Tok::Ref(a)) = self.next() else { return Err(()) };
                let target = self.reference(sheet.unwrap_or(0), a)?;
                // A sheet that doesn't exist (or was deleted) is #REF!, as in Excel.
                Ok(if sheet.is_some() { target } else { Expr::Error(ErrorKind::Ref) })
            }
            Tok::Ref(a) => self.reference(self.current, a),
            Tok::Ident(name) => {
                if self.peek() == Some(&Tok::LParen) {
                    self.pos += 1;
                    let mut args = Vec::new();
                    if self.peek() == Some(&Tok::RParen) {
                        self.pos += 1;
                        return Ok(Expr::Call(name, args));
                    }
                    loop {
                        match self.peek() {
                            Some(Tok::Comma) | Some(Tok::RParen) => args.push(Expr::Missing),
                            _ => match self.expr(0)? {
                                Expr::Call(f, ranges) if f == SHEETS_3D => args.extend(ranges),
                                a => args.push(a),
                            },
                        }
                        match self.next() {
                            Some(Tok::Comma) => continue,
                            Some(Tok::RParen) => break,
                            _ => return Err(()),
                        }
                    }
                    Ok(Expr::Call(name, args))
                } else {
                    Ok(match name.as_str() {
                        "TRUE" => Expr::Bool(true),
                        "FALSE" => Expr::Bool(false),
                        _ => Expr::Name(name),
                    })
                }
            }
            _ => Err(()),
        }
    }
}

impl Parser<'_> {
    /// The rest of an array constant after its `{`: constants only, rows
    /// separated by `;` and all the same length.
    fn array(&mut self) -> Result<Expr, ()> {
        use crate::value::Value;
        let mut vals = Vec::new();
        let mut cols = 0;
        let mut in_row = 0;
        loop {
            let negative = self.peek() == Some(&Tok::Op("-"));
            if negative {
                self.pos += 1;
            }
            let v = match self.next().ok_or(())? {
                Tok::Num(n) => Value::Number(if negative { -n } else { n }),
                _ if negative => return Err(()),
                Tok::Str(t) => Value::Text(t),
                Tok::Err(e) => Value::Error(e),
                Tok::Ident(w) if w == "TRUE" => Value::Bool(true),
                Tok::Ident(w) if w == "FALSE" => Value::Bool(false),
                _ => return Err(()),
            };
            vals.push(v);
            in_row += 1;
            match self.next().ok_or(())? {
                Tok::Comma => {}
                t @ (Tok::Semi | Tok::RBrace) => {
                    if cols == 0 {
                        cols = in_row;
                    } else if in_row != cols {
                        return Err(());
                    }
                    in_row = 0;
                    if t == Tok::RBrace {
                        return Ok(Expr::Array(vals, cols));
                    }
                }
                _ => return Err(()),
            }
        }
    }

    /// The reference after a 3-D prefix, on each sheet from `first` to `last`.
    fn three_d(&mut self, first: &str, last: &str) -> Result<Expr, ()> {
        let Some(Tok::Ref(a)) = self.next() else { return Err(()) };
        let target = self.reference(0, a)?;
        let (Some(x), Some(y)) = ((self.resolve)(first), (self.resolve)(last)) else {
            return Ok(Expr::Error(ErrorKind::Ref));
        };
        let tabs = (self.tabs)();
        let (Some(i), Some(j)) = (tabs.iter().position(|t| *t == x), tabs.iter().position(|t| *t == y)) else {
            return Ok(Expr::Error(ErrorKind::Ref));
        };
        let on = |sheet: u32| match &target {
            Expr::Ref(r) => Expr::Ref(CellRef { sheet, ..*r }),
            Expr::Range(a, b) => Expr::Range(CellRef { sheet, ..*a }, CellRef { sheet, ..*b }),
            e => e.clone(),
        };
        Ok(Expr::Call(SHEETS_3D.into(), tabs[i.min(j)..=i.max(j)].iter().map(|t| on(*t)).collect()))
    }

    /// A reference, or a range if a `:` follows, on `sheet`.
    fn reference(&mut self, sheet: u32, a: RefTok) -> Result<Expr, ()> {
        if self.peek() != Some(&Tok::Colon) {
            return Ok(Expr::Ref(CellRef { sheet, row: a.row, col: a.col }));
        }
        self.pos += 1;
        // `Sheet2!A1:Sheet2!B3` is allowed if both name the same sheet.
        if let Some(Tok::Sheet(name)) = self.peek().cloned() {
            if (self.resolve)(&name) != Some(sheet) {
                return Err(());
            }
            self.pos += 1;
        }
        match self.next() {
            Some(Tok::Ref(b)) => Ok(range(sheet, a, b)),
            Some(Tok::Err(e)) => Ok(Expr::Error(e)),
            _ => Err(()),
        }
    }
}

fn range(sheet: u32, a: RefTok, b: RefTok) -> Expr {
    Expr::Range(
        CellRef { sheet, row: a.row.min(b.row), col: a.col.min(b.col) },
        CellRef { sheet, row: a.row.max(b.row), col: a.col.max(b.col) },
    )
}

/// Parse a formula body (the text after `=`) on sheet 0 of a one-sheet book.
pub fn parse_formula(src: &str) -> Expr {
    parse_formula_in(src, 0, &|_| None)
}

/// Parse a formula body (the text after `=`). Unqualified references point at
/// `current`; `resolve` maps sheet names to ids. A syntax error becomes #ERROR!.
pub fn parse_formula_in(src: &str, current: u32, resolve: &dyn Fn(&str) -> Option<u32>) -> Expr {
    parse_formula_tabs(src, current, resolve, &Vec::new)
}

/// `parse_formula_in`, with the sheets' tab order for 3-D references.
pub fn parse_formula_tabs(src: &str, current: u32, resolve: &dyn Fn(&str) -> Option<u32>, tabs: Tabs) -> Expr {
    let toks = match tokenize(src) {
        Ok(t) => t.into_iter().map(|s| s.tok).collect(),
        Err(()) => return Expr::Error(ErrorKind::Parse),
    };
    let mut p = Parser { toks, pos: 0, depth: 0, current, resolve, tabs };
    match p.expr(0) {
        Ok(e) if p.pos == p.toks.len() => e,
        _ => Expr::Error(ErrorKind::Parse),
    }
}

/// Rewrite a formula as if copied `drow` rows down and `dcol` columns right.
/// Relative parts of references move; `$`-anchored parts stay. References
/// pushed off the sheet become #REF!. Names and references come back
/// uppercased, so `shift_formula(f, 0, 0)` also normalizes a formula.
/// Text that isn't a formula, or doesn't tokenize, is returned unchanged.
pub fn shift_formula(input: &str, drow: i64, dcol: i64) -> String {
    let Some(body) = input.strip_prefix('=') else {
        return input.to_string();
    };
    let Ok(toks) = tokenize(body) else {
        return input.to_string();
    };
    let mut out = String::with_capacity(input.len() + 8);
    out.push('=');
    let mut last = 0;
    for t in &toks {
        let replacement = match &t.tok {
            Tok::Ref(r) => {
                let row = if r.abs_row { r.row as i64 } else { r.row as i64 + drow };
                let col = if r.abs_col { r.col as i64 } else { r.col as i64 + dcol };
                if row < 0 || col < 0 || row >= MAX_ROWS as i64 || col >= MAX_COLS as i64 {
                    "#REF!".to_string()
                } else {
                    ref_text(&RefTok { row: row as u32, col: col as u32, ..*r })
                }
            }
            Tok::Ident(name) => name.clone(),
            _ => continue,
        };
        out.push_str(&body[last..t.start]);
        out.push_str(&replacement);
        last = t.end;
    }
    out.push_str(&body[last..]);
    out
}

/// Functions newer than Excel 2007 are stored with a prefix (`_xlfn.CONCAT`)
/// that Excel hides when showing them. Add it back when writing a file, or
/// Excel shows #NAME?. `body` is a formula without its `=`.
pub fn add_future_prefixes(body: &str) -> String {
    const PLAIN: [&str; 23] = [
        "CONCAT", "TEXTJOIN", "IFS", "SWITCH", "MAXIFS", "MINIFS", "XLOOKUP", "XMATCH", "IFNA", "UNIQUE",
        "SEQUENCE", "RANDARRAY", "LET", "LAMBDA", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "DAYS", "ISOWEEKNUM",
        "CEILING.MATH", "FLOOR.MATH", "RANK.EQ",
    ];
    const WORKSHEET: [&str; 3] = ["FILTER", "SORT", "SORTBY"];
    let Ok(toks) = tokenize(body) else { return body.to_string() };
    let mut out = String::with_capacity(body.len() + 16);
    let mut last = 0;
    for (i, t) in toks.iter().enumerate() {
        let Tok::Ident(name) = &t.tok else { continue };
        if !matches!(toks.get(i + 1).map(|n| &n.tok), Some(Tok::LParen)) {
            continue;
        }
        let prefix = if PLAIN.contains(&name.as_str()) {
            "_xlfn."
        } else if WORKSHEET.contains(&name.as_str()) {
            "_xlfn._xlws."
        } else {
            continue;
        };
        out.push_str(&body[last..t.start]);
        out.push_str(prefix);
        out.push_str(name);
        last = t.end;
    }
    out.push_str(&body[last..]);
    out
}

/// A sheet name as a formula writes it: bare if it's a plain identifier that
/// can't be mistaken for a cell (`Data`), quoted otherwise (`'Q1 Sales'`, `'A1'`).
pub fn quote_sheet_name(name: &str) -> String {
    let plain = name.chars().next().is_some_and(|c| c.is_ascii_alphabetic() || c == '_')
        && name.chars().all(|c| c.is_ascii_alphanumeric() || c == '_' || c == '.')
        && parse_ref(name).is_none()
        && !name.eq_ignore_ascii_case("TRUE")
        && !name.eq_ignore_ascii_case("FALSE");
    if plain {
        name.to_string()
    } else {
        format!("'{}'", name.replace('\'', "''"))
    }
}

/// Rewrite references to sheet `old` (matched case-insensitively): with
/// `Some(new)`, point them at the renamed sheet; with `None` (the sheet was
/// deleted), replace each whole reference with `#REF!`, as Excel does.
/// Text that isn't a formula, or doesn't tokenize, is returned unchanged.
pub fn rewrite_sheet_refs(input: &str, old: &str, new: Option<&str>) -> String {
    let Some(body) = input.strip_prefix('=') else {
        return input.to_string();
    };
    let Ok(toks) = tokenize(body) else {
        return input.to_string();
    };
    let mut out = String::with_capacity(input.len() + 8);
    out.push('=');
    let mut last = 0;
    let mut i = 0;
    while i < toks.len() {
        let Tok::Sheet(name) = &toks[i].tok else {
            i += 1;
            continue;
        };
        if !name.eq_ignore_ascii_case(old) {
            i += 1;
            continue;
        }
        out.push_str(&body[last..toks[i].start]);
        match new {
            Some(n) => {
                out.push_str(&quote_sheet_name(n));
                out.push('!');
                last = toks[i].end;
                i += 1;
            }
            None => {
                // The prefix, its reference, and a range's second half if any.
                let mut end = i + 1;
                if matches!(toks.get(end).map(|t| &t.tok), Some(Tok::Ref(_))) {
                    end += 1;
                    if matches!(toks.get(end).map(|t| &t.tok), Some(Tok::Colon)) {
                        let mut k = end + 1;
                        if matches!(toks.get(k).map(|t| &t.tok), Some(Tok::Sheet(_))) {
                            k += 1;
                        }
                        if matches!(toks.get(k).map(|t| &t.tok), Some(Tok::Ref(_))) {
                            end = k + 1;
                        }
                    }
                }
                out.push_str("#REF!");
                last = toks[end - 1].end;
                i = end;
            }
        }
    }
    out.push_str(&body[last..]);
    out
}

// ---- Inserting and deleting rows and columns --------------------------

/// Rows or columns.
#[derive(Clone, Copy, Debug, PartialEq, Eq, Hash)]
pub enum Axis {
    Rows,
    Cols,
}

/// Rows or columns inserted into, or deleted from, one sheet: `count` of them
/// starting at zero-based index `at`.
#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub struct StructEdit {
    pub sheet: u32,
    pub axis: Axis,
    pub at: u32,
    pub count: u32,
    pub insert: bool,
}

impl StructEdit {
    fn limit(&self) -> u32 {
        match self.axis {
            Axis::Rows => MAX_ROWS,
            Axis::Cols => MAX_COLS,
        }
    }

    /// Where index `i` (on the edited axis) ends up, or None if it was deleted
    /// or pushed off the end of the sheet.
    pub fn map_index(&self, i: u32) -> Option<u32> {
        if i < self.at {
            Some(i)
        } else if self.insert {
            let j = i as u64 + self.count as u64;
            (j < self.limit() as u64).then_some(j as u32)
        } else if i < self.at + self.count {
            None
        } else {
            Some(i - self.count)
        }
    }

    /// Where the span `lo..=hi` ends up, or None if all of it was deleted. As in
    /// Excel, inserting inside a span (or at its first index) widens or moves
    /// it, inserting just past its end doesn't, and deleting part of it shrinks it.
    pub fn map_span(&self, lo: u32, hi: u32) -> Option<(u32, u32)> {
        if self.insert {
            let last = self.limit() - 1;
            let lo2 = self.map_index(lo)?;
            // A span reaching the last row (a whole column, say) stays there.
            let hi2 = self.map_index(hi).unwrap_or(last);
            return Some((lo2, hi2));
        }
        let end = self.at + self.count; // first index after the deleted ones
        if lo >= self.at && hi < end {
            return None;
        }
        let lo2 = if lo < self.at { lo } else if lo >= end { lo - self.count } else { self.at };
        let hi2 = if hi < self.at { hi } else if hi >= end { hi - self.count } else { self.at - 1 };
        Some((lo2, hi2))
    }

    /// Where cell (row, col) of the edited sheet ends up.
    pub fn map_cell(&self, row: u32, col: u32) -> Option<(u32, u32)> {
        match self.axis {
            Axis::Rows => self.map_index(row).map(|r| (r, col)),
            Axis::Cols => self.map_index(col).map(|c| (row, c)),
        }
    }

    /// Where the area from (r0, c0) to (r1, c1) ends up.
    pub fn map_area(&self, r0: u32, c0: u32, r1: u32, c1: u32) -> Option<(u32, u32, u32, u32)> {
        match self.axis {
            Axis::Rows => self.map_span(r0.min(r1), r0.max(r1)).map(|(a, b)| (a, c0.min(c1), b, c0.max(c1))),
            Axis::Cols => self.map_span(c0.min(c1), c0.max(c1)).map(|(a, b)| (r0.min(r1), a, r0.max(r1), b)),
        }
    }
}

/// Rewrite a formula's references for a row or column insert or delete, as
/// Excel does: references move with their cells (anchored or not), ranges
/// widen or shrink, and references to deleted cells become #REF!. `current`
/// is the sheet the formula is on (unqualified references point there) and
/// `resolve` maps sheet names, as the formula writes them, to ids. Only the
/// references that change are rewritten; the rest of the text is untouched.
pub fn adjust_refs(input: &str, current: u32, resolve: &dyn Fn(&str) -> Option<u32>, e: &StructEdit) -> String {
    match input.strip_prefix('=') {
        Some(body) => format!("={}", adjust_refs_body(body, current, resolve, e)),
        None => input.to_string(),
    }
}

/// `adjust_refs` for formula text without its `=` (as defined names store it).
pub fn adjust_refs_body(body: &str, current: u32, resolve: &dyn Fn(&str) -> Option<u32>, e: &StructEdit) -> String {
    let Ok(toks) = tokenize(body) else { return body.to_string() };
    let tok = |i: usize| toks.get(i).map(|t| &t.tok);
    let mut edits: Vec<(usize, usize, String)> = Vec::new();
    let mut i = 0;
    while i < toks.len() {
        // [Sheet!]Ref, optionally followed by :[Sheet!]Ref.
        let mut j = i;
        let sheet = match tok(j) {
            Some(Tok::Sheet(name)) => {
                j += 1;
                resolve(name)
            }
            _ => Some(current),
        };
        let Some(Tok::Ref(a)) = tok(j) else {
            i += 1;
            continue;
        };
        let a_at = j;
        let mut b: Option<(usize, RefTok)> = None;
        if matches!(tok(j + 1), Some(Tok::Colon)) {
            let mut k = j + 2;
            if matches!(tok(k), Some(Tok::Sheet(_))) {
                k += 1;
            }
            if let Some(Tok::Ref(r)) = tok(k) {
                b = Some((k, *r));
            }
        }
        let next = b.map_or(a_at + 1, |(k, _)| k + 1);
        if sheet != Some(e.sheet) {
            i = next;
            continue;
        }
        match b {
            None => match e.map_cell(a.row, a.col) {
                Some((row, col)) if (row, col) != (a.row, a.col) => {
                    edits.push((toks[a_at].start, toks[a_at].end, ref_text(&RefTok { row, col, ..*a })));
                }
                Some(_) => {}
                // The whole reference, sheet prefix included, as Excel writes it.
                None => edits.push((toks[i].start, toks[a_at].end, "#REF!".into())),
            },
            Some((k, bt)) => {
                // Keep which corner was written first, so B3:A1 stays that way round.
                let (r0, r1) = (a.row.min(bt.row), a.row.max(bt.row));
                let (c0, c1) = (a.col.min(bt.col), a.col.max(bt.col));
                match e.map_area(r0, c0, r1, c1) {
                    Some((nr0, nc0, nr1, nc1)) => {
                        let pick = |v: u32, lo: u32, nlo: u32, nhi: u32| if v == lo { nlo } else { nhi };
                        let na = RefTok { row: pick(a.row, r0, nr0, nr1), col: pick(a.col, c0, nc0, nc1), ..*a };
                        let nb = RefTok { row: pick(bt.row, r0, nr0, nr1), col: pick(bt.col, c0, nc0, nc1), ..bt };
                        if na != *a {
                            edits.push((toks[a_at].start, toks[a_at].end, ref_text(&na)));
                        }
                        if nb != bt {
                            edits.push((toks[k].start, toks[k].end, ref_text(&nb)));
                        }
                    }
                    None => edits.push((toks[i].start, toks[k].end, "#REF!".into())),
                }
            }
        }
        i = next;
    }
    if edits.is_empty() {
        return body.to_string();
    }
    let mut out = String::with_capacity(body.len() + 8);
    let mut last = 0;
    for (s, e, text) in edits {
        out.push_str(&body[last..s]);
        out.push_str(&text);
        last = e;
    }
    out.push_str(&body[last..]);
    out
}

/// Adjust a space-separated list of cells and areas (`A1 B2:C4`, as in a
/// sheet's `sqref` attributes) for an edit to that sheet. Deleted items drop
/// out; None if nothing is left.
pub fn adjust_area_list(list: &str, e: &StructEdit) -> Option<String> {
    let mut out: Vec<String> = Vec::new();
    for item in list.split_whitespace() {
        let (a, b) = item.split_once(':').unwrap_or((item, item));
        let (Some(ra), Some(rb)) = (parse_ref(a), parse_ref(b)) else {
            out.push(item.to_string());
            continue;
        };
        let Some((r0, c0, r1, c1)) = e.map_area(ra.row, ra.col, rb.row, rb.col) else { continue };
        let tl = ref_text(&RefTok { row: r0, col: c0, ..ra });
        if item.contains(':') {
            let br = ref_text(&RefTok { row: r1, col: c1, ..rb });
            out.push(format!("{tl}:{br}"));
        } else {
            out.push(tl);
        }
    }
    (!out.is_empty()).then(|| out.join(" "))
}
