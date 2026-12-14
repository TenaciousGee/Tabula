//! Formula lexer and Pratt-style parser following Excel operator precedence.

use crate::address::{MAX_COLS, MAX_ROWS, letters_to_col};
use crate::value::XlError;
use regex::Regex;
use std::sync::LazyLock;

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
pub enum RefKind {
    Cell,
    Area,
    Cols,
    Rows,
}

#[derive(Clone, Debug, PartialEq)]
pub struct RefTok {
    pub sheet: Option<String>,
    pub kind: RefKind,
    pub r1: u32,
    pub c1: u32,
    pub r2: u32,
    pub c2: u32,
    /// absolute flags: [c1, r1, c2, r2]
    pub abs: [bool; 4],
    /// reference was #REF! (deleted)
    pub invalid: bool,
}

impl RefTok {
    pub fn range(&self) -> crate::address::Range {
        crate::address::Range::new(self.r1, self.c1, self.r2, self.c2)
    }

    pub fn to_text(&self) -> String {
        let mut s = String::new();
        if let Some(sh) = &self.sheet {
            s.push_str(&quote_sheet(sh));
            s.push('!');
        }
        if self.invalid {
            s.push_str("#REF!");
            return s;
        }
        let d = |b: bool| if b { "$" } else { "" };
        let col = crate::address::col_to_letters;
        match self.kind {
            RefKind::Cell => s.push_str(&format!("{}{}{}{}", d(self.abs[0]), col(self.c1), d(self.abs[1]), self.r1 + 1)),
            RefKind::Area => s.push_str(&format!(
                "{}{}{}{}:{}{}{}{}",
                d(self.abs[0]),
                col(self.c1),
                d(self.abs[1]),
                self.r1 + 1,
                d(self.abs[2]),
                col(self.c2),
                d(self.abs[3]),
                self.r2 + 1
            )),
            RefKind::Cols => s.push_str(&format!("{}{}:{}{}", d(self.abs[0]), col(self.c1), d(self.abs[2]), col(self.c2))),
            RefKind::Rows => s.push_str(&format!("{}{}:{}{}", d(self.abs[1]), self.r1 + 1, d(self.abs[3]), self.r2 + 1)),
        }
        s
    }
}

pub fn quote_sheet(name: &str) -> String {
    let simple = !name.is_empty()
        && name.chars().next().map(|c| c.is_alphabetic() || c == '_').unwrap_or(false)
        && name.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.')
        && crate::address::parse_a1(name).is_none();
    if simple { name.to_string() } else { format!("'{}'", name.replace('\'', "''")) }
}

#[derive(Clone, Debug, PartialEq)]
pub enum TokKind {
    Num(f64),
    Str(String),
    Bool(bool),
    Err(XlError),
    Ref(RefTok),
    Func(String),
    Name(String),
    Op(&'static str),
    LParen,
    RParen,
    Comma,
    Semi,
    LBrace,
    RBrace,
    Colon,
    Space,
}

#[derive(Clone, Debug)]
pub struct Token {
    pub kind: TokKind,
    pub start: usize,
    pub end: usize,
}

static RE_REF: LazyLock<Regex> = LazyLock::new(|| {
    Regex::new(
        r"^(?:('(?:[^']|'')+'|\[[^\]]+\][A-Za-z0-9_.\p{L}]+|[A-Za-z_\p{L}][A-Za-z0-9_.\p{L}]*)!)?(?:(\$?[A-Za-z]{1,3})(\$?\d+)(?::(\$?[A-Za-z]{1,3})(\$?\d+))?|(\$?[A-Za-z]{1,3}):(\$?[A-Za-z]{1,3})|(\$?\d+):(\$?\d+)|(#REF!))",
    )
    .unwrap()
});
static RE_NUM: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?").unwrap());
static RE_WORD: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^[A-Za-z_\\\p{L}][A-Za-z0-9_.\p{L}]*").unwrap());

fn strip_abs(s: &str) -> (bool, &str) {
    match s.strip_prefix('$') {
        Some(r) => (true, r),
        None => (false, s),
    }
}

pub fn tokenize(src: &str) -> Result<Vec<Token>, String> {
    let mut toks = Vec::new();
    let b = src.as_bytes();
    let mut i = 0;
    while i < src.len() {
        let c = b[i];
        let rest = &src[i..];
        // whitespace
        if c == b' ' || c == b'\n' || c == b'\r' || c == b'\t' {
            let st = i;
            while i < src.len() && matches!(b[i], b' ' | b'\n' | b'\r' | b'\t') {
                i += 1;
            }
            toks.push(Token { kind: TokKind::Space, start: st, end: i });
            continue;
        }
        if c == b'"' {
            let mut j = i + 1;
            let mut s = String::new();
            loop {
                if j >= src.len() {
                    return Err("Unterminated string".into());
                }
                if b[j] == b'"' {
                    if j + 1 < src.len() && b[j + 1] == b'"' {
                        s.push('"');
                        j += 2;
                        continue;
                    }
                    break;
                }
                let ch = src[j..].chars().next().unwrap();
                s.push(ch);
                j += ch.len_utf8();
            }
            toks.push(Token { kind: TokKind::Str(s), start: i, end: j + 1 });
            i = j + 1;
            continue;
        }
        if c == b'#' {
            let mut found = false;
            for e in ["#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"] {
                if rest.len() >= e.len() && rest[..e.len()].eq_ignore_ascii_case(e) {
                    toks.push(Token { kind: TokKind::Err(XlError::parse(e).unwrap()), start: i, end: i + e.len() });
                    i += e.len();
                    found = true;
                    break;
                }
            }
            if found {
                continue;
            }
            return Err("Bad error literal".into());
        }
        // references (try before numbers so that 1:3 row ranges work)
        if let Some(m) = RE_REF.captures(rest) {
            let whole = m.get(0).unwrap();
            let end = whole.end();
            let next = rest[end..].chars().next();
            let boundary_ok = match next {
                None => true,
                Some(ch) => !(ch.is_alphanumeric() || ch == '_' || ch == '(' || ch == '.' || ch == '!'),
            };
            // A pure number match like "1:3" should only be taken if preceded by operator context
            let prev_is_value = toks.iter().rev().find(|t| t.kind != TokKind::Space).map(|t| matches!(t.kind, TokKind::Num(_) | TokKind::Str(_) | TokKind::Ref(_) | TokKind::RParen)).unwrap_or(false);
            if boundary_ok && !prev_is_value {
                let sheet = m.get(1).map(|s| {
                    let s = s.as_str();
                    if s.starts_with('\'') { s[1..s.len() - 1].replace("''", "'") } else { s.to_string() }
                });
                let mut rt = RefTok { sheet, kind: RefKind::Cell, r1: 0, c1: 0, r2: 0, c2: 0, abs: [false; 4], invalid: false };
                let mut ok = true;
                if let (Some(cl), Some(rw)) = (m.get(2), m.get(3)) {
                    let (ac, cl) = strip_abs(cl.as_str());
                    let (ar, rw) = strip_abs(rw.as_str());
                    let c1 = letters_to_col(cl);
                    let r1: Option<u32> = rw.parse().ok().filter(|r| *r >= 1 && *r <= MAX_ROWS);
                    match (c1, r1) {
                        (Some(c1), Some(r1)) => {
                            rt.c1 = c1;
                            rt.r1 = r1 - 1;
                            rt.c2 = c1;
                            rt.r2 = r1 - 1;
                            rt.abs = [ac, ar, ac, ar];
                        }
                        _ => ok = false,
                    }
                    if let (Some(cl2), Some(rw2)) = (m.get(4), m.get(5)) {
                        let (ac2, cl2) = strip_abs(cl2.as_str());
                        let (ar2, rw2) = strip_abs(rw2.as_str());
                        match (letters_to_col(cl2), rw2.parse::<u32>().ok().filter(|r| *r >= 1 && *r <= MAX_ROWS)) {
                            (Some(c2), Some(r2)) => {
                                rt.kind = RefKind::Area;
                                rt.c2 = c2;
                                rt.r2 = r2 - 1;
                                rt.abs[2] = ac2;
                                rt.abs[3] = ar2;
                            }
                            _ => ok = false,
                        }
                    }
                } else if let (Some(a), Some(bb)) = (m.get(6), m.get(7)) {
                    let (aa, a) = strip_abs(a.as_str());
                    let (ab, bb) = strip_abs(bb.as_str());
                    match (letters_to_col(a), letters_to_col(bb)) {
                        (Some(c1), Some(c2)) => {
                            rt.kind = RefKind::Cols;
                            rt.c1 = c1;
                            rt.c2 = c2;
                            rt.r1 = 0;
                            rt.r2 = MAX_ROWS - 1;
                            rt.abs = [aa, false, ab, false];
                        }
                        _ => ok = false,
                    }
                } else if let (Some(a), Some(bb)) = (m.get(8), m.get(9)) {
                    let (aa, a) = strip_abs(a.as_str());
                    let (ab, bb) = strip_abs(bb.as_str());
                    match (a.parse::<u32>(), bb.parse::<u32>()) {
                        (Ok(r1), Ok(r2)) if r1 >= 1 && r2 >= 1 && r1 <= MAX_ROWS && r2 <= MAX_ROWS => {
                            rt.kind = RefKind::Rows;
                            rt.r1 = r1 - 1;
                            rt.r2 = r2 - 1;
                            rt.c1 = 0;
                            rt.c2 = MAX_COLS - 1;
                            rt.abs = [false, aa, false, ab];
                        }
                        _ => ok = false,
                    }
                } else if m.get(10).is_some() {
                    rt.invalid = true;
                }
                if ok {
                    // normalise ordering
                    if rt.r1 > rt.r2 {
                        std::mem::swap(&mut rt.r1, &mut rt.r2);
                        rt.abs.swap(1, 3);
                    }
                    if rt.c1 > rt.c2 {
                        std::mem::swap(&mut rt.c1, &mut rt.c2);
                        rt.abs.swap(0, 2);
                    }
                    toks.push(Token { kind: TokKind::Ref(rt), start: i, end: i + end });
                    i += end;
                    continue;
                }
            }
        }
        if c.is_ascii_digit() || (c == b'.' && rest.len() > 1 && b[i + 1].is_ascii_digit()) {
            let m = RE_NUM.find(rest).unwrap();
            let n: f64 = m.as_str().parse().map_err(|_| "Bad number")?;
            toks.push(Token { kind: TokKind::Num(n), start: i, end: i + m.end() });
            i += m.end();
            continue;
        }
        if let Some(m) = RE_WORD.find(rest) {
            let w = m.as_str();
            let end = i + m.end();
            // allow whitespace before '(' for function call? Excel does not.
            if src[end..].starts_with('(') {
                let mut name = w.to_ascii_uppercase();
                for p in ["_XLFN._XLWS.", "_XLFN.", "_XLWS.", "COM.MICROSOFT."] {
                    if let Some(r) = name.strip_prefix(p) {
                        name = r.to_string();
                    }
                }
                toks.push(Token { kind: TokKind::Func(name), start: i, end: end + 1 });
                i = end + 1;
                continue;
            }
            let up = w.to_ascii_uppercase();
            let kind = match up.as_str() {
                "TRUE" => TokKind::Bool(true),
                "FALSE" => TokKind::Bool(false),
                _ => TokKind::Name(w.to_string()),
            };
            toks.push(Token { kind, start: i, end });
            i = end;
            continue;
        }
        // quoted sheet name that failed the ref regex
        let (kind, len) = match c {
            b'+' => (TokKind::Op("+"), 1),
            b'-' => (TokKind::Op("-"), 1),
            b'*' => (TokKind::Op("*"), 1),
            b'/' => (TokKind::Op("/"), 1),
            b'^' => (TokKind::Op("^"), 1),
            b'&' => (TokKind::Op("&"), 1),
            b'%' => (TokKind::Op("%"), 1),
            b'=' => (TokKind::Op("="), 1),
            b'<' if rest.starts_with("<=") => (TokKind::Op("<="), 2),
            b'<' if rest.starts_with("<>") => (TokKind::Op("<>"), 2),
            b'<' => (TokKind::Op("<"), 1),
            b'>' if rest.starts_with(">=") => (TokKind::Op(">="), 2),
            b'>' => (TokKind::Op(">"), 1),
            b'(' => (TokKind::LParen, 1),
            b')' => (TokKind::RParen, 1),
            b',' => (TokKind::Comma, 1),
            b';' => (TokKind::Semi, 1),
            b'{' => (TokKind::LBrace, 1),
            b'}' => (TokKind::RBrace, 1),
            b':' => (TokKind::Colon, 1),
            b'@' => (TokKind::Space, 1),
            _ => return Err(format!("Unexpected character '{}'", rest.chars().next().unwrap())),
        };
        toks.push(Token { kind, start: i, end: i + len });
        i += len;
    }
    Ok(toks)
}

#[derive(Clone, Copy, Debug, PartialEq, Eq)]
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
    Num(f64),
    Str(String),
    Bool(bool),
    Err(XlError),
    Missing,
    Ref(RefTok),
    Name(String),
    Neg(Box<Expr>),
    Pct(Box<Expr>),
    Bin(BinOp, Box<Expr>, Box<Expr>),
    Func(String, Vec<Expr>),
    Array(Vec<Vec<Expr>>),
    Range(Box<Expr>, Box<Expr>),
}

struct P {
    toks: Vec<Token>,
    pos: usize,
}

impl P {
    fn peek(&self) -> Option<&TokKind> {
        self.toks.get(self.pos).map(|t| &t.kind)
    }
    fn next(&mut self) -> Option<TokKind> {
        let t = self.toks.get(self.pos).map(|t| t.kind.clone());
        self.pos += 1;
        t
    }
    fn is_op(&self, op: &str) -> bool {
        matches!(self.peek(), Some(TokKind::Op(o)) if *o == op)
    }

    fn expr(&mut self) -> Result<Expr, String> {
        self.cmp()
    }
    fn cmp(&mut self) -> Result<Expr, String> {
        let mut l = self.concat()?;
        loop {
            let op = match self.peek() {
                Some(TokKind::Op("=")) => BinOp::Eq,
                Some(TokKind::Op("<>")) => BinOp::Ne,
                Some(TokKind::Op("<")) => BinOp::Lt,
                Some(TokKind::Op("<=")) => BinOp::Le,
                Some(TokKind::Op(">")) => BinOp::Gt,
                Some(TokKind::Op(">=")) => BinOp::Ge,
                _ => break,
            };
            self.pos += 1;
            let r = self.concat()?;
            l = Expr::Bin(op, Box::new(l), Box::new(r));
        }
        Ok(l)
    }
    fn concat(&mut self) -> Result<Expr, String> {
        let mut l = self.add()?;
        while self.is_op("&") {
            self.pos += 1;
            let r = self.add()?;
            l = Expr::Bin(BinOp::Concat, Box::new(l), Box::new(r));
        }
        Ok(l)
    }
    fn add(&mut self) -> Result<Expr, String> {
        let mut l = self.mul()?;
        loop {
            let op = if self.is_op("+") {
                BinOp::Add
            } else if self.is_op("-") {
                BinOp::Sub
            } else {
                break;
            };
            self.pos += 1;
            let r = self.mul()?;
            l = Expr::Bin(op, Box::new(l), Box::new(r));
        }
        Ok(l)
    }
    fn mul(&mut self) -> Result<Expr, String> {
        let mut l = self.pow()?;
        loop {
            let op = if self.is_op("*") {
                BinOp::Mul
            } else if self.is_op("/") {
                BinOp::Div
            } else {
                break;
            };
            self.pos += 1;
            let r = self.pow()?;
            l = Expr::Bin(op, Box::new(l), Box::new(r));
        }
        Ok(l)
    }
    fn pow(&mut self) -> Result<Expr, String> {
        let mut l = self.unary()?;
        while self.is_op("^") {
            self.pos += 1;
            let r = self.unary()?;
            l = Expr::Bin(BinOp::Pow, Box::new(l), Box::new(r));
        }
        Ok(l)
    }
    fn unary(&mut self) -> Result<Expr, String> {
        if self.is_op("-") {
            self.pos += 1;
            let e = self.unary()?;
            return Ok(Expr::Neg(Box::new(e)));
        }
        if self.is_op("+") {
            self.pos += 1;
            return self.unary();
        }
        self.postfix()
    }
    fn postfix(&mut self) -> Result<Expr, String> {
        let mut e = self.range()?;
        while self.is_op("%") {
            self.pos += 1;
            e = Expr::Pct(Box::new(e));
        }
        Ok(e)
    }
    fn range(&mut self) -> Result<Expr, String> {
        let mut l = self.primary()?;
        while matches!(self.peek(), Some(TokKind::Colon)) {
            self.pos += 1;
            let r = self.primary()?;
            l = Expr::Range(Box::new(l), Box::new(r));
        }
        Ok(l)
    }
    fn primary(&mut self) -> Result<Expr, String> {
        match self.next() {
            Some(TokKind::Num(n)) => Ok(Expr::Num(n)),
            Some(TokKind::Str(s)) => Ok(Expr::Str(s)),
            Some(TokKind::Bool(b)) => Ok(Expr::Bool(b)),
            Some(TokKind::Err(e)) => Ok(Expr::Err(e)),
            Some(TokKind::Ref(r)) => Ok(Expr::Ref(r)),
            Some(TokKind::Name(n)) => Ok(Expr::Name(n)),
            Some(TokKind::LParen) => {
                let e = self.expr()?;
                match self.next() {
                    Some(TokKind::RParen) => Ok(e),
                    _ => Err("Missing )".into()),
                }
            }
            Some(TokKind::Func(name)) => {
                let mut args = Vec::new();
                if matches!(self.peek(), Some(TokKind::RParen)) {
                    self.pos += 1;
                    return Ok(Expr::Func(name, args));
                }
                loop {
                    if matches!(self.peek(), Some(TokKind::Comma) | Some(TokKind::RParen)) {
                        args.push(Expr::Missing);
                    } else {
                        args.push(self.expr()?);
                    }
                    match self.next() {
                        Some(TokKind::Comma) => continue,
                        Some(TokKind::RParen) => break,
                        _ => return Err(format!("Missing ) in {}", name)),
                    }
                }
                Ok(Expr::Func(name, args))
            }
            Some(TokKind::LBrace) => {
                let mut rows = vec![vec![]];
                loop {
                    let neg = if self.is_op("-") {
                        self.pos += 1;
                        true
                    } else {
                        false
                    };
                    let item = match self.next() {
                        Some(TokKind::Num(n)) => Expr::Num(if neg { -n } else { n }),
                        Some(TokKind::Str(s)) => Expr::Str(s),
                        Some(TokKind::Bool(b)) => Expr::Bool(b),
                        Some(TokKind::Err(e)) => Expr::Err(e),
                        _ => return Err("Bad array constant".into()),
                    };
                    rows.last_mut().unwrap().push(item);
                    match self.next() {
                        Some(TokKind::Comma) => {}
                        Some(TokKind::Semi) => rows.push(vec![]),
                        Some(TokKind::RBrace) => break,
                        _ => return Err("Bad array constant".into()),
                    }
                }
                let w = rows[0].len();
                if rows.iter().any(|r| r.len() != w) {
                    return Err("Array rows differ in length".into());
                }
                Ok(Expr::Array(rows))
            }
            Some(TokKind::Op(o)) => Err(format!("Unexpected operator {}", o)),
            Some(t) => Err(format!("Unexpected token {:?}", t)),
            None => Err("Unexpected end of formula".into()),
        }
    }
}

pub fn parse(src: &str) -> Result<Expr, String> {
    let toks: Vec<Token> = tokenize(src)?.into_iter().filter(|t| t.kind != TokKind::Space).collect();
    let mut p = P { toks, pos: 0 };
    let e = p.expr()?;
    if p.pos < p.toks.len() {
        return Err("Unexpected trailing input".into());
    }
    Ok(e)
}

/// Rewrite references in formula text, keeping everything else verbatim.
pub fn rewrite_refs(src: &str, mut f: impl FnMut(&RefTok) -> RefTok) -> String {
    let Ok(toks) = tokenize(src) else { return src.to_string() };
    let mut out = String::with_capacity(src.len());
    let mut last = 0;
    for t in toks {
        if let TokKind::Ref(r) = &t.kind {
            out.push_str(&src[last..t.start]);
            out.push_str(&f(r).to_text());
            last = t.end;
        }
    }
    out.push_str(&src[last..]);
    out
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn parses() {
        assert!(parse("SUM(A1:B3)+1").is_ok());
        assert!(parse("'My Sheet'!A1*2").is_ok());
        assert!(parse("IF(A1>1,\"a\",IF(A2,1,2))").is_ok());
        assert!(parse("SUM(A:A)").is_ok());
        assert!(parse("SUM(1:3)").is_ok());
        assert!(parse("{1,2;3,4}").is_ok());
        assert!(parse("_xlfn.XLOOKUP(A1,B:B,C:C)").is_ok());
        assert!(parse("-2^2").is_ok());
        assert!(parse("LOG10(100)").is_ok());
        assert_eq!(rewrite_refs("A1+$B$2", |r| { let mut r = r.clone(); if !r.abs[1] { r.r1 += 1; r.r2 += 1; } r }), "A2+$B$2");
    }
}
