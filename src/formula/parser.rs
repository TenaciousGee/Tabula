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

/// A reference to part of a table: Sales[Amount], Sales[[#Totals],[Amount]], [@Amount].
/// Without a table's name it's the one the formula is in.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct TableRef {
    pub table: Option<String>,
    pub all: bool,
    pub data: bool,
    pub headers: bool,
    pub totals: bool,
    pub this_row: bool,
    /// One column, or the first and last of several.
    pub c1: Option<String>,
    pub c2: Option<String>,
}

impl TableRef {
    /// `file`: as files keep it, with [#This Row] rather than @.
    pub fn to_text(&self, file: bool) -> String {
        let esc = |n: &str| n.chars().flat_map(|c| if matches!(c, '[' | ']' | '#' | '\'') { vec!['\'', c] } else { vec![c] }).collect::<String>();
        let name = self.table.as_deref().unwrap_or("");
        let cols = match (&self.c1, &self.c2) {
            (Some(a), Some(b)) => Some(format!("[{}]:[{}]", esc(a), esc(b))),
            (Some(a), None) => Some(format!("[{}]", esc(a))),
            _ => None,
        };
        if self.this_row && !file {
            // [@Amount], but [@[Unit price]] when there's more to it than letters and digits
            return match (&self.c1, &self.c2, cols) {
                (Some(a), None, _) if a.chars().all(|c| c.is_alphanumeric() || c == '_' || c == '.') => format!("{}[@{}]", name, a),
                (_, _, Some(c)) => format!("{}[@{}]", name, c),
                _ => format!("{}[@]", name),
            };
        }
        let mut items: Vec<String> = [(self.all, "[#All]"), (self.headers, "[#Headers]"), (self.data, "[#Data]"), (self.totals, "[#Totals]"), (self.this_row, "[#This Row]")].iter().filter(|x| x.0).map(|x| x.1.to_string()).collect();
        let special = !items.is_empty();
        items.extend(cols);
        match items.as_slice() {
            [] => format!("{}[]", name),
            [one] if special || self.c2.is_none() => format!("{}{}", name, one),
            _ => format!("{}[{}]", name, items.join(",")),
        }
    }
}

/// The brackets of a table reference at the start of `s`, and how long they are.
fn scan_table(s: &str) -> Option<(TableRef, usize)> {
    // a name up to its closing bracket; ' goes before a bracket, # or ' that's part of it
    fn name(s: &str) -> Option<(String, usize)> {
        let mut out = String::new();
        let mut it = s.char_indices();
        while let Some((i, c)) = it.next() {
            match c {
                '\'' => out.push(it.next()?.1),
                ']' => return Some((out, i + 1)),
                '[' => return None,
                c => out.push(c),
            }
        }
        None
    }
    fn item(t: &mut TableRef, n: &str) -> Option<()> {
        match n.trim().to_ascii_lowercase().as_str() {
            "#all" => t.all = true,
            "#data" => t.data = true,
            "#headers" => t.headers = true,
            "#totals" => t.totals = true,
            "#this row" => t.this_row = true,
            _ => return None,
        }
        Some(())
    }
    // [a]:[b] or [a]
    fn columns(t: &mut TableRef, s: &str) -> Option<usize> {
        let (a, n) = name(s.strip_prefix('[')?)?;
        let mut at = n + 1;
        t.c1 = Some(a);
        if let Some(r) = s[at..].trim_start().strip_prefix(':') {
            let r2 = r.trim_start();
            let (b, n) = name(r2.strip_prefix('[')?)?;
            t.c2 = Some(b);
            at = s.len() - r2.len() + n + 1;
        }
        Some(at)
    }
    let mut t = TableRef::default();
    let body = s.strip_prefix('[')?;
    let lead = body.len() - body.trim_start().len();
    let mut at = 1 + lead;
    let next = |at: usize| s.get(at..).and_then(|r| r.chars().next());
    match next(at)? {
        ']' => return Some((t, at + 1)),
        '@' => {
            t.this_row = true;
            at += 1;
            match next(at)? {
                ']' => return Some((t, at + 1)),
                '[' => at += columns(&mut t, &s[at..])?,
                _ => {
                    let (n, len) = name(&s[at..])?;
                    t.c1 = Some(n);
                    return Some((t, at + len));
                }
            }
        }
        '#' => {
            let (n, len) = name(&s[at..])?;
            item(&mut t, &n)?;
            return Some((t, at + len));
        }
        '[' => loop {
            if s[at..].starts_with("[#") {
                let (n, len) = name(&s[at + 1..])?;
                item(&mut t, &n)?;
                at += 1 + len;
            } else {
                at += columns(&mut t, &s[at..])?;
            }
            at += s[at..].len() - s[at..].trim_start().len();
            if next(at)? != ',' {
                break;
            }
            at += 1;
            at += s[at..].len() - s[at..].trim_start().len();
        },
        _ => {
            let (n, len) = name(&s[1..])?;
            t.c1 = Some(n);
            return Some((t, 1 + len));
        }
    }
    at += s[at..].len() - s[at..].trim_start().len();
    (next(at)? == ']').then_some((t, at + 1))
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
    Table(TableRef),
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
static RE_WORD: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^[A-Za-z_\\\p{L}][A-Za-z0-9_.\\?\p{L}]*").unwrap());

fn strip_abs(s: &str) -> (bool, &str) {
    match s.strip_prefix('$') {
        Some(r) => (true, r),
        None => (false, s),
    }
}

/// Characters that end a reference, number or name whatever comes after them.
fn ends_token(b: Option<&u8>) -> bool {
    matches!(b, None | Some(b',' | b')' | b'+' | b'-' | b'*' | b'/' | b'^' | b'&' | b'=' | b'<' | b'>' | b'%' | b' ' | b';' | b'}' | b'\n' | b'\r' | b'\t'))
}

/// Length of the plain (ASCII) word at the start of `b`: letters, digits, _, dots, and the \ and ? names
/// can have.
fn word_len(b: &[u8]) -> usize {
    b.iter().take_while(|c| c.is_ascii_alphanumeric() || matches!(c, b'_' | b'.' | b'\\' | b'?')).count()
}

/// `$A` at `i`: (absolute, column, position after it).
fn scan_col(b: &[u8], mut i: usize) -> Option<(bool, u32, usize)> {
    let abs = b.get(i) == Some(&b'$');
    i += abs as usize;
    let st = i;
    let mut c = 0u32;
    while i < b.len() && b[i].is_ascii_alphabetic() {
        if i - st == 3 {
            return None;
        }
        c = c * 26 + (b[i].to_ascii_uppercase() - b'A' + 1) as u32;
        i += 1;
    }
    (i > st && c <= MAX_COLS).then(|| (abs, c - 1, i))
}

/// `$12` at `i`: (absolute, row, position after it).
fn scan_row(b: &[u8], mut i: usize) -> Option<(bool, u32, usize)> {
    let abs = b.get(i) == Some(&b'$');
    i += abs as usize;
    let st = i;
    let mut r = 0u32;
    while i < b.len() && b[i].is_ascii_digit() {
        r = r.saturating_mul(10).saturating_add((b[i] - b'0') as u32);
        i += 1;
    }
    (i > st && r >= 1 && r <= MAX_ROWS).then(|| (abs, r - 1, i))
}

/// Reads an ordinary reference (A1, $A$1:B2, $A:$C, each with or without a sheet name) without
/// the regular expression, which costs far more. None for anything else: the regular expression
/// then decides, so this only has to be right about what it accepts.
fn scan_ref(src: &str) -> Option<(RefTok, usize)> {
    let b = src.as_bytes();
    let mut i = 0;
    let mut sheet = None;
    if b[0] == b'\'' {
        let mut j = 1;
        let mut doubled = false;
        loop {
            match b.get(j)? {
                b'\'' if b.get(j + 1) == Some(&b'\'') => {
                    doubled = true;
                    j += 2;
                }
                b'\'' => break,
                _ => j += 1,
            }
        }
        if j == 1 || b.get(j + 1) != Some(&b'!') {
            return None;
        }
        sheet = Some(if doubled { src[1..j].replace("''", "'") } else { src[1..j].to_string() });
        i = j + 2;
    } else if b[0] != b'$' {
        let n = word_len(b);
        if n > 0 && b.get(n) == Some(&b'!') && !b[..n].iter().any(|c| matches!(c, b'\\' | b'?')) {
            if b[0].is_ascii_digit() || b[0] == b'.' {
                return None;
            }
            sheet = Some(src[..n].to_string());
            i = n + 1;
        }
    }
    let (ac, c1, j) = scan_col(b, i)?;
    let mut rt = RefTok { sheet, kind: RefKind::Cell, r1: 0, c1, r2: 0, c2: c1, abs: [ac, false, ac, false], invalid: false };
    if b.get(j) == Some(&b':') {
        let (ac2, c2, end) = scan_col(b, j + 1)?;
        rt.kind = RefKind::Cols;
        rt.c2 = c2;
        rt.r2 = MAX_ROWS - 1;
        rt.abs[2] = ac2;
        return ends_token(b.get(end)).then_some((rt, end));
    }
    let (ar, r1, mut end) = scan_row(b, j)?;
    rt.r1 = r1;
    rt.r2 = r1;
    rt.abs = [ac, ar, ac, ar];
    if b.get(end) == Some(&b':') {
        let (ac2, c2, j) = scan_col(b, end + 1)?;
        let (ar2, r2, e) = scan_row(b, j)?;
        rt.kind = RefKind::Area;
        rt.c2 = c2;
        rt.r2 = r2;
        rt.abs[2] = ac2;
        rt.abs[3] = ar2;
        end = e;
    }
    ends_token(b.get(end)).then_some((rt, end))
}

/// False when nothing starting here can be a reference, so there's no need to look for one.
fn may_be_ref(b: &[u8]) -> bool {
    match b[0] {
        b'$' | b'\'' | b'[' => true,
        // only 1:3 (whole rows)
        b'0'..=b'9' => b.get(b.iter().take_while(|c| c.is_ascii_digit()).count()) == Some(&b':'),
        // a function name, or a plain name, isn't one (cells were tried first)
        c if c.is_ascii_alphabetic() || c == b'_' => {
            let next = b.get(word_len(b));
            next != Some(&b'(') && !ends_token(next)
        }
        c => !c.is_ascii(),
    }
}

/// Swaps the corners of a reference typed the wrong way round (B2:A1).
fn normalise(rt: &mut RefTok) {
    if rt.r1 > rt.r2 {
        std::mem::swap(&mut rt.r1, &mut rt.r2);
        rt.abs.swap(1, 3);
    }
    if rt.c1 > rt.c2 {
        std::mem::swap(&mut rt.c1, &mut rt.c2);
        rt.abs.swap(0, 2);
    }
}

pub fn tokenize(src: &str) -> Result<Vec<Token>, String> {
    tokenize_with(src, true)
}

/// `quick` false uses only the regular expressions, for checking the scanner against them.
fn tokenize_with(src: &str, quick: bool) -> Result<Vec<Token>, String> {
    let mut toks: Vec<Token> = Vec::with_capacity(src.len() / 3 + 2);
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
                if rest.get(..e.len()).is_some_and(|x| x.eq_ignore_ascii_case(e)) {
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
        // a reference can't directly follow a value (the 1:3 of A1:3, say)
        let prev_is_value = toks.iter().rev().find(|t| t.kind != TokKind::Space).map(|t| matches!(t.kind, TokKind::Num(_) | TokKind::Str(_) | TokKind::Ref(_) | TokKind::RParen)).unwrap_or(false);
        if quick && !prev_is_value && (c.is_ascii_alphabetic() || matches!(c, b'$' | b'\'' | b'_')) {
            if let Some((mut rt, len)) = scan_ref(rest) {
                normalise(&mut rt);
                toks.push(Token { kind: TokKind::Ref(rt), start: i, end: i + len });
                i += len;
                continue;
            }
        }
        // references (try before numbers so that 1:3 row ranges work)
        let look = !prev_is_value && (!quick || may_be_ref(rest.as_bytes()));
        if let Some(m) = look.then(|| RE_REF.captures(rest)).flatten() {
            let whole = m.get(0).unwrap();
            let end = whole.end();
            let next = rest[end..].chars().next();
            let boundary_ok = match next {
                None => true,
                Some(ch) => !(ch.is_alphanumeric() || ch == '_' || ch == '(' || matches!(ch, '.' | '\\' | '?') || ch == '!'),
            };
            if boundary_ok {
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
                    normalise(&mut rt);
                    toks.push(Token { kind: TokKind::Ref(rt), start: i, end: i + end });
                    i += end;
                    continue;
                }
            }
        }
        if c.is_ascii_digit() || (c == b'.' && rest.len() > 1 && b[i + 1].is_ascii_digit()) {
            // digits, perhaps with a point; the regular expression is only for exponents (1.5E+3)
            let plain = rest.bytes().take_while(|c| c.is_ascii_digit() || *c == b'.').count();
            let simple = quick && ends_token(b.get(i + plain)) && rest[..plain].bytes().filter(|c| *c == b'.').count() <= 1;
            let len = if simple { plain } else { RE_NUM.find(rest).unwrap().end() };
            let n: f64 = rest[..len].parse().map_err(|_| "Bad number")?;
            toks.push(Token { kind: TokKind::Num(n), start: i, end: i + len });
            i += len;
            continue;
        }
        let word = if quick && (c.is_ascii_alphabetic() || c == b'_') && b.get(i + word_len(rest.as_bytes())).is_none_or(|n| n.is_ascii()) {
            Some(word_len(rest.as_bytes()))
        } else {
            RE_WORD.find(rest).map(|m| m.end())
        };
        if let Some(len) = word {
            let w = &rest[..len];
            let end = i + len;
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
            // a name that belongs to a sheet: Budget!Rate
            if let Some(n) = src[end..].strip_prefix('!').and_then(|r| RE_WORD.find(r)) {
                let end = end + 1 + n.end();
                if !src[end..].starts_with(['(', '!']) {
                    toks.push(Token { kind: TokKind::Name(src[i..end].to_string()), start: i, end });
                    i = end;
                    continue;
                }
            }
            if src[end..].starts_with('[') {
                if let Some((mut t, n)) = scan_table(&src[end..]) {
                    t.table = Some(w.to_string());
                    toks.push(Token { kind: TokKind::Table(t), start: i, end: end + n });
                    i = end + n;
                    continue;
                }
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
        if c == b'[' {
            if let Some((t, n)) = scan_table(rest) {
                toks.push(Token { kind: TokKind::Table(t), start: i, end: i + n });
                i += n;
                continue;
            }
        }
        // a quoted sheet's name for something: 'My sheet'!Rate
        if c == b'\'' {
            static RE: LazyLock<Regex> = LazyLock::new(|| Regex::new(r"^'(?:[^']|'')+'![A-Za-z_\\\p{L}][A-Za-z0-9_.\\?\p{L}]*").unwrap());
            if let Some(m) = RE.find(rest).filter(|m| !rest[m.end()..].starts_with(['(', '!'])) {
                toks.push(Token { kind: TokKind::Name(m.as_str().to_string()), start: i, end: i + m.end() });
                i += m.end();
                continue;
            }
        }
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
    Table(Box<TableRef>),
    Neg(Box<Expr>),
    Pct(Box<Expr>),
    Bin(BinOp, Box<Expr>, Box<Expr>),
    Func(String, Vec<Expr>),
    Array(Vec<Vec<Expr>>),
    Range(Box<Expr>, Box<Expr>),
    /// A function made on the spot, called: LAMBDA(x,x+1)(5).
    Call(Box<Expr>, Vec<Expr>),
    /// A value worked out already, handed to a function (never written in a formula).
    Given(std::sync::Arc<super::eval::Arr>),
}

/// How deep brackets and signs can go inside one another: a file could otherwise have enough of
/// them to run out of stack. (Excel stops at 64.)
const DEEPEST: usize = 256;

struct P {
    toks: Vec<Token>,
    pos: usize,
    depth: usize,
}

impl P {
    fn peek(&self) -> Option<&TokKind> {
        self.toks.get(self.pos).map(|t| &t.kind)
    }
    fn next(&mut self) -> Option<TokKind> {
        // taken, not copied: the parser never goes back over a token
        let t = self.toks.get_mut(self.pos).map(|t| std::mem::replace(&mut t.kind, TokKind::Space));
        self.pos += 1;
        t
    }
    fn is_op(&self, op: &str) -> bool {
        matches!(self.peek(), Some(TokKind::Op(o)) if *o == op)
    }

    fn expr(&mut self) -> Result<Expr, String> {
        self.deeper(Self::cmp)
    }
    fn deeper(&mut self, f: fn(&mut Self) -> Result<Expr, String>) -> Result<Expr, String> {
        if self.depth >= DEEPEST {
            return Err("The formula has too many levels of nesting".into());
        }
        self.depth += 1;
        let e = f(self);
        self.depth -= 1;
        e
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
            let e = self.deeper(Self::unary)?;
            return Ok(Expr::Neg(Box::new(e)));
        }
        if self.is_op("+") {
            self.pos += 1;
            return self.deeper(Self::unary);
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
        while matches!(l, Expr::Func(..) | Expr::Call(..)) && matches!(self.peek(), Some(TokKind::LParen)) {
            self.pos += 1;
            l = Expr::Call(Box::new(l), self.args("LAMBDA")?);
        }
        while matches!(self.peek(), Some(TokKind::Colon)) {
            self.pos += 1;
            let r = self.primary()?;
            l = Expr::Range(Box::new(l), Box::new(r));
        }
        Ok(l)
    }
    /// What's in a function's brackets, after the first.
    fn args(&mut self, name: &str) -> Result<Vec<Expr>, String> {
        let mut args = Vec::new();
        if matches!(self.peek(), Some(TokKind::RParen)) {
            self.pos += 1;
            return Ok(args);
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
        Ok(args)
    }
    fn primary(&mut self) -> Result<Expr, String> {
        match self.next() {
            Some(TokKind::Num(n)) => Ok(Expr::Num(n)),
            Some(TokKind::Str(s)) => Ok(Expr::Str(s)),
            Some(TokKind::Bool(b)) => Ok(Expr::Bool(b)),
            Some(TokKind::Err(e)) => Ok(Expr::Err(e)),
            Some(TokKind::Ref(r)) => Ok(Expr::Ref(r)),
            Some(TokKind::Name(n)) => Ok(Expr::Name(n)),
            Some(TokKind::Table(t)) => Ok(Expr::Table(Box::new(t))),
            Some(TokKind::LParen) => {
                let e = self.expr()?;
                match self.next() {
                    Some(TokKind::RParen) => Ok(e),
                    _ => Err("Missing )".into()),
                }
            }
            Some(TokKind::Func(name)) => {
                let args = self.args(&name)?;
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
    let mut p = P { toks, pos: 0, depth: 0 };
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

/// Rewrites references to tables (Sales[Amount]); None leaves one as it is.
pub fn rewrite_tables(src: &str, mut f: impl FnMut(&TableRef) -> Option<String>) -> String {
    if !src.contains('[') {
        return src.to_string();
    }
    rewrite(src, |k| if let TokKind::Table(t) = k { f(t) } else { None })
}

/// Rewrites names that stand on their own, such as a table's.
pub fn rewrite_names(src: &str, mut f: impl FnMut(&str) -> Option<String>) -> String {
    rewrite(src, |k| if let TokKind::Name(n) = k { f(n) } else { None })
}

pub(crate) fn rewrite(src: &str, mut f: impl FnMut(&TokKind) -> Option<String>) -> String {
    let Ok(toks) = tokenize(src) else { return src.to_string() };
    let mut out = String::with_capacity(src.len());
    let mut last = 0;
    for t in toks {
        if let Some(new) = f(&t.kind) {
            out.push_str(&src[last..t.start]);
            out.push_str(&new);
            last = t.end;
        }
    }
    out.push_str(&src[last..]);
    out
}

#[cfg(test)]
mod tests {
    /// The quick scanner and the regular expressions split every formula the same way.
    #[test]
    fn quick_scanner_matches_regex() {
        let same = |f: &str| {
            let k = |q: bool| super::tokenize_with(f, q).map(|v| v.into_iter().map(|t| (format!("{:?}", t.kind), t.start, t.end)).collect::<Vec<_>>());
            assert_eq!(k(true), k(false), "{}", f);
        };
        for f in [
            "IF(D13>0,D13,SUMIFS('Cash report'!$F:$F,'Cash report'!$G:$G,Parameters!$D$3)+IF(D3=\"Royal Society of Chemistry\",-SUMIFS('Cash report'!$F:$F,'Cash report'!$G:$G,\"EXCLUDE\"),0))",
            "_xlfn.XLOOKUP(A1,'It''s'!B:B,[1]Sheet1!$C$1:$C$9)", "LOG10(A1)+ATAN2(1,2)", "SUM(1:3)+SUM($1:$3)", "Sheet1!#REF!+1", "A1:B2:C3", "XFE1+XFD1048576+XFD1048577",
            "1.5E+3*.5+2.", "A1.5", "tax_rate*A1", "R1C1", "B2:A1", "Übersicht!A1+Zürich", "ABC", "TRUE&FALSE", "A1#", "A0", "A00012", "{1,2;3,-4}", "A1 B1", "3 A1", "2:2", "A:A", "A$:B", "''!A1", "'a'b!A1", "@A1:A3",
        ] {
            same(f);
        }
        // and random runs of pieces that formulas are made of
        let bits = ["A1", "$B$2", "AB12", "XFE9", "C", "$C", ":", "1", "12", "1.5", ".", "E5", "e+3", "(", ")", ",", "!", "'", "''", "Sheet1", "'My Sheet'", "[1]", "SUM(", "IF(", "_x", "é", "日本", "$", "#REF!", "#N/A", "\"t\"", " ", "+", "-", "%", "&", "<=", "TRUE", "1048576", "1048577", "00001", "_", "{", ";", "}", "\\", "LOG10("];
        let mut x = 12345u64;
        for _ in 0..300_000 {
            let mut f = String::new();
            for _ in 0..(2 + x % 7) {
                x = x.wrapping_mul(6364136223846793005).wrapping_add(1442695040888963407);
                f.push_str(bits[(x >> 33) as usize % bits.len()]);
            }
            same(&f);
        }
    }

    use super::*;

    /// Every form Excel writes, there and back.
    #[test]
    fn table_references() {
        for f in ["Sales[Amount]", "Sales[]", "Sales[#Totals]", "Sales[[#Headers],[Amount]]", "Sales[[Q1]:[Q4]]", "Sales[[#Headers],[#Data],[Q1]:[Q4]]", "Sales[@Amount]", "[@Amount]", "[@[Unit price]]", "[@[Q1]:[Q4]]", "Sales[It''s]", "Sales['#Items]", "Sales[a'[b']c]", "[Amount]", "[@]", "Sales[Größe]"] {
            let Ok(Expr::Table(t)) = parse(f) else { panic!("{}", f) };
            assert_eq!(t.to_text(false), f);
        }
        let Ok(Expr::Table(t)) = parse("Sales[@[Unit price]]") else { panic!() };
        assert_eq!(t.to_text(true), "Sales[[#This Row],[Unit price]]");
        assert_eq!(parse("Sales[[#This Row],[Unit price]]").unwrap(), Expr::Table(t));
        assert!(parse("SUM(Sales[[#Headers], [Q1]:[Q2]])*[@Rate]-'My Sheet'!A1").is_ok());
        // still links to other workbooks
        assert!(matches!(parse("[Budget.xlsx]Sheet1!A1"), Ok(Expr::Ref(_))) && matches!(parse("[1]Sheet1!$A$1:$B$2"), Ok(Expr::Ref(_))));
        assert_eq!(rewrite_tables("SUM(Sales[Amount])+[@Qty]", |t| (t.table.is_none()).then(|| "X".into())), "SUM(Sales[Amount])+X");
    }

    #[test]
    fn names() {
        for (f, n) in [("VAT_Rate", "VAT_Rate"), ("Main!Local", "Main!Local"), ("'My data'!Local", "'My data'!Local"), ("Größe.2", "Größe.2"), ("a\\b?", "a\\b?")] {
            assert_eq!(parse(f), Ok(Expr::Name(n.into())), "{}", f);
        }
        assert!(parse("SUM('It''s'!Local)*Main!Rate+Main!A1").is_ok());
        assert_eq!(rewrite_names("Rate+Main!Rate+'x y'!Rate", |n| (n != "Rate").then(|| "Z".into())), "Rate+Z+Z");
    }

    #[test]
    fn endless_nesting_is_refused() {
        for n in [200, 100_000] {
            assert_eq!(parse(&format!("{}1{}", "(".repeat(n), ")".repeat(n))).is_ok(), n < 256);
            assert_eq!(parse(&format!("{}1", "-".repeat(n))).is_ok(), n < 256);
        }
    }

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
