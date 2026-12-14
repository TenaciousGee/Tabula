//! Excel criteria strings (">=10", "<>", "a*", "~*", "=") used by *IF/*IFS and D-functions,
//! plus wildcard matching shared with MATCH/VLOOKUP/XLOOKUP/SEARCH.

use crate::value::{Value, XlError, parse_number_text};

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Op {
    Eq,
    Ne,
    Lt,
    Le,
    Gt,
    Ge,
}

#[derive(Clone, Debug)]
enum CVal {
    Num(f64),
    /// original text, lower-cased text, has wildcards
    Text(String, String, bool),
    Bool(bool),
    Err(XlError),
    Blank,
}

#[derive(Clone, Debug)]
pub struct Criterion {
    op: Op,
    val: CVal,
}

pub fn has_wildcards(s: &str) -> bool {
    s.contains(['*', '?', '~'])
}

/// Case-insensitive glob with Excel's `*`, `?` and `~` escape.
pub fn wildcard_match(pattern: &str, text: &str) -> bool {
    let p: Vec<char> = pattern.to_lowercase().chars().collect();
    let t: Vec<char> = text.to_lowercase().chars().collect();
    // tokens: (char, is_literal)
    let mut toks: Vec<(char, bool)> = Vec::new();
    let mut i = 0;
    while i < p.len() {
        if p[i] == '~' && i + 1 < p.len() && matches!(p[i + 1], '*' | '?' | '~') {
            toks.push((p[i + 1], true));
            i += 2;
        } else {
            toks.push((p[i], false));
            i += 1;
        }
    }
    let (mut ti, mut pi) = (0usize, 0usize);
    let (mut star, mut mark) = (None::<usize>, 0usize);
    while ti < t.len() {
        if pi < toks.len() && ((toks[pi].0 == '?' && !toks[pi].1) || (toks[pi].0 == t[ti] && (toks[pi].1 || (toks[pi].0 != '*' && toks[pi].0 != '?')))) {
            ti += 1;
            pi += 1;
        } else if pi < toks.len() && toks[pi].0 == '*' && !toks[pi].1 {
            star = Some(pi);
            mark = ti;
            pi += 1;
        } else if let Some(s) = star {
            pi = s + 1;
            mark += 1;
            ti = mark;
        } else {
            return false;
        }
    }
    while pi < toks.len() && toks[pi].0 == '*' && !toks[pi].1 {
        pi += 1;
    }
    pi == toks.len()
}

/// Find a wildcard pattern within text (for SEARCH); returns char index of match start.
pub fn wildcard_find(pattern: &str, text: &str, start: usize) -> Option<usize> {
    let t: Vec<char> = text.chars().collect();
    for i in start..=t.len() {
        for j in i..=t.len() {
            let sub: String = t[i..j].iter().collect();
            if wildcard_match(pattern, &sub) {
                return Some(i);
            }
        }
    }
    None
}

impl Criterion {
    pub fn parse(v: &Value) -> Criterion {
        match v {
            Value::Number(n) => Criterion { op: Op::Eq, val: CVal::Num(*n) },
            Value::Bool(b) => Criterion { op: Op::Eq, val: CVal::Bool(*b) },
            Value::Error(e) => Criterion { op: Op::Eq, val: CVal::Err(*e) },
            Value::Empty => Criterion { op: Op::Eq, val: CVal::Num(0.0) },
            Value::Text(s) => {
                let (op, rest) = if let Some(r) = s.strip_prefix("<=") {
                    (Op::Le, r)
                } else if let Some(r) = s.strip_prefix(">=") {
                    (Op::Ge, r)
                } else if let Some(r) = s.strip_prefix("<>") {
                    (Op::Ne, r)
                } else if let Some(r) = s.strip_prefix('<') {
                    (Op::Lt, r)
                } else if let Some(r) = s.strip_prefix('>') {
                    (Op::Gt, r)
                } else if let Some(r) = s.strip_prefix('=') {
                    (Op::Eq, r)
                } else {
                    (Op::Eq, s.as_str())
                };
                let val = if rest.is_empty() {
                    CVal::Blank
                } else if let Some((n, _)) = parse_number_text(rest) {
                    CVal::Num(n)
                } else if rest.eq_ignore_ascii_case("TRUE") {
                    CVal::Bool(true)
                } else if rest.eq_ignore_ascii_case("FALSE") {
                    CVal::Bool(false)
                } else if let Some(e) = XlError::parse(rest) {
                    CVal::Err(e)
                } else {
                    CVal::Text(rest.to_string(), rest.to_lowercase(), has_wildcards(rest))
                };
                Criterion { op, val }
            }
        }
    }

    pub fn matches(&self, v: &Value) -> bool {
        let ord_ok = |o: std::cmp::Ordering| -> bool {
            use std::cmp::Ordering::*;
            match self.op {
                Op::Eq => o == Equal,
                Op::Ne => o != Equal,
                Op::Lt => o == Less,
                Op::Le => o != Greater,
                Op::Gt => o == Greater,
                Op::Ge => o != Less,
            }
        };
        match &self.val {
            CVal::Blank => {
                let blank = matches!(v, Value::Empty) || matches!(v, Value::Text(s) if s.is_empty());
                match self.op {
                    Op::Eq => blank,
                    Op::Ne => !matches!(v, Value::Empty),
                    _ => false,
                }
            }
            CVal::Num(n) => {
                let cell_num = match v {
                    Value::Number(x) => Some(*x),
                    Value::Text(s) if matches!(self.op, Op::Eq | Op::Ne) => parse_number_text(s).map(|x| x.0),
                    _ => None,
                };
                match cell_num {
                    Some(x) => ord_ok(x.partial_cmp(n).unwrap_or(std::cmp::Ordering::Equal)),
                    None => self.op == Op::Ne,
                }
            }
            CVal::Bool(b) => match v {
                Value::Bool(x) => ord_ok(x.cmp(b)),
                _ => self.op == Op::Ne,
            },
            CVal::Err(e) => match v {
                Value::Error(x) => (x == e) == (self.op == Op::Eq),
                _ => self.op == Op::Ne,
            },
            CVal::Text(t, tl, wild) => match v {
                Value::Text(s) => {
                    let eq = || if *wild { wildcard_match(t, s) } else if s.is_ascii() && t.is_ascii() { s.eq_ignore_ascii_case(t) } else { s.to_lowercase() == *tl };
                    match self.op {
                        Op::Eq => eq(),
                        Op::Ne => !eq(),
                        _ => ord_ok(s.to_lowercase().cmp(tl)),
                    }
                }
                _ => self.op == Op::Ne,
            },
        }
    }

    /// For an "equals" criterion on a single value, the key to look up in a criteria index.
    pub fn eq_key(&self) -> Option<super::eval::LKey> {
        if self.op != Op::Eq {
            return None;
        }
        match &self.val {
            CVal::Num(n) => Some(super::eval::num_key(*n)),
            CVal::Text(t, _, false) => Some(super::eval::text_key(t)),
            CVal::Bool(b) => Some(super::eval::LKey::Bool(*b)),
            CVal::Err(e) => Some(super::eval::LKey::Err(*e)),
            _ => None,
        }
    }

    pub fn matches_blank(&self) -> bool {
        self.matches(&Value::Empty)
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn crit() {
        let t = |s: &str| Criterion::parse(&Value::Text(s.into()));
        assert!(t(">5").matches(&Value::Number(6.0)));
        assert!(!t(">5").matches(&Value::Text("6".into())));
        assert!(t("<>5").matches(&Value::Empty));
        assert!(t("a*").matches(&Value::Text("Apple".into())));
        assert!(t("=").matches(&Value::Empty));
        assert!(!t("=").matches(&Value::Number(0.0)));
        assert!(t("<>").matches(&Value::Number(0.0)));
        assert!(t("?pple").matches(&Value::Text("apple".into())));
        assert!(t("~*").matches(&Value::Text("*".into())));
        assert!(!t("~*").matches(&Value::Text("a".into())));
        assert!(Criterion::parse(&Value::Number(5.0)).matches(&Value::Text("5".into())));
    }
}
