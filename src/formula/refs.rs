//! Reference rewriting: relative shifting on copy/fill, row/column insert/delete adjustment,
//! sheet renames, and F4 absolute/relative cycling.

use super::parser::{RefKind, RefTok, rewrite_refs, tokenize, TokKind};
use crate::address::{MAX_COLS, MAX_ROWS};

/// Shift relative parts of every reference (copy/paste, fill down/right).
pub fn shift_formula(f: &str, dr: i64, dc: i64) -> String {
    rewrite_refs(f, |r| {
        let mut n = r.clone();
        if r.invalid {
            return n;
        }
        let mv = |v: u32, abs: bool, d: i64, max: u32| -> Option<u32> {
            if abs {
                return Some(v);
            }
            let x = v as i64 + d;
            if x < 0 || x >= max as i64 { None } else { Some(x as u32) }
        };
        let mut ok = true;
        if r.kind != RefKind::Cols {
            match (mv(r.r1, r.abs[1], dr, MAX_ROWS), mv(r.r2, r.abs[3], dr, MAX_ROWS)) {
                (Some(a), Some(b)) => {
                    n.r1 = a;
                    n.r2 = b;
                }
                _ => ok = false,
            }
        }
        if r.kind != RefKind::Rows {
            match (mv(r.c1, r.abs[0], dc, MAX_COLS), mv(r.c2, r.abs[2], dc, MAX_COLS)) {
                (Some(a), Some(b)) => {
                    n.c1 = a;
                    n.c2 = b;
                }
                _ => ok = false,
            }
        }
        if !ok {
            n.invalid = true;
        }
        n
    })
}

#[derive(Clone, Copy, PartialEq, Eq)]
pub enum Axis {
    Rows,
    Cols,
}

/// Adjust references after inserting (count > 0) or deleting (count < 0) rows/cols at `at`
/// in sheet `target`. `own_sheet` is the sheet the formula lives in.
pub fn adjust_insert_delete(f: &str, own_sheet: &str, target: &str, axis: Axis, at: u32, count: i64) -> String {
    rewrite_refs(f, |r| {
        let mut n = r.clone();
        let sheet = r.sheet.as_deref().unwrap_or(own_sheet);
        if !sheet.eq_ignore_ascii_case(target) || r.invalid {
            return n;
        }
        let (lo, hi, whole) = match axis {
            Axis::Rows => (r.r1, r.r2, r.kind == RefKind::Cols),
            Axis::Cols => (r.c1, r.c2, r.kind == RefKind::Rows),
        };
        if whole {
            return n;
        }
        let max = if axis == Axis::Rows { MAX_ROWS } else { MAX_COLS } as i64;
        let (nlo, nhi): (i64, i64);
        if count > 0 {
            nlo = if lo >= at { lo as i64 + count } else { lo as i64 };
            nhi = if hi >= at { hi as i64 + count } else { hi as i64 };
        } else {
            let del = -count;
            let d_end = at as i64 + del - 1; // inclusive
            let map = |v: u32| -> Option<i64> {
                let v = v as i64;
                if v < at as i64 { Some(v) } else if v > d_end { Some(v - del) } else { None }
            };
            match (map(lo), map(hi)) {
                (Some(a), Some(b)) => {
                    nlo = a;
                    nhi = b;
                }
                (None, None) => {
                    n.invalid = true;
                    return n;
                }
                (None, Some(b)) => {
                    nlo = at as i64;
                    nhi = b;
                }
                (Some(a), None) => {
                    nlo = a;
                    nhi = at as i64 - 1;
                }
            }
        }
        if nhi >= max || nlo >= max {
            n.invalid = true;
            return n;
        }
        match axis {
            Axis::Rows => {
                n.r1 = nlo as u32;
                n.r2 = nhi as u32;
            }
            Axis::Cols => {
                n.c1 = nlo as u32;
                n.c2 = nhi as u32;
            }
        }
        n
    })
}

pub fn rename_sheet(f: &str, old: &str, new: &str) -> String {
    let f = rewrite_refs(f, |r| {
        let mut n = r.clone();
        if let Some(s) = &r.sheet {
            if s.eq_ignore_ascii_case(old) {
                n.sheet = Some(new.to_string());
            }
        }
        n
    });
    // names that belong to the sheet
    if !f.contains('!') {
        return f;
    }
    super::parser::rewrite_names(&f, |n| {
        let (s, name) = crate::names::split(n);
        s.filter(|s| s.eq_ignore_ascii_case(old)).map(|_| format!("{}!{}", super::parser::quote_sheet(new), name))
    })
}

pub fn invalidate_sheet(f: &str, name: &str) -> String {
    rewrite_refs(f, |r| {
        let mut n = r.clone();
        if let Some(s) = &r.sheet {
            if s.eq_ignore_ascii_case(name) {
                n.invalid = true;
            }
        }
        n
    })
}

/// F4: cycle the reference at/just before the caret through $A$1 -> A$1 -> $A1 -> A1.
/// Returns new text and new caret position (byte offsets).
pub fn cycle_abs(src: &str, caret: usize) -> (String, usize) {
    let body = src.strip_prefix('=').unwrap_or(src);
    let off = src.len() - body.len();
    let Ok(toks) = tokenize(body) else { return (src.to_string(), caret) };
    let c = caret.saturating_sub(off);
    for t in toks {
        if let TokKind::Ref(r) = &t.kind {
            if c >= t.start && c <= t.end {
                let mut n: RefTok = r.clone();
                let next = |a: bool, b: bool| -> (bool, bool) {
                    match (a, b) {
                        (false, false) => (true, true),
                        (true, true) => (false, true),
                        (false, true) => (true, false),
                        (true, false) => (false, false),
                    }
                };
                let (c1, r1) = next(r.abs[0], r.abs[1]);
                let (c2, r2) = next(r.abs[2], r.abs[3]);
                n.abs = [c1, r1, c2, r2];
                let txt = n.to_text();
                let out = format!("{}{}{}{}", &src[..off], &body[..t.start], txt, &body[t.end..]);
                return (out, off + t.start + txt.len());
            }
        }
    }
    (src.to_string(), caret)
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn shifts() {
        assert_eq!(shift_formula("A1+$B$1+B$2+$C3", 1, 1), "B2+$B$1+C$2+$C4");
        assert_eq!(shift_formula("SUM(A:A)", 5, 1), "SUM(B:B)");
        assert_eq!(shift_formula("A1", -1, 0), "#REF!");
        assert_eq!(adjust_insert_delete("SUM(A1:A10)", "S", "S", Axis::Rows, 4, 2), "SUM(A1:A12)");
        assert_eq!(adjust_insert_delete("SUM(A1:A10)", "S", "S", Axis::Rows, 0, -3), "SUM(A1:A7)");
        assert_eq!(adjust_insert_delete("A5", "S", "S", Axis::Rows, 4, -1), "#REF!");
        assert_eq!(cycle_abs("=A1", 3).0, "=$A$1");
    }
}
