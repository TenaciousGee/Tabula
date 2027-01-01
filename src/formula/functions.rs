//! Excel worksheet functions.

use super::criteria::{Criterion, has_wildcards, wildcard_find, wildcard_match};
use super::eval::{Arr, Ctx, EV};
use super::parser::Expr;
use crate::address::{MAX_COLS, MAX_ROWS, Range};
use crate::numfmt::{self, excel_date, serial_to_naive, serial_to_ymd};
use crate::value::{Value, XlError, compare_values, number_to_string, parse_number_text};
use chrono::Datelike;
use std::sync::Arc;

type R<T> = Result<T, XlError>;

pub const FUNCTION_NAMES: &[&str] = &[
    "ABS", "ADDRESS", "AND", "ARRAYTOTEXT", "AVERAGE", "AVERAGEA", "AVERAGEIF", "AVERAGEIFS", "CEILING", "CEILING.MATH", "CHAR", "CHOOSE", "CLEAN", "CODE", "COLUMN",
    "COLUMNS", "CONCAT", "CONCATENATE", "COUNT", "COUNTA", "COUNTBLANK", "COUNTIF", "COUNTIFS", "DATE", "DATEDIF", "DATEVALUE", "DAVERAGE", "DAY",
    "DAYS", "DCOUNT", "DCOUNTA", "DGET", "DMAX", "DMIN", "DOLLAR", "DSUM", "EDATE", "EOMONTH", "ERROR.TYPE", "EVEN", "EXACT", "EXP", "FALSE", "FILTER",
    "FIND", "FIXED", "FLOOR", "FLOOR.MATH", "FUZZYCOMPARE", "FUZZYDISTANCE", "FUZZYMATCH", "FUZZYSCORE", "FUZZYSEARCH", "FV", "GROUPBY", "HLOOKUP", "HOUR", "HSTACK", "HYPERLINK", "IF", "IFERROR", "IFNA", "IFS", "INDEX", "INDIRECT", "INT", "IPMT", "IRR", "ISBLANK",
    "ISERR", "ISERROR", "ISEVEN", "ISFORMULA", "ISLOGICAL", "ISNA", "ISNONTEXT", "ISNUMBER", "ISODD", "ISOWEEKNUM", "ISTEXT", "LAMBDA", "LARGE", "LEFT", "LEN", "LET",
    "LN", "LOG", "LOG10", "LOOKUP", "LOWER", "MATCH", "MAX", "MAXA", "MAXIFS", "MEDIAN", "MID", "MIN", "MINA", "MINIFS", "MINUTE", "MOD", "MODE", "MODE.SNGL",
    "MONTH", "MROUND", "N", "NA", "NETWORKDAYS", "NOT", "NOW", "NPER", "NPV", "NUMBERVALUE", "ODD", "OFFSET", "OR", "PERCENTOF", "PI", "PMT", "POWER", "PPMT",
    "PRODUCT", "PROPER", "PV", "RAND", "RANDBETWEEN", "RANK", "RANK.EQ", "RATE", "REPLACE", "REPT", "RIGHT", "ROUND", "ROUNDDOWN", "ROUNDUP", "ROW",
    "ROWS", "SEARCH", "SECOND", "SEQUENCE", "SIGN", "SLN", "SMALL", "SORT", "SQRT", "STDEV", "STDEV.P", "STDEV.S", "STDEVP", "SUBSTITUTE", "SUBTOTAL",
    "SUM", "SUMIF", "SUMIFS", "SUMPRODUCT", "SUMSQ", "SWITCH", "T", "TEXT", "TEXTAFTER", "TEXTBEFORE", "TEXTJOIN", "TEXTSPLIT", "TIME", "TIMEVALUE",
    "TODAY", "TRANSPOSE", "TRIM", "TRUE", "TRUNC", "UNIQUE", "UPPER", "VALUE", "VAR", "VAR.P", "VAR.S", "VARP", "VLOOKUP", "VSTACK", "WEEKDAY", "WEEKNUM",
    "WORKDAY", "XIRR", "XLOOKUP", "XMATCH", "XNPV", "XOR", "YEAR", "YEARFRAC",
];

/// Functions Excel stores with the _xlfn. prefix in XLSX files.
pub const FUTURE_FUNCTIONS: &[&str] = &[
    "XLOOKUP", "XMATCH", "IFS", "MAXIFS", "MINIFS", "SWITCH", "CONCAT", "TEXTJOIN", "FILTER", "SORT", "UNIQUE", "SEQUENCE", "TEXTBEFORE", "TEXTAFTER",
    "TEXTSPLIT", "IFNA", "DAYS", "ISOWEEKNUM", "CEILING.MATH", "FLOOR.MATH", "STDEV.S", "STDEV.P", "VAR.S", "VAR.P", "RANK.EQ", "NUMBERVALUE",
    "ISFORMULA", "XOR", "MODE.SNGL", "ARRAYTOTEXT", "GROUPBY", "HSTACK", "LAMBDA", "LET", "PERCENTOF", "VSTACK",
];

macro_rules! argc {
    ($args:expr, $min:expr, $max:expr) => {
        #[allow(unused_comparisons)]
        if $args.len() < $min || $args.len() > $max {
            return EV::err(XlError::Value);
        }
    };
}

macro_rules! tryv {
    ($e:expr) => {
        match $e {
            Ok(v) => v,
            Err(e) => return EV::err(e),
        }
    };
}

fn is_multi(ev: &EV) -> bool {
    match ev {
        EV::V(_) => false,
        EV::A(a) => a.rows * a.cols > 1,
        EV::R(_, r) => r.rows() > 1 || r.cols() > 1,
    }
}

/// Evaluate args and apply a scalar function, lifting over arrays element-wise.
pub(super) fn lift(ctx: &Ctx, args: &[Expr], f: impl Fn(&[Value]) -> Value) -> EV {
    let evs: Vec<EV> = args.iter().map(|a| ctx.eval(a)).collect();
    lift_evs(ctx, &evs, f)
}

fn lift_evs(ctx: &Ctx, evs: &[EV], f: impl Fn(&[Value]) -> Value) -> EV {
    if !evs.iter().any(is_multi) {
        let vals: Vec<Value> = evs.iter().map(|e| ctx.scalar(e)).collect();
        return EV::V(f(&vals));
    }
    let arrs: Vec<Arc<Arr>> = evs.iter().map(|e| ctx.to_arr(e)).collect();
    let rows = arrs.iter().map(|a| a.rows).max().unwrap();
    let cols = arrs.iter().map(|a| a.cols).max().unwrap();
    let mut data = Vec::with_capacity(rows * cols);
    for r in 0..rows {
        for c in 0..cols {
            let vals: Vec<Value> = arrs
                .iter()
                .map(|a| {
                    if (a.rows == 1 || r < a.rows) && (a.cols == 1 || c < a.cols) {
                        a.get(r, c).clone()
                    } else {
                        Value::Error(XlError::NA)
                    }
                })
                .collect();
            data.push(f(&vals));
        }
    }
    EV::A(Arc::new(Arr::new(rows, cols, data)))
}

fn num(v: &Value) -> R<f64> {
    v.to_number()
}
fn text(v: &Value) -> R<String> {
    v.to_text()
}
fn opt_num(vals: &[Value], i: usize, def: f64) -> R<f64> {
    match vals.get(i) {
        None | Some(Value::Empty) => Ok(def),
        Some(v) => num(v),
    }
}
fn nv(r: R<f64>) -> Value {
    match r {
        Ok(n) if n.is_finite() => Value::Number(n),
        Ok(_) => Value::Error(XlError::Num),
        Err(e) => Value::Error(e),
    }
}
fn tv(r: R<String>) -> Value {
    match r {
        Ok(s) => Value::Text(s),
        Err(e) => Value::Error(e),
    }
}
fn bv(r: R<bool>) -> Value {
    match r {
        Ok(b) => Value::Bool(b),
        Err(e) => Value::Error(e),
    }
}

/// Excel ROUND: half away from zero, applied on the 15-significant-digit value.
pub fn xl_round(x: f64, d: i32, mode: i8) -> f64 {
    let m = 10f64.powi(d.abs());
    let scaled = if d >= 0 { x * m } else { x / m };
    let scaled = crate::value::round15(scaled);
    let r = match mode {
        0 => scaled.round(),
        1 => if scaled >= 0.0 { scaled.ceil() } else { scaled.floor() },
        _ => scaled.trunc(),
    };
    let res = if d >= 0 { r / m } else { r * m };
    crate::value::round15(res)
}

// ---------------------------------------------------------------------------
// Numeric collection (SUM, AVERAGE, COUNT, ...)
// ---------------------------------------------------------------------------

#[derive(Clone, Copy, Default)]
struct Collect {
    /// SUBTOTAL: Some(include_manual_hidden)
    subtotal: Option<bool>,
    /// COUNTA-style: count any non-empty
    all_values: bool,
    /// AVERAGEA/MAXA style: text = 0, bools = 1/0 in refs
    a_mode: bool,
}

fn collect_values(args: &[Expr], ctx: &Ctx, opt: Collect) -> R<Vec<Value>> {
    let mut out = Vec::new();
    for a in args {
        let ev = ctx.eval(a);
        match ev {
            EV::V(v) => {
                if matches!(a, Expr::Missing) {
                    continue;
                }
                if opt.subtotal.is_some() {
                    return Err(XlError::Value);
                }
                out.push(v);
            }
            EV::A(arr) => {
                if opt.subtotal.is_some() {
                    return Err(XlError::Value);
                }
                for v in arr.data.iter() {
                    out.push(v.clone());
                }
            }
            EV::R(s, r) => {
                let mut err = None;
                ctx.for_each_cell(s, r, |rr, cc, v| {
                    if err.is_some() {
                        return;
                    }
                    if let Some(manual) = opt.subtotal {
                        if ctx.is_hidden_row(s, rr, manual) || ctx.cell_has_subtotal(s, rr, cc) {
                            return;
                        }
                    }
                    out.push(match v {
                        // mark ref-sourced values so text/bools are ignored
                        Value::Text(t) => Value::Text(format!("\u{1}{}", t)),
                        Value::Bool(b) => Value::Text(format!("\u{2}{}", if b { 1 } else { 0 })),
                        Value::Error(e) if opt.all_values => Value::Error(e),
                        Value::Error(e) => {
                            err = Some(e);
                            Value::Empty
                        }
                        v => v,
                    });
                });
                if let Some(e) = err {
                    return Err(e);
                }
            }
        }
    }
    Ok(out)
}

/// Numbers per Excel rules: direct args coerce, ref/array text and bools ignored.
fn collect_nums(args: &[Expr], ctx: &Ctx, opt: Collect) -> R<Vec<f64>> {
    let mut out = Vec::new();
    for a in args {
        if matches!(a, Expr::Missing) {
            continue;
        }
        let ev = ctx.eval(a);
        match ev {
            EV::V(v) => {
                if opt.subtotal.is_some() {
                    return Err(XlError::Value);
                }
                match v {
                    Value::Error(e) => return Err(e),
                    Value::Empty => {}
                    v => out.push(v.to_number()?),
                }
            }
            EV::A(arr) => {
                if opt.subtotal.is_some() {
                    return Err(XlError::Value);
                }
                for v in arr.data.iter() {
                    match v {
                        Value::Number(n) => out.push(*n),
                        Value::Error(e) => return Err(*e),
                        Value::Bool(b) if opt.a_mode => out.push(if *b { 1.0 } else { 0.0 }),
                        Value::Text(_) if opt.a_mode => out.push(0.0),
                        _ => {}
                    }
                }
            }
            EV::R(s, r) => {
                let mut err = None;
                ctx.for_each_cell(s, r, |rr, cc, v| {
                    if err.is_some() {
                        return;
                    }
                    if let Some(manual) = opt.subtotal {
                        if ctx.is_hidden_row(s, rr, manual) || ctx.cell_has_subtotal(s, rr, cc) {
                            return;
                        }
                    }
                    match v {
                        Value::Number(n) => out.push(n),
                        Value::Error(e) => err = Some(e),
                        Value::Bool(b) if opt.a_mode => out.push(if b { 1.0 } else { 0.0 }),
                        Value::Text(_) if opt.a_mode => out.push(0.0),
                        _ => {}
                    }
                });
                if let Some(e) = err {
                    return Err(e);
                }
            }
        }
    }
    Ok(out)
}

fn count_numbers(args: &[Expr], ctx: &Ctx, sub: Option<bool>) -> R<f64> {
    // COUNT never errors on error values; counts numbers (direct numeric text/bools count)
    let mut n = 0.0;
    for a in args {
        if matches!(a, Expr::Missing) {
            continue;
        }
        match ctx.eval(a) {
            EV::V(v) => {
                if sub.is_some() {
                    return Err(XlError::Value);
                }
                match v {
                    Value::Number(_) | Value::Bool(_) => n += 1.0,
                    Value::Text(t) if parse_number_text(&t).is_some() => n += 1.0,
                    _ => {}
                }
            }
            EV::A(arr) => n += arr.data.iter().filter(|v| matches!(v, Value::Number(_))).count() as f64,
            EV::R(s, r) => ctx.for_each_cell(s, r, |rr, cc, v| {
                if let Some(manual) = sub {
                    if ctx.is_hidden_row(s, rr, manual) || ctx.cell_has_subtotal(s, rr, cc) {
                        return;
                    }
                }
                if matches!(v, Value::Number(_)) {
                    n += 1.0
                }
            }),
        }
    }
    Ok(n)
}

fn count_a(args: &[Expr], ctx: &Ctx, sub: Option<bool>) -> R<f64> {
    let mut n = 0.0;
    for a in args {
        if matches!(a, Expr::Missing) {
            continue;
        }
        match ctx.eval(a) {
            EV::V(_) => {
                if sub.is_some() {
                    return Err(XlError::Value);
                }
                n += 1.0
            }
            EV::A(arr) => n += arr.data.iter().filter(|v| !v.is_empty()).count() as f64,
            EV::R(s, r) => ctx.for_each_cell(s, r, |rr, cc, _| {
                if let Some(manual) = sub {
                    if ctx.is_hidden_row(s, rr, manual) || ctx.cell_has_subtotal(s, rr, cc) {
                        return;
                    }
                }
                n += 1.0
            }),
        }
    }
    Ok(n)
}

fn stdev(v: &[f64], sample: bool) -> R<f64> {
    let var = variance(v, sample)?;
    Ok(var.sqrt())
}
fn variance(v: &[f64], sample: bool) -> R<f64> {
    let n = v.len() as f64;
    if (sample && v.len() < 2) || v.is_empty() {
        return Err(XlError::Div0);
    }
    let mean = v.iter().sum::<f64>() / n;
    let ss: f64 = v.iter().map(|x| (x - mean).powi(2)).sum();
    Ok(ss / if sample { n - 1.0 } else { n })
}
fn median(mut v: Vec<f64>) -> R<f64> {
    if v.is_empty() {
        return Err(XlError::Num);
    }
    v.sort_by(|a, b| a.partial_cmp(b).unwrap());
    let n = v.len();
    Ok(if n % 2 == 1 { v[n / 2] } else { (v[n / 2 - 1] + v[n / 2]) / 2.0 })
}

fn sum_kahan(v: &[f64]) -> f64 {
    let mut s = 0.0;
    for x in v {
        s += x;
    }
    s
}

// ---------------------------------------------------------------------------
// Criteria-range helpers
// ---------------------------------------------------------------------------

/// Materialise several equally-shaped ranges; returns arrays plus the number of cells
/// outside the trimmed area (all blank).
fn aligned(ctx: &Ctx, evs: &[EV]) -> R<(Vec<Arc<Arr>>, f64)> {
    let mut shape: Option<(u32, u32)> = None;
    let mut max_rows = 1u32;
    let mut max_cols = 1u32;
    for e in evs {
        let (rws, cls, tr, tc) = match e {
            EV::R(s, r) => {
                let t = ctx.ev.trim(*s, *r);
                (r.rows(), r.cols(), t.rows(), t.cols())
            }
            EV::A(a) => (a.rows as u32, a.cols as u32, a.rows as u32, a.cols as u32),
            EV::V(Value::Error(e)) => return Err(*e),
            EV::V(_) => (1, 1, 1, 1),
        };
        match shape {
            None => shape = Some((rws, cls)),
            Some(s) if s != (rws, cls) => return Err(XlError::Value),
            _ => {}
        }
        max_rows = max_rows.max(tr);
        max_cols = max_cols.max(tc);
    }
    let (rws, cls) = shape.unwrap_or((1, 1));
    let mut out = Vec::new();
    for e in evs {
        match e {
            EV::R(s, r) => {
                let rg = Range::new(r.r1, r.c1, r.r1 + max_rows.min(r.rows()) - 1, r.c1 + max_cols.min(r.cols()) - 1);
                let a = ctx.range_rc(*s, rg);
                if a.rows == rg.rows() as usize && a.cols == rg.cols() as usize {
                    out.push(a);
                } else {
                    // range_rc may trim further; pad to shape
                    let mut data = vec![Value::Empty; (rg.rows() * rg.cols()) as usize];
                    for i in 0..a.rows {
                        for j in 0..a.cols {
                            data[i * rg.cols() as usize + j] = a.get(i, j).clone();
                        }
                    }
                    out.push(Arc::new(Arr::new(rg.rows() as usize, rg.cols() as usize, data)));
                }
            }
            EV::A(a) => out.push(a.clone()),
            EV::V(v) => out.push(Arc::new(Arr::new(1, 1, vec![v.clone()]))),
        }
    }
    let used = (out[0].rows * out[0].cols) as f64;
    let extra = (rws as f64) * (cls as f64) - used;
    Ok((out, extra.max(0.0)))
}

/// Evaluate a criteria function: returns matching row indexes and the outside-area blanks count.
fn ifs_matches(ctx: &Ctx, pairs: &[(EV, Value)], extra_target: Option<&EV>) -> R<(Vec<usize>, Vec<Arc<Arr>>, f64)> {
    let mut evs: Vec<EV> = pairs.iter().map(|p| p.0.clone()).collect();
    if let Some(t) = extra_target {
        evs.push(t.clone());
    }
    let (arrs, extra) = aligned(ctx, &evs)?;
    let n = arrs[0].data.len();
    // With an "equals" criterion on a reference, start from the matching rows in its index
    // and check the other criteria on those rows only.
    let crits: Vec<Criterion> = pairs.iter().map(|p| Criterion::parse(&p.1)).collect();
    let mut best: Option<(usize, Arc<super::eval::CritIndex>, super::eval::LKey)> = None;
    let mut best_len = usize::MAX;
    for (k, (ev, _)) in pairs.iter().enumerate() {
        if let (EV::R(s, r), Some(key)) = (ev, crits[k].eq_key()) {
            let a = &arrs[k];
            if a.rows == 0 || a.cols == 0 {
                continue;
            }
            let rg = Range::new(r.r1, r.c1, r.r1 + a.rows as u32 - 1, r.c1 + a.cols as u32 - 1);
            let ix = ctx.crit_index(*s, rg, a);
            let len = ix.map.get(&key).map(|v| v.len()).unwrap_or(0);
            if len < best_len {
                best_len = len;
                best = Some((k, ix, key));
            }
        }
    }
    if let Some((k0, ix, key)) = best {
        let empty = Vec::new();
        let list = ix.map.get(&key).unwrap_or(&empty);
        let idx: Vec<usize> = list
            .iter()
            .map(|i| *i as usize)
            .filter(|&i| i < n && crits.iter().enumerate().all(|(j, c)| j == k0 || c.matches(&arrs[j].data[i])))
            .collect();
        return Ok((idx, arrs, 0.0));
    }
    let mut mask: Option<Vec<bool>> = None;
    for (k, (ev, cv)) in pairs.iter().enumerate() {
        let m = criteria_mask(ctx, ev, &arrs[k], cv);
        mask = Some(match mask {
            None => m.as_ref().clone(),
            Some(mut x) => {
                for (a, b) in x.iter_mut().zip(m.iter()) {
                    *a = *a && *b;
                }
                x
            }
        });
    }
    let mask = mask.unwrap_or_else(|| vec![true; n]);
    let idx: Vec<usize> = mask.iter().enumerate().filter(|(_, m)| **m).map(|(i, _)| i).collect();
    let blank_all = pairs.iter().all(|p| Criterion::parse(&p.1).matches_blank());
    Ok((idx, arrs, if blank_all { extra } else { 0.0 }))
}

/// Which cells of a criteria range match; memoised per recalculation for references.
fn criteria_mask(ctx: &Ctx, ev: &EV, arr: &Arr, crit: &Value) -> Arc<Vec<bool>> {
    let key = match ev {
        EV::R(s, r) => Some(((*s, r.r1, r.c1, r.r1 + arr.rows as u32, r.c1 + arr.cols as u32), format!("{:?}", crit))),
        _ => None,
    };
    ctx.cached_mask(key, || {
        let c = Criterion::parse(crit);
        arr.data.iter().map(|v| c.matches(v)).collect()
    })
}

/// Lift over array criteria: e.g. SUMIFS(..., {"a","b"}) -> array result.
fn crit_lift(ctx: &Ctx, args: &[Expr], crit_positions: &[usize], f: impl Fn(&[EV]) -> Value) -> EV {
    let evs: Vec<EV> = args.iter().map(|a| ctx.eval(a)).collect();
    let multi: Vec<usize> = crit_positions.iter().copied().filter(|&i| i < evs.len() && is_multi(&evs[i])).collect();
    if multi.is_empty() {
        return EV::V(f(&evs));
    }
    let arrs: Vec<(usize, Arc<Arr>)> = multi.iter().map(|&i| (i, ctx.to_arr(&evs[i]))).collect();
    let rows = arrs.iter().map(|a| a.1.rows).max().unwrap();
    let cols = arrs.iter().map(|a| a.1.cols).max().unwrap();
    let mut data = Vec::new();
    for r in 0..rows {
        for c in 0..cols {
            let mut e2 = evs.clone();
            for (i, a) in &arrs {
                e2[*i] = EV::V(a.get(r, c).clone());
            }
            data.push(f(&e2));
        }
    }
    EV::A(Arc::new(Arr::new(rows, cols, data)))
}

fn sumifs_core(ctx: &Ctx, evs: &[EV], mode: &str) -> Value {
    // evs: [target, r1, c1, r2, c2 ...]
    let target = &evs[0];
    let mut pairs = Vec::new();
    for p in evs[1..].chunks(2) {
        if p.len() != 2 {
            return Value::Error(XlError::Value);
        }
        if !matches!(p[0], EV::R(..) | EV::A(..)) {
            return Value::Error(XlError::Value);
        }
        pairs.push((p[0].clone(), ctx.scalar(&p[1])));
    }
    let (idx, arrs, _) = match ifs_matches(ctx, &pairs, Some(target)) {
        Ok(x) => x,
        Err(e) => return Value::Error(e),
    };
    let t = arrs.last().unwrap();
    let mut nums = Vec::new();
    for i in idx {
        match &t.data[i] {
            Value::Number(n) => nums.push(*n),
            Value::Error(e) => return Value::Error(*e),
            _ => {}
        }
    }
    match mode {
        "SUM" => Value::Number(sum_kahan(&nums)),
        "AVG" => {
            if nums.is_empty() {
                Value::Error(XlError::Div0)
            } else {
                Value::Number(sum_kahan(&nums) / nums.len() as f64)
            }
        }
        "MAX" => Value::Number(nums.iter().cloned().fold(f64::NEG_INFINITY, f64::max).max(if nums.is_empty() { 0.0 } else { f64::NEG_INFINITY })),
        "MIN" => Value::Number(if nums.is_empty() { 0.0 } else { nums.iter().cloned().fold(f64::INFINITY, f64::min) }),
        _ => Value::Error(XlError::Value),
    }
}

/// Resize a reference to the shape of another (SUMIF/AVERAGEIF sum_range semantics).
fn resize_like(target: &EV, like: &EV) -> EV {
    match (target, like) {
        (EV::R(s, t), EV::R(_, l)) => {
            let r2 = (t.r1 + l.rows() - 1).min(MAX_ROWS - 1);
            let c2 = (t.c1 + l.cols() - 1).min(MAX_COLS - 1);
            EV::R(*s, Range::new(t.r1, t.c1, r2, c2))
        }
        _ => target.clone(),
    }
}

// ---------------------------------------------------------------------------
// Lookup helpers
// ---------------------------------------------------------------------------

fn lookup_eq(a: &Value, b: &Value, wildcard: bool) -> bool {
    match (a, b) {
        (Value::Number(x), Value::Number(y)) => x == y,
        (Value::Text(x), Value::Text(y)) => {
            if wildcard && has_wildcards(x) {
                wildcard_match(x, y)
            } else {
                x.to_lowercase() == y.to_lowercase()
            }
        }
        (Value::Bool(x), Value::Bool(y)) => x == y,
        (Value::Empty, Value::Empty) => true,
        _ => false,
    }
}

fn same_type(a: &Value, b: &Value) -> bool {
    matches!((a, b), (Value::Number(_), Value::Number(_)) | (Value::Text(_), Value::Text(_)) | (Value::Bool(_), Value::Bool(_)))
}

/// Excel-style binary search: last position where item <= x (ascending) or >= x (descending).
fn binary_search(items: &[Value], x: &Value, descending: bool) -> Option<usize> {
    if items.is_empty() {
        return None;
    }
    let mut lo: isize = 0;
    let mut hi: isize = items.len() as isize - 1;
    let mut found = None;
    while lo <= hi {
        let mid = (lo + hi) / 2;
        let mut m = mid;
        // skip blanks / mismatched types toward lo
        while m >= lo && !same_type(&items[m as usize], x) {
            m -= 1;
        }
        if m < lo {
            lo = mid + 1;
            continue;
        }
        let o = compare_values(&items[m as usize], x);
        let ok = if descending { o != std::cmp::Ordering::Less } else { o != std::cmp::Ordering::Greater };
        if ok {
            found = Some(m as usize);
            lo = mid + 1;
        } else {
            hi = m - 1;
        }
    }
    found
}

fn vector_of(arr: &Arr) -> Option<Vec<Value>> {
    if arr.rows == 1 || arr.cols == 1 { Some(arr.data.clone()) } else { None }
}

fn xmatch_core(x: &Value, items: &[Value], match_mode: i32, search_mode: i32) -> R<Option<usize>> {
    let n = items.len();
    match search_mode {
        2 | -2 => {
            let desc = search_mode == -2;
            if match_mode == 2 {
                return Err(XlError::Value);
            }
            // binary search for exact / next
            let pos = binary_search(items, x, desc);
            if let Some(p) = pos {
                if lookup_eq(&items[p], x, false) {
                    return Ok(Some(p));
                }
            }
            match match_mode {
                0 => Ok(None),
                -1 => Ok(if desc { pos.map(|p| p + 1).filter(|p| *p < n) } else { pos }),
                1 => Ok(if desc { pos } else { Some(pos.map(|p| p + 1).unwrap_or(0)).filter(|p| *p < n) }),
                _ => Err(XlError::Value),
            }
        }
        1 | -1 => {
            let order: Box<dyn Iterator<Item = usize>> = if search_mode == 1 { Box::new(0..n) } else { Box::new((0..n).rev()) };
            let mut best: Option<usize> = None;
            for i in order {
                let it = &items[i];
                if lookup_eq(x, it, match_mode == 2) && (match_mode != 2 || matches!(x, Value::Text(_)) || same_type(it, x)) {
                    return Ok(Some(i));
                }
                if match_mode == -1 || match_mode == 1 {
                    if !same_type(it, x) {
                        continue;
                    }
                    let o = compare_values(it, x);
                    let cand = (match_mode == -1 && o == std::cmp::Ordering::Less) || (match_mode == 1 && o == std::cmp::Ordering::Greater);
                    if cand {
                        best = match best {
                            None => Some(i),
                            Some(b) => {
                                let ob = compare_values(it, &items[b]);
                                if (match_mode == -1 && ob == std::cmp::Ordering::Greater) || (match_mode == 1 && ob == std::cmp::Ordering::Less) { Some(i) } else { Some(b) }
                            }
                        };
                    }
                }
            }
            Ok(best)
        }
        _ => Err(XlError::Value),
    }
}

// ---------------------------------------------------------------------------
// Date helpers
// ---------------------------------------------------------------------------

fn to_serial(v: &Value) -> R<f64> {
    let n = match v {
        Value::Text(t) => parse_number_text(t).map(|x| x.0).ok_or(XlError::Value)?,
        v => num(v)?,
    };
    if !(0.0..2958466.0).contains(&n) {
        return Err(XlError::Num);
    }
    Ok(n)
}

fn eomonth(start: f64, months: f64) -> R<f64> {
    let (y, m, _) = serial_to_ymd(start).ok_or(XlError::Num)?;
    let total = y as i64 * 12 + (m as i64 - 1) + months.trunc() as i64 + 1;
    let ny = total.div_euclid(12);
    let nm = total.rem_euclid(12) + 1;
    let first_next = excel_date(ny as f64, nm as f64, 1.0).ok_or(XlError::Num)?;
    let r = first_next - 1.0;
    if r < 0.0 { Err(XlError::Num) } else { Ok(r) }
}

fn edate(start: f64, months: f64) -> R<f64> {
    let (y, m, d) = serial_to_ymd(start).ok_or(XlError::Num)?;
    let total = y as i64 * 12 + (m as i64 - 1) + months.trunc() as i64;
    let ny = total.div_euclid(12);
    let nm = total.rem_euclid(12) + 1;
    let last = eomonth(excel_date(ny as f64, nm as f64, 1.0).ok_or(XlError::Num)?, 0.0)?;
    let (_, _, ld) = serial_to_ymd(last).unwrap();
    excel_date(ny as f64, nm as f64, d.min(ld) as f64).ok_or(XlError::Num)
}

fn is_workday(serial: f64, holidays: &[f64]) -> bool {
    let wd = numfmt::weekday_sun1(serial);
    wd != 1 && wd != 7 && !holidays.contains(&serial.floor())
}

fn days_in_year(y: i32) -> f64 {
    if chrono::NaiveDate::from_ymd_opt(y, 2, 29).is_some() { 366.0 } else { 365.0 }
}

fn yearfrac(s: f64, e: f64, basis: i32) -> R<f64> {
    let (s, e) = if s > e { (e, s) } else { (s, e) };
    let (y1, m1, d1) = serial_to_ymd(s).ok_or(XlError::Num)?;
    let (y2, m2, d2) = serial_to_ymd(e).ok_or(XlError::Num)?;
    let (mut d1, mut d2) = (d1 as i64, d2 as i64);
    Ok(match basis {
        0 => {
            let last_feb = |y: i32, m: u32, d: i64| m == 2 && d == if days_in_year(y) == 366.0 { 29 } else { 28 };
            if last_feb(y1, m1, d1) && last_feb(y2, m2, d2) {
                d2 = 30;
            }
            if last_feb(y1, m1, d1) {
                d1 = 30;
            }
            if d2 == 31 && d1 >= 30 {
                d2 = 30;
            }
            if d1 == 31 {
                d1 = 30;
            }
            ((y2 - y1) as f64 * 360.0 + (m2 as f64 - m1 as f64) * 30.0 + (d2 - d1) as f64) / 360.0
        }
        1 => {
            let days = e - s;
            if y1 == y2 {
                days / days_in_year(y1)
            } else if (y2 - y1 == 1) && (m1 > m2 || (m1 == m2 && d1 >= d2)) {
                let span_has_leap = (y1..=y2).any(|y| {
                    let feb29 = chrono::NaiveDate::from_ymd_opt(y, 2, 29);
                    feb29.map(|f| {
                        let fs = numfmt::naive_to_serial(f);
                        fs >= s && fs <= e
                    }).unwrap_or(false)
                });
                days / if span_has_leap { 366.0 } else { 365.0 }
            } else {
                let years = (y2 - y1 + 1) as f64;
                let total: f64 = (y1..=y2).map(days_in_year).sum();
                days / (total / years)
            }
        }
        2 => (e - s) / 360.0,
        3 => (e - s) / 365.0,
        4 => {
            if d1 == 31 {
                d1 = 30;
            }
            if d2 == 31 {
                d2 = 30;
            }
            ((y2 - y1) as f64 * 360.0 + (m2 as f64 - m1 as f64) * 30.0 + (d2 - d1) as f64) / 360.0
        }
        _ => return Err(XlError::Num),
    })
}

// ---------------------------------------------------------------------------
// Financial helpers
// ---------------------------------------------------------------------------

fn fin_pmt(rate: f64, nper: f64, pv: f64, fv: f64, t: f64) -> f64 {
    if rate == 0.0 {
        -(pv + fv) / nper
    } else {
        let f = (1.0 + rate).powf(nper);
        -(rate * (pv * f + fv)) / ((1.0 + rate * t) * (f - 1.0))
    }
}
fn fin_fv(rate: f64, nper: f64, pmt: f64, pv: f64, t: f64) -> f64 {
    if rate == 0.0 {
        -(pv + pmt * nper)
    } else {
        let f = (1.0 + rate).powf(nper);
        -(pv * f + pmt * (1.0 + rate * t) * (f - 1.0) / rate)
    }
}
fn fin_ipmt(rate: f64, per: f64, nper: f64, pv: f64, fv: f64, t: f64) -> f64 {
    let pmt = fin_pmt(rate, nper, pv, fv, t);
    let ip = if per == 1.0 {
        if t == 1.0 { 0.0 } else { -pv * rate }
    } else if t == 1.0 {
        fin_fv(rate, per - 2.0, pmt, pv, 1.0) - pmt
    } else {
        fin_fv(rate, per - 1.0, pmt, pv, 0.0)
    };
    if t == 1.0 && per != 1.0 { ip * rate } else if per == 1.0 { ip } else { ip * rate }
}

fn irr(values: &[f64], guess: f64) -> R<f64> {
    if !values.iter().any(|v| *v > 0.0) || !values.iter().any(|v| *v < 0.0) {
        return Err(XlError::Num);
    }
    let mut r = guess;
    for _ in 0..100 {
        let mut f = 0.0;
        let mut df = 0.0;
        for (i, v) in values.iter().enumerate() {
            let d = (1.0 + r).powi(i as i32);
            f += v / d;
            df -= i as f64 * v / (d * (1.0 + r));
        }
        if df == 0.0 {
            break;
        }
        let nr = r - f / df;
        if (nr - r).abs() < 1e-10 {
            return Ok(nr);
        }
        r = nr;
        if !r.is_finite() || r <= -1.0 {
            break;
        }
    }
    Err(XlError::Num)
}

fn xnpv(rate: f64, vals: &[f64], dates: &[f64]) -> f64 {
    let d0 = dates[0];
    vals.iter().zip(dates).map(|(v, d)| v / (1.0 + rate).powf((d - d0) / 365.0)).sum()
}

// ---------------------------------------------------------------------------
// Database functions
// ---------------------------------------------------------------------------

fn db_values(ctx: &Ctx, args: &[Expr]) -> R<Vec<Value>> {
    if args.len() != 3 {
        return Err(XlError::Value);
    }
    let db = ctx.to_arr(&ctx.eval(&args[0]));
    let field = ctx.eval_scalar(&args[1]);
    let crit = ctx.to_arr(&ctx.eval(&args[2]));
    if db.rows < 1 || crit.rows < 1 {
        return Err(XlError::Value);
    }
    let headers: Vec<String> = (0..db.cols).map(|c| db.get(0, c).display_raw().to_lowercase()).collect();
    let fcol = match &field {
        Value::Number(n) => {
            let i = *n as usize;
            if i < 1 || i > db.cols {
                return Err(XlError::Value);
            }
            Some(i - 1)
        }
        Value::Text(t) => Some(headers.iter().position(|h| *h == t.to_lowercase()).ok_or(XlError::Value)?),
        Value::Empty => None,
        _ => return Err(XlError::Value),
    };
    let mut out = Vec::new();
    for r in 1..db.rows {
        let mut any = crit.rows < 2;
        for cr in 1..crit.rows {
            let mut all = true;
            for cc in 0..crit.cols {
                let cv = crit.get(cr, cc);
                if cv.is_empty() {
                    continue;
                }
                let h = crit.get(0, cc).display_raw().to_lowercase();
                let Some(col) = headers.iter().position(|x| *x == h) else {
                    all = false;
                    break;
                };
                let c = Criterion::parse(cv);
                if !c.matches(db.get(r, col)) {
                    all = false;
                    break;
                }
            }
            if all {
                any = true;
                break;
            }
        }
        if any {
            out.push(match fcol {
                Some(c) => db.get(r, c).clone(),
                None => Value::Bool(true),
            });
        }
    }
    Ok(out)
}

// ---------------------------------------------------------------------------
// Dispatcher
// ---------------------------------------------------------------------------

pub fn call(name: &str, args: &[Expr], ctx: &Ctx) -> EV {
    // the same aggregate over the same cells (=A2/SUM(A:A) down a column) is worked out once
    if args.len() == 1 && matches!(args[0], Expr::Ref(_) | Expr::Range(..) | Expr::Table(_) | Expr::Name(_)) && matches!(name, "SUM" | "SUMSQ" | "PRODUCT" | "AVERAGE" | "AVERAGEA" | "MIN" | "MAX" | "MINA" | "MAXA" | "MEDIAN" | "COUNT" | "COUNTA" | "COUNTBLANK" | "STDEV" | "STDEV.S" | "STDEV.P" | "STDEVP" | "VAR" | "VAR.S" | "VAR.P" | "VARP") {
        let ev = ctx.eval(&args[0]);
        if matches!(ev, EV::R(..)) {
            return ctx.cached_agg(name, &ev, || call_inner(name, args, ctx));
        }
    }
    call_inner(name, args, ctx)
}

fn call_inner(name: &str, args: &[Expr], ctx: &Ctx) -> EV {
    match name {
        // ---------------- Math & aggregates ----------------
        "SUM" => EV::num(sum_kahan(&tryv!(collect_nums(args, ctx, Collect::default())))),
        "SUMSQ" => EV::num(tryv!(collect_nums(args, ctx, Collect::default())).iter().map(|x| x * x).sum()),
        "PRODUCT" => {
            let v = tryv!(collect_nums(args, ctx, Collect::default()));
            EV::num(if v.is_empty() { 0.0 } else { v.iter().product() })
        }
        "AVERAGE" | "AVERAGEA" => {
            let v = tryv!(collect_nums(args, ctx, Collect { a_mode: name == "AVERAGEA", ..Default::default() }));
            if v.is_empty() { EV::err(XlError::Div0) } else { EV::num(sum_kahan(&v) / v.len() as f64) }
        }
        "MIN" | "MAX" | "MINA" | "MAXA" => {
            let v = tryv!(collect_nums(args, ctx, Collect { a_mode: name.ends_with('A'), ..Default::default() }));
            if v.is_empty() {
                return EV::num(0.0);
            }
            EV::num(if name.starts_with("MIN") { v.iter().cloned().fold(f64::INFINITY, f64::min) } else { v.iter().cloned().fold(f64::NEG_INFINITY, f64::max) })
        }
        "MEDIAN" => EV::num(tryv!(median(tryv!(collect_nums(args, ctx, Collect::default()))))),
        "MODE" | "MODE.SNGL" => {
            let v = tryv!(collect_nums(args, ctx, Collect::default()));
            let mut best = None;
            let mut best_n = 1;
            for (i, x) in v.iter().enumerate() {
                let n = v.iter().filter(|y| *y == x).count();
                if n > best_n || (n == best_n && best.is_none() && n > 1) {
                    if n > best_n || best.is_none() {
                        best = Some(i);
                        best_n = n;
                    }
                }
            }
            match best {
                Some(i) if best_n > 1 => EV::num(v[i]),
                _ => EV::err(XlError::NA),
            }
        }
        "STDEV" | "STDEV.S" => EV::num(tryv!(stdev(&tryv!(collect_nums(args, ctx, Collect::default())), true))),
        "STDEVP" | "STDEV.P" => EV::num(tryv!(stdev(&tryv!(collect_nums(args, ctx, Collect::default())), false))),
        "VAR" | "VAR.S" => EV::num(tryv!(variance(&tryv!(collect_nums(args, ctx, Collect::default())), true))),
        "VARP" | "VAR.P" => EV::num(tryv!(variance(&tryv!(collect_nums(args, ctx, Collect::default())), false))),
        "LARGE" | "SMALL" => {
            argc!(args, 2, 2);
            let mut v = tryv!(collect_nums(&args[..1], ctx, Collect::default()));
            let k = ctx.eval(&args[1]);
            let large = name == "LARGE";
            v.sort_by(|a, b| if large { b.partial_cmp(a).unwrap() } else { a.partial_cmp(b).unwrap() });
            ctx.map1(k, |kv| match num(kv) {
                Ok(k) => {
                    let k = k.ceil() as usize;
                    if k < 1 || k > v.len() { Value::Error(XlError::Num) } else { Value::Number(v[k - 1]) }
                }
                Err(e) => Value::Error(e),
            })
        }
        "RANK" | "RANK.EQ" => {
            argc!(args, 2, 3);
            let x = tryv!(num(&ctx.eval_scalar(&args[0])));
            let v = tryv!(collect_nums(&args[1..2], ctx, Collect::default()));
            let asc = args.len() == 3 && tryv!(num(&ctx.eval_scalar(&args[2]))) != 0.0;
            if !v.contains(&x) {
                return EV::err(XlError::NA);
            }
            let r = v.iter().filter(|y| if asc { **y < x } else { **y > x }).count() + 1;
            EV::num(r as f64)
        }
        "COUNT" => EV::num(tryv!(count_numbers(args, ctx, None))),
        "COUNTA" => EV::num(tryv!(count_a(args, ctx, None))),
        "COUNTBLANK" => {
            argc!(args, 1, 1);
            match ctx.eval(&args[0]) {
                EV::R(s, r) => {
                    let mut nonblank = 0.0;
                    ctx.for_each_cell(s, r, |_, _, v| {
                        if !matches!(&v, Value::Text(t) if t.is_empty()) {
                            nonblank += 1.0
                        }
                    });
                    EV::num(r.rows() as f64 * r.cols() as f64 - nonblank)
                }
                _ => EV::err(XlError::Value),
            }
        }
        "COUNTIF" | "COUNTIFS" => {
            if name == "COUNTIF" {
                argc!(args, 2, 2);
            }
            let positions: Vec<usize> = (1..args.len()).step_by(2).collect();
            crit_lift(ctx, args, &positions, |evs| {
                let mut pairs = Vec::new();
                for p in evs.chunks(2) {
                    if p.len() != 2 || !matches!(p[0], EV::R(..) | EV::A(..)) {
                        return Value::Error(XlError::Value);
                    }
                    pairs.push((p[0].clone(), ctx.scalar(&p[1])));
                }
                match ifs_matches(ctx, &pairs, None) {
                    Ok((idx, _, extra)) => Value::Number(idx.len() as f64 + extra),
                    Err(e) => Value::Error(e),
                }
            })
        }
        "SUMIF" | "AVERAGEIF" => {
            argc!(args, 2, 3);
            crit_lift(ctx, args, &[1], |evs| {
                let rng = evs[0].clone();
                if !matches!(rng, EV::R(..) | EV::A(..)) {
                    return Value::Error(XlError::Value);
                }
                let target = if evs.len() == 3 && !matches!(args[2], Expr::Missing) { resize_like(&evs[2], &rng) } else { rng.clone() };
                let mode = if name == "SUMIF" { "SUM" } else { "AVG" };
                sumifs_core(ctx, &[target, rng, evs[1].clone()], mode)
            })
        }
        "SUMIFS" | "AVERAGEIFS" | "MAXIFS" | "MINIFS" => {
            if args.len() < 3 || args.len() % 2 == 0 {
                return EV::err(XlError::Value);
            }
            let positions: Vec<usize> = (2..args.len()).step_by(2).collect();
            let mode = match name {
                "SUMIFS" => "SUM",
                "AVERAGEIFS" => "AVG",
                "MAXIFS" => "MAX",
                _ => "MIN",
            };
            crit_lift(ctx, args, &positions, |evs| sumifs_core(ctx, evs, mode))
        }
        "SUMPRODUCT" => {
            if args.is_empty() {
                return EV::err(XlError::Value);
            }
            let arrs: Vec<Arc<Arr>> = args.iter().map(|a| ctx.to_arr(&ctx.eval(a))).collect();
            let (r, c) = (arrs[0].rows, arrs[0].cols);
            if arrs.iter().any(|a| a.rows != r || a.cols != c) {
                return EV::err(XlError::Value);
            }
            let mut total = 0.0;
            for i in 0..r * c {
                let mut p = 1.0;
                for a in &arrs {
                    match &a.data[i] {
                        Value::Number(n) => p *= n,
                        Value::Error(e) => return EV::err(*e),
                        _ => p = 0.0,
                    }
                }
                total += p;
            }
            EV::num(total)
        }
        "SUBTOTAL" => {
            if args.len() < 2 {
                return EV::err(XlError::Value);
            }
            let f = tryv!(num(&ctx.eval_scalar(&args[0]))) as i32;
            let manual = f > 100;
            let code = if manual { f - 100 } else { f };
            let refs = &args[1..];
            let c = Collect { subtotal: Some(manual), ..Default::default() };
            match code {
                1 => {
                    let v = tryv!(collect_nums(refs, ctx, c));
                    if v.is_empty() { EV::err(XlError::Div0) } else { EV::num(sum_kahan(&v) / v.len() as f64) }
                }
                2 => EV::num(tryv!(count_numbers(refs, ctx, Some(manual)))),
                3 => EV::num(tryv!(count_a(refs, ctx, Some(manual)))),
                4 => {
                    let v = tryv!(collect_nums(refs, ctx, c));
                    EV::num(if v.is_empty() { 0.0 } else { v.iter().cloned().fold(f64::NEG_INFINITY, f64::max) })
                }
                5 => {
                    let v = tryv!(collect_nums(refs, ctx, c));
                    EV::num(if v.is_empty() { 0.0 } else { v.iter().cloned().fold(f64::INFINITY, f64::min) })
                }
                6 => {
                    let v = tryv!(collect_nums(refs, ctx, c));
                    EV::num(if v.is_empty() { 0.0 } else { v.iter().product() })
                }
                7 => EV::num(tryv!(stdev(&tryv!(collect_nums(refs, ctx, c)), true))),
                8 => EV::num(tryv!(stdev(&tryv!(collect_nums(refs, ctx, c)), false))),
                9 => EV::num(sum_kahan(&tryv!(collect_nums(refs, ctx, c)))),
                10 => EV::num(tryv!(variance(&tryv!(collect_nums(refs, ctx, c)), true))),
                11 => EV::num(tryv!(variance(&tryv!(collect_nums(refs, ctx, c)), false))),
                _ => EV::err(XlError::Value),
            }
        }
        "ROUND" | "ROUNDUP" | "ROUNDDOWN" => {
            argc!(args, 2, 2);
            let mode = match name {
                "ROUND" => 0,
                "ROUNDUP" => 1,
                _ => 2,
            };
            lift(ctx, args, |v| nv((|| Ok(xl_round(num(&v[0])?, num(&v[1])?.trunc() as i32, mode)))()))
        }
        "MROUND" => {
            argc!(args, 2, 2);
            lift(ctx, args, |v| {
                nv((|| {
                    let (n, m) = (num(&v[0])?, num(&v[1])?);
                    if m == 0.0 {
                        return Ok(0.0);
                    }
                    if n * m < 0.0 {
                        return Err(XlError::Num);
                    }
                    Ok(crate::value::round15(xl_round(n / m, 0, 0) * m))
                })())
            })
        }
        "INT" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv(num(&v[0]).map(f64::floor)))
        }
        "TRUNC" => {
            argc!(args, 1, 2);
            lift(ctx, args, |v| nv((|| Ok(xl_round(num(&v[0])?, opt_num(v, 1, 0.0)?.trunc() as i32, 2)))()))
        }
        "MOD" => {
            argc!(args, 2, 2);
            lift(ctx, args, |v| {
                nv((|| {
                    let (n, d) = (num(&v[0])?, num(&v[1])?);
                    if d == 0.0 {
                        return Err(XlError::Div0);
                    }
                    Ok(crate::value::round15(n - d * (n / d).floor()))
                })())
            })
        }
        "ABS" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv(num(&v[0]).map(f64::abs)))
        }
        "SIGN" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv(num(&v[0]).map(|x| if x > 0.0 { 1.0 } else if x < 0.0 { -1.0 } else { 0.0 })))
        }
        "SQRT" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv(num(&v[0]).and_then(|x| if x < 0.0 { Err(XlError::Num) } else { Ok(x.sqrt()) })))
        }
        "POWER" => {
            argc!(args, 2, 2);
            lift(ctx, args, |v| super::eval::binop(super::parser::BinOp::Pow, &v[0], &v[1]))
        }
        "EXP" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv(num(&v[0]).map(f64::exp)))
        }
        "LN" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv(num(&v[0]).and_then(|x| if x <= 0.0 { Err(XlError::Num) } else { Ok(x.ln()) })))
        }
        "LOG10" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv(num(&v[0]).and_then(|x| if x <= 0.0 { Err(XlError::Num) } else { Ok(x.log10()) })))
        }
        "LOG" => {
            argc!(args, 1, 2);
            lift(ctx, args, |v| {
                nv((|| {
                    let x = num(&v[0])?;
                    let b = opt_num(v, 1, 10.0)?;
                    if x <= 0.0 || b <= 0.0 {
                        return Err(XlError::Num);
                    }
                    if b == 1.0 {
                        return Err(XlError::Div0);
                    }
                    Ok(x.ln() / b.ln())
                })())
            })
        }
        "PI" => EV::num(std::f64::consts::PI),
        "RAND" => EV::num(rand01()),
        "RANDBETWEEN" => {
            argc!(args, 2, 2);
            lift(ctx, args, |v| {
                nv((|| {
                    let (a, b) = (num(&v[0])?.ceil(), num(&v[1])?.floor());
                    if a > b {
                        return Err(XlError::Num);
                    }
                    Ok((a + (rand01() * (b - a + 1.0)).floor()).min(b))
                })())
            })
        }
        "CEILING" | "FLOOR" => {
            argc!(args, 1, 2);
            let ceil = name == "CEILING";
            lift(ctx, args, |v| {
                nv((|| {
                    let n = num(&v[0])?;
                    let s = opt_num(v, 1, 1.0)?;
                    if s == 0.0 {
                        return if ceil { Ok(0.0) } else { Err(XlError::Div0) };
                    }
                    if n > 0.0 && s < 0.0 {
                        return Err(XlError::Num);
                    }
                    let q = crate::value::round15(n / s);
                    let r = if s < 0.0 {
                        // both negative: away from zero for CEILING, towards zero for FLOOR
                        if ceil { q.ceil() * s } else { q.floor() * s }
                    } else if ceil {
                        q.ceil() * s
                    } else {
                        q.floor() * s
                    };
                    Ok(crate::value::round15(r))
                })())
            })
        }
        "CEILING.MATH" | "FLOOR.MATH" => {
            argc!(args, 1, 3);
            let ceil = name == "CEILING.MATH";
            lift(ctx, args, |v| {
                nv((|| {
                    let n = num(&v[0])?;
                    let s = opt_num(v, 1, 1.0)?.abs();
                    let mode = opt_num(v, 2, 0.0)?;
                    if s == 0.0 {
                        return Ok(0.0);
                    }
                    let q = crate::value::round15(n / s);
                    let r = if n < 0.0 && mode != 0.0 {
                        if ceil { q.floor() } else { q.ceil() }
                    } else if ceil {
                        q.ceil()
                    } else {
                        q.floor()
                    };
                    Ok(crate::value::round15(r * s))
                })())
            })
        }
        "EVEN" | "ODD" => {
            argc!(args, 1, 1);
            let even = name == "EVEN";
            lift(ctx, args, |v| {
                nv(num(&v[0]).map(|n| {
                    let a = n.abs().ceil();
                    let r = if even {
                        if a % 2.0 == 0.0 { a } else { a + 1.0 }
                    } else if a % 2.0 == 1.0 {
                        a
                    } else {
                        a + 1.0
                    };
                    if n < 0.0 { -r } else { r }
                }))
            })
        }

        // ---------------- Logical ----------------
        "TRUE" => EV::boolean(true),
        "FALSE" => EV::boolean(false),
        "IF" => {
            argc!(args, 1, 3);
            let c = ctx.eval(&args[0]);
            if is_multi(&c) {
                let t = if args.len() > 1 { ctx.eval(&args[1]) } else { EV::V(Value::Bool(true)) };
                let f = if args.len() > 2 { ctx.eval(&args[2]) } else { EV::V(Value::Bool(false)) };
                let ca = ctx.to_arr(&c);
                let ta = ctx.to_arr(&t);
                let fa = ctx.to_arr(&f);
                let rows = ca.rows.max(ta.rows).max(fa.rows);
                let cols = ca.cols.max(ta.cols).max(fa.cols);
                let mut data = Vec::new();
                for r in 0..rows {
                    for col in 0..cols {
                        data.push(match ca.get(r, col).to_bool() {
                            Ok(true) => ta.get(r, col).clone(),
                            Ok(false) => fa.get(r, col).clone(),
                            Err(e) => Value::Error(e),
                        });
                    }
                }
                return EV::A(Arc::new(Arr::new(rows, cols, data)));
            }
            match ctx.scalar(&c).to_bool() {
                Ok(true) => {
                    if args.len() < 2 || matches!(args[1], Expr::Missing) {
                        if args.len() < 2 { EV::boolean(true) } else { EV::num(0.0) }
                    } else {
                        ctx.eval(&args[1])
                    }
                }
                Ok(false) => {
                    if args.len() < 3 {
                        EV::boolean(false)
                    } else if matches!(args[2], Expr::Missing) {
                        EV::num(0.0)
                    } else {
                        ctx.eval(&args[2])
                    }
                }
                Err(e) => EV::err(e),
            }
        }
        "IFS" => {
            if args.len() < 2 || args.len() % 2 != 0 {
                return EV::err(XlError::Value);
            }
            for p in args.chunks(2) {
                match ctx.eval_scalar(&p[0]).to_bool() {
                    Ok(true) => return ctx.eval(&p[1]),
                    Ok(false) => {}
                    Err(e) => return EV::err(e),
                }
            }
            EV::err(XlError::NA)
        }
        "IFERROR" | "IFNA" => {
            argc!(args, 2, 2);
            let na_only = name == "IFNA";
            let v = ctx.eval(&args[0]);
            let is_err = |x: &Value| match x {
                Value::Error(e) => !na_only || *e == XlError::NA,
                _ => false,
            };
            if is_multi(&v) {
                let alt = ctx.eval(&args[1]);
                let a = ctx.to_arr(&v);
                let b = ctx.to_arr(&alt);
                let data = (0..a.rows * a.cols).map(|i| {
                    let x = &a.data[i];
                    if is_err(x) { b.get(i / a.cols, i % a.cols).clone() } else { x.clone() }
                });
                return EV::A(Arc::new(Arr::new(a.rows, a.cols, data.collect())));
            }
            let s = ctx.scalar(&v);
            if is_err(&s) {
                let alt = ctx.eval(&args[1]);
                if matches!(args[1], Expr::Missing) { EV::num(0.0) } else { alt }
            } else {
                v
            }
        }
        "AND" | "OR" | "XOR" => {
            if args.is_empty() {
                return EV::err(XlError::Value);
            }
            let vals = tryv!(collect_values(args, ctx, Collect::default()));
            let mut bools = Vec::new();
            for v in vals {
                match v {
                    Value::Bool(b) => bools.push(b),
                    Value::Number(n) => bools.push(n != 0.0),
                    Value::Error(e) => return EV::err(e),
                    Value::Text(t) if t.starts_with('\u{2}') => bools.push(&t[1..] == "1"),
                    Value::Text(t) if t.starts_with('\u{1}') => {}
                    Value::Text(t) => match t.to_ascii_uppercase().as_str() {
                        "TRUE" => bools.push(true),
                        "FALSE" => bools.push(false),
                        _ => return EV::err(XlError::Value),
                    },
                    Value::Empty => {}
                }
            }
            if bools.is_empty() {
                return EV::err(XlError::Value);
            }
            EV::boolean(match name {
                "AND" => bools.iter().all(|b| *b),
                "OR" => bools.iter().any(|b| *b),
                _ => bools.iter().filter(|b| **b).count() % 2 == 1,
            })
        }
        "NOT" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| bv(v[0].to_bool().map(|b| !b)))
        }
        "SWITCH" => {
            if args.len() < 3 {
                return EV::err(XlError::Value);
            }
            let x = ctx.eval_scalar(&args[0]);
            if let Value::Error(e) = x {
                return EV::err(e);
            }
            let rest = &args[1..];
            for p in rest.chunks(2) {
                if p.len() == 2 {
                    if lookup_eq(&ctx.eval_scalar(&p[0]), &x, false) {
                        return ctx.eval(&p[1]);
                    }
                } else {
                    return ctx.eval(&p[0]);
                }
            }
            EV::err(XlError::NA)
        }
        "CHOOSE" => {
            if args.len() < 2 {
                return EV::err(XlError::Value);
            }
            let i = tryv!(num(&ctx.eval_scalar(&args[0]))).trunc() as usize;
            if i < 1 || i >= args.len() {
                return EV::err(XlError::Value);
            }
            ctx.eval(&args[i])
        }

        // ---------------- Text ----------------
        "LEFT" | "RIGHT" => {
            argc!(args, 1, 2);
            let left = name == "LEFT";
            lift(ctx, args, |v| {
                tv((|| {
                    let s = text(&v[0])?;
                    let n = opt_num(v, 1, 1.0)?;
                    if n < 0.0 {
                        return Err(XlError::Value);
                    }
                    let n = n.trunc() as usize;
                    let ch: Vec<char> = s.chars().collect();
                    let n = n.min(ch.len());
                    Ok(if left { ch[..n].iter().collect() } else { ch[ch.len() - n..].iter().collect() })
                })())
            })
        }
        "MID" => {
            argc!(args, 3, 3);
            lift(ctx, args, |v| {
                tv((|| {
                    let s = text(&v[0])?;
                    let st = num(&v[1])?.trunc();
                    let n = num(&v[2])?.trunc();
                    if st < 1.0 || n < 0.0 {
                        return Err(XlError::Value);
                    }
                    Ok(s.chars().skip(st as usize - 1).take(n as usize).collect())
                })())
            })
        }
        "LEN" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv(text(&v[0]).map(|s| s.chars().count() as f64)))
        }
        "UPPER" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| tv(text(&v[0]).map(|s| s.to_uppercase())))
        }
        "LOWER" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| tv(text(&v[0]).map(|s| s.to_lowercase())))
        }
        "PROPER" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| {
                tv(text(&v[0]).map(|s| {
                    let mut out = String::new();
                    let mut prev_letter = false;
                    for c in s.chars() {
                        if c.is_alphabetic() {
                            if prev_letter { out.extend(c.to_lowercase()) } else { out.extend(c.to_uppercase()) }
                            prev_letter = true;
                        } else {
                            out.push(c);
                            prev_letter = false;
                        }
                    }
                    out
                }))
            })
        }
        // shows the friendly name, or failing that the address; clicking the cell follows it
        "HYPERLINK" => {
            argc!(args, 1, 2);
            lift(ctx, &args[args.len() - 1..], |v| v[0].clone())
        }
        "TRIM" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| tv(text(&v[0]).map(|s| s.split(' ').filter(|p| !p.is_empty()).collect::<Vec<_>>().join(" "))))
        }
        "CLEAN" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| tv(text(&v[0]).map(|s| s.chars().filter(|c| (*c as u32) >= 32).collect())))
        }
        "CONCATENATE" => {
            if args.is_empty() {
                return EV::err(XlError::Value);
            }
            lift(ctx, args, |v| {
                let mut s = String::new();
                for x in v {
                    match text(x) {
                        Ok(t) => s.push_str(&t),
                        Err(e) => return Value::Error(e),
                    }
                }
                Value::Text(s)
            })
        }
        "CONCAT" | "TEXTJOIN" => {
            let (delim, ignore, items) = if name == "TEXTJOIN" {
                if args.len() < 3 {
                    return EV::err(XlError::Value);
                }
                let d = tryv!(text(&ctx.eval_scalar(&args[0])));
                let ig = tryv!(ctx.eval_scalar(&args[1]).to_bool());
                (d, ig, &args[2..])
            } else {
                (String::new(), false, args)
            };
            let mut parts = Vec::new();
            for a in items {
                let arr = ctx.to_arr(&ctx.eval(a));
                for v in arr.data.iter() {
                    let t = tryv!(text(v));
                    if ignore && t.is_empty() {
                        continue;
                    }
                    parts.push(t);
                }
            }
            let s = parts.join(&delim);
            if s.chars().count() > 32767 { EV::err(XlError::Value) } else { EV::text(s) }
        }
        "FIND" | "SEARCH" => {
            argc!(args, 2, 3);
            let search = name == "SEARCH";
            lift(ctx, args, |v| {
                nv((|| {
                    let needle = text(&v[0])?;
                    let hay = text(&v[1])?;
                    let st = opt_num(v, 2, 1.0)?.trunc();
                    let hc: Vec<char> = hay.chars().collect();
                    if st < 1.0 || st as usize > hc.len() + 1 {
                        return Err(XlError::Value);
                    }
                    let st = st as usize - 1;
                    if needle.is_empty() {
                        return Ok((st + 1) as f64);
                    }
                    if search {
                        if has_wildcards(&needle) {
                            return wildcard_find(&needle, &hay, st).map(|i| (i + 1) as f64).ok_or(XlError::Value);
                        }
                        let hl: Vec<char> = hay.to_lowercase().chars().collect();
                        let nl: Vec<char> = needle.to_lowercase().chars().collect();
                        (st..hl.len()).find(|&i| hl[i..].starts_with(&nl)).map(|i| (i + 1) as f64).ok_or(XlError::Value)
                    } else {
                        let nc: Vec<char> = needle.chars().collect();
                        (st..hc.len()).find(|&i| hc[i..].starts_with(&nc)).map(|i| (i + 1) as f64).ok_or(XlError::Value)
                    }
                })())
            })
        }
        "SUBSTITUTE" => {
            argc!(args, 3, 4);
            lift(ctx, args, |v| {
                tv((|| {
                    let s = text(&v[0])?;
                    let old = text(&v[1])?;
                    let new = text(&v[2])?;
                    if old.is_empty() {
                        return Ok(s);
                    }
                    if v.len() == 4 && !v[3].is_empty() {
                        let inst = num(&v[3])?.trunc();
                        if inst < 1.0 {
                            return Err(XlError::Value);
                        }
                        let mut count = 0;
                        let mut idx = 0;
                        while let Some(p) = s[idx..].find(&old) {
                            count += 1;
                            let at = idx + p;
                            if count == inst as usize {
                                return Ok(format!("{}{}{}", &s[..at], new, &s[at + old.len()..]));
                            }
                            idx = at + old.len();
                        }
                        return Ok(s);
                    }
                    Ok(s.replace(&old, &new))
                })())
            })
        }
        "REPLACE" => {
            argc!(args, 4, 4);
            lift(ctx, args, |v| {
                tv((|| {
                    let s: Vec<char> = text(&v[0])?.chars().collect();
                    let st = num(&v[1])?.trunc();
                    let n = num(&v[2])?.trunc();
                    let new = text(&v[3])?;
                    if st < 1.0 || n < 0.0 {
                        return Err(XlError::Value);
                    }
                    let st = (st as usize - 1).min(s.len());
                    let end = (st + n as usize).min(s.len());
                    Ok(format!("{}{}{}", s[..st].iter().collect::<String>(), new, s[end..].iter().collect::<String>()))
                })())
            })
        }
        "REPT" => {
            argc!(args, 2, 2);
            lift(ctx, args, |v| {
                tv((|| {
                    let s = text(&v[0])?;
                    let n = num(&v[1])?.trunc();
                    if n < 0.0 || s.len() * n as usize > 32767 {
                        return Err(XlError::Value);
                    }
                    Ok(s.repeat(n as usize))
                })())
            })
        }
        "EXACT" => {
            argc!(args, 2, 2);
            lift(ctx, args, |v| bv((|| Ok(text(&v[0])? == text(&v[1])?))()))
        }
        "CHAR" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| {
                tv((|| {
                    let n = num(&v[0])?.trunc() as u32;
                    if !(1..=255).contains(&n) {
                        return Err(XlError::Value);
                    }
                    // Windows-1252
                    let b = [n as u8];
                    let (s, _, _) = encoding_1252(&b);
                    Ok(s)
                })())
            })
        }
        "CODE" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| {
                nv((|| {
                    let s = text(&v[0])?;
                    let c = s.chars().next().ok_or(XlError::Value)?;
                    Ok(code_1252(c) as f64)
                })())
            })
        }
        "T" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| match &v[0] {
                Value::Text(s) => Value::Text(s.clone()),
                Value::Error(e) => Value::Error(*e),
                _ => Value::Text(String::new()),
            })
        }
        "N" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| match &v[0] {
                Value::Number(n) => Value::Number(*n),
                Value::Bool(b) => Value::Number(if *b { 1.0 } else { 0.0 }),
                Value::Error(e) => Value::Error(*e),
                _ => Value::Number(0.0),
            })
        }
        "TEXT" => {
            argc!(args, 2, 2);
            lift(ctx, args, |v| {
                tv((|| {
                    let f = text(&v[1])?;
                    let val = match &v[0] {
                        Value::Text(t) => match parse_number_text(t) {
                            Some((n, _)) => Value::Number(n),
                            None => Value::Text(t.clone()),
                        },
                        Value::Error(e) => return Err(*e),
                        Value::Empty => Value::Number(0.0),
                        x => x.clone(),
                    };
                    Ok(numfmt::text_function(&val, &f))
                })())
            })
        }
        "VALUE" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| match &v[0] {
                Value::Number(n) => Value::Number(*n),
                Value::Empty => Value::Number(0.0),
                Value::Text(t) => nv(parse_number_text(t).map(|x| x.0).ok_or(XlError::Value)),
                Value::Error(e) => Value::Error(*e),
                Value::Bool(_) => Value::Error(XlError::Value),
            })
        }
        "NUMBERVALUE" => {
            argc!(args, 1, 3);
            lift(ctx, args, |v| {
                nv((|| {
                    let mut s = text(&v[0])?;
                    let dec = if v.len() > 1 && !v[1].is_empty() { text(&v[1])? } else { ".".into() };
                    let grp = if v.len() > 2 && !v[2].is_empty() { text(&v[2])? } else { ",".into() };
                    s.retain(|c| !c.is_whitespace());
                    if s.is_empty() {
                        return Ok(0.0);
                    }
                    let g = grp.chars().next().unwrap_or(',');
                    let d = dec.chars().next().unwrap_or('.');
                    let mut t: String = s.chars().filter(|c| *c != g).collect();
                    t = t.replace(d, ".");
                    let pct = t.chars().rev().take_while(|c| *c == '%').count();
                    let t = t.trim_end_matches('%');
                    let n: f64 = t.parse().map_err(|_| XlError::Value)?;
                    Ok(n / 100f64.powi(pct as i32))
                })())
            })
        }
        "FIXED" | "DOLLAR" => {
            argc!(args, 1, 3);
            let dollar = name == "DOLLAR";
            lift(ctx, args, |v| {
                tv((|| {
                    let n = num(&v[0])?;
                    let d = opt_num(v, 1, 2.0)?.trunc() as i32;
                    let no_commas = !dollar && v.len() > 2 && v[2].to_bool()?;
                    let r = xl_round(n, d, 0);
                    let dd = d.max(0) as usize;
                    let base = if no_commas { format!("0{}", if dd > 0 { format!(".{}", "0".repeat(dd)) } else { String::new() }) } else { format!("#,##0{}", if dd > 0 { format!(".{}", "0".repeat(dd)) } else { String::new() }) };
                    if dollar {
                        Ok(numfmt::format_number(r, &format!("£{};-£{}", base, base)).text)
                    } else {
                        Ok(numfmt::format_number(r, &base).text)
                    }
                })())
            })
        }
        "TEXTBEFORE" | "TEXTAFTER" => {
            argc!(args, 2, 6);
            let before = name == "TEXTBEFORE";
            lift(ctx, args, |v| {
                let r = (|| -> R<Option<String>> {
                    let s = text(&v[0])?;
                    let d = text(&v[1])?;
                    let inst = opt_num(v, 2, 1.0)?.trunc() as i64;
                    let ci = opt_num(v, 3, 0.0)? != 0.0;
                    if inst == 0 {
                        return Err(XlError::Value);
                    }
                    let (hs, ds) = if ci { (s.to_lowercase(), d.to_lowercase()) } else { (s.clone(), d.clone()) };
                    let mut positions: Vec<usize> = hs.match_indices(&ds).map(|(i, _)| i).collect();
                    if d.is_empty() {
                        positions = vec![if inst > 0 { 0 } else { s.len() }];
                    }
                    let idx = if inst > 0 { positions.get(inst as usize - 1) } else { positions.len().checked_sub((-inst) as usize).and_then(|i| positions.get(i)) };
                    Ok(idx.map(|&i| if before { s[..i].to_string() } else { s[i + d.len()..].to_string() }))
                })();
                match r {
                    Ok(Some(s)) => Value::Text(s),
                    Ok(None) => {
                        if v.len() > 5 && !v[5].is_empty() { v[5].clone() } else { Value::Error(XlError::NA) }
                    }
                    Err(e) => Value::Error(e),
                }
            })
        }
        "TEXTSPLIT" => {
            argc!(args, 2, 6);
            let s = tryv!(text(&ctx.eval_scalar(&args[0])));
            let cd = tryv!(text(&ctx.eval_scalar(&args[1])));
            let rd = if args.len() > 2 { tryv!(text(&ctx.eval_scalar(&args[2]))) } else { String::new() };
            let ignore = args.len() > 3 && tryv!(ctx.eval_scalar(&args[3]).to_bool());
            let rows: Vec<&str> = if rd.is_empty() { vec![s.as_str()] } else { s.split(rd.as_str()).collect() };
            let mut grid: Vec<Vec<String>> = rows
                .iter()
                .map(|r| {
                    let parts: Vec<String> = if cd.is_empty() { vec![r.to_string()] } else { r.split(cd.as_str()).map(|x| x.to_string()).collect() };
                    if ignore { parts.into_iter().filter(|p| !p.is_empty()).collect() } else { parts }
                })
                .collect();
            if ignore {
                grid.retain(|r| !r.is_empty());
            }
            let cols = grid.iter().map(|r| r.len()).max().unwrap_or(1).max(1);
            let rows_n = grid.len().max(1);
            let mut data = Vec::new();
            for r in 0..rows_n {
                for c in 0..cols {
                    data.push(grid.get(r).and_then(|x| x.get(c)).map(|x| Value::Text(x.clone())).unwrap_or(Value::Error(XlError::NA)));
                }
            }
            EV::A(Arc::new(Arr::new(rows_n, cols, data)))
        }

        // ---------------- Date & time ----------------
        "TODAY" => EV::num(numfmt::today_serial()),
        "NOW" => EV::num(numfmt::now_serial()),
        "DATE" => {
            argc!(args, 3, 3);
            lift(ctx, args, |v| nv((|| excel_date(num(&v[0])?, num(&v[1])?, num(&v[2])?).ok_or(XlError::Num))()))
        }
        "TIME" => {
            argc!(args, 3, 3);
            lift(ctx, args, |v| nv((|| Ok(numfmt::time_serial(num(&v[0])?, num(&v[1])?, num(&v[2])?)))()))
        }
        "YEAR" | "MONTH" | "DAY" => {
            argc!(args, 1, 1);
            let which = name.to_string();
            lift(ctx, args, move |v| {
                nv((|| {
                    let s = to_serial(&v[0])?;
                    let (y, m, d) = serial_to_ymd(s).ok_or(XlError::Num)?;
                    Ok(match which.as_str() {
                        "YEAR" => y as f64,
                        "MONTH" => m as f64,
                        _ => d as f64,
                    })
                })())
            })
        }
        "HOUR" | "MINUTE" | "SECOND" => {
            argc!(args, 1, 1);
            let which = name.to_string();
            lift(ctx, args, move |v| {
                nv((|| {
                    let s = to_serial(&v[0])?;
                    let (h, m, sec) = numfmt::naive_time_parts(s);
                    Ok(match which.as_str() {
                        "HOUR" => h as f64,
                        "MINUTE" => m as f64,
                        _ => sec as f64,
                    })
                })())
            })
        }
        "EOMONTH" | "EDATE" => {
            argc!(args, 2, 2);
            let eo = name == "EOMONTH";
            lift(ctx, args, |v| {
                nv((|| {
                    let s = to_serial(&v[0])?.trunc();
                    let m = num(&v[1])?;
                    if eo { eomonth(s, m) } else { edate(s, m) }
                })())
            })
        }
        "WEEKDAY" => {
            argc!(args, 1, 2);
            lift(ctx, args, |v| {
                nv((|| {
                    let s = to_serial(&v[0])?;
                    let t = opt_num(v, 1, 1.0)? as i32;
                    let w = numfmt::weekday_sun1(s) as i32; // 1=Sun..7=Sat
                    let mon0 = (w + 5) % 7; // 0=Mon..6=Sun
                    Ok(match t {
                        1 | 17 => w,
                        2 | 11 => mon0 + 1,
                        3 => mon0,
                        12..=16 => ((mon0 - (t - 11)).rem_euclid(7)) + 1,
                        _ => return Err(XlError::Num),
                    } as f64)
                })())
            })
        }
        "WEEKNUM" => {
            argc!(args, 1, 2);
            lift(ctx, args, |v| {
                nv((|| {
                    let s = to_serial(&v[0])?;
                    let t = opt_num(v, 1, 1.0)? as i32;
                    let d = serial_to_naive(s).ok_or(XlError::Num)?;
                    if t == 21 {
                        return Ok(d.iso_week().week() as f64);
                    }
                    let start_dow: u32 = match t {
                        1 | 17 => 0,
                        2 | 11 => 1,
                        12 => 2,
                        13 => 3,
                        14 => 4,
                        15 => 5,
                        16 => 6,
                        _ => return Err(XlError::Num),
                    }; // 0=Sun
                    let jan1 = chrono::NaiveDate::from_ymd_opt(d.year(), 1, 1).unwrap();
                    let jan1_dow = jan1.weekday().num_days_from_sunday();
                    let offset = (jan1_dow + 7 - start_dow) % 7;
                    Ok(((d.ordinal0() + offset) / 7 + 1) as f64)
                })())
            })
        }
        "ISOWEEKNUM" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv((|| Ok(serial_to_naive(to_serial(&v[0])?).ok_or(XlError::Num)?.iso_week().week() as f64))()))
        }
        "DAYS" => {
            argc!(args, 2, 2);
            lift(ctx, args, |v| nv((|| Ok(to_serial(&v[0])?.trunc() - to_serial(&v[1])?.trunc()))()))
        }
        "DATEDIF" => {
            argc!(args, 3, 3);
            lift(ctx, args, |v| {
                nv((|| {
                    let s = to_serial(&v[0])?.trunc();
                    let e = to_serial(&v[1])?.trunc();
                    if s > e {
                        return Err(XlError::Num);
                    }
                    let unit = text(&v[2])?.to_ascii_uppercase();
                    let (y1, m1, d1) = serial_to_ymd(s).unwrap();
                    let (y2, m2, d2) = serial_to_ymd(e).unwrap();
                    let months = (y2 - y1) as i64 * 12 + m2 as i64 - m1 as i64 - if d2 < d1 { 1 } else { 0 };
                    Ok(match unit.as_str() {
                        "Y" => (months / 12) as f64,
                        "M" => months as f64,
                        "D" => e - s,
                        "YM" => (months % 12) as f64,
                        "MD" => {
                            if d2 >= d1 {
                                (d2 - d1) as f64
                            } else {
                                let prev = eomonth(e, -1.0)?;
                                let (_, _, ld) = serial_to_ymd(prev).unwrap();
                                (ld as i64 - d1 as i64 + d2 as i64).max(0) as f64
                            }
                        }
                        "YD" => {
                            let mut ys = y2;
                            let mut anniv = excel_date(ys as f64, m1 as f64, d1 as f64).ok_or(XlError::Num)?;
                            if anniv > e {
                                ys -= 1;
                                anniv = excel_date(ys as f64, m1 as f64, d1 as f64).ok_or(XlError::Num)?;
                            }
                            e - anniv
                        }
                        _ => return Err(XlError::Num),
                    })
                })())
            })
        }
        "NETWORKDAYS" | "WORKDAY" => {
            argc!(args, 2, 3);
            let hol: Vec<f64> = if args.len() == 3 { tryv!(collect_nums(&args[2..], ctx, Collect::default())).iter().map(|x| x.floor()).collect() } else { vec![] };
            let a = tryv!(to_serial(&ctx.eval_scalar(&args[0]))).floor();
            if name == "NETWORKDAYS" {
                let b = tryv!(to_serial(&ctx.eval_scalar(&args[1]))).floor();
                let (lo, hi, sign) = if a <= b { (a, b, 1.0) } else { (b, a, -1.0) };
                let mut n = 0.0;
                let mut d = lo;
                while d <= hi {
                    if is_workday(d, &hol) {
                        n += 1.0;
                    }
                    d += 1.0;
                }
                EV::num(n * sign)
            } else {
                let days = tryv!(num(&ctx.eval_scalar(&args[1]))).trunc() as i64;
                let step = if days >= 0 { 1.0 } else { -1.0 };
                let mut left = days.abs();
                let mut d = a;
                while left > 0 {
                    d += step;
                    if is_workday(d, &hol) {
                        left -= 1;
                    }
                }
                EV::num(d)
            }
        }
        "DATEVALUE" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv((|| {
                let t = text(&v[0])?;
                numfmt::parse_datetime_text(&t).map(|x| x.0.floor()).ok_or(XlError::Value)
            })()))
        }
        "TIMEVALUE" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| nv((|| {
                let t = text(&v[0])?;
                numfmt::parse_datetime_text(&t).map(|x| x.0.fract()).ok_or(XlError::Value)
            })()))
        }
        "YEARFRAC" => {
            argc!(args, 2, 3);
            lift(ctx, args, |v| nv((|| yearfrac(to_serial(&v[0])?.trunc(), to_serial(&v[1])?.trunc(), opt_num(v, 2, 0.0)? as i32))()))
        }

        // ---------------- Information ----------------
        "ISBLANK" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| Value::Bool(v[0].is_empty()))
        }
        "ISNUMBER" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| Value::Bool(matches!(v[0], Value::Number(_))))
        }
        "ISTEXT" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| Value::Bool(matches!(v[0], Value::Text(_))))
        }
        "ISNONTEXT" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| Value::Bool(!matches!(v[0], Value::Text(_))))
        }
        "ISLOGICAL" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| Value::Bool(matches!(v[0], Value::Bool(_))))
        }
        "ISERROR" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| Value::Bool(matches!(v[0], Value::Error(_))))
        }
        "ISERR" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| Value::Bool(matches!(v[0], Value::Error(e) if e != XlError::NA)))
        }
        "ISNA" => {
            argc!(args, 1, 1);
            lift(ctx, args, |v| Value::Bool(matches!(v[0], Value::Error(XlError::NA))))
        }
        "ISEVEN" | "ISODD" => {
            argc!(args, 1, 1);
            let even = name == "ISEVEN";
            lift(ctx, args, |v| bv(num(&v[0]).map(|n| ((n.trunc() as i64) % 2 == 0) == even)))
        }
        "ISFORMULA" => {
            argc!(args, 1, 1);
            match ctx.eval(&args[0]) {
                EV::R(s, r) => EV::boolean(ctx.wb().sheets[s].get(r.r1, r.c1).map(|c| c.formula.is_some()).unwrap_or(false)),
                _ => EV::err(XlError::Value),
            }
        }
        "NA" => EV::err(XlError::NA),
        "ERROR.TYPE" => {
            argc!(args, 1, 1);
            match ctx.eval_scalar(&args[0]) {
                Value::Error(e) => EV::num(e.code()),
                _ => EV::err(XlError::NA),
            }
        }
        "ROW" | "COLUMN" => {
            argc!(args, 0, 1);
            let row = name == "ROW";
            if args.is_empty() {
                return EV::num(if row { ctx.row + 1 } else { ctx.col + 1 } as f64);
            }
            match ctx.eval(&args[0]) {
                EV::R(_, r) => {
                    if row {
                        if r.rows() == 1 {
                            EV::num((r.r1 + 1) as f64)
                        } else {
                            EV::A(Arc::new(Arr::new(r.rows() as usize, 1, (r.r1..=r.r2).map(|x| Value::Number((x + 1) as f64)).collect())))
                        }
                    } else if r.cols() == 1 {
                        EV::num((r.c1 + 1) as f64)
                    } else {
                        EV::A(Arc::new(Arr::new(1, r.cols() as usize, (r.c1..=r.c2).map(|x| Value::Number((x + 1) as f64)).collect())))
                    }
                }
                EV::V(Value::Error(e)) => EV::err(e),
                _ => EV::err(XlError::Value),
            }
        }
        "ROWS" | "COLUMNS" => {
            argc!(args, 1, 1);
            let row = name == "ROWS";
            match ctx.eval(&args[0]) {
                EV::R(_, r) => EV::num(if row { r.rows() } else { r.cols() } as f64),
                EV::A(a) => EV::num(if row { a.rows } else { a.cols } as f64),
                EV::V(Value::Error(e)) => EV::err(e),
                EV::V(_) => EV::num(1.0),
            }
        }
        "ADDRESS" => {
            argc!(args, 2, 5);
            lift(ctx, args, |v| {
                tv((|| {
                    let r = num(&v[0])?.trunc();
                    let c = num(&v[1])?.trunc();
                    let abs = opt_num(v, 2, 1.0)? as i32;
                    if r < 1.0 || c < 1.0 || r > MAX_ROWS as f64 || c > MAX_COLS as f64 {
                        return Err(XlError::Value);
                    }
                    let (ca, ra) = match abs {
                        1 => ("$", "$"),
                        2 => ("", "$"),
                        3 => ("$", ""),
                        _ => ("", ""),
                    };
                    let mut s = format!("{}{}{}{}", ca, crate::address::col_to_letters(c as u32 - 1), ra, r as u32);
                    if v.len() > 4 && !v[4].is_empty() {
                        s = format!("{}!{}", super::parser::quote_sheet(&text(&v[4])?), s);
                    }
                    Ok(s)
                })())
            })
        }

        // ---------------- Lookup & reference ----------------
        "XLOOKUP" => {
            argc!(args, 3, 6);
            let lv = ctx.eval(&args[0]);
            let la_ev = ctx.eval(&args[1]);
            let ra_ev = ctx.eval(&args[2]);
            let mm = if args.len() > 4 { tryv!(opt_num(&[ctx.eval_scalar(&args[4])], 0, 0.0)) as i32 } else { 0 };
            let sm = if args.len() > 5 { tryv!(opt_num(&[ctx.eval_scalar(&args[5])], 0, 1.0)) as i32 } else { 1 };
            if let EV::V(Value::Error(e)) = la_ev {
                return EV::err(e);
            }
            // shape of lookup array (untrimmed for references)
            let (lrows, lcols) = match &la_ev {
                EV::R(_, r) => (r.rows(), r.cols()),
                EV::A(a) => (a.rows as u32, a.cols as u32),
                _ => (1, 1),
            };
            if lrows != 1 && lcols != 1 {
                return EV::err(XlError::Value);
            }
            let vertical = lcols == 1 && lrows >= 1 && !(lrows == 1 && lcols > 1);
            let (rrows, rcols) = match &ra_ev {
                EV::R(_, r) => (r.rows(), r.cols()),
                EV::A(a) => (a.rows as u32, a.cols as u32),
                _ => (1, 1),
            };
            if (vertical && rrows != lrows) || (!vertical && rcols != lcols) {
                return EV::err(XlError::Value);
            }
            let items = ctx.to_arr(&la_ev);
            let index = if mm == 0 && (sm == 1 || sm == -1) { ctx.lookup_index(&la_ev) } else { None };
            let lookup_one = |x: &Value| -> EV {
                if let Value::Error(e) = x {
                    return EV::err(*e);
                }
                let found = match &index {
                    Some(ix) => Ok(super::eval::lookup_key(x).and_then(|k| ix.map.get(&k)).map(|p| if sm == -1 { p.1 as usize } else { p.0 as usize })),
                    None => xmatch_core(x, &items.data, mm, sm),
                };
                match found {
                    Err(e) => EV::err(e),
                    Ok(Some(i)) => match &ra_ev {
                        EV::R(s, r) => {
                            if vertical {
                                EV::R(*s, Range::new(r.r1 + i as u32, r.c1, r.r1 + i as u32, r.c2))
                            } else {
                                EV::R(*s, Range::new(r.r1, r.c1 + i as u32, r.r2, r.c1 + i as u32))
                            }
                        }
                        other => {
                            let a = ctx.to_arr(other);
                            if vertical {
                                EV::A(Arc::new(Arr::new(1, a.cols, (0..a.cols).map(|c| a.get(i, c).clone()).collect())))
                            } else {
                                EV::A(Arc::new(Arr::new(a.rows, 1, (0..a.rows).map(|r| a.get(r, i).clone()).collect())))
                            }
                        }
                    },
                    Ok(None) => {
                        if args.len() > 3 && !matches!(args[3], Expr::Missing) {
                            ctx.eval(&args[3])
                        } else {
                            EV::err(XlError::NA)
                        }
                    }
                }
            };
            if is_multi(&lv) {
                let la = ctx.to_arr(&lv);
                let data = la.data.iter().map(|x| ctx.scalar(&lookup_one(x))).collect();
                return EV::A(Arc::new(Arr::new(la.rows, la.cols, data)));
            }
            lookup_one(&ctx.scalar(&lv))
        }
        "XMATCH" => {
            argc!(args, 2, 4);
            let la_ev = ctx.eval(&args[1]);
            let la = ctx.to_arr(&la_ev);
            let Some(items) = vector_of(&la) else { return EV::err(XlError::Value) };
            let mm = if args.len() > 2 { tryv!(opt_num(&[ctx.eval_scalar(&args[2])], 0, 0.0)) as i32 } else { 0 };
            let sm = if args.len() > 3 { tryv!(opt_num(&[ctx.eval_scalar(&args[3])], 0, 1.0)) as i32 } else { 1 };
            let index = if mm == 0 && (sm == 1 || sm == -1) { ctx.lookup_index(&la_ev) } else { None };
            let lv = ctx.eval(&args[0]);
            ctx.map1(lv, |x| match index.as_ref().map(|ix| Ok(super::eval::lookup_key(x).and_then(|k| ix.map.get(&k)).map(|p| if sm == -1 { p.1 as usize } else { p.0 as usize }))).unwrap_or_else(|| xmatch_core(x, &items, mm, sm)) {
                Ok(Some(i)) => Value::Number((i + 1) as f64),
                Ok(None) => Value::Error(XlError::NA),
                Err(e) => Value::Error(e),
            })
        }
        "MATCH" => {
            argc!(args, 2, 3);
            let la_ev = ctx.eval(&args[1]);
            let la = ctx.to_arr(&la_ev);
            let Some(items) = vector_of(&la) else { return EV::err(XlError::NA) };
            let mt = if args.len() > 2 { tryv!(opt_num(&[ctx.eval_scalar(&args[2])], 0, 1.0)) } else { 1.0 };
            let index = if mt == 0.0 { ctx.lookup_index(&la_ev) } else { None };
            let lv = ctx.eval(&args[0]);
            ctx.map1(lv, |x| {
                if let Value::Error(e) = x {
                    return Value::Error(*e);
                }
                let wild = matches!(x, Value::Text(t) if has_wildcards(t));
                let r = if let (Some(ix), false) = (&index, wild) {
                    super::eval::lookup_key(x).and_then(|k| ix.map.get(&k)).map(|p| p.0 as usize)
                } else if mt == 0.0 {
                    items.iter().position(|it| lookup_eq(x, it, true) && (same_type(x, it) || matches!((x, it), (Value::Empty, Value::Empty))))
                } else {
                    binary_search(&items, x, mt < 0.0)
                };
                match r {
                    Some(i) => Value::Number((i + 1) as f64),
                    None => Value::Error(XlError::NA),
                }
            })
        }
        "VLOOKUP" | "HLOOKUP" => {
            argc!(args, 3, 4);
            let vert = name == "VLOOKUP";
            let tbl = ctx.eval(&args[1]);
            let idx = tryv!(num(&ctx.eval_scalar(&args[2]))).trunc() as i64;
            let approx = if args.len() > 3 { tryv!(ctx.eval_scalar(&args[3]).to_bool()) } else { true };
            let arr = ctx.to_arr(&tbl);
            let (n_items, width) = if vert { (arr.rows, arr.cols) } else { (arr.cols, arr.rows) };
            let full_width = match &tbl {
                EV::R(_, r) => if vert { r.cols() as usize } else { r.rows() as usize },
                _ => width,
            };
            if idx < 1 {
                return EV::err(XlError::Value);
            }
            if idx as usize > full_width {
                return EV::err(XlError::Ref);
            }
            let index = match (&tbl, approx) {
                (EV::R(s, r), false) => ctx.lookup_index(&EV::R(*s, if vert { Range::new(r.r1, r.c1, r.r2, r.c1) } else { Range::new(r.r1, r.c1, r.r1, r.c2) })),
                _ => None,
            };
            let items: Vec<Value> = if index.is_some() { Vec::new() } else { (0..n_items).map(|i| if vert { arr.get(i, 0).clone() } else { arr.get(0, i).clone() }).collect() };
            let lv = ctx.eval(&args[0]);
            ctx.map1(lv, |x| {
                if let Value::Error(e) = x {
                    return Value::Error(*e);
                }
                let wild = matches!(x, Value::Text(t) if has_wildcards(t));
                let pos = if let (Some(ix), false) = (&index, wild) {
                    super::eval::lookup_key(x).and_then(|k| ix.map.get(&k)).map(|p| p.0 as usize).filter(|i| *i < n_items)
                } else if index.is_some() {
                    (0..n_items).map(|i| if vert { arr.get(i, 0) } else { arr.get(0, i) }).position(|it| lookup_eq(x, it, true) && same_type(x, it))
                } else if approx { binary_search(&items, x, false) } else { items.iter().position(|it| lookup_eq(x, it, true) && same_type(x, it)) };
                match pos {
                    Some(i) => {
                        let j = idx as usize - 1;
                        let v = if j < width { if vert { arr.get(i, j).clone() } else { arr.get(j, i).clone() } } else { Value::Empty };
                        if v.is_empty() { Value::Number(0.0) } else { v }
                    }
                    None => Value::Error(XlError::NA),
                }
            })
        }
        "LOOKUP" => {
            argc!(args, 2, 3);
            let la = ctx.to_arr(&ctx.eval(&args[1]));
            let (items, results): (Vec<Value>, Vec<Value>) = if args.len() == 3 {
                let ra = ctx.to_arr(&ctx.eval(&args[2]));
                (la.data.clone(), ra.data.clone())
            } else if la.rows >= la.cols {
                ((0..la.rows).map(|r| la.get(r, 0).clone()).collect(), (0..la.rows).map(|r| la.get(r, la.cols - 1).clone()).collect())
            } else {
                ((0..la.cols).map(|c| la.get(0, c).clone()).collect(), (0..la.cols).map(|c| la.get(la.rows - 1, c).clone()).collect())
            };
            let x = ctx.eval_scalar(&args[0]);
            match binary_search(&items, &x, false) {
                Some(i) => EV::V(results.get(i).cloned().unwrap_or(Value::Error(XlError::NA))),
                None => EV::err(XlError::NA),
            }
        }
        "INDEX" => {
            argc!(args, 2, 4);
            let a = ctx.eval(&args[0]);
            let rn = tryv!(opt_num(&[ctx.eval_scalar(&args[1])], 0, 0.0)).trunc() as i64;
            let cn = if args.len() > 2 { tryv!(opt_num(&[ctx.eval_scalar(&args[2])], 0, 0.0)).trunc() as i64 } else { -1 };
            if rn < 0 || cn < -1 {
                return EV::err(XlError::Value);
            }
            let (rows, cols) = match &a {
                EV::R(_, r) => (r.rows() as i64, r.cols() as i64),
                EV::A(x) => (x.rows as i64, x.cols as i64),
                EV::V(Value::Error(e)) => return EV::err(*e),
                EV::V(_) => (1, 1),
            };
            // single row/col with only one index -> index along the vector
            let (r, c) = if cn == -1 {
                if rows == 1 && cols > 1 { (1, rn) } else { (rn, if cols == 1 { 1 } else { 0 }) }
            } else {
                (rn, cn)
            };
            if r > rows || c > cols {
                return EV::err(XlError::Ref);
            }
            match &a {
                EV::R(s, rg) => {
                    let (r1, r2) = if r == 0 { (rg.r1, rg.r2) } else { (rg.r1 + r as u32 - 1, rg.r1 + r as u32 - 1) };
                    let (c1, c2) = if c == 0 { (rg.c1, rg.c2) } else { (rg.c1 + c as u32 - 1, rg.c1 + c as u32 - 1) };
                    EV::R(*s, Range::new(r1, c1, r2, c2))
                }
                _ => {
                    let arr = ctx.to_arr(&a);
                    match (r, c) {
                        (0, 0) => EV::A(arr),
                        (0, c) => EV::A(Arc::new(Arr::new(arr.rows, 1, (0..arr.rows).map(|i| arr.get(i, c as usize - 1).clone()).collect()))),
                        (r, 0) => EV::A(Arc::new(Arr::new(1, arr.cols, (0..arr.cols).map(|j| arr.get(r as usize - 1, j).clone()).collect()))),
                        (r, c) => EV::V(arr.get(r as usize - 1, c as usize - 1).clone()),
                    }
                }
            }
        }
        "OFFSET" => {
            argc!(args, 3, 5);
            let EV::R(s, base) = ctx.eval(&args[0]) else { return EV::err(XlError::Value) };
            let dr = tryv!(num(&ctx.eval_scalar(&args[1]))).trunc() as i64;
            let dc = tryv!(num(&ctx.eval_scalar(&args[2]))).trunc() as i64;
            let h = if args.len() > 3 && !matches!(args[3], Expr::Missing) { tryv!(num(&ctx.eval_scalar(&args[3]))).trunc() as i64 } else { base.rows() as i64 };
            let w = if args.len() > 4 && !matches!(args[4], Expr::Missing) { tryv!(num(&ctx.eval_scalar(&args[4]))).trunc() as i64 } else { base.cols() as i64 };
            if h == 0 || w == 0 {
                return EV::err(XlError::Ref);
            }
            let r1 = base.r1 as i64 + dr;
            let c1 = base.c1 as i64 + dc;
            let (r1, r2) = if h > 0 { (r1, r1 + h - 1) } else { (r1 + h + 1, r1) };
            let (c1, c2) = if w > 0 { (c1, c1 + w - 1) } else { (c1 + w + 1, c1) };
            if r1 < 0 || c1 < 0 || r2 >= MAX_ROWS as i64 || c2 >= MAX_COLS as i64 {
                return EV::err(XlError::Ref);
            }
            EV::R(s, Range::new(r1 as u32, c1 as u32, r2 as u32, c2 as u32))
        }
        "INDIRECT" => {
            argc!(args, 1, 2);
            let t = tryv!(text(&ctx.eval_scalar(&args[0])));
            match super::parser::parse(t.trim()) {
                Ok(Expr::Ref(r)) => ctx.eval(&Expr::Ref(r)),
                Ok(e @ (Expr::Range(..) | Expr::Table(_) | Expr::Name(_))) => ctx.eval(&e),
                _ => EV::err(XlError::Ref),
            }
        }
        "TRANSPOSE" => {
            argc!(args, 1, 1);
            let a = ctx.to_arr(&ctx.eval(&args[0]));
            let mut data = Vec::with_capacity(a.data.len());
            for c in 0..a.cols {
                for r in 0..a.rows {
                    data.push(a.get(r, c).clone());
                }
            }
            EV::A(Arc::new(Arr::new(a.cols, a.rows, data)))
        }
        "UNIQUE" => {
            argc!(args, 1, 3);
            let a = ctx.to_arr(&ctx.eval(&args[0]));
            let by_col = args.len() > 1 && tryv!(ctx.eval_scalar(&args[1]).to_bool());
            let once = args.len() > 2 && tryv!(ctx.eval_scalar(&args[2]).to_bool());
            let n = if by_col { a.cols } else { a.rows };
            let m = if by_col { a.rows } else { a.cols };
            let key = |i: usize| -> Vec<String> {
                (0..m).map(|j| { let v = if by_col { a.get(j, i) } else { a.get(i, j) }; format!("{:?}", match v { Value::Text(t) => Value::Text(t.to_lowercase()), v => v.clone() }) }).collect()
            };
            let keys: Vec<Vec<String>> = (0..n).map(key).collect();
            let mut picked = Vec::new();
            for i in 0..n {
                let cnt = keys.iter().filter(|k| **k == keys[i]).count();
                let first = keys.iter().position(|k| *k == keys[i]) == Some(i);
                if (once && cnt == 1) || (!once && first) {
                    picked.push(i);
                }
            }
            if picked.is_empty() {
                return EV::err(XlError::Calc);
            }
            let mut data = Vec::new();
            if by_col {
                for r in 0..m {
                    for &i in &picked {
                        data.push(a.get(r, i).clone());
                    }
                }
                EV::A(Arc::new(Arr::new(m, picked.len(), data)))
            } else {
                for &i in &picked {
                    for c in 0..m {
                        data.push(a.get(i, c).clone());
                    }
                }
                EV::A(Arc::new(Arr::new(picked.len(), m, data)))
            }
        }
        "FILTER" => {
            argc!(args, 2, 3);
            let a = ctx.to_arr(&ctx.eval(&args[0]));
            let inc = ctx.to_arr(&ctx.eval(&args[1]));
            let by_rows = inc.cols == 1 && inc.rows == a.rows;
            let by_cols = inc.rows == 1 && inc.cols == a.cols && !by_rows;
            if !by_rows && !by_cols {
                return EV::err(XlError::Value);
            }
            let mut keep = Vec::new();
            for (i, v) in inc.data.iter().enumerate() {
                match v.to_bool() {
                    Ok(true) => keep.push(i),
                    Ok(false) => {}
                    Err(e) => return EV::err(e),
                }
            }
            if keep.is_empty() {
                return if args.len() > 2 { ctx.eval(&args[2]) } else { EV::err(XlError::Calc) };
            }
            let mut data = Vec::new();
            if by_rows {
                for &r in &keep {
                    for c in 0..a.cols {
                        data.push(a.get(r, c).clone());
                    }
                }
                EV::A(Arc::new(Arr::new(keep.len(), a.cols, data)))
            } else {
                for r in 0..a.rows {
                    for &c in &keep {
                        data.push(a.get(r, c).clone());
                    }
                }
                EV::A(Arc::new(Arr::new(a.rows, keep.len(), data)))
            }
        }
        "SORT" => {
            argc!(args, 1, 4);
            let a = ctx.to_arr(&ctx.eval(&args[0]));
            let idx = if args.len() > 1 { tryv!(opt_num(&[ctx.eval_scalar(&args[1])], 0, 1.0)) as usize } else { 1 };
            let ord = if args.len() > 2 { tryv!(opt_num(&[ctx.eval_scalar(&args[2])], 0, 1.0)) } else { 1.0 };
            let by_col = args.len() > 3 && tryv!(ctx.eval_scalar(&args[3]).to_bool());
            let (n, m) = if by_col { (a.cols, a.rows) } else { (a.rows, a.cols) };
            if idx < 1 || idx > m {
                return EV::err(XlError::Value);
            }
            let mut order: Vec<usize> = (0..n).collect();
            order.sort_by(|&x, &y| {
                let (vx, vy) = if by_col { (a.get(idx - 1, x), a.get(idx - 1, y)) } else { (a.get(x, idx - 1), a.get(y, idx - 1)) };
                let o = sort_cmp(vx, vy);
                if ord < 0.0 { o.reverse() } else { o }
            });
            let mut data = Vec::new();
            if by_col {
                for r in 0..a.rows {
                    for &c in &order {
                        data.push(a.get(r, c).clone());
                    }
                }
            } else {
                for &r in &order {
                    for c in 0..a.cols {
                        data.push(a.get(r, c).clone());
                    }
                }
            }
            EV::A(Arc::new(Arr::new(a.rows, a.cols, data)))
        }
        "SEQUENCE" => {
            argc!(args, 1, 4);
            let r = tryv!(num(&ctx.eval_scalar(&args[0]))).trunc() as i64;
            let c = if args.len() > 1 { tryv!(opt_num(&[ctx.eval_scalar(&args[1])], 0, 1.0)).trunc() as i64 } else { 1 };
            let st = if args.len() > 2 { tryv!(opt_num(&[ctx.eval_scalar(&args[2])], 0, 1.0)) } else { 1.0 };
            let step = if args.len() > 3 { tryv!(opt_num(&[ctx.eval_scalar(&args[3])], 0, 1.0)) } else { 1.0 };
            if r < 1 || c < 1 || r * c > 1_000_000 {
                return EV::err(XlError::Calc);
            }
            let data = (0..r * c).map(|i| Value::Number(st + step * i as f64)).collect();
            EV::A(Arc::new(Arr::new(r as usize, c as usize, data)))
        }

        // ---------------- Financial ----------------
        "PMT" | "FV" | "PV" | "NPER" | "IPMT" | "PPMT" | "RATE" => {
            let n_args = match name {
                "IPMT" | "PPMT" => (4, 6),
                "RATE" => (3, 6),
                _ => (3, 5),
            };
            argc!(args, n_args.0, n_args.1);
            let which = name.to_string();
            lift(ctx, args, move |v| {
                nv((|| {
                    let g = |i: usize, d: f64| opt_num(v, i, d);
                    Ok(match which.as_str() {
                        "PMT" => fin_pmt(g(0, 0.0)?, g(1, 0.0)?, g(2, 0.0)?, g(3, 0.0)?, if g(4, 0.0)? != 0.0 { 1.0 } else { 0.0 }),
                        "FV" => fin_fv(g(0, 0.0)?, g(1, 0.0)?, g(2, 0.0)?, g(3, 0.0)?, if g(4, 0.0)? != 0.0 { 1.0 } else { 0.0 }),
                        "PV" => {
                            let (rate, nper, pmt, fv, t) = (g(0, 0.0)?, g(1, 0.0)?, g(2, 0.0)?, g(3, 0.0)?, if g(4, 0.0)? != 0.0 { 1.0 } else { 0.0 });
                            if rate == 0.0 { -(fv + pmt * nper) } else { let f = (1.0 + rate).powf(nper); -(fv + pmt * (1.0 + rate * t) * (f - 1.0) / rate) / f }
                        }
                        "NPER" => {
                            let (rate, pmt, pv, fv, t) = (g(0, 0.0)?, g(1, 0.0)?, g(2, 0.0)?, g(3, 0.0)?, if g(4, 0.0)? != 0.0 { 1.0 } else { 0.0 });
                            if rate == 0.0 {
                                if pmt == 0.0 { return Err(XlError::Num); }
                                -(pv + fv) / pmt
                            } else {
                                let a = pmt * (1.0 + rate * t) / rate;
                                let x = (a - fv) / (a + pv);
                                if x <= 0.0 { return Err(XlError::Num); }
                                x.ln() / (1.0 + rate).ln()
                            }
                        }
                        "IPMT" | "PPMT" => {
                            let (rate, per, nper, pv, fv, t) = (g(0, 0.0)?, g(1, 0.0)?, g(2, 0.0)?, g(3, 0.0)?, g(4, 0.0)?, if g(5, 0.0)? != 0.0 { 1.0 } else { 0.0 });
                            if per < 1.0 || per > nper { return Err(XlError::Num); }
                            let ip = fin_ipmt(rate, per, nper, pv, fv, t);
                            if which == "IPMT" { ip } else { fin_pmt(rate, nper, pv, fv, t) - ip }
                        }
                        _ => {
                            // RATE via Newton
                            let (nper, pmt, pv, fv, t) = (g(0, 0.0)?, g(1, 0.0)?, g(2, 0.0)?, g(3, 0.0)?, if g(4, 0.0)? != 0.0 { 1.0 } else { 0.0 });
                            let mut r = g(5, 0.1)?;
                            let f = |r: f64| if r == 0.0 { pv + pmt * nper + fv } else { let x = (1.0 + r).powf(nper); pv * x + pmt * (1.0 + r * t) * (x - 1.0) / r + fv };
                            for _ in 0..100 {
                                let y = f(r);
                                let dy = (f(r + 1e-7) - y) / 1e-7;
                                if dy == 0.0 { return Err(XlError::Num); }
                                let nr = r - y / dy;
                                if (nr - r).abs() < 1e-10 { return Ok(nr); }
                                r = nr;
                            }
                            return Err(XlError::Num);
                        }
                    })
                })())
            })
        }
        "NPV" => {
            if args.len() < 2 {
                return EV::err(XlError::Value);
            }
            let rate = tryv!(num(&ctx.eval_scalar(&args[0])));
            let v = tryv!(collect_nums(&args[1..], ctx, Collect::default()));
            EV::num(v.iter().enumerate().map(|(i, x)| x / (1.0 + rate).powi(i as i32 + 1)).sum())
        }
        "IRR" => {
            argc!(args, 1, 2);
            let v = tryv!(collect_nums(&args[..1], ctx, Collect::default()));
            let g = if args.len() > 1 { tryv!(opt_num(&[ctx.eval_scalar(&args[1])], 0, 0.1)) } else { 0.1 };
            EV::num(tryv!(irr(&v, g)))
        }
        "XNPV" => {
            argc!(args, 3, 3);
            let rate = tryv!(num(&ctx.eval_scalar(&args[0])));
            let v = tryv!(collect_nums(&args[1..2], ctx, Collect::default()));
            let d = tryv!(collect_nums(&args[2..3], ctx, Collect::default()));
            if v.len() != d.len() || v.is_empty() {
                return EV::err(XlError::Num);
            }
            EV::num(xnpv(rate, &v, &d))
        }
        "XIRR" => {
            argc!(args, 2, 3);
            let v = tryv!(collect_nums(&args[..1], ctx, Collect::default()));
            let d = tryv!(collect_nums(&args[1..2], ctx, Collect::default()));
            if v.len() != d.len() || v.is_empty() {
                return EV::err(XlError::Num);
            }
            let mut r = if args.len() > 2 { tryv!(opt_num(&[ctx.eval_scalar(&args[2])], 0, 0.1)) } else { 0.1 };
            for _ in 0..100 {
                let y = xnpv(r, &v, &d);
                let dy = (xnpv(r + 1e-7, &v, &d) - y) / 1e-7;
                if dy == 0.0 {
                    break;
                }
                let nr = r - y / dy;
                if (nr - r).abs() < 1e-10 {
                    return EV::num(nr);
                }
                r = nr;
            }
            EV::err(XlError::Num)
        }
        "SLN" => {
            argc!(args, 3, 3);
            lift(ctx, args, |v| nv((|| { let l = num(&v[2])?; if l == 0.0 { Err(XlError::Div0) } else { Ok((num(&v[0])? - num(&v[1])?) / l) } })()))
        }

        // ---------------- Database ----------------
        "DSUM" | "DAVERAGE" | "DCOUNT" | "DCOUNTA" | "DMAX" | "DMIN" | "DGET" => {
            let vals = tryv!(db_values(ctx, args));
            let nums: Vec<f64> = vals.iter().filter_map(|v| v.as_number_opt()).collect();
            match name {
                "DSUM" => EV::num(nums.iter().sum()),
                "DAVERAGE" => if nums.is_empty() { EV::err(XlError::Div0) } else { EV::num(nums.iter().sum::<f64>() / nums.len() as f64) },
                "DCOUNT" => EV::num(nums.len() as f64),
                "DCOUNTA" => EV::num(vals.iter().filter(|v| !v.is_empty()).count() as f64),
                "DMAX" => EV::num(if nums.is_empty() { 0.0 } else { nums.iter().cloned().fold(f64::NEG_INFINITY, f64::max) }),
                "DMIN" => EV::num(if nums.is_empty() { 0.0 } else { nums.iter().cloned().fold(f64::INFINITY, f64::min) }),
                _ => match vals.len() {
                    0 => EV::err(XlError::Value),
                    1 => EV::V(vals[0].clone()),
                    _ => EV::err(XlError::Num),
                },
            }
        }
        "LAMBDA" => EV::err(if ctx.as_fun(&Expr::Func(name.into(), args.to_vec())).is_some() { XlError::Calc } else { XlError::Value }),
        "LET" => ctx.let_(args),
        "HSTACK" | "VSTACK" => ctx.stack(args, name == "VSTACK"),
        "GROUPBY" => super::lambda::groupby(ctx, args).unwrap_or_else(EV::err),
        "PERCENTOF" => {
            argc!(args, 2, 2);
            let part = sum_kahan(&tryv!(collect_nums(&args[..1], ctx, Collect::default())));
            let all = sum_kahan(&tryv!(collect_nums(&args[1..], ctx, Collect::default())));
            if all == 0.0 { EV::err(XlError::Div0) } else { EV::num(part / all) }
        }
        "ARRAYTOTEXT" => {
            argc!(args, 1, 2);
            let strict = args.len() > 1 && tryv!(opt_num(&[ctx.eval_scalar(&args[1])], 0, 0.0)) != 0.0;
            let a = ctx.to_arr(&ctx.eval(&args[0]));
            let one = |v: &Value| match v {
                Value::Text(t) if strict => format!("\"{}\"", t.replace('"', "\"\"")),
                v => v.display_raw(),
            };
            let rows: Vec<String> = a.data.chunks(a.cols.max(1)).map(|r| r.iter().map(one).collect::<Vec<_>>().join(if strict { "," } else { ", " })).collect();
            EV::text(if strict { format!("{{{}}}", rows.join(";")) } else { rows.join(", ") })
        }
        n if n.starts_with("FUZZY") => super::fuzzy::call(n, args, ctx),
        // a LAMBDA with a name of its own
        _ => match ctx.own_fun(name) {
            Some(f) => ctx.call_fun(&f, args),
            None => EV::err(XlError::Name),
        },
    }
}

/// Sort ordering used by SORT and the Sort command: numbers < text < logicals < errors < blanks.
pub fn sort_cmp(a: &Value, b: &Value) -> std::cmp::Ordering {
    use std::cmp::Ordering::*;
    match (a.is_empty(), b.is_empty()) {
        (true, true) => return Equal,
        (true, false) => return Greater,
        (false, true) => return Less,
        _ => {}
    }
    compare_values(a, b)
}

fn rand01() -> f64 {
    use std::cell::Cell;
    thread_local!(static SEED: Cell<u64> = Cell::new(
        std::time::SystemTime::now().duration_since(std::time::UNIX_EPOCH).map(|d| d.as_nanos() as u64).unwrap_or(42) | 1
    ));
    SEED.with(|s| {
        let mut x = s.get();
        x ^= x << 13;
        x ^= x >> 7;
        x ^= x << 17;
        s.set(x);
        (x >> 11) as f64 / (1u64 << 53) as f64
    })
}

const CP1252_HIGH: [u32; 32] = [
    0x20AC, 0x81, 0x201A, 0x0192, 0x201E, 0x2026, 0x2020, 0x2021, 0x02C6, 0x2030, 0x0160, 0x2039, 0x0152, 0x8D, 0x017D, 0x8F, 0x90, 0x2018, 0x2019,
    0x201C, 0x201D, 0x2022, 0x2013, 0x2014, 0x02DC, 0x2122, 0x0161, 0x203A, 0x0153, 0x9D, 0x017E, 0x0178,
];

fn encoding_1252(b: &[u8]) -> (String, (), ()) {
    let s = b
        .iter()
        .map(|&x| if (0x80..0xA0).contains(&x) { char::from_u32(CP1252_HIGH[(x - 0x80) as usize]).unwrap_or('?') } else { x as char })
        .collect();
    (s, (), ())
}

pub fn code_1252(c: char) -> u32 {
    let u = c as u32;
    if let Some(i) = CP1252_HIGH.iter().position(|&x| x == u) {
        return 0x80 + i as u32;
    }
    if u < 256 { u } else { 63 }
}

pub fn number_text(n: f64) -> String {
    number_to_string(n)
}
