//! FUZZYCOMPARE, FUZZYSEARCH and the like: Tabula's own functions for finding misspelt entries.

use super::eval::{Arr, Ctx, EV};
use super::parser::Expr;
use crate::fuzzy::{CLOSE, Wanted, distance, similarity};
use crate::value::{Value, XlError};
use std::sync::Arc;

type R<T> = Result<T, XlError>;

/// How alike entries have to be: 0.8 or 80%, or 80.
fn least(v: Option<&Value>) -> R<f64> {
    match v {
        None | Some(Value::Empty) => Ok(CLOSE),
        Some(v) => {
            let n = v.to_number()?;
            let n = if n > 1.0 { n / 100.0 } else { n };
            if (0.0..=1.0).contains(&n) { Ok(n) } else { Err(XlError::Num) }
        }
    }
}

pub fn call(name: &str, args: &[Expr], ctx: &Ctx) -> EV {
    match name {
        "FUZZYCOMPARE" | "FUZZYSCORE" | "FUZZYDISTANCE" => {
            if args.len() < 2 || args.len() > if name == "FUZZYCOMPARE" { 3 } else { 2 } {
                return EV::err(XlError::Value);
            }
            super::functions::lift(ctx, args, |v| {
                let go = || -> R<Value> {
                    let (a, b) = (v[0].to_text()?, v[1].to_text()?);
                    Ok(match name {
                        "FUZZYSCORE" => Value::Number(similarity(&a, &b)),
                        "FUZZYDISTANCE" => Value::Number(distance(&a, &b) as f64),
                        _ => {
                            let least = least(v.get(2))?;
                            let s = similarity(&a, &b);
                            Value::Text(if s >= 1.0 { "Match" } else if s >= least - 1e-9 && s > 0.0 { "Close match" } else { "No match" }.into())
                        }
                    })
                };
                go().unwrap_or_else(Value::Error)
            })
        }
        "FUZZYSEARCH" => search(args, ctx).unwrap_or_else(EV::err),
        "FUZZYMATCH" => position(args, ctx).unwrap_or_else(EV::err),
        _ => EV::err(XlError::Name),
    }
}

/// Entries that are alike enough, the closest first: how alike and where.
fn ranked(want: &Value, items: &[Value], least: f64) -> R<Vec<(f64, usize)>> {
    let w = Wanted::new(&want.to_text()?, least);
    // (the same entry is only compared once)
    let mut seen: rustc_hash::FxHashMap<String, Option<f64>> = Default::default();
    let mut v = vec![];
    for (i, x) in items.iter().enumerate() {
        if x.is_empty() || matches!(x, Value::Error(_)) {
            continue;
        }
        let t = x.to_text()?;
        let s = match seen.get(&t) {
            Some(s) => *s,
            None => {
                let s = w.score(&t);
                seen.insert(t, s);
                s
            }
        };
        v.extend(s.map(|s| (s, i)));
    }
    v.sort_by(|a, b| b.0.total_cmp(&a.0).then(a.1.cmp(&b.1)));
    Ok(v)
}

fn list(ctx: &Ctx, e: &Expr) -> R<Arc<Arr>> {
    match ctx.eval(e) {
        EV::V(Value::Error(e)) => Err(e),
        v => {
            let a = ctx.to_arr(&v);
            if a.rows > 1 && a.cols > 1 { Err(XlError::Value) } else { Ok(a) }
        }
    }
}

fn given<'e>(args: &'e [Expr], i: usize) -> Option<&'e Expr> {
    args.get(i).filter(|e| !matches!(e, Expr::Missing))
}

/// One answer for each value looked for.
fn each(ctx: &Ctx, e: &Expr, f: impl Fn(&Value) -> R<EV>) -> R<EV> {
    let w = ctx.eval(e);
    let a = ctx.to_arr(&w);
    if a.data.len() == 1 {
        return match ctx.scalar(&w) {
            Value::Error(e) => Err(e),
            v => f(&v),
        };
    }
    let mut data = vec![];
    for v in &a.data {
        data.push(match v {
            Value::Error(e) => Value::Error(*e),
            v => f(v).map_or_else(Value::Error, |x| ctx.scalar(&x)),
        });
    }
    Ok(EV::A(Arc::new(Arr::new(a.rows, a.cols, data))))
}

/// FUZZYSEARCH(lookup_value, lookup_array, [return_array], [if_not_found], [similarity], [match_num])
fn search(args: &[Expr], ctx: &Ctx) -> R<EV> {
    if args.len() < 2 || args.len() > 6 {
        return Err(XlError::Value);
    }
    let items = list(ctx, &args[1])?;
    let down = items.cols == 1;
    let from = match given(args, 2) {
        None => items.clone(),
        Some(e) => {
            let ev = ctx.eval(e);
            if let EV::V(Value::Error(e)) = ev {
                return Err(e);
            }
            ctx.to_arr(&ev)
        }
    };
    let n = items.data.len();
    // (whole columns are both cut off where the sheet's data ends)
    if n > if down { from.rows } else { from.cols } {
        return Err(XlError::Value);
    }
    let least = least(given(args, 4).map(|e| ctx.eval_scalar(e)).as_ref())?;
    let which = match given(args, 5) {
        Some(e) => ctx.eval_scalar(e).to_number()?.trunc(),
        None => 1.0,
    };
    if which < 0.0 {
        return Err(XlError::Num);
    }
    each(ctx, &args[0], |w| {
        let found = ranked(w, &items.data, least)?;
        let picked: Vec<usize> = match which as usize {
            0 => found.iter().map(|f| f.1).collect(),
            k => found.get(k - 1).map(|f| f.1).into_iter().collect(),
        };
        if picked.is_empty() {
            return match given(args, 3) {
                Some(e) => Ok(ctx.eval(e)),
                None => Err(XlError::NA),
            };
        }
        let a = if down {
            Arr::new(picked.len(), from.cols, picked.iter().flat_map(|r| from.data[r * from.cols..(r + 1) * from.cols].iter().cloned()).collect())
        } else {
            Arr::new(from.rows, picked.len(), (0..from.rows).flat_map(|r| picked.iter().map(move |c| (r, *c))).map(|(r, c)| from.data[r * from.cols + c].clone()).collect())
        };
        Ok(EV::A(Arc::new(a)))
    })
}

/// FUZZYMATCH(lookup_value, lookup_array, [similarity])
fn position(args: &[Expr], ctx: &Ctx) -> R<EV> {
    if args.len() < 2 || args.len() > 3 {
        return Err(XlError::Value);
    }
    let items = list(ctx, &args[1])?;
    let least = least(given(args, 2).map(|e| ctx.eval_scalar(e)).as_ref())?;
    each(ctx, &args[0], |w| ranked(w, &items.data, least)?.first().map(|f| EV::num(f.1 as f64 + 1.0)).ok_or(XlError::NA))
}
