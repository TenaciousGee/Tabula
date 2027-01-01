//! Functions as values: LAMBDA and LET, functions named without brackets (SUM on its own), and
//! what uses them: GROUPBY.

use super::eval::{Arr, Ctx, EV, LKey, lookup_key};
use super::functions::{FUNCTION_NAMES, call, sort_cmp};
use super::parser::Expr;
use crate::value::{Value, XlError};
use std::cmp::Ordering;
use std::rc::Rc;
use std::sync::Arc;

type R<T> = Result<T, XlError>;

/// The variables a formula has at some point (LET's names and a LAMBDA's parameters), the
/// innermost first.
pub type Vars = Option<Rc<Var>>;

pub struct Var {
    name: String,
    val: Val,
    up: Vars,
}

#[derive(Clone)]
pub enum Val {
    V(EV),
    F(Fun),
}

#[derive(Clone)]
pub enum Fun {
    /// One of the worksheet functions.
    Named(String),
    Lambda(Rc<Lambda>),
}

pub struct Lambda {
    params: Vec<String>,
    body: Expr,
    vars: Vars,
}

impl Fun {
    /// What GROUPBY heads its column with.
    fn label(&self) -> String {
        match self {
            Fun::Named(n) => n.clone(),
            Fun::Lambda(_) => "CUSTOM".into(),
        }
    }

    fn params(&self) -> usize {
        match self {
            Fun::Named(n) => if n == "PERCENTOF" { 2 } else { 1 },
            Fun::Lambda(l) => l.params.len(),
        }
    }
}

fn with(name: &str, val: Val, up: &Vars) -> Vars {
    Some(Rc::new(Var { name: name.to_string(), val, up: up.clone() }))
}

fn var_name(e: &Expr) -> Option<&str> {
    match e {
        Expr::Name(n) if !n.contains('!') => Some(n.strip_prefix("_xlpm.").unwrap_or(n)),
        _ => None,
    }
}

/// How deep one LAMBDA can call another, or itself.
const DEEPEST: u32 = 200;

impl<'a, 'b> Ctx<'a, 'b> {
    pub fn var(&self, name: &str) -> Option<&Val> {
        let mut at = self.vars.as_deref();
        let name = name.strip_prefix("_xlpm.").unwrap_or(name);
        while let Some(v) = at {
            if v.name.eq_ignore_ascii_case(name) {
                return Some(&v.val);
            }
            at = v.up.as_deref();
        }
        None
    }

    fn inner(&self, vars: Vars) -> Ctx<'a, 'b> {
        Ctx { ev: self.ev, sheet: self.sheet, row: self.row, col: self.col, vars }
    }

    /// The function an expression stands for, if it does.
    pub fn as_fun(&self, e: &Expr) -> Option<Fun> {
        match e {
            Expr::Name(n) => {
                match self.var(n) {
                    Some(Val::F(f)) => return Some(f.clone()),
                    Some(_) => return None,
                    None => {}
                }
                if let Some(d) = crate::names::lookup(self.wb(), self.sheet, n) {
                    return match d.at(self.row, self.col).as_deref() {
                        Some(e @ Expr::Func(f, _)) if f == "LAMBDA" => self.inner(None).as_fun(e),
                        _ => None,
                    };
                }
                let u = n.to_ascii_uppercase();
                let u = u.strip_prefix("_XLETA.").unwrap_or(&u);
                FUNCTION_NAMES.contains(&u).then(|| Fun::Named(u.to_string()))
            }
            Expr::Func(f, args) if f == "LAMBDA" => {
                let (body, params) = args.split_last()?;
                let params: Option<Vec<String>> = params.iter().map(|p| var_name(p).map(str::to_string)).collect();
                Some(Fun::Lambda(Rc::new(Lambda { params: params?, body: body.clone(), vars: self.vars.clone() })))
            }
            _ => None,
        }
    }

    /// The function a formula calls by name that isn't one of Excel's: a LET name, a parameter
    /// or a defined name.
    pub fn own_fun(&self, name: &str) -> Option<Fun> {
        self.as_fun(&Expr::Name(name.to_string())).filter(|f| matches!(f, Fun::Lambda(_)) || self.var(name).is_some())
    }

    pub fn apply(&self, f: &Fun, args: Vec<Val>) -> EV {
        thread_local!(static DEPTH: std::cell::Cell<u32> = const { std::cell::Cell::new(0) });
        match f {
            Fun::Named(n) => {
                let mut given = vec![];
                for a in args {
                    match a {
                        Val::V(EV::R(s, r)) => given.push(Expr::Given(self.range_rc(s, r))),
                        Val::V(EV::A(a)) => given.push(Expr::Given(a)),
                        Val::V(EV::V(v)) => given.push(Expr::Given(Arc::new(Arr::new(1, 1, vec![v])))),
                        Val::F(_) => return EV::err(XlError::Value),
                    }
                }
                call(n, &given, self)
            }
            Fun::Lambda(l) => {
                if args.len() != l.params.len() {
                    return EV::err(XlError::Value);
                }
                if DEPTH.get() >= DEEPEST {
                    return EV::err(XlError::Num);
                }
                let mut vars = l.vars.clone();
                for (p, a) in l.params.iter().zip(args) {
                    vars = with(p, a, &vars);
                }
                DEPTH.set(DEPTH.get() + 1);
                let v = self.inner(vars).eval(&l.body);
                DEPTH.set(DEPTH.get() - 1);
                v
            }
        }
    }

    fn val(&self, e: &Expr) -> Val {
        // (a name that happens to be a function's isn't one here unless nothing else has it)
        match self.as_fun(e) {
            Some(f) if crate::tables::resolve_name(self.wb(), if let Expr::Name(n) = e { n } else { "" }).is_none() => Val::F(f),
            _ => Val::V(self.eval(e)),
        }
    }

    pub fn call_fun(&self, f: &Fun, args: &[Expr]) -> EV {
        let args = if args.len() == 1 && matches!(args[0], Expr::Missing) { vec![] } else { args.iter().map(|a| self.val(a)).collect() };
        self.apply(f, args)
    }

    pub fn let_(&self, args: &[Expr]) -> EV {
        if args.len() < 3 || args.len() % 2 == 0 {
            return EV::err(XlError::Value);
        }
        let mut cx = self.inner(self.vars.clone());
        for p in args[..args.len() - 1].chunks(2) {
            let Some(n) = var_name(&p[0]) else { return EV::err(XlError::Name) };
            let v = cx.val(&p[1]);
            cx = self.inner(with(n, v, &cx.vars));
        }
        cx.eval(&args[args.len() - 1])
    }

    /// HSTACK and VSTACK.
    pub fn stack(&self, args: &[Expr], down: bool) -> EV {
        if args.is_empty() {
            return EV::err(XlError::Value);
        }
        let parts: Vec<Arc<Arr>> = args.iter().map(|a| self.to_arr(&self.eval(a))).collect();
        EV::A(Arc::new(join(&parts, down)))
    }
}

fn join(parts: &[Arc<Arr>], down: bool) -> Arr {
    let na = Value::Error(XlError::NA);
    let at = |a: &Arr, r: usize, c: usize| if r < a.rows && c < a.cols { a.data[r * a.cols + c].clone() } else { na.clone() };
    if down {
        let cols = parts.iter().map(|a| a.cols).max().unwrap_or(1);
        let data = parts.iter().flat_map(|a| (0..a.rows).flat_map(move |r| (0..cols).map(move |c| (a, r, c)))).map(|(a, r, c)| at(a, r, c)).collect();
        Arr::new(parts.iter().map(|a| a.rows).sum(), cols, data)
    } else {
        let rows = parts.iter().map(|a| a.rows).max().unwrap_or(1);
        let data = (0..rows).flat_map(|r| parts.iter().flat_map(move |a| (0..a.cols).map(move |c| (a, r, c)))).map(|(a, r, c)| at(a, r, c)).collect();
        Arr::new(rows, parts.iter().map(|a| a.cols).sum(), data)
    }
}

// ---------------------------------------------------------------------------
// GROUPBY
// ---------------------------------------------------------------------------

/// One item of GROUPBY's function argument: a function, or a label for one.
enum Item {
    F(Fun),
    L(Value),
}

/// The function argument as a grid (HSTACK lays functions side by side, VSTACK one above
/// another, and each can have a row or column of labels).
fn fun_grid(ctx: &Ctx, e: &Expr) -> R<Vec<Vec<Item>>> {
    if let Some(f) = ctx.as_fun(e) {
        return Ok(vec![vec![Item::F(f)]]);
    }
    if let Expr::Func(n, args) = e {
        if n == "HSTACK" || n == "VSTACK" {
            let mut out: Vec<Vec<Item>> = vec![];
            for a in args {
                let g = fun_grid(ctx, a)?;
                if n == "VSTACK" {
                    out.extend(g);
                } else if out.is_empty() {
                    out = g;
                } else {
                    if out.len() != g.len() {
                        return Err(XlError::Value);
                    }
                    out.iter_mut().zip(g).for_each(|(o, g)| o.extend(g));
                }
            }
            return Ok(out);
        }
    }
    let a = match ctx.eval(e) {
        EV::V(Value::Error(e)) => return Err(e),
        v => ctx.to_arr(&v),
    };
    Ok(a.data.chunks(a.cols.max(1)).map(|r| r.iter().map(|v| Item::L(v.clone())).collect()).collect())
}

struct Funs {
    list: Vec<(Fun, String)>,
    /// One above another rather than side by side.
    down: bool,
    /// Whether the names are shown: with more than one, or when labels are given.
    named: bool,
}

fn functions(ctx: &Ctx, e: &Expr) -> R<Funs> {
    let g = fun_grid(ctx, e)?;
    let (rows, cols) = (g.len(), g.first().map_or(0, |r| r.len()));
    if rows == 0 || cols == 0 || g.iter().any(|r| r.len() != cols) {
        return Err(XlError::Value);
    }
    let mut funs = vec![];
    let mut labels = vec![];
    // functions in one row (labels in another) or in one column
    let across = g.iter().any(|r| r.iter().all(|i| matches!(i, Item::F(_)))) && !(cols == 1 && rows > 1 && g.iter().all(|r| matches!(r[0], Item::F(_))));
    if rows > 2 && across || !across && cols > 2 {
        return Err(XlError::Value);
    }
    for item in g.into_iter().flatten() {
        match item {
            Item::F(f) => funs.push(f),
            Item::L(v) => labels.push(v.to_text()?),
        }
    }
    if funs.is_empty() || !labels.is_empty() && labels.len() != funs.len() {
        return Err(XlError::Value);
    }
    let named = funs.len() > 1 || !labels.is_empty();
    if labels.is_empty() {
        let own = funs.iter().filter(|f| matches!(f, Fun::Lambda(_))).count();
        let mut n = 0;
        labels = funs
            .iter()
            .map(|f| match f {
                Fun::Lambda(_) if own > 1 => {
                    n += 1;
                    format!("{}{}", f.label(), n)
                }
                f => f.label(),
            })
            .collect();
    }
    Ok(Funs { list: funs.into_iter().zip(labels).collect(), down: !across, named })
}

/// A group of rows with the same labels, down to one level of the row fields.
struct Group {
    rows: Vec<usize>,
    /// The results: for each function, for each value column.
    out: Vec<Vec<Value>>,
    kids: Vec<Group>,
}

fn key_of(v: &Value) -> LKey {
    match v {
        Value::Text(t) if t.is_empty() => LKey::Empty,
        Value::Error(e) => LKey::Err(*e),
        v => lookup_key(v).unwrap_or(LKey::Empty),
    }
}

struct By<'c, 'a, 'b> {
    ctx: &'c Ctx<'a, 'b>,
    keys: Arc<Arr>,
    vals: Arc<Arr>,
    funs: Funs,
    /// Each value column whole, for functions that compare with the total.
    whole: Vec<Arc<Arr>>,
    sort: Vec<i64>,
}

impl By<'_, '_, '_> {
    fn work_out(&self, rows: &[usize]) -> R<Vec<Vec<Value>>> {
        let cols: Vec<Arc<Arr>> = (0..self.vals.cols).map(|c| Arc::new(Arr::new(rows.len(), 1, rows.iter().map(|r| self.vals.get(*r, c).clone()).collect()))).collect();
        let mut out = vec![];
        for (f, _) in &self.funs.list {
            let mut line = vec![];
            for (c, a) in cols.iter().enumerate() {
                let mut args = vec![Val::V(EV::A(a.clone()))];
                if f.params() == 2 {
                    args.push(Val::V(EV::A(self.whole[c].clone())));
                }
                let v = self.ctx.apply(f, args);
                line.push(match &v {
                    EV::A(a) if a.rows * a.cols > 1 => Value::Error(XlError::Calc),
                    v => match self.ctx.scalar(v) {
                        Value::Empty => Value::Number(0.0),
                        v => v,
                    },
                });
            }
            out.push(line);
        }
        Ok(out)
    }

    /// The n-th result of a group, counting along the columns shown.
    fn result<'g>(&self, g: &'g Group, i: usize) -> &'g Value {
        let nf = self.funs.list.len();
        if self.funs.down { &g.out[0][i] } else { &g.out[i % nf][i / nf] }
    }

    fn results(&self) -> usize {
        self.vals.cols * if self.funs.down { 1 } else { self.funs.list.len() }
    }

    fn split(&self, rows: &[usize], level: usize, levels: usize) -> R<Vec<Group>> {
        let mut at: std::collections::HashMap<Vec<LKey>, usize> = Default::default();
        let mut found: Vec<Vec<usize>> = vec![];
        for r in rows {
            let k: Vec<LKey> = (level..level + levels).map(|c| key_of(self.keys.get(*r, c))).collect();
            let i = *at.entry(k).or_insert_with(|| {
                found.push(vec![]);
                found.len() - 1
            });
            found[i].push(*r);
        }
        let nf = self.keys.cols;
        let mut v = vec![];
        for rows in found {
            let kids = if level + levels < nf { self.split(&rows, level + levels, 1)? } else { vec![] };
            v.push(Group { out: self.work_out(&rows)?, rows, kids });
        }
        let field = |a: &Group, b: &Group, c: usize| sort_cmp(&blank(self.keys.get(a.rows[0], c)), &blank(self.keys.get(b.rows[0], c)));
        v.sort_by(|a, b| {
            for s in &self.sort {
                let c = s.unsigned_abs() as usize - 1;
                let o = if c >= nf {
                    let (x, y) = (self.result(a, c - nf), self.result(b, c - nf));
                    // errors come last either way
                    match (matches!(x, Value::Error(_)), matches!(y, Value::Error(_))) {
                        (true, false) => return Ordering::Greater,
                        (false, true) => return Ordering::Less,
                        _ => sort_cmp(x, y),
                    }
                } else if (level..level + levels).contains(&c) {
                    field(a, b, c)
                } else {
                    continue;
                };
                let o = if *s < 0 { o.reverse() } else { o };
                if o != Ordering::Equal {
                    return o;
                }
            }
            (level..level + levels).map(|c| field(a, b, c)).find(|o| *o != Ordering::Equal).unwrap_or(Ordering::Equal)
        });
        Ok(v)
    }
}

/// Cells with an empty text are blank as labels.
fn blank(v: &Value) -> Value {
    match v {
        Value::Text(t) if t.is_empty() => Value::Empty,
        v => v.clone(),
    }
}

fn label(v: &Value) -> Value {
    if v.is_empty() { Value::Text(String::new()) } else { v.clone() }
}

fn opt(ctx: &Ctx, args: &[Expr], i: usize) -> R<Option<i64>> {
    match args.get(i) {
        None | Some(Expr::Missing) => Ok(None),
        Some(e) => Ok(Some(ctx.eval_scalar(e).to_number()?.trunc() as i64)),
    }
}

pub fn groupby(ctx: &Ctx, args: &[Expr]) -> R<EV> {
    if args.len() < 3 || args.len() > 8 {
        return Err(XlError::Value);
    }
    let array = |i: usize| -> R<Arc<Arr>> {
        match ctx.eval(&args[i]) {
            EV::V(Value::Error(e)) => Err(e),
            v => Ok(ctx.to_arr(&v)),
        }
    };
    let (keys, vals) = (array(0)?, array(1)?);
    if keys.rows != vals.rows || keys.rows == 0 {
        return Err(XlError::Value);
    }
    let funs = functions(ctx, &args[2])?;
    let nf = keys.cols;

    // headings: whether the data has them, and whether to show them
    let headers = opt(ctx, args, 3)?;
    let guess = vals.rows > 1 && matches!(vals.get(0, 0), Value::Text(_)) && matches!(vals.get(1, 0), Value::Number(_));
    let (has, show) = match headers {
        None => (guess, guess && nf > 1),
        Some(0) => (false, false),
        Some(1) => (true, false),
        Some(2) => (false, true),
        Some(3) => (true, true),
        Some(_) => return Err(XlError::Value),
    };

    let table = match opt(ctx, args, 7)? {
        None | Some(0) => false,
        Some(1) => true,
        _ => return Err(XlError::Value),
    };
    // totals: 1 for the grand total, 2 and up for that many levels
    let (depth, top) = match opt(ctx, args, 4)? {
        None => (if table || nf < 2 { 1 } else { 2 }, false),
        Some(d) => (d.unsigned_abs() as usize, d < 0),
    };
    if depth > nf || table && depth > 1 {
        return Err(XlError::Value);
    }

    let sort: Vec<i64> = match args.get(5) {
        None | Some(Expr::Missing) => vec![],
        Some(e) => {
            let a = ctx.to_arr(&ctx.eval(e));
            a.data.iter().map(|v| v.to_number().map(|n| n.trunc() as i64)).collect::<R<_>>()?
        }
    };
    let mut rows: Vec<usize> = (has as usize..keys.rows).collect();
    if let Some(e) = args.get(6).filter(|e| !matches!(e, Expr::Missing)) {
        let f = match ctx.eval(e) {
            EV::V(Value::Error(e)) => return Err(e),
            v => ctx.to_arr(&v),
        };
        // it can leave the heading out
        let off = match (f.cols == 1).then_some(f.rows) {
            Some(n) if n == keys.rows => 0,
            Some(n) if has && n + 1 == keys.rows => 1,
            _ => return Err(XlError::Value),
        };
        let mut keep = vec![];
        for r in rows {
            if f.data[r - off].to_bool()? {
                keep.push(r);
            }
        }
        rows = keep;
    }
    if rows.is_empty() {
        return Err(XlError::Calc);
    }

    let whole = (0..vals.cols).map(|c| Arc::new(Arr::new(rows.len(), 1, rows.iter().map(|r| vals.get(*r, c).clone()).collect()))).collect();
    let by = By { ctx, keys, vals, funs, whole, sort };
    let n = by.results();
    if by.sort.iter().any(|s| *s == 0 || s.unsigned_abs() as usize > nf + n) || by.sort.len() > 1 && by.sort.iter().any(|s| s.unsigned_abs() as usize > nf) {
        return Err(XlError::Value);
    }
    let groups = by.split(&rows, 0, if table { nf } else { 1 })?;

    // the lines: the labels, then the results (one line for each function when they go down)
    let side = by.funs.down && by.funs.named;
    let width = nf + side as usize + n;
    let mut out: Vec<Value> = vec![];
    let put = |out: &mut Vec<Value>, labels: Vec<Value>, res: &[Vec<Value>]| {
        let times = if by.funs.down { by.funs.list.len() } else { 1 };
        for i in 0..times {
            out.extend(labels.iter().cloned());
            if side {
                out.push(Value::Text(by.funs.list[i].1.clone()));
            }
            if by.funs.down {
                out.extend(res[i].iter().cloned());
            } else {
                out.extend((0..by.vals.cols).flat_map(|c| res.iter().map(move |f| f[c].clone())));
            }
        }
    };
    let none = || Value::Text(String::new());
    if show {
        out.extend((0..nf).map(|c| if has { label(by.keys.get(0, c)) } else { Value::Text(format!("Row Field {}", c + 1)) }));
        out.extend(side.then(none));
        let each = n / by.vals.cols;
        out.extend((0..n).map(|i| if has { label(by.vals.get(0, i / each)) } else { Value::Text(format!("Value {}", i / each + 1)) }));
    }
    if by.funs.named && !by.funs.down {
        out.extend((0..nf).map(|_| none()));
        out.extend((0..n).map(|i| Value::Text(by.funs.list[i % by.funs.list.len()].1.clone())));
    }
    let grand = |out: &mut Vec<Value>| -> R<()> {
        let mut l = vec![none(); nf];
        l[0] = Value::Text(if depth > 1 { "Grand Total" } else { "Total" }.into());
        put(out, l, &by.work_out(&rows)?);
        Ok(())
    };
    if depth > 0 && top {
        grand(&mut out)?;
    }
    #[allow(clippy::too_many_arguments)]
    fn lines(by: &By, gs: &[Group], over: &[Value], level: usize, subs: usize, top: bool, out: &mut Vec<Value>, put: &dyn Fn(&mut Vec<Value>, Vec<Value>, &[Vec<Value>])) {
        for g in gs {
            // the levels above keep the group's own spelling
            let labels = |upto: usize| (0..by.keys.cols).map(|c| if c >= upto { Value::Text(String::new()) } else { over.get(c).cloned().unwrap_or_else(|| label(by.keys.get(g.rows[0], c))) }).collect::<Vec<_>>();
            if g.kids.is_empty() {
                put(out, labels(by.keys.cols), &g.out);
                continue;
            }
            let sub = level < subs;
            if sub && top {
                put(out, labels(level + 1), &g.out);
            }
            lines(by, &g.kids, &labels(level + 1)[..level + 1], level + 1, subs, top, out, put);
            if sub && !top {
                put(out, labels(level + 1), &g.out);
            }
        }
    }
    lines(&by, &groups, &[], 0, depth.saturating_sub(1), top, &mut out, &put);
    if depth > 0 && !top {
        grand(&mut out)?;
    }
    if out.len() > 5_000_000 {
        return Err(XlError::Num);
    }
    Ok(EV::A(Arc::new(Arr::new(out.len() / width, width, out))))
}
