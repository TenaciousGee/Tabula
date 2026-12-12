//! Formula evaluation with Excel semantics: coercion, array broadcasting, spilling,
//! circular-reference detection and memoised recalculation.

use super::parser::{BinOp, Expr, RefTok};
use crate::address::Range;
use crate::value::{Value, XlError, compare_values};
use crate::workbook::Workbook;
use std::cell::{Cell as StdCell, RefCell};
use std::collections::{HashMap, HashSet};
use std::rc::Rc;

#[derive(Clone, Debug, PartialEq)]
pub struct Arr {
    pub rows: usize,
    pub cols: usize,
    pub data: Vec<Value>,
}

impl Arr {
    pub fn new(rows: usize, cols: usize, data: Vec<Value>) -> Self {
        Arr { rows, cols, data }
    }
    pub fn get(&self, r: usize, c: usize) -> &Value {
        // broadcasting for single row/col
        let r = if self.rows == 1 { 0 } else { r };
        let c = if self.cols == 1 { 0 } else { c };
        self.data.get(r * self.cols + c).unwrap_or(&Value::Error(XlError::NA))
    }
}

#[derive(Clone, Debug)]
pub enum EV {
    V(Value),
    A(Rc<Arr>),
    R(usize, Range),
}

impl EV {
    pub fn err(e: XlError) -> EV {
        EV::V(Value::Error(e))
    }
    pub fn num(n: f64) -> EV {
        if n.is_finite() { EV::V(Value::Number(n)) } else { EV::err(XlError::Num) }
    }
    pub fn text(s: impl Into<String>) -> EV {
        EV::V(Value::Text(s.into()))
    }
    pub fn boolean(b: bool) -> EV {
        EV::V(Value::Bool(b))
    }
}

pub struct Evaluator<'a> {
    pub wb: &'a Workbook,
    cache: RefCell<HashMap<(usize, u32, u32), Value>>,
    arrays: RefCell<HashMap<(usize, u32, u32), Rc<Arr>>>,
    visiting: RefCell<HashSet<(usize, u32, u32)>>,
    pub circular: StdCell<bool>,
    extents: Vec<(u32, u32)>,
    /// Read stored results for formula cells instead of recalculating.
    pub use_stored: bool,
    range_cache: RefCell<HashMap<(usize, u32, u32, u32, u32), Rc<Arr>>>,
    pub crit_cache: RefCell<HashMap<(usize, u32, u32, u32, u32, String), Rc<Vec<bool>>>>,
}

pub struct Ctx<'a, 'b> {
    pub ev: &'b Evaluator<'a>,
    pub sheet: usize,
    pub row: u32,
    pub col: u32,
}

impl<'a> Evaluator<'a> {
    pub fn new(wb: &'a Workbook) -> Self {
        let extents = wb.sheets.iter().map(|s| s.data_extent()).collect();
        Evaluator { wb, cache: Default::default(), arrays: Default::default(), visiting: Default::default(), circular: StdCell::new(false), extents, use_stored: false, range_cache: Default::default(), crit_cache: Default::default() }
    }

    /// Value of a cell, evaluating its formula if needed.
    pub fn cell_value(&self, s: usize, r: u32, c: u32) -> Value {
        let sheet = &self.wb.sheets[s];
        let Some(cell) = sheet.get(r, c) else {
            return sheet.spill.get(&(r, c)).cloned().unwrap_or(Value::Empty);
        };
        if self.use_stored && cell.formula.is_some() {
            return cell.value.clone();
        }
        let Some(ast) = &cell.ast else {
            if cell.formula.is_some() {
                return Value::Error(XlError::Name);
            }
            if cell.value.is_empty() {
                return sheet.spill.get(&(r, c)).cloned().unwrap_or(Value::Empty);
            }
            return cell.value.clone();
        };
        let key = (s, r, c);
        if let Some(v) = self.cache.borrow().get(&key) {
            return v.clone();
        }
        if self.visiting.borrow().contains(&key) {
            self.circular.set(true);
            return Value::Number(0.0);
        }
        self.visiting.borrow_mut().insert(key);
        let ast = ast.clone();
        let ctx = Ctx { ev: self, sheet: s, row: r, col: c };
        let res = ctx.eval(&ast);
        let v = match res {
            EV::V(v) => v,
            EV::A(a) => {
                let v = a.get(0, 0).clone();
                if a.rows * a.cols > 1 {
                    self.arrays.borrow_mut().insert(key, a);
                }
                v
            }
            EV::R(rs, rg) => {
                if rg.rows() == 1 && rg.cols() == 1 {
                    let v = self.cell_value(rs, rg.r1, rg.c1);
                    if v.is_empty() { Value::Number(0.0) } else { v }
                } else {
                    let a = ctx.range_to_arr(rs, rg);
                    let v = a.get(0, 0).clone();
                    self.arrays.borrow_mut().insert(key, Rc::new(a));
                    v
                }
            }
        };
        let v = match v {
            Value::Empty => Value::Number(0.0),
            Value::Number(n) if !n.is_finite() => Value::Error(XlError::Num),
            v => v,
        };
        self.visiting.borrow_mut().remove(&key);
        self.cache.borrow_mut().insert(key, v.clone());
        v
    }

    /// Trim whole-row/column references to the sheet's used area.
    pub fn trim(&self, s: usize, r: Range) -> Range {
        let (mr, mc) = self.extents[s];
        let mut t = r;
        if t.r2 >= mr {
            t.r2 = mr.saturating_sub(1).max(t.r1);
        }
        if t.c2 >= mc {
            t.c2 = mc.saturating_sub(1).max(t.c1);
        }
        t
    }
}

impl<'a, 'b> Ctx<'a, 'b> {
    pub fn wb(&self) -> &'a Workbook {
        self.ev.wb
    }

    pub fn resolve_sheet(&self, r: &RefTok) -> Option<usize> {
        match &r.sheet {
            None => Some(self.sheet),
            Some(n) => self.wb().sheet_index(n),
        }
    }

    pub fn eval(&self, e: &Expr) -> EV {
        match e {
            Expr::Num(n) => EV::V(Value::Number(*n)),
            Expr::Str(s) => EV::V(Value::Text(s.clone())),
            Expr::Bool(b) => EV::V(Value::Bool(*b)),
            Expr::Err(e) => EV::err(*e),
            Expr::Missing => EV::V(Value::Empty),
            Expr::Name(_) => EV::err(XlError::Name),
            Expr::Ref(r) => {
                if r.invalid {
                    return EV::err(XlError::Ref);
                }
                match self.resolve_sheet(r) {
                    Some(s) => EV::R(s, r.range()),
                    None => EV::err(XlError::Ref),
                }
            }
            Expr::Array(rows) => {
                let nr = rows.len();
                let nc = rows[0].len();
                let mut data = Vec::with_capacity(nr * nc);
                for row in rows {
                    for x in row {
                        data.push(self.scalar(&self.eval(x)));
                    }
                }
                EV::A(Rc::new(Arr::new(nr, nc, data)))
            }
            Expr::Range(a, b) => {
                let (ea, eb) = (self.eval(a), self.eval(b));
                match (ea, eb) {
                    (EV::R(s1, r1), EV::R(s2, r2)) if s1 == s2 => {
                        EV::R(s1, Range::new(r1.r1.min(r2.r1), r1.c1.min(r2.c1), r1.r2.max(r2.r2), r1.c2.max(r2.c2)))
                    }
                    (EV::V(Value::Error(e)), _) | (_, EV::V(Value::Error(e))) => EV::err(e),
                    _ => EV::err(XlError::Value),
                }
            }
            Expr::Neg(x) => self.map1(self.eval(x), |v| match v.to_number() {
                Ok(n) => Value::Number(-n),
                Err(e) => Value::Error(e),
            }),
            Expr::Pct(x) => self.map1(self.eval(x), |v| match v.to_number() {
                Ok(n) => Value::Number(n / 100.0),
                Err(e) => Value::Error(e),
            }),
            Expr::Bin(op, a, b) => {
                let (ea, eb) = (self.eval(a), self.eval(b));
                let op = *op;
                self.map2(ea, eb, |x, y| binop(op, x, y))
            }
            Expr::Func(name, args) => super::functions::call(name, args, self),
        }
    }

    /// Reduce an EV to a single value (top-left for arrays, implicit intersection for ranges).
    pub fn scalar(&self, v: &EV) -> Value {
        match v {
            EV::V(v) => v.clone(),
            EV::A(a) => a.get(0, 0).clone(),
            EV::R(s, r) => {
                if r.rows() == 1 && r.cols() == 1 {
                    self.ev.cell_value(*s, r.r1, r.c1)
                } else if r.cols() == 1 && r.contains(self.row, r.c1) && *s == self.sheet {
                    self.ev.cell_value(*s, self.row, r.c1)
                } else if r.rows() == 1 && r.contains(r.r1, self.col) && *s == self.sheet {
                    self.ev.cell_value(*s, r.r1, self.col)
                } else {
                    self.ev.cell_value(*s, r.r1, r.c1)
                }
            }
        }
    }

    pub fn eval_scalar(&self, e: &Expr) -> Value {
        let v = self.eval(e);
        self.scalar(&v)
    }

    pub fn range_to_arr(&self, s: usize, r: Range) -> Arr {
        (*self.range_rc(s, r)).clone()
    }

    /// Materialise a range once per recalculation pass (shared by all formulas reading it).
    pub fn range_rc(&self, s: usize, r: Range) -> Rc<Arr> {
        let t = self.ev.trim(s, r);
        let key = (s, t.r1, t.c1, t.r2, t.c2);
        if let Some(a) = self.ev.range_cache.borrow().get(&key) {
            return a.clone();
        }
        let a = Rc::new(self.range_to_arr_uncached(s, t));
        self.ev.range_cache.borrow_mut().insert(key, a.clone());
        a
    }

    fn range_to_arr_uncached(&self, s: usize, t: Range) -> Arr {
        let rows = t.rows() as usize;
        let cols = t.cols() as usize;
        let mut data = vec![Value::Empty; rows * cols];
        let sheet = &self.wb().sheets[s];
        for rr in t.r1..=t.r2 {
            for ((_, cc), _) in sheet.row_cells(rr, t.c1, t.c2) {
                data[(rr - t.r1) as usize * cols + (*cc - t.c1) as usize] = self.ev.cell_value(s, rr, *cc);
            }
        }
        for ((rr, cc), v) in sheet.spill.iter() {
            if t.contains(*rr, *cc) && sheet.get(*rr, *cc).map(|c| c.is_blank()).unwrap_or(true) {
                data[(rr - t.r1) as usize * cols + (cc - t.c1) as usize] = v.clone();
            }
        }
        Arr::new(rows, cols, data)
    }

    pub fn to_arr(&self, v: &EV) -> Rc<Arr> {
        match v {
            EV::V(v) => Rc::new(Arr::new(1, 1, vec![v.clone()])),
            EV::A(a) => a.clone(),
            EV::R(s, r) => self.range_rc(*s, *r),
        }
    }

    /// Visit non-empty cells of a range (sparse iteration), in row-major order.
    pub fn for_each_cell(&self, s: usize, r: Range, mut f: impl FnMut(u32, u32, Value)) {
        let t = self.ev.trim(s, r);
        let sheet = &self.wb().sheets[s];
        let has_spill = sheet.spill.keys().any(|(rr, cc)| t.contains(*rr, *cc));
        for rr in t.r1..=t.r2 {
            for ((_, cc), _) in sheet.row_cells(rr, t.c1, t.c2) {
                let v = self.ev.cell_value(s, rr, *cc);
                if !v.is_empty() {
                    f(rr, *cc, v);
                }
            }
            if has_spill {
                for cc in t.c1..=t.c2 {
                    if let Some(v) = sheet.spill.get(&(rr, cc)) {
                        if sheet.get(rr, cc).map(|c| c.is_blank()).unwrap_or(true) {
                            f(rr, cc, v.clone());
                        }
                    }
                }
            }
        }
    }

    pub fn map1(&self, v: EV, f: impl Fn(&Value) -> Value) -> EV {
        match v {
            EV::V(x) => EV::V(f(&x)),
            EV::R(_, r) if r.rows() == 1 && r.cols() == 1 => EV::V(f(&self.scalar(&v))),
            other => {
                let a = self.to_arr(&other);
                EV::A(Rc::new(Arr::new(a.rows, a.cols, a.data.iter().map(&f).collect())))
            }
        }
    }

    pub fn map2(&self, a: EV, b: EV, f: impl Fn(&Value, &Value) -> Value) -> EV {
        let single = |v: &EV| match v {
            EV::V(_) => true,
            EV::R(_, r) => r.rows() == 1 && r.cols() == 1,
            EV::A(a) => a.rows == 1 && a.cols == 1,
        };
        if single(&a) && single(&b) {
            return EV::V(f(&self.scalar(&a), &self.scalar(&b)));
        }
        let x = self.to_arr(&a);
        let y = self.to_arr(&b);
        let rows = broadcast_dim(x.rows, y.rows);
        let cols = broadcast_dim(x.cols, y.cols);
        let mut data = Vec::with_capacity(rows * cols);
        for r in 0..rows {
            for c in 0..cols {
                let xv = if (x.rows == 1 || r < x.rows) && (x.cols == 1 || c < x.cols) { x.get(r, c).clone() } else { Value::Error(XlError::NA) };
                let yv = if (y.rows == 1 || r < y.rows) && (y.cols == 1 || c < y.cols) { y.get(r, c).clone() } else { Value::Error(XlError::NA) };
                data.push(f(&xv, &yv));
            }
        }
        EV::A(Rc::new(Arr::new(rows, cols, data)))
    }

    pub fn is_hidden_row(&self, s: usize, r: u32, include_manual: bool) -> bool {
        let sh = &self.wb().sheets[s];
        sh.filtered_rows.contains(&r) || (include_manual && sh.hidden_rows.contains(&r))
    }

    pub fn cell_has_subtotal(&self, s: usize, r: u32, c: u32) -> bool {
        self.wb().sheets[s]
            .get(r, c)
            .and_then(|c| c.formula.as_ref())
            .map(|f| {
                let u = f.to_ascii_uppercase();
                u.contains("SUBTOTAL(") || u.contains("AGGREGATE(")
            })
            .unwrap_or(false)
    }
}

fn broadcast_dim(a: usize, b: usize) -> usize {
    if a == 1 { b } else if b == 1 { a } else { a.max(b) }
}

pub fn binop(op: BinOp, a: &Value, b: &Value) -> Value {
    if let Value::Error(e) = a {
        return Value::Error(*e);
    }
    if let Value::Error(e) = b {
        return Value::Error(*e);
    }
    let arith = |f: fn(f64, f64) -> Value| -> Value {
        match (a.to_number(), b.to_number()) {
            (Ok(x), Ok(y)) => f(x, y),
            (Err(e), _) | (_, Err(e)) => Value::Error(e),
        }
    };
    let num = |n: f64| if n.is_finite() { Value::Number(n) } else { Value::Error(XlError::Num) };
    match op {
        BinOp::Add => arith(|x, y| { let n = x + y; if n.is_finite() { Value::Number(n) } else { Value::Error(XlError::Num) } }),
        BinOp::Sub => arith(|x, y| { let n = x - y; if n.is_finite() { Value::Number(n) } else { Value::Error(XlError::Num) } }),
        BinOp::Mul => arith(|x, y| { let n = x * y; if n.is_finite() { Value::Number(n) } else { Value::Error(XlError::Num) } }),
        BinOp::Div => arith(|x, y| if y == 0.0 { Value::Error(XlError::Div0) } else { let n = x / y; if n.is_finite() { Value::Number(n) } else { Value::Error(XlError::Num) } }),
        BinOp::Pow => match (a.to_number(), b.to_number()) {
            (Ok(x), Ok(y)) => {
                if x == 0.0 && y == 0.0 {
                    Value::Error(XlError::Num)
                } else if x == 0.0 && y < 0.0 {
                    Value::Error(XlError::Div0)
                } else {
                    num(x.powf(y))
                }
            }
            (Err(e), _) | (_, Err(e)) => Value::Error(e),
        },
        BinOp::Concat => match (a.to_text(), b.to_text()) {
            (Ok(x), Ok(y)) => Value::Text(x + &y),
            (Err(e), _) | (_, Err(e)) => Value::Error(e),
        },
        _ => {
            let ord = compare_values(a, b);
            use std::cmp::Ordering::*;
            let r = match op {
                BinOp::Eq => ord == Equal,
                BinOp::Ne => ord != Equal,
                BinOp::Lt => ord == Less,
                BinOp::Le => ord != Greater,
                BinOp::Gt => ord == Greater,
                BinOp::Ge => ord != Less,
                _ => unreachable!(),
            };
            Value::Bool(r)
        }
    }
}

/// Full recalculation of the workbook, including dynamic-array spilling.
pub fn recalc(wb: &mut Workbook) {
    let mut prev_spills: Vec<HashMap<(u32, u32), Value>> = wb.sheets.iter().map(|s| s.spill.clone()).collect();
    for _pass in 0..4 {
        let (values, arrays, circular) = {
            let ev = Evaluator::new(wb);
            let mut out = Vec::new();
            for (si, sh) in wb.sheets.iter().enumerate() {
                for ((r, c), cell) in sh.cells.iter() {
                    if cell.formula.is_some() {
                        out.push(((si, *r, *c), ev.cell_value(si, *r, *c)));
                    }
                }
            }
            let arrays = ev.arrays.borrow().clone();
            (out, arrays, ev.circular.get())
        };
        wb.circular = circular;
        let mut new_spills: Vec<HashMap<(u32, u32), Value>> = vec![HashMap::new(); wb.sheets.len()];
        let mut values: HashMap<(usize, u32, u32), Value> = values.into_iter().collect();
        for ((s, r, c), arr) in arrays.iter() {
            let sh = &wb.sheets[*s];
            let mut blocked = false;
            'outer: for i in 0..arr.rows {
                for j in 0..arr.cols {
                    if i == 0 && j == 0 {
                        continue;
                    }
                    let (rr, cc) = (r + i as u32, c + j as u32);
                    if rr >= crate::address::MAX_ROWS || cc >= crate::address::MAX_COLS {
                        blocked = true;
                        break 'outer;
                    }
                    if sh.get(rr, cc).map(|x| !x.is_blank()).unwrap_or(false) || new_spills[*s].contains_key(&(rr, cc)) {
                        blocked = true;
                        break 'outer;
                    }
                }
            }
            if blocked {
                values.insert((*s, *r, *c), Value::Error(XlError::Spill));
            } else {
                for i in 0..arr.rows {
                    for j in 0..arr.cols {
                        if i == 0 && j == 0 {
                            continue;
                        }
                        let v = match arr.get(i, j) {
                            Value::Empty => Value::Number(0.0),
                            v => v.clone(),
                        };
                        new_spills[*s].insert((r + i as u32, c + j as u32), v);
                    }
                }
            }
        }
        for ((s, r, c), v) in values {
            if let Some(cell) = wb.sheets[s].cells.get_mut(&(r, c)) {
                cell.value = v;
            }
        }
        let stable = new_spills == prev_spills;
        for (s, sp) in new_spills.iter().enumerate() {
            wb.sheets[s].spill = sp.clone();
        }
        if stable {
            break;
        }
        prev_spills = new_spills;
    }
}

/// Evaluate an ad-hoc formula (e.g. conditional-format rule) in the context of a cell,
/// using already-calculated cell values.
pub fn eval_formula_at(wb: &Workbook, sheet: usize, r: u32, c: u32, formula: &str) -> Value {
    let Ok(ast) = super::parse(formula.strip_prefix('=').unwrap_or(formula)) else { return Value::Error(XlError::Name) };
    let mut ev = Evaluator::new(wb);
    ev.use_stored = true;
    let ctx = Ctx { ev: &ev, sheet, row: r, col: c };
    let v = ctx.eval(&ast);
    ctx.scalar(&v)
}
