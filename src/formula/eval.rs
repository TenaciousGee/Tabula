//! Formula evaluation with Excel semantics: coercion, array broadcasting, spilling,
//! circular-reference detection and memoised recalculation.

use super::parser::{BinOp, Expr, RefTok};
use crate::address::Range;
use crate::value::{Value, XlError, compare_values};
use crate::workbook::Workbook;
use std::cell::{Cell as StdCell, RefCell};
// a quicker hash than the standard one: these tables hold an entry per formula
use rustc_hash::{FxHashMap as HashMap, FxHashSet as HashSet};
use std::sync::{Arc, OnceLock, RwLock};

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
    A(Arc<Arr>),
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

pub type Key = (usize, u32, u32);
type RKey = (usize, u32, u32, u32, u32);

/// A value as a hash key for exact-match lookups (numbers by value, text ignoring case).
#[derive(Clone, Debug, PartialEq, Eq, Hash)]
pub enum LKey {
    Num(u64),
    Text(String),
    Bool(bool),
    Empty,
    Err(XlError),
}

pub fn num_key(n: f64) -> LKey {
    LKey::Num(if n == 0.0 { 0 } else { n.to_bits() })
}

pub fn text_key(t: &str) -> LKey {
    LKey::Text(if t.is_ascii() { t.to_ascii_lowercase() } else { t.to_lowercase() })
}

/// Key for looking a value up (None for errors, which never match).
pub fn lookup_key(v: &Value) -> Option<LKey> {
    match v {
        Value::Number(n) => Some(num_key(*n)),
        Value::Text(t) => Some(text_key(t)),
        Value::Bool(b) => Some(LKey::Bool(*b)),
        Value::Empty => Some(LKey::Empty),
        Value::Error(_) => None,
    }
}

/// First and last position of each value in a lookup vector.
pub struct LookupIndex {
    pub map: HashMap<LKey, (u32, u32)>,
}

/// Positions of each value in a criteria range, for "equals" criteria. Text that looks like a
/// number is listed under the number too, as Excel's criteria treat them alike.
pub struct CritIndex {
    pub map: HashMap<LKey, Vec<u32>>,
}

/// Caches shared by every thread working on one recalculation step: materialised ranges,
/// criteria masks and lookup indexes. They are cleared where cells change between steps.
#[derive(Default)]
pub struct Shared {
    pub extents: Vec<(u32, u32)>,
    ranges: RwLock<HashMap<RKey, Arc<OnceLock<Arc<Arr>>>>>,
    masks: RwLock<HashMap<(RKey, String), Arc<OnceLock<Arc<Vec<bool>>>>>>,
    lookups: RwLock<HashMap<RKey, Arc<OnceLock<Arc<LookupIndex>>>>>,
    crits: RwLock<HashMap<RKey, Arc<OnceLock<Arc<CritIndex>>>>>,
    /// Results of SUM, AVERAGE, COUNT and the like over one whole reference: thousands of
    /// formulas such as =A2/SUM(A:A) then add the column up once, not once each.
    aggs: RwLock<HashMap<(RKey, String), Arc<OnceLock<Arc<EV>>>>>,
}

/// True when reading a range is quicker as one pass over its rows (filtering out other
/// columns) than as a lookup per row: tall ranges on sheets not much wider than the range.
fn scan_whole(sheet: &crate::workbook::Sheet, t: &Range) -> bool {
    t.rows() > 32 && sheet.cells.data_extent().1 <= t.cols() * 4 + 8
}

/// Get a cached item or build it once (other threads asking meanwhile wait for it).
fn once<K: std::hash::Hash + Eq + Clone, T>(map: &RwLock<HashMap<K, Arc<OnceLock<Arc<T>>>>>, key: &K, build: impl FnOnce() -> T) -> Arc<T> {
    let cell = {
        let found = map.read().unwrap().get(key).cloned();
        match found {
            Some(c) => c,
            None => map.write().unwrap().entry(key.clone()).or_default().clone(),
        }
    };
    cell.get_or_init(|| Arc::new(build())).clone()
}

impl Shared {
    pub fn new(wb: &Workbook) -> Self {
        Shared { extents: wb.sheets.iter().map(|s| s.data_extent()).collect(), ..Default::default() }
    }

    pub fn with_extents(extents: Vec<(u32, u32)>) -> Self {
        Shared { extents, ..Default::default() }
    }

    /// Forget cached data covering any of the given cells (grouped by sheet and column).
    /// A sheet whose used area changed loses all its cached data.
    pub fn invalidate(&mut self, wb: &Workbook, written: &HashMap<(usize, u32), Vec<u32>>) {
        let ext: Vec<(u32, u32)> = wb.sheets.iter().map(|s| s.data_extent()).collect();
        let moved: HashSet<usize> = (0..ext.len()).filter(|i| self.extents.get(*i) != Some(&ext[*i])).collect();
        if written.is_empty() && moved.is_empty() && self.extents.len() == ext.len() {
            return;
        }
        let resized = self.extents.len() != ext.len();
        self.extents = ext;
        let hit = |k: &RKey| -> bool {
            let (s, r1, c1, r2, c2) = *k;
            if resized || moved.contains(&s) {
                return true;
            }
            for c in c1..=c2.min(c1 + 64) {
                if let Some(rows) = written.get(&(s, c)) {
                    let i = rows.partition_point(|x| *x < r1);
                    if i < rows.len() && rows[i] <= r2 {
                        return true;
                    }
                }
            }
            if c2 > c1 + 64 {
                return written.iter().any(|((ws, wc), rows)| *ws == s && *wc >= c1 && *wc <= c2 && rows.iter().any(|r| *r >= r1 && *r <= r2));
            }
            false
        };
        self.ranges.get_mut().unwrap().retain(|k, _| !hit(k));
        self.masks.get_mut().unwrap().retain(|k, _| !hit(&k.0));
        self.lookups.get_mut().unwrap().retain(|k, _| !hit(k));
        self.crits.get_mut().unwrap().retain(|k, _| !hit(k));
        self.aggs.get_mut().unwrap().retain(|k, _| !hit(&k.0));
        // don't let cached copies of the sheet grow without limit
        let cells: usize = self.ranges.get_mut().unwrap().values().filter_map(|c| c.get()).map(|a| a.data.len()).sum();
        if cells > 30_000_000 {
            self.ranges.get_mut().unwrap().clear();
            self.masks.get_mut().unwrap().clear();
        }
    }
}

pub struct Evaluator<'a> {
    pub wb: &'a Workbook,
    pub shared: Arc<Shared>,
    cache: RefCell<HashMap<Key, Value>>,
    pub arrays: RefCell<HashMap<Key, Arc<Arr>>>,
    visiting: RefCell<HashSet<Key>>,
    pub circular: StdCell<bool>,
    /// Read stored results for formula cells instead of recalculating them...
    pub use_stored: bool,
    /// ...except for these cells, which are calculated (with memoisation) when read.
    pub compute: Option<&'a HashSet<Key>>,
    local_ranges: RefCell<HashMap<RKey, Arc<Arr>>>,
    local_lookups: RefCell<HashMap<RKey, Arc<LookupIndex>>>,
    local_crits: RefCell<HashMap<RKey, Arc<CritIndex>>>,
}

pub struct Ctx<'a, 'b> {
    pub ev: &'b Evaluator<'a>,
    pub sheet: usize,
    pub row: u32,
    pub col: u32,
    /// LET's names and a LAMBDA's parameters, inside one.
    pub vars: super::lambda::Vars,
}

impl<'a> Evaluator<'a> {
    pub fn new(wb: &'a Workbook) -> Self {
        Self::with_shared(wb, Arc::new(Shared::new(wb)))
    }

    pub fn with_shared(wb: &'a Workbook, shared: Arc<Shared>) -> Self {
        Evaluator { wb, shared, cache: Default::default(), arrays: Default::default(), visiting: Default::default(), circular: StdCell::new(false), use_stored: false, compute: None, local_ranges: Default::default(), local_lookups: Default::default(), local_crits: Default::default() }
    }

    /// Value of a cell, evaluating its formula if needed.
    pub fn cell_value(&self, s: usize, r: u32, c: u32) -> Value {
        let sheet = &self.wb.sheets[s];
        let Some(cell) = sheet.get(r, c) else {
            return sheet.spill.get(&(r, c)).cloned().unwrap_or(Value::Empty);
        };
        if cell.formula.is_some() && self.use_stored && !self.compute.map(|set| set.contains(&(s, r, c))).unwrap_or(false) {
            return cell.value.clone();
        }
        // links to other workbooks keep the value last read from the source (Edit Links updates it)
        if cell.formula.as_deref().map(crate::links::has_external).unwrap_or(false) {
            return cell.value.clone();
        }
        if self.wb.names_frozen && !cell.value.is_empty() && cell.ast.as_ref().is_some_and(|a| crate::names::is_frozen(self.wb, s, a)) {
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
            // a circular reference: use the cell's previous result (as Excel does)
            self.circular.set(true);
            return match &cell.value {
                Value::Empty => Value::Number(0.0),
                v => v.clone(),
            };
        }
        let v = self.compute(key, ast.clone());
        self.cache.borrow_mut().insert(key, v.clone());
        v
    }

    /// What a name gives for a cell, when that's one value.
    pub fn eval_name(&self, s: usize, r: u32, c: u32, d: &crate::names::DefinedName) -> Option<Value> {
        let e = d.at(r, c)?;
        match (Ctx { ev: self, sheet: s, row: r, col: c, vars: None }).eval(&e) {
            EV::V(v) => Some(v),
            _ => None,
        }
    }

    /// What an expression gives for a cell, when that's one value.
    pub fn eval_one(&self, s: usize, r: u32, c: u32, e: &Expr) -> Option<Value> {
        let cx = Ctx { ev: self, sheet: s, row: r, col: c, vars: None };
        match cx.eval(e) {
            EV::V(v) => Some(v),
            EV::R(s, g) => Some(self.cell_value(s, g.r1, g.c1)),
            _ => None,
        }
    }

    /// The cells an expression gives, if it gives cells rather than values.
    pub fn eval_cells(&self, s: usize, e: &Expr) -> Option<(usize, Range)> {
        match (Ctx { ev: self, sheet: s, row: 0, col: 0, vars: None }).eval(e) {
            EV::R(s, r) => Some((s, r)),
            _ => None,
        }
    }

    /// Calculate a formula cell now, whatever is stored, returning its value and any array
    /// it produced (for spilling).
    pub fn eval_fresh(&self, s: usize, r: u32, c: u32) -> (Value, Option<Arc<Arr>>) {
        let key = (s, r, c);
        let Some(cell) = self.wb.sheets[s].get(r, c) else { return (Value::Empty, None) };
        if cell.formula.as_deref().map(crate::links::has_external).unwrap_or(false) {
            return (cell.value.clone(), None);
        }
        if self.wb.names_frozen && !cell.value.is_empty() && cell.ast.as_ref().is_some_and(|a| crate::names::is_frozen(self.wb, s, a)) {
            return (cell.value.clone(), None);
        }
        let Some(ast) = cell.ast.clone() else {
            return (if cell.formula.is_some() { Value::Error(XlError::Name) } else { cell.value.clone() }, None);
        };
        let v = self.compute(key, ast);
        let arr = self.arrays.borrow_mut().remove(&key);
        (v, arr)
    }

    fn compute(&self, key: Key, ast: Arc<Expr>) -> Value {
        let (s, r, c) = key;
        self.visiting.borrow_mut().insert(key);
        let ctx = Ctx { ev: self, sheet: s, row: r, col: c, vars: None };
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
                    let a = ctx.range_rc(rs, rg);
                    let v = a.get(0, 0).clone();
                    self.arrays.borrow_mut().insert(key, a);
                    v
                }
            }
        };
        self.visiting.borrow_mut().remove(&key);
        match v {
            Value::Empty => Value::Number(0.0),
            Value::Number(n) if !n.is_finite() => Value::Error(XlError::Num),
            v => v,
        }
    }

    /// Values computed so far (pull mode).
    pub fn computed(&self) -> HashMap<Key, Value> {
        self.cache.borrow().clone()
    }

    /// Trim whole-row/column references to the sheet's used area.
    pub fn trim(&self, s: usize, r: Range) -> Range {
        let (mr, mc) = self.shared.extents.get(s).copied().unwrap_or((0, 0));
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
            Expr::Name(n) if self.vars.is_some() && self.var(n).is_some() => match self.var(n) {
                Some(super::lambda::Val::V(v)) => v.clone(),
                // a function that isn't called has no value
                _ => EV::err(XlError::Calc),
            },
            Expr::Name(n) => match crate::names::lookup(self.wb(), self.sheet, n) {
                Some(d) => {
                    thread_local!(static DEPTH: std::cell::Cell<u32> = const { std::cell::Cell::new(0) });
                    let Some(e) = d.at(self.row, self.col).filter(|_| DEPTH.get() < 30) else { return EV::err(XlError::Name) };
                    DEPTH.set(DEPTH.get() + 1);
                    let v = self.eval(&e);
                    DEPTH.set(DEPTH.get() - 1);
                    v
                }
                None => match crate::tables::resolve_name(self.wb(), n) {
                    Some((s, r)) => EV::R(s, r),
                    None => EV::err(XlError::Name),
                },
            },
            Expr::Table(t) => match crate::tables::resolve(self.wb(), t, (self.sheet, self.row, self.col)) {
                Ok((s, r)) => EV::R(s, r),
                Err(e) => EV::err(e),
            },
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
                EV::A(Arc::new(Arr::new(nr, nc, data)))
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
            Expr::Func(name, args) => match if self.vars.is_some() { self.own_fun(name).filter(|_| self.var(name).is_some()) } else { None } {
                Some(f) => self.call_fun(&f, args),
                None => super::functions::call(name, args, self),
            },
            Expr::Call(f, args) => match self.as_fun(f) {
                Some(f) => self.call_fun(&f, args),
                None => EV::err(XlError::Ref),
            },
            Expr::Given(a) => EV::A(a.clone()),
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
    pub fn range_rc(&self, s: usize, r: Range) -> Arc<Arr> {
        let t = self.ev.trim(s, r);
        let key = (s, t.r1, t.c1, t.r2, t.c2);
        // ranges holding cells being calculated right now (pull mode) can't be shared
        if self.ev.compute.is_some() {
            return Arc::new(self.range_to_arr_uncached(s, t));
        }
        if let Some(a) = self.ev.local_ranges.borrow().get(&key) {
            return a.clone();
        }
        let a = once(&self.ev.shared.ranges, &key, || self.range_to_arr_uncached(s, t));
        self.ev.local_ranges.borrow_mut().insert(key, a.clone());
        a
    }

    fn range_to_arr_uncached(&self, s: usize, t: Range) -> Arr {
        let rows = t.rows() as usize;
        let cols = t.cols() as usize;
        let mut data = vec![Value::Empty; rows * cols];
        let sheet = &self.wb().sheets[s];
        let mut put = |rr: u32, cc: u32, cell: &crate::workbook::Cell| {
            let i = (rr - t.r1) as usize * cols + (cc - t.c1) as usize;
            data[i] = if cell.formula.is_none() && !cell.value.is_empty() { cell.value.clone() } else { self.ev.cell_value(s, rr, cc) };
        };
        if scan_whole(sheet, &t) {
            for (&(rr, cc), cell) in sheet.cells.range((t.r1, t.c1)..=(t.r2, t.c2)) {
                if cc >= t.c1 && cc <= t.c2 {
                    put(rr, cc, cell);
                }
            }
        } else {
            for rr in t.r1..=t.r2 {
                for ((_, cc), cell) in sheet.row_cells(rr, t.c1, t.c2) {
                    put(rr, *cc, cell);
                }
            }
        }
        for ((rr, cc), v) in sheet.spill.iter() {
            if t.contains(*rr, *cc) && sheet.get(*rr, *cc).map(|c| c.is_blank()).unwrap_or(true) {
                data[(rr - t.r1) as usize * cols + (cc - t.c1) as usize] = v.clone();
            }
        }
        Arr::new(rows, cols, data)
    }

    fn shared_key(&self, ev: &EV) -> Option<RKey> {
        match ev {
            EV::R(s, r) if self.ev.compute.is_none() => {
                let t = self.ev.trim(*s, *r);
                Some((*s, t.r1, t.c1, t.r2, t.c2))
            }
            _ => None,
        }
    }

    /// The result of an aggregate function over one reference, worked out once per recalculation
    /// step and shared by every formula asking for the same function over the same cells.
    pub fn cached_agg(&self, name: &str, ev: &EV, build: impl FnOnce() -> EV) -> EV {
        match self.shared_key(ev) {
            Some(key) => (*once(&self.ev.shared.aggs, &(key, name.to_string()), build)).clone(),
            None => build(),
        }
    }

    /// Exact-match index of a one-row or one-column reference (built once, then shared).
    pub fn lookup_index(&self, ev: &EV) -> Option<Arc<LookupIndex>> {
        let key = self.shared_key(ev)?;
        if let Some(ix) = self.ev.local_lookups.borrow().get(&key) {
            return Some(ix.clone());
        }
        let ix = once(&self.ev.shared.lookups, &key, || {
            let a = self.to_arr(ev);
            let mut map: HashMap<LKey, (u32, u32)> = HashMap::with_capacity_and_hasher(a.data.len(), Default::default());
            for (i, v) in a.data.iter().enumerate() {
                if let Some(k) = lookup_key(v) {
                    map.entry(k).and_modify(|e| e.1 = i as u32).or_insert((i as u32, i as u32));
                }
            }
            LookupIndex { map }
        });
        self.ev.local_lookups.borrow_mut().insert(key, ix.clone());
        Some(ix)
    }

    /// "Equals" criteria index of a reference, keyed by its aligned range.
    pub fn crit_index(&self, s: usize, rg: Range, arr: &Arr) -> Arc<CritIndex> {
        let key = (s, rg.r1, rg.c1, rg.r2, rg.c2);
        let build = || {
            let mut map: HashMap<LKey, Vec<u32>> = HashMap::default();
            for (i, v) in arr.data.iter().enumerate() {
                match v {
                    Value::Number(n) => map.entry(num_key(*n)).or_default().push(i as u32),
                    Value::Text(t) => {
                        map.entry(text_key(t)).or_default().push(i as u32);
                        if let Some((n, _)) = crate::value::parse_number_text(t) {
                            map.entry(num_key(n)).or_default().push(i as u32);
                        }
                    }
                    Value::Bool(b) => map.entry(LKey::Bool(*b)).or_default().push(i as u32),
                    Value::Error(e) => map.entry(LKey::Err(*e)).or_default().push(i as u32),
                    Value::Empty => {}
                }
            }
            CritIndex { map }
        };
        if self.ev.compute.is_some() {
            return Arc::new(build());
        }
        if let Some(ix) = self.ev.local_crits.borrow().get(&key) {
            return ix.clone();
        }
        let ix = once(&self.ev.shared.crits, &key, build);
        self.ev.local_crits.borrow_mut().insert(key, ix.clone());
        ix
    }

    /// Cached criteria mask for a reference.
    pub fn cached_mask(&self, key: Option<(RKey, String)>, build: impl FnOnce() -> Vec<bool>) -> Arc<Vec<bool>> {
        match key.filter(|_| self.ev.compute.is_none()) {
            Some(k) => once(&self.ev.shared.masks, &k, build),
            None => Arc::new(build()),
        }
    }

    pub fn to_arr(&self, v: &EV) -> Arc<Arr> {
        match v {
            EV::V(v) => Arc::new(Arr::new(1, 1, vec![v.clone()])),
            EV::A(a) => a.clone(),
            EV::R(s, r) => self.range_rc(*s, *r),
        }
    }

    /// Visit non-empty cells of a range (sparse iteration), in row-major order.
    pub fn for_each_cell(&self, s: usize, r: Range, mut f: impl FnMut(u32, u32, Value)) {
        let t = self.ev.trim(s, r);
        let sheet = &self.wb().sheets[s];
        let has_spill = sheet.spill.keys().any(|(rr, cc)| t.contains(*rr, *cc));
        if !has_spill && scan_whole(sheet, &t) {
            // a tall range on a narrow sheet: one pass over the rows beats a lookup per row
            for (&(rr, cc), cell) in sheet.cells.range((t.r1, t.c1)..=(t.r2, t.c2)) {
                if cc < t.c1 || cc > t.c2 {
                    continue;
                }
                if cell.formula.is_none() {
                    if !cell.value.is_empty() {
                        f(rr, cc, cell.value.clone());
                    }
                    continue;
                }
                let v = self.ev.cell_value(s, rr, cc);
                if !v.is_empty() {
                    f(rr, cc, v);
                }
            }
            return;
        }
        for rr in t.r1..=t.r2 {
            for ((_, cc), cell) in sheet.row_cells(rr, t.c1, t.c2) {
                // plain values are read straight from the cell (no second lookup)
                if cell.formula.is_none() {
                    if !cell.value.is_empty() {
                        f(rr, *cc, cell.value.clone());
                    }
                    continue;
                }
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
                EV::A(Arc::new(Arr::new(a.rows, a.cols, a.data.iter().map(&f).collect())))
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
        EV::A(Arc::new(Arr::new(rows, cols, data)))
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

/// Evaluate an ad-hoc formula and return every value of its result (a range or an array
/// gives all its cells, row by row).
pub fn eval_formula_values_at(wb: &Workbook, sheet: usize, r: u32, c: u32, formula: &str) -> Vec<Value> {
    let Ok(ast) = super::parse(formula.strip_prefix('=').unwrap_or(formula)) else { return vec![Value::Error(XlError::Name)] };
    let mut ev = Evaluator::new(wb);
    ev.use_stored = true;
    let ctx = Ctx { ev: &ev, sheet, row: r, col: c, vars: None };
    let v = ctx.eval(&ast);
    match v {
        EV::V(v) => vec![v],
        other => ctx.to_arr(&other).data.clone(),
    }
}

/// Evaluate an ad-hoc formula (e.g. conditional-format rule) in the context of a cell,
/// using already-calculated cell values.
pub fn eval_formula_at(wb: &Workbook, sheet: usize, r: u32, c: u32, formula: &str) -> Value {
    let Ok(ast) = super::parse(formula.strip_prefix('=').unwrap_or(formula)) else { return Value::Error(XlError::Name) };
    let mut ev = Evaluator::new(wb);
    ev.use_stored = true;
    let _ = &mut ev;
    let ctx = Ctx { ev: &ev, sheet, row: r, col: c, vars: None };
    let v = ctx.eval(&ast);
    ctx.scalar(&v)
}
