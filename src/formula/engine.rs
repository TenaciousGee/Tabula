//! Recalculation engine.
//!
//! * A dependency graph records which cells each formula reads, so a change recalculates
//!   only the formulas that depend on it (directly or through other formulas).
//! * Formulas to recalculate are put in order and split into levels: no formula depends on
//!   another in its own level, so each level is calculated in parallel on all CPU cores.
//! * Circular references are found as groups. Each formula in a group starts from its
//!   previous result, as Excel does. With iterative calculation on, the group is repeated
//!   until results settle; otherwise it is calculated once.
//! * Formulas whose references can't be known in advance (OFFSET, INDIRECT) and everything
//!   depending on them are calculated last, on demand.
//! * Dynamic arrays spill into neighbouring cells. When a spill area changes, its dependants
//!   are recalculated in a further round.

use super::eval::{Arr, Evaluator, Key, Shared};
use super::parser::Expr;
use crate::address::{MAX_ROWS, Range};
use crate::value::{Value, XlError};
use crate::workbook::Workbook;
use rayon::prelude::*;
use std::collections::{HashMap, HashSet};
use std::sync::Arc;

/// Ranges this wide (in columns) are listed per column in the reverse index.
const NARROW: u32 = 32;
/// Below this many formulas a level is calculated on one thread.
const PAR_MIN: usize = 48;

const VOLATILE: &[&str] = &["NOW", "TODAY", "RAND", "RANDBETWEEN", "RANDARRAY", "CELL", "INFO"];
const DYNAMIC: &[&str] = &["OFFSET", "INDIRECT"];

/// What one formula reads.
#[derive(Clone, Debug, Default, PartialEq)]
pub struct FRefs {
    pub refs: Vec<(usize, Range)>,
    pub volatile: bool,
    /// Reads cells only known when it runs (OFFSET, INDIRECT).
    pub dynamic: bool,
}

impl FRefs {
    fn covers(&self, s: usize, r: u32, c: u32) -> bool {
        self.refs.iter().any(|(rs, rg)| *rs == s && rg.contains(r, c))
    }
}

/// The references of a formula, with sheet names resolved to positions.
pub fn formula_refs(wb: &Workbook, sheet: usize, e: &Expr) -> FRefs {
    let mut out = FRefs::default();
    walk(wb, sheet, e, &mut out);
    out
}

fn ref_sheet(wb: &Workbook, sheet: usize, name: &Option<String>) -> Option<usize> {
    match name {
        None => Some(sheet),
        Some(n) if n.contains('[') => None,
        Some(n) => wb.sheet_index(n),
    }
}

fn walk(wb: &Workbook, sheet: usize, e: &Expr, out: &mut FRefs) {
    match e {
        Expr::Ref(r) => {
            if !r.invalid {
                if let Some(s) = ref_sheet(wb, sheet, &r.sheet) {
                    out.refs.push((s, r.range()));
                }
            }
        }
        Expr::Range(a, b) => {
            if let (Expr::Ref(x), Expr::Ref(y)) = (a.as_ref(), b.as_ref()) {
                if let (Some(s1), Some(s2)) = (ref_sheet(wb, sheet, &x.sheet), ref_sheet(wb, sheet, &y.sheet).or(ref_sheet(wb, sheet, &x.sheet))) {
                    if s1 == s2 && !x.invalid && !y.invalid {
                        let (p, q) = (x.range(), y.range());
                        out.refs.push((s1, Range::new(p.r1.min(q.r1), p.c1.min(q.c1), p.r2.max(q.r2), p.c2.max(q.c2))));
                        return;
                    }
                }
            }
            // a range built by a function (e.g. A1:INDEX(...)) can reach anywhere
            out.dynamic = true;
            out.volatile = true;
            walk(wb, sheet, a, out);
            walk(wb, sheet, b, out);
        }
        Expr::Neg(x) | Expr::Pct(x) => walk(wb, sheet, x, out),
        Expr::Bin(_, a, b) => {
            walk(wb, sheet, a, out);
            walk(wb, sheet, b, out);
        }
        Expr::Array(rows) => {
            for row in rows {
                for x in row {
                    walk(wb, sheet, x, out);
                }
            }
        }
        Expr::Func(name, args) => {
            let u = name.to_ascii_uppercase();
            let u = u.strip_prefix("_XLFN.").unwrap_or(&u);
            if VOLATILE.contains(&u) {
                out.volatile = true;
            }
            if DYNAMIC.contains(&u) {
                out.volatile = true;
                out.dynamic = true;
            }
            for a in args {
                walk(wb, sheet, a, out);
            }
        }
        _ => {}
    }
}

/// Which formulas read which cells.
#[derive(Default)]
pub struct Graph {
    names: Vec<String>,
    refs: HashMap<Key, Arc<FRefs>>,
    single: HashMap<Key, Vec<Key>>,
    cols: HashMap<(usize, u32), Vec<(u32, u32, Key)>>,
    wide: Vec<(usize, Range, Key)>,
    volatile: HashSet<Key>,
    dynamic: HashSet<Key>,
    entries: usize,
}

fn sheet_names(wb: &Workbook) -> Vec<String> {
    wb.sheets.iter().map(|s| s.name.to_lowercase()).collect()
}

impl Graph {
    pub fn build(wb: &Workbook) -> Graph {
        let mut g = Graph { names: sheet_names(wb), ..Default::default() };
        for (si, sh) in wb.sheets.iter().enumerate() {
            for ((r, c), cell) in sh.cells.iter() {
                if let Some(ast) = &cell.ast {
                    g.register((si, *r, *c), formula_refs(wb, si, ast));
                }
            }
        }
        g
    }

    fn register(&mut self, k: Key, f: FRefs) {
        for (s, rg) in &f.refs {
            if rg.r1 == rg.r2 && rg.c1 == rg.c2 {
                self.single.entry((*s, rg.r1, rg.c1)).or_default().push(k);
            } else if rg.c2 - rg.c1 < NARROW {
                for c in rg.c1..=rg.c2 {
                    self.cols.entry((*s, c)).or_default().push((rg.r1, rg.r2, k));
                }
            } else {
                self.wide.push((*s, *rg, k));
            }
            self.entries += 1;
        }
        if f.volatile {
            self.volatile.insert(k);
        }
        if f.dynamic {
            self.dynamic.insert(k);
        }
        self.refs.insert(k, Arc::new(f));
    }

    /// Bring one cell's entry up to date. Old index entries are left in place and skipped when
    /// looked up (they no longer match the formula's references).
    fn sync(&mut self, wb: &Workbook, k: Key) {
        let (s, r, c) = k;
        let new = wb.sheets[s].get(r, c).and_then(|cell| cell.ast.as_ref()).map(|ast| formula_refs(wb, s, ast));
        match new {
            Some(f) => {
                if self.refs.get(&k).map(|old| **old == f).unwrap_or(false) {
                    return;
                }
                self.volatile.remove(&k);
                self.dynamic.remove(&k);
                self.register(k, f);
            }
            None => {
                self.refs.remove(&k);
                self.volatile.remove(&k);
                self.dynamic.remove(&k);
            }
        }
    }

    fn live(&self, dep: &Key, s: usize, r: u32, c: u32) -> bool {
        self.refs.get(dep).map(|f| f.covers(s, r, c)).unwrap_or(false)
    }

    /// Formulas reading any of these cells (cells grouped by sheet and column, rows sorted).
    fn dependents(&self, cells: &HashMap<(usize, u32), Vec<u32>>, out: &mut Vec<Key>) {
        for (&(s, c), rows) in cells {
            for &r in rows {
                if let Some(v) = self.single.get(&(s, r, c)) {
                    for d in v {
                        if self.live(d, s, r, c) {
                            out.push(*d);
                        }
                    }
                }
            }
            if let Some(v) = self.cols.get(&(s, c)) {
                for &(r1, r2, d) in v {
                    let i = rows.partition_point(|x| *x < r1);
                    if i < rows.len() && rows[i] <= r2 && self.live(&d, s, rows[i], c) {
                        out.push(d);
                    }
                }
            }
        }
        for (s, rg, d) in &self.wide {
            'w: for c in rg.c1..=rg.c2 {
                if let Some(rows) = cells.get(&(*s, c)) {
                    let i = rows.partition_point(|x| *x < rg.r1);
                    if i < rows.len() && rows[i] <= rg.r2 && self.live(d, *s, rows[i], c) {
                        out.push(*d);
                        break 'w;
                    }
                }
                if c - rg.c1 > 2048 && !cells.keys().any(|(ss, cc)| ss == s && *cc > c && *cc <= rg.c2) {
                    break;
                }
            }
        }
    }

    /// Drop index entries that no longer match any formula.
    fn compact_if_needed(&mut self, wb: &Workbook) {
        let live: usize = self.refs.values().map(|f| f.refs.len()).sum();
        if self.entries > 4 * live + 100_000 {
            *self = Graph::build(wb);
        }
    }
}

/// Kept with the workbook between recalculations. Not copied with the workbook (undo copies
/// get a fresh graph when they are next recalculated).
#[derive(Default)]
pub struct DepCache(pub Option<Box<Graph>>, pub Option<Box<Shared>>);

impl Clone for DepCache {
    fn clone(&self) -> Self {
        DepCache(None, None)
    }
}

impl std::fmt::Debug for DepCache {
    fn fmt(&self, f: &mut std::fmt::Formatter<'_>) -> std::fmt::Result {
        write!(f, "DepCache({})", if self.0.is_some() { "built" } else { "empty" })
    }
}

fn group(keys: impl IntoIterator<Item = Key>) -> HashMap<(usize, u32), Vec<u32>> {
    let mut m: HashMap<(usize, u32), Vec<u32>> = HashMap::new();
    for (s, r, c) in keys {
        m.entry((s, c)).or_default().push(r);
    }
    for v in m.values_mut() {
        v.sort_unstable();
        v.dedup();
    }
    m
}

#[derive(Clone, Copy, PartialEq)]
pub enum Mode {
    /// Formulas affected by changes since the last recalculation (plus volatile ones).
    Changes,
    /// Every formula (Ctrl+Alt+F9).
    Full,
    /// Just opened: formulas without a saved result, and volatile ones.
    Loaded,
}

/// Recalculate the workbook.
pub fn recalc(wb: &mut Workbook, mode: Mode) {
    let names = sheet_names(wb);
    // sheets added, removed, renamed or moved: references may now point elsewhere
    let mut full = mode == Mode::Full || wb.deps.0.as_ref().map(|g| g.names != names).unwrap_or(false);
    let mut graph = match wb.deps.0.take() {
        Some(g) if !full => g,
        _ => Box::new(Graph::build(wb)),
    };
    let mut changed: Vec<Key> = Vec::new();
    for si in 0..wb.sheets.len() {
        match wb.sheets[si].cells.take_touched() {
            Some(t) => changed.extend(t.into_iter().map(|(r, c)| (si, r, c))),
            None => full = true,
        }
    }
    if full {
        graph = Box::new(Graph::build(wb));
    } else {
        for k in &changed {
            graph.sync(wb, *k);
        }
        graph.compact_if_needed(wb);
    }
    // cached ranges and indexes from last time, minus what the changes cover
    let mut shared = match wb.deps.1.take() {
        Some(sh) if !full => sh,
        _ => Box::new(Shared::new(wb)),
    };
    shared.invalidate(wb, &group(changed.iter().copied()));
    wb.circular = false;
    wb.circular_cells.clear();
    let mut seed: Vec<Key> = match mode {
        _ if full => graph.refs.keys().copied().collect(),
        Mode::Loaded => wb
            .sheets
            .iter()
            .enumerate()
            .flat_map(|(si, sh)| sh.cells.iter().filter(|(_, c)| c.formula.is_some() && c.value.is_empty()).map(move |((r, c), _)| (si, *r, *c)))
            .collect(),
        _ => Vec::new(),
    };
    seed.extend(graph.volatile.iter().copied());
    let prof = crate::profiling();
    for round in 0..5 {
        let t = std::time::Instant::now();
        let dirty = dirty_set(wb, &graph, &changed, &seed);
        if prof {
            eprintln!("  dirty {} in {:.2?}", dirty.len(), t.elapsed());
        }
        if dirty.is_empty() {
            break;
        }
        let t = std::time::Instant::now();
        let spill_changed = run(wb, &graph, &mut shared, dirty);
        if prof {
            eprintln!("  run {:.2?}", t.elapsed());
        }
        if spill_changed.is_empty() || round == 4 {
            break;
        }
        changed = spill_changed;
        seed.clear();
    }
    wb.deps.0 = Some(graph);
    wb.deps.1 = Some(shared);
}

/// Formulas to recalculate: changed formulas, the seeds, and everything depending on them.
fn dirty_set(wb: &Workbook, g: &Graph, changed: &[Key], seed: &[Key]) -> HashSet<Key> {
    let mut dirty: HashSet<Key> = HashSet::new();
    let is_formula = |k: &Key| wb.sheets.get(k.0).and_then(|s| s.get(k.1, k.2)).map(|c| c.formula.is_some()).unwrap_or(false);
    let mut frontier: Vec<Key> = Vec::new();
    for k in changed.iter().chain(seed.iter()) {
        if is_formula(k) && dirty.insert(*k) {
            frontier.push(*k);
        } else if !is_formula(k) {
            frontier.push(*k);
        }
    }
    // a cell typed into a spill area blocks it: the array formula must be recalculated
    for &(s, r, c) in changed {
        if let Some(sh) = wb.sheets.get(s) {
            for (&(ar, ac), &(rows, cols)) in sh.spill_src.iter() {
                if r >= ar && r < ar + rows && c >= ac && c < ac + cols && dirty.insert((s, ar, ac)) {
                    frontier.push((s, ar, ac));
                }
            }
        }
    }
    while !frontier.is_empty() {
        // spilled values are read through their anchor's spill area
        let mut cells: Vec<Key> = frontier.clone();
        for &(s, r, c) in &frontier {
            if let Some(&(rows, cols)) = wb.sheets.get(s).and_then(|sh| sh.spill_src.get(&(r, c))) {
                for i in 0..rows.min(100_000) {
                    for j in 0..cols.min(16_384) {
                        if i + j > 0 {
                            cells.push((s, r + i, c + j));
                        }
                    }
                }
            }
        }
        let mut found = Vec::new();
        g.dependents(&group(cells), &mut found);
        frontier.clear();
        for d in found {
            if dirty.insert(d) {
                frontier.push(d);
            }
        }
    }
    dirty
}

enum Task {
    Cell(Key),
    Cycle(Vec<Key>),
}

/// Order and calculate the dirty formulas. Returns spill cells whose value changed.
fn run(wb: &mut Workbook, g: &Graph, shared: &mut Shared, dirty: HashSet<Key>) -> Vec<Key> {
    let mut cells: Vec<Key> = dirty.iter().copied().collect();
    cells.sort_unstable();
    let n = cells.len();
    let idx: HashMap<Key, usize> = cells.iter().enumerate().map(|(i, k)| (*k, i)).collect();
    // dirty formulas by sheet and column, for finding those inside a range
    let mut by_col: HashMap<(usize, u32), Vec<(u32, usize)>> = HashMap::new();
    for (i, (s, r, c)) in cells.iter().enumerate() {
        by_col.entry((*s, *c)).or_default().push((*r, i));
    }
    for v in by_col.values_mut() {
        v.sort_unstable();
    }
    let mut sheet_cols: HashMap<usize, Vec<u32>> = HashMap::new();
    for (s, c) in by_col.keys() {
        sheet_cols.entry(*s).or_default().push(*c);
    }
    for v in sheet_cols.values_mut() {
        v.sort_unstable();
    }
    // nodes: formula cells, then ranges (shared by all formulas reading the same range)
    let mut adj: Vec<Vec<usize>> = vec![Vec::new(); n];
    let mut range_node: HashMap<(usize, Range), usize> = HashMap::new();
    let anchors: Vec<(Key, Range)> = cells
        .iter()
        .filter_map(|k| wb.sheets[k.0].spill_src.get(&(k.1, k.2)).map(|&(rows, cols)| (*k, Range::new(k.1, k.2, k.1 + rows - 1, k.2 + cols - 1))))
        .collect();
    let empty = FRefs::default();
    for i in 0..n {
        let k = cells[i];
        let f = g.refs.get(&k).map(|f| f.as_ref()).unwrap_or(&empty);
        for (s, rg) in &f.refs {
            if rg.r1 == rg.r2 && rg.c1 == rg.c2 {
                if let Some(&j) = idx.get(&(*s, rg.r1, rg.c1)) {
                    adj[i].push(j);
                }
                for (a, ar) in &anchors {
                    if a.0 == *s && ar.contains(rg.r1, rg.c1) && (a.1, a.2) != (rg.r1, rg.c1) {
                        adj[i].push(idx[a]);
                    }
                }
                continue;
            }
            let node = match range_node.get(&(*s, *rg)) {
                Some(&x) => x,
                None => {
                    let x = adj.len();
                    let mut members = Vec::new();
                    if let Some(cs) = sheet_cols.get(s) {
                        let lo = cs.partition_point(|c| *c < rg.c1);
                        for &c in cs[lo..].iter().take_while(|c| **c <= rg.c2) {
                            let v = &by_col[&(*s, c)];
                            let a = v.partition_point(|(r, _)| *r < rg.r1);
                            members.extend(v[a..].iter().take_while(|(r, _)| *r <= rg.r2).map(|(_, j)| *j));
                        }
                    }
                    for (a, ar) in &anchors {
                        if a.0 == *s && ar.intersect(rg).is_some() {
                            members.push(idx[a]);
                        }
                    }
                    adj.push(members);
                    range_node.insert((*s, *rg), x);
                    x
                }
            };
            adj[i].push(node);
        }
    }
    let total = adj.len();
    // strongly connected components (Tarjan, iterative); emitted precedents-first
    let sccs = tarjan(&adj);
    let mut comp = vec![0usize; total];
    for (ci, comp_nodes) in sccs.iter().enumerate() {
        for &v in comp_nodes {
            comp[v] = ci;
        }
    }
    // formulas that depend on OFFSET/INDIRECT are calculated last, on demand
    let mut late: HashSet<usize> = HashSet::new();
    if cells.iter().any(|k| g.dynamic.contains(k)) {
        let mut rev: Vec<Vec<usize>> = vec![Vec::new(); total];
        for (v, outs) in adj.iter().enumerate() {
            for &w in outs {
                rev[w].push(v);
            }
        }
        let mut stack: Vec<usize> = (0..n).filter(|&i| g.dynamic.contains(&cells[i])).collect();
        let mut seen: HashSet<usize> = stack.iter().copied().collect();
        while let Some(v) = stack.pop() {
            for &u in &rev[v] {
                if seen.insert(u) {
                    stack.push(u);
                }
            }
        }
        late = seen.into_iter().filter(|v| *v < n).collect();
    }
    // levels
    let mut level = vec![0usize; sccs.len()];
    let mut tasks: Vec<(usize, Task)> = Vec::new();
    for (ci, nodes) in sccs.iter().enumerate() {
        let has_cell = nodes.iter().any(|v| *v < n);
        let mut lv = 0;
        for &v in nodes {
            for &w in &adj[v] {
                if comp[w] != ci {
                    lv = lv.max(level[comp[w]]);
                }
            }
        }
        if has_cell {
            lv += 1;
        }
        level[ci] = lv;
        let members: Vec<Key> = nodes.iter().filter(|v| **v < n && !late.contains(v)).map(|v| cells[*v]).collect();
        if members.is_empty() {
            continue;
        }
        let cyclic = nodes.len() > 1 || adj[nodes[0]].contains(&nodes[0]);
        if cyclic {
            tasks.push((lv, Task::Cycle(members)));
        } else {
            tasks.push((lv, Task::Cell(members[0])));
        }
    }
    tasks.sort_by_key(|t| t.0);
    if crate::profiling() {
        eprintln!("  scheduled {} tasks, {} levels", tasks.len(), tasks.last().map(|t| t.0).unwrap_or(0));
    }
    let mut spill_changed: Vec<Key> = Vec::new();
    let mut i = 0;
    while i < tasks.len() {
        let lv = tasks[i].0;
        let mut j = i;
        while j < tasks.len() && tasks[j].0 == lv {
            j += 1;
        }
        let singles: Vec<Key> = tasks[i..j].iter().filter_map(|t| if let Task::Cell(k) = &t.1 { Some(*k) } else { None }).collect();
        let cycles: Vec<Vec<Key>> = tasks[i..j].iter().filter_map(|t| if let Task::Cycle(v) = &t.1 { Some(v.clone()) } else { None }).collect();
        if !singles.is_empty() {
            let t = std::time::Instant::now();
            let mut singles = singles;
            singles.sort_unstable();
            let res = eval_batch(wb, shared, &singles);
            let te = t.elapsed();
            apply(wb, shared, res, &mut spill_changed);
            if crate::profiling() && singles.len() > 1000 {
                eprintln!("  level {}: {} formulas, eval {:.2?}, store {:.2?}", lv, singles.len(), te, t.elapsed() - te);
            }
        }
        if !cycles.is_empty() {
            let members: Vec<Key> = cycles.concat();
            wb.circular = true;
            if wb.circular_cells.len() < 8 {
                wb.circular_cells.extend(members.iter().take(8 - wb.circular_cells.len()));
            }
            let iters = if wb.iterate { wb.iterate_count.max(1) } else { 1 };
            for _ in 0..iters {
                let before: Vec<Value> = members.iter().map(|k| wb.sheets[k.0].get(k.1, k.2).map(|c| c.value.clone()).unwrap_or_default()).collect();
                let res = eval_batch(wb, shared, &members);
                let delta = res
                    .iter()
                    .zip(before.iter())
                    .map(|((_, v, _), b)| match (v, b) {
                        (Value::Number(x), Value::Number(y)) => (x - y).abs(),
                        (x, y) if x == y => 0.0,
                        _ => f64::INFINITY,
                    })
                    .fold(0.0, f64::max);
                apply(wb, shared, res, &mut spill_changed);
                if delta <= wb.iterate_delta {
                    break;
                }
            }
        }
        i = j;
    }
    if !late.is_empty() {
        let set: HashSet<Key> = late.iter().map(|v| cells[*v]).collect();
        let circ;
        let res: Vec<(Key, Value, Option<Arc<Arr>>)> = {
            let mut ev = Evaluator::new(wb);
            ev.use_stored = true;
            ev.compute = Some(&set);
            for k in &set {
                ev.cell_value(k.0, k.1, k.2);
            }
            circ = ev.circular.get();
            let arrays = ev.arrays.borrow().clone();
            ev.computed().into_iter().filter(|(k, _)| set.contains(k)).map(|(k, v)| (k, v, arrays.get(&k).cloned())).collect()
        };
        wb.circular |= circ;
        apply(wb, shared, res, &mut spill_changed);
    }
    spill_changed
}

fn tarjan(adj: &[Vec<usize>]) -> Vec<Vec<usize>> {
    let n = adj.len();
    let mut index = vec![usize::MAX; n];
    let mut low = vec![0usize; n];
    let mut on_stack = vec![false; n];
    let mut stack: Vec<usize> = Vec::new();
    let mut out: Vec<Vec<usize>> = Vec::new();
    let mut next = 0usize;
    let mut call: Vec<(usize, usize)> = Vec::new();
    for root in 0..n {
        if index[root] != usize::MAX {
            continue;
        }
        call.push((root, 0));
        while let Some(&mut (v, ref mut ei)) = call.last_mut() {
            if *ei == 0 && index[v] == usize::MAX {
                index[v] = next;
                low[v] = next;
                next += 1;
                stack.push(v);
                on_stack[v] = true;
            }
            if *ei < adj[v].len() {
                let w = adj[v][*ei];
                *ei += 1;
                if index[w] == usize::MAX {
                    call.push((w, 0));
                } else if on_stack[w] {
                    low[v] = low[v].min(index[w]);
                }
                continue;
            }
            call.pop();
            if let Some(&(p, _)) = call.last() {
                low[p] = low[p].min(low[v]);
            }
            if low[v] == index[v] {
                let mut comp = Vec::new();
                loop {
                    let w = stack.pop().unwrap();
                    on_stack[w] = false;
                    comp.push(w);
                    if w == v {
                        break;
                    }
                }
                out.push(comp);
            }
        }
    }
    out
}

/// Calculate formulas that don't depend on each other, against stored values, in parallel.
fn eval_batch(wb: &Workbook, shared: &mut Shared, keys: &[Key]) -> Vec<(Key, Value, Option<Arc<Arr>>)> {
    let sh = Arc::new(std::mem::take(shared));
    let res: Vec<(Key, Value, Option<Arc<Arr>>)> = if keys.len() < PAR_MIN {
        let mut ev = Evaluator::with_shared(wb, sh.clone());
        ev.use_stored = true;
        keys.iter().map(|k| eval_one(&ev, *k)).collect()
    } else {
        keys.par_iter()
            .with_min_len(16)
            .map_init(
                || {
                    let mut ev = Evaluator::with_shared(wb, sh.clone());
                    ev.use_stored = true;
                    ev
                },
                |ev, k| eval_one(ev, *k),
            )
            .collect()
    };
    *shared = Arc::try_unwrap(sh).unwrap_or_else(|a| Shared::with_extents(a.extents.clone()));
    res
}

fn eval_one(ev: &Evaluator, k: Key) -> (Key, Value, Option<Arc<Arr>>) {
    let (v, a) = ev.eval_fresh(k.0, k.1, k.2);
    (k, v, a)
}

/// Store results, spill arrays, and clear cached data that covered changed cells.
fn apply(wb: &mut Workbook, shared: &mut Shared, res: Vec<(Key, Value, Option<Arc<Arr>>)>, spill_changed: &mut Vec<Key>) {
    let mut written: Vec<Key> = Vec::new();
    for (k, v, arr) in res {
        let (s, r, c) = k;
        let mut v = v;
        // remove the old spill of this anchor
        let old = wb.sheets[s].spill_src.remove(&(r, c));
        let mut old_cells: Vec<((u32, u32), Value)> = Vec::new();
        if let Some((rows, cols)) = old {
            for i in 0..rows {
                for j in 0..cols {
                    if i + j > 0 {
                        if let Some(ov) = wb.sheets[s].spill.remove(&(r + i, c + j)) {
                            old_cells.push(((r + i, c + j), ov));
                        }
                    }
                }
            }
        }
        let mut new_cells: HashMap<(u32, u32), Value> = HashMap::new();
        if let Some(a) = arr.filter(|a| a.rows * a.cols > 1) {
            let sh = &wb.sheets[s];
            let (rows, cols) = (a.rows as u32, a.cols as u32);
            let blocked = r + rows > MAX_ROWS
                || c + cols > crate::address::MAX_COLS
                || (0..rows).any(|i| (0..cols).any(|j| (i + j > 0) && (sh.get(r + i, c + j).map(|x| !x.is_blank()).unwrap_or(false) || sh.spill.contains_key(&(r + i, c + j)))));
            // a blocked anchor keeps its area, so clearing the way recalculates it
            wb.sheets[s].spill_src.insert((r, c), (rows, cols));
            if blocked {
                v = Value::Error(XlError::Spill);
            } else {
                for i in 0..a.rows {
                    for j in 0..a.cols {
                        if i + j > 0 {
                            let x = match a.get(i, j) {
                                Value::Empty => Value::Number(0.0),
                                x => x.clone(),
                            };
                            new_cells.insert((r + i as u32, c + j as u32), x);
                        }
                    }
                }
            }
        }
        for (p, ov) in &old_cells {
            if new_cells.get(p) != Some(ov) {
                spill_changed.push((s, p.0, p.1));
                written.push((s, p.0, p.1));
            }
        }
        let old_map: HashMap<(u32, u32), Value> = old_cells.into_iter().collect();
        for (p, nv) in new_cells {
            if old_map.get(&p) != Some(&nv) {
                spill_changed.push((s, p.0, p.1));
                written.push((s, p.0, p.1));
            }
            wb.sheets[s].spill.insert(p, nv);
        }
        let same = wb.sheets[s].get(r, c).map(|x| x.value == v).unwrap_or(true);
        if !same {
            wb.sheets[s].cells.set_value_quiet(&(r, c), v);
            written.push(k);
        }
    }
    spill_changed.sort_unstable();
    spill_changed.dedup();
    shared.invalidate(wb, &group(written));
}

#[cfg(test)]
mod tests {
    use super::*;

    fn v(wb: &Workbook, a: &str) -> Value {
        let rg = crate::address::parse_range(a).unwrap();
        let (r, c) = (rg.r1, rg.c1);
        wb.sheets[0].value_ref(r, c).cloned().unwrap_or(Value::Empty)
    }

    #[test]
    fn incremental_and_parallel() {
        let mut wb = Workbook::new();
        for r in 0..300u32 {
            wb.set_input(0, r, 0, &format!("{}", r + 1));
            wb.set_input(0, r, 1, &format!("=A{}*2", r + 1));
            wb.set_input(0, r, 2, &format!("=SUM($B$1:B{})", r + 1));
        }
        wb.set_input(0, 0, 4, "=SUM(C:C)");
        wb.recalc();
        assert_eq!(v(&wb, "C300"), Value::Number(300.0 * 301.0));
        let e = v(&wb, "E1");
        wb.set_input(0, 0, 0, "11");
        wb.recalc();
        assert_eq!(v(&wb, "B1"), Value::Number(22.0));
        assert_eq!(v(&wb, "C300"), Value::Number(300.0 * 301.0 + 20.0));
        if let (Value::Number(a), Value::Number(b)) = (e, v(&wb, "E1")) {
            assert_eq!(b - a, 300.0 * 20.0);
        } else {
            panic!()
        }
    }

    #[test]
    fn self_referencing_sumifs_uses_previous_values() {
        // like =(SUMIFS(F:F,$R:$R,$B60)*1000)/$C60 in F60: circular, but the formula's own row
        // never matches, so one pass gives the true total
        let mut wb = Workbook::new();
        for r in 0..20u32 {
            wb.set_input(0, r, 5, &format!("{}", r + 1));
            wb.set_input(0, r, 17, if r % 2 == 0 { "A" } else { "B" });
        }
        wb.set_input(0, 59, 1, "A");
        wb.set_input(0, 59, 2, "=1+1");
        wb.set_input(0, 59, 5, "=(SUMIFS(F:F,$R:$R,$B60)*1000)/$C60");
        wb.set_input(0, 59, 4, "=(SUMIFS(F:F,$R:$R,$B60)*1000)/$C60");
        wb.recalc();
        let odd: f64 = (0..20).filter(|r| r % 2 == 0).map(|r| (r + 1) as f64).sum();
        assert_eq!(v(&wb, "F60"), Value::Number(odd * 1000.0 / 2.0));
        assert!(wb.circular);
    }

    #[test]
    fn iterative_calculation_converges() {
        let mut wb = Workbook::new();
        wb.iterate = true;
        wb.iterate_count = 100;
        wb.iterate_delta = 1e-9;
        // A1 = (A1 + 10) / 2 converges to 10
        wb.set_input(0, 0, 0, "=(A1+10)/2");
        wb.recalc();
        if let Value::Number(x) = v(&wb, "A1") {
            assert!((x - 10.0).abs() < 1e-6, "{}", x);
        } else {
            panic!()
        }
    }

    #[test]
    fn spills_and_dependents() {
        let mut wb = Workbook::new();
        wb.set_input(0, 0, 0, "=SEQUENCE(3)");
        wb.set_input(0, 0, 1, "=SUM(A1:A3)");
        wb.recalc();
        assert_eq!(v(&wb, "B1"), Value::Number(6.0));
        wb.set_input(0, 0, 0, "=SEQUENCE(3,1,10)");
        wb.recalc();
        assert_eq!(v(&wb, "B1"), Value::Number(33.0));
        wb.set_input(0, 1, 0, "x");
        wb.recalc();
        assert_eq!(v(&wb, "A1"), Value::Error(XlError::Spill));
        wb.set_input(0, 1, 0, "");
        wb.recalc();
        assert_eq!(v(&wb, "A1"), Value::Number(10.0));
        assert_eq!(v(&wb, "B1"), Value::Number(33.0));
    }

    #[test]
    fn indirect_runs_after_its_inputs() {
        let mut wb = Workbook::new();
        wb.set_input(0, 0, 0, "=INDIRECT(\"B1\")*2");
        wb.set_input(0, 0, 1, "=C1+1");
        wb.set_input(0, 0, 2, "4");
        wb.recalc();
        assert_eq!(v(&wb, "A1"), Value::Number(10.0));
        wb.set_input(0, 0, 2, "9");
        wb.recalc();
        assert_eq!(v(&wb, "A1"), Value::Number(20.0));
    }

    #[test]
    fn lookups_use_indexes() {
        let mut wb = Workbook::new();
        for r in 0..1000u32 {
            wb.set_input(0, r, 0, &format!("k{}", r % 400));
            wb.set_input(0, r, 1, &format!("{}", r));
        }
        wb.set_input(0, 0, 3, "=XLOOKUP(\"K5\",A:A,B:B)");
        wb.set_input(0, 1, 3, "=XLOOKUP(\"k5\",A:A,B:B,,0,-1)");
        wb.set_input(0, 2, 3, "=SUMIFS(B:B,A:A,\"k5\")");
        wb.set_input(0, 3, 3, "=COUNTIFS(A:A,\"k5\",B:B,\">500\")");
        wb.set_input(0, 4, 3, "=MATCH(\"k7\",A:A,0)");
        wb.set_input(0, 5, 3, "=VLOOKUP(\"k9\",A:B,2,FALSE)");
        wb.set_input(0, 6, 3, "=XLOOKUP(\"nope\",A:A,B:B,\"none\")");
        wb.recalc();
        assert_eq!(v(&wb, "D1"), Value::Number(5.0));
        assert_eq!(v(&wb, "D2"), Value::Number(805.0));
        assert_eq!(v(&wb, "D3"), Value::Number(5.0 + 405.0 + 805.0));
        assert_eq!(v(&wb, "D4"), Value::Number(1.0));
        assert_eq!(v(&wb, "D5"), Value::Number(8.0));
        assert_eq!(v(&wb, "D6"), Value::Number(9.0));
        assert_eq!(v(&wb, "D7"), Value::Text("none".into()));
        // a changed key moves the results
        wb.set_input(0, 6, 0, "k5");
        wb.recalc();
        assert_eq!(v(&wb, "D3"), Value::Number(6.0 + 5.0 + 405.0 + 805.0));
        assert_eq!(v(&wb, "D1"), Value::Number(5.0));
    }
}
