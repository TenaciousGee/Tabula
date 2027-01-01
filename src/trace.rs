//! Where a cell's result comes from and what goes on to use it: the cells feeding a formula, the
//! formulas that use a cell, and the whole way from the first inputs to the final results.

use crate::address::Range;
use crate::formula::engine::{Graph, formula_refs};
use crate::formula::eval::{Ctx, EV, Evaluator, Key};
use crate::formula::parser::Expr;
use crate::value::Value;
use crate::workbook::Workbook;
use std::collections::{HashMap, HashSet, VecDeque};

/// A cell, or a range that a formula uses as a whole.
#[derive(Clone, Copy, PartialEq, Eq, Hash, Debug)]
pub struct Node {
    pub sheet: usize,
    pub range: Range,
}

impl Node {
    pub fn cell(s: usize, r: u32, c: u32) -> Node {
        Node { sheet: s, range: Range::cell(r, c) }
    }
    pub fn is_cell(&self) -> bool {
        self.range.rows() == 1 && self.range.cols() == 1
    }
    fn key(&self) -> Key {
        (self.sheet, self.range.r1, self.range.c1)
    }
}

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum Kind {
    /// A value typed in, or an empty cell.
    Input,
    Formula,
    Range,
    /// A name that stands for a value, not cells.
    Constant,
    Outside,
    Chart,
    Pivot,
}

/// One thing that feeds a cell or uses it.
#[derive(Clone, PartialEq, Debug)]
pub struct Link {
    pub kind: Kind,
    /// Where it is, when it's something in this workbook to go to.
    pub node: Option<Node>,
    /// The name a formula uses for it, or what it is when it isn't cells.
    pub name: String,
}

/// How many entries a list has at most.
pub const MOST: usize = 400;
/// How many cells a search goes through before it stops.
const REACH: usize = 40_000;
/// How many steps of the way are kept on each side of the starting cell.
const STEPS: usize = 40;

fn kind_of(wb: &Workbook, n: &Node) -> Kind {
    if !n.is_cell() {
        Kind::Range
    } else if wb.sheets[n.sheet].get(n.range.r1, n.range.c1).is_some_and(|c| c.formula.is_some()) {
        Kind::Formula
    } else {
        Kind::Input
    }
}

fn link(wb: &Workbook, node: Node, name: &str) -> Link {
    Link { kind: kind_of(wb, &node), node: Some(node), name: name.into() }
}

/// The part of a range where there can be anything.
fn used(wb: &Workbook, n: &Node) -> Option<Range> {
    let sh = &wb.sheets[n.sheet];
    let (r, c) = sh.used_extent();
    n.range.intersect(&Range::new(0, 0, r, c))
}

/// The cells of a node with something in them, in order, up to `most`.
pub fn filled(wb: &Workbook, n: &Node, most: usize) -> Vec<Key> {
    if n.is_cell() {
        return vec![n.key()];
    }
    let sh = &wb.sheets[n.sheet];
    let Some(g) = used(wb, n) else { return vec![] };
    let mut v: Vec<Key> = sh.cells.range((g.r1, 0)..=(g.r2, u32::MAX)).filter(|(k, c)| g.contains(k.0, k.1) && (c.formula.is_some() || !c.value.is_empty())).map(|(k, _)| (n.sheet, k.0, k.1)).take(most).collect();
    if !sh.spill.is_empty() && v.len() < most {
        v.extend(sh.spill.keys().filter(|k| g.contains(k.0, k.1) && sh.is_spill_target(k.0, k.1)).map(|k| (n.sheet, k.0, k.1)).take(most - v.len()));
        v.sort_unstable();
    }
    v
}

/// The formula a spilled cell's value comes from.
fn spilled_from(wb: &Workbook, (s, r, c): Key) -> Option<Key> {
    let sh = &wb.sheets[s];
    if !sh.is_spill_target(r, c) {
        return None;
    }
    sh.spill_src.iter().find(|((a, b), (rows, cols))| (*a, *b) != (r, c) && r >= *a && r < a + rows && c >= *b && c < b + cols).map(|((a, b), _)| (s, *a, *b))
}

fn collect(wb: &Workbook, ev: &Evaluator, at: Key, e: &Expr, via: &str, depth: u32, out: &mut Vec<Link>) {
    let mut push = |l: Link| {
        if !out.contains(&l) {
            out.push(l);
        }
    };
    // cells known only once the formula runs
    let worked_out = |e: &Expr| match (Ctx { ev, sheet: at.0, row: at.1, col: at.2, vars: None }).eval(e) {
        EV::R(s, g) => Some(Node { sheet: s, range: g }),
        _ => None,
    };
    match e {
        Expr::Ref(r) if !r.invalid => {
            let s = match &r.sheet {
                None => Some(at.0),
                Some(n) if n.contains('[') => None,
                Some(n) => wb.sheet_index(n),
            };
            if let Some(s) = s {
                push(link(wb, Node { sheet: s, range: r.range() }, via));
            }
        }
        Expr::Table(t) => {
            if let Ok((s, g)) = crate::tables::resolve(wb, t, at) {
                push(link(wb, Node { sheet: s, range: g }, &t.to_text(false)));
            }
        }
        Expr::Name(n) => match crate::names::lookup(wb, at.0, n) {
            Some(d) => {
                let Some(e) = d.at(at.1, at.2).filter(|_| depth < 20) else { return };
                let before = out.len();
                collect(wb, ev, at, &e, n, depth + 1, out);
                if out.len() == before && !out.iter().any(|l| l.name.eq_ignore_ascii_case(n)) {
                    out.push(Link { kind: if crate::links::has_external(&d.refers) { Kind::Outside } else { Kind::Constant }, node: None, name: format!("{} = {}", n, d.refers) });
                }
            }
            None => {
                if let Some((s, g)) = crate::tables::resolve_name(wb, n) {
                    push(link(wb, Node { sheet: s, range: g }, n));
                }
            }
        },
        Expr::Range(a, b) => match worked_out(e) {
            Some(n) => {
                push(link(wb, n, via));
                if !matches!((a.as_ref(), b.as_ref()), (Expr::Ref(_), Expr::Ref(_))) {
                    for x in [a, b] {
                        if let Expr::Func(_, args) = x.as_ref() {
                            args.iter().for_each(|x| collect(wb, ev, at, x, via, depth, out));
                        }
                    }
                }
            }
            None => {
                collect(wb, ev, at, a, via, depth, out);
                collect(wb, ev, at, b, via, depth, out);
            }
        },
        Expr::Func(name, args) => {
            if matches!(name.to_ascii_uppercase().as_str(), "OFFSET" | "INDIRECT") {
                if let Some(n) = worked_out(e) {
                    push(link(wb, n, &format!("found by {}", name.to_uppercase())));
                }
            }
            args.iter().for_each(|x| collect(wb, ev, at, x, via, depth, out));
        }
        Expr::Neg(x) | Expr::Pct(x) => collect(wb, ev, at, x, via, depth, out),
        Expr::Bin(_, a, b) => {
            collect(wb, ev, at, a, via, depth, out);
            collect(wb, ev, at, b, via, depth, out);
        }
        Expr::Array(rows) => rows.iter().flatten().for_each(|x| collect(wb, ev, at, x, via, depth, out)),
        _ => {}
    }
}

/// What a cell's result is worked out from. For a range: the cells in it.
pub fn feeds(wb: &Workbook, n: &Node) -> Vec<Link> {
    if !n.is_cell() {
        return filled(wb, n, MOST + 1).into_iter().map(|(s, r, c)| link(wb, Node::cell(s, r, c), "")).collect();
    }
    let at = n.key();
    let mut out = vec![];
    if let Some((s, r, c)) = spilled_from(wb, at) {
        return vec![link(wb, Node::cell(s, r, c), "its result fills this cell")];
    }
    let sh = &wb.sheets[at.0];
    let cell = sh.get(at.1, at.2);
    if let Some(p) = sh.pivots.iter().find(|p| p.out.is_some_and(|o| o.contains(at.1, at.2))).filter(|_| cell.is_none_or(|c| c.formula.is_none())) {
        if let Some(s) = wb.sheet_index(&p.source.sheet) {
            return vec![link(wb, Node { sheet: s, range: p.source.range }, &format!("source of {}", p.name))];
        }
    }
    let Some(cell) = cell else { return out };
    if let Some(e) = &cell.ast {
        let mut ev = Evaluator::new(wb);
        ev.use_stored = true;
        collect(wb, &ev, at, e, "", 0, &mut out);
    }
    if let Some(f) = &cell.formula {
        for x in crate::links::find_refs(f) {
            let l = Link { kind: Kind::Outside, node: None, name: format!("[{}]{}!{}", x.file, x.sheet, x.cells) };
            if !out.contains(&l) {
                out.push(l);
            }
        }
    }
    out
}

/// Who uses which cells, ready for many questions.
pub struct Users<'a> {
    wb: &'a Workbook,
    own: Option<Box<Graph>>,
}

impl<'a> Users<'a> {
    pub fn new(wb: &'a Workbook) -> Users<'a> {
        // (the recalculation's own record, unless there's none yet)
        let own = if wb.deps.0.as_ref().is_some_and(|g| g.fits(wb)) { None } else { Some(Box::new(Graph::build(wb))) };
        Users { wb, own }
    }

    /// The formulas that read any of these cells.
    fn cells(&self, keys: &[Key]) -> Vec<Key> {
        let mut all = keys.to_vec();
        for (s, r, c) in keys {
            if let Some((rows, cols)) = self.wb.sheets[*s].spill_src.get(&(*r, *c)) {
                all.extend((0..(*rows).min(2000)).flat_map(|i| (0..(*cols).min(200)).map(move |j| (i, j))).filter(|x| *x != (0, 0)).map(|(i, j)| (*s, r + i, c + j)));
            }
        }
        let g = self.own.as_deref().or(self.wb.deps.0.as_deref()).unwrap();
        let mut v = g.readers(all);
        v.sort_unstable();
        v.dedup();
        // (a formula over cells that include its own isn't its own next step)
        v.retain(|k| !keys.contains(k) || keys.len() > 1);
        v
    }

    /// What uses a cell or any of a range: formulas (those side by side with the same formula
    /// together), charts and PivotTables.
    pub fn uses(&self, n: &Node) -> Vec<Link> {
        let wb = self.wb;
        let keys = filled(wb, n, REACH);
        let keys = if keys.is_empty() { vec![n.key()] } else { keys };
        let found: Vec<Key> = self.cells(&keys).into_iter().filter(|k| wb.sheets[k.0].get(k.1, k.2).is_some()).collect();
        // the same formula as seen from each cell
        let form = |k: &Key| wb.sheets[k.0].get(k.1, k.2).and_then(|c| c.formula.as_ref()).map(|f| crate::names::rebase(f, -(k.1 as i64), -(k.2 as i64)));
        let mut out = vec![];
        let mut by_col = found.clone();
        by_col.sort_unstable_by_key(|k| (k.0, k.2, k.1));
        let mut taken: HashSet<Key> = HashSet::new();
        for down in [true, false] {
            let list = if down { &by_col } else { &found };
            let mut i = 0;
            while i < list.len() {
                let mut j = i + 1;
                let f = if taken.contains(&list[i]) { None } else { form(&list[i]) };
                while f.is_some() && j < list.len() {
                    let (a, b) = (list[j - 1], list[j]);
                    let next = if down { (a.0, a.1 + 1, a.2) } else { (a.0, a.1, a.2 + 1) };
                    if b != next || taken.contains(&b) || form(&b) != f {
                        break;
                    }
                    j += 1;
                }
                if j - i > 3 {
                    let (a, b) = (list[i], list[j - 1]);
                    out.push((a, link(wb, Node { sheet: a.0, range: Range::new(a.1, a.2, b.1, b.2) }, "the same formula in each")));
                    taken.extend(&list[i..j]);
                }
                i = j;
            }
        }
        out.extend(found.iter().filter(|k| !taken.contains(k)).map(|k| (*k, link(wb, Node::cell(k.0, k.1, k.2), ""))));
        // this sheet's first, then in order
        out.sort_by_key(|(k, _)| (k.0 != n.sheet, *k));
        let mut out: Vec<Link> = out.into_iter().map(|x| x.1).collect();
        let on = &wb.sheets[n.sheet].name;
        for (si, sh) in wb.sheets.iter().enumerate() {
            for ch in &sh.charts {
                let hit = ch.series.iter().flat_map(|s| [&s.name_ref, &s.cats, &s.vals]).flatten().any(|r| r.sheet.eq_ignore_ascii_case(on) && r.range.intersect(&n.range).is_some());
                if hit {
                    let t = &ch.title;
                    out.push(Link { kind: Kind::Chart, node: Some(Node::cell(si, ch.row, ch.col)), name: if t.is_empty() { "Chart".into() } else { format!("Chart: {}", t) } });
                }
            }
            for p in &sh.pivots {
                if p.source.sheet.eq_ignore_ascii_case(on) && p.source.range.intersect(&n.range).is_some() {
                    out.push(Link { kind: Kind::Pivot, node: Some(Node::cell(si, p.anchor.0, p.anchor.1)), name: format!("PivotTable: {}", p.name) });
                }
            }
        }
        out
    }
}

/// The way from the first inputs to the final results, through one cell.
#[derive(Clone, Debug, Default)]
pub struct Route {
    /// In the order things are worked out. A range is a step of its own.
    pub trail: Vec<Node>,
    /// Where the cell asked about is in it.
    pub at: usize,
    /// How many cells feed it and are fed by it, directly or not, and in how many steps.
    pub before: (usize, usize),
    pub after: (usize, usize),
    /// There are more: the search was stopped.
    pub more: bool,
}

/// The longest way on from a cell through a map of steps, without going over any cell twice.
fn longest(steps: &HashMap<Key, Vec<(Key, Node)>>, start: Key) -> Vec<(Key, Node)> {
    // how far each cell is from its furthest end, and the step that leads there
    let mut done: HashMap<Key, (usize, Option<(Key, Node)>)> = HashMap::new();
    let mut open: HashSet<Key> = HashSet::from([start]);
    let mut stack = vec![(start, 0usize, (0usize, None::<(Key, Node)>))];
    let none = vec![];
    while let Some((k, i, best)) = stack.last_mut() {
        let list = steps.get(k).unwrap_or(&none);
        if let Some(s) = list.get(*i) {
            if let Some(d) = done.get(&s.0) {
                if d.0 + 1 > best.0 {
                    *best = (d.0 + 1, Some(*s));
                }
                *i += 1;
            } else if open.insert(s.0) {
                let next = s.0;
                stack.push((next, 0, (0, None)));
            } else {
                // round in a circle
                *i += 1;
            }
        } else {
            let (k, best) = (*k, *best);
            open.remove(&k);
            done.insert(k, best);
            stack.pop();
        }
    }
    let mut out = vec![];
    let mut at = start;
    while let Some((_, Some(s))) = done.get(&at) {
        if out.len() > steps.len() + 1 {
            break;
        }
        out.push(*s);
        at = s.0;
    }
    out
}

/// Follows a cell back to what it starts from and on to what it ends in, by the longest way.
pub fn route(wb: &Workbook, users: &Users, start: Key) -> Route {
    let mut out = Route::default();
    let ev = {
        let mut e = Evaluator::new(wb);
        e.use_stored = true;
        e
    };
    // ---- back: every cell that feeds it, then the longest way among them
    let time = std::time::Instant::now();
    let slow = |t: &std::time::Instant| t.elapsed().as_millis() > 700;
    let mut fed: HashMap<Key, Vec<(Key, Node)>> = HashMap::new();
    let mut queue = VecDeque::from([start]);
    let mut seen = HashSet::from([start]);
    let mut room = 3_000_000usize;
    while let Some(k) = queue.pop_front() {
        let list = match (&wb.sheets[k.0].get(k.1, k.2).and_then(|c| c.ast.clone()), spilled_from(wb, k)) {
            (_, Some(a)) => vec![Node::cell(a.0, a.1, a.2)],
            (Some(e), _) => {
                let mut v = vec![];
                collect(wb, &ev, k, e, "", 0, &mut v);
                v.into_iter().filter_map(|l| l.node).collect()
            }
            _ => continue,
        };
        let mut from = vec![];
        for n in list {
            for x in filled(wb, &n, REACH) {
                if x != k {
                    from.push((x, n));
                    if seen.len() < REACH && seen.insert(x) {
                        queue.push_back(x);
                    }
                }
            }
        }
        room = room.saturating_sub(from.len());
        fed.insert(k, from);
        if room == 0 || seen.len() >= REACH || slow(&time) {
            out.more = true;
            break;
        }
    }
    let way = longest(&fed, start);
    out.before = (seen.len() - 1, way.len());
    for (x, through) in way.iter().take(STEPS) {
        if !through.is_cell() {
            out.trail.push(*through);
        }
        out.trail.push(Node::cell(x.0, x.1, x.2));
    }
    out.trail.reverse();
    let cut = out.trail.len().saturating_sub(STEPS);
    out.trail.drain(..cut);
    out.at = out.trail.len();
    out.trail.push(Node::cell(start.0, start.1, start.2));
    // ---- on
    let time = std::time::Instant::now();
    let mut feeds: HashMap<Key, Vec<(Key, Node)>> = HashMap::new();
    let mut queue = VecDeque::from([start]);
    let mut seen = HashSet::from([start]);
    while let Some(k) = queue.pop_front() {
        let next: Vec<(Key, Node)> = users.cells(&[k]).into_iter().filter(|x| wb.sheets[x.0].get(x.1, x.2).is_some()).map(|x| (x, Node::cell(k.0, k.1, k.2))).collect();
        for (x, _) in &next {
            if seen.len() < REACH && seen.insert(*x) {
                queue.push_back(*x);
            }
        }
        feeds.insert(k, next);
        if seen.len() >= REACH || slow(&time) {
            out.more = true;
            break;
        }
    }
    let way = longest(&feeds, start);
    out.after = (seen.len() - 1, way.len());
    let mut on = vec![];
    for (k, from) in way.iter().take(STEPS).rev() {
        let prev = from.key();
        on.push(Node::cell(k.0, k.1, k.2));
        // through which range?
        if let Some(e) = wb.sheets[k.0].get(k.1, k.2).and_then(|c| c.ast.as_ref()) {
            let refs = formula_refs(wb, *k, e).refs;
            let hit = |r: &&(usize, Range)| r.0 == prev.0 && r.1.contains(prev.1, prev.2);
            if !refs.iter().filter(hit).any(|r| r.1.rows() == 1 && r.1.cols() == 1) {
                if let Some(r) = refs.iter().find(hit) {
                    on.push(Node { sheet: r.0, range: r.1 });
                }
            }
        }
    }
    on.reverse();
    on.truncate(STEPS);
    out.trail.extend(on);
    out
}

/// A cell in words, from its name or the headings beside and above it.
pub fn label(wb: &Workbook, n: &Node) -> String {
    let sh = &wb.sheets[n.sheet];
    if let Some(name) = crate::names::name_of(wb, n.sheet, n.range) {
        return name.to_string();
    }
    let g = used(wb, n).unwrap_or(n.range);
    let text = |r: u32, c: u32| match sh.value_ref(r, c) {
        Some(Value::Text(t)) if !t.trim().is_empty() => Some(t.trim().chars().take(60).collect::<String>()),
        _ => None,
    };
    if n.is_cell() && text(g.r1, g.c1).is_some() {
        return String::new();
    }
    let above = if n.range.cols() > 1 { None } else { sh.table_at(g.r1, g.c1).filter(|t| t.header && g.r1 > t.range.r1).map(|t| t.range.r1).map_or_else(|| (0..g.r1).rev().take(300).find_map(|r| text(r, g.c1)), |r| text(r, g.c1)) };
    let left = if g.rows() > 1 { None } else { (0..g.c1).rev().take(30).find_map(|c| text(g.r1, c)) };
    match (left, above) {
        (Some(a), Some(b)) if a != b => format!("{} · {}", a, b),
        (Some(a), _) | (None, Some(a)) => a,
        _ => String::new(),
    }
}

/// Sheet1!B5, or 'My sheet'!B2:B9.
pub fn address(wb: &Workbook, n: &Node) -> String {
    format!("{}!{}", crate::formula::parser::quote_sheet(&wb.sheets[n.sheet].name), n.range.to_a1())
}

/// Whether one step of a way still leads to the next (the workbook may have changed).
pub fn joined(wb: &Workbook, a: &Node, b: &Node) -> bool {
    if [a, b].iter().any(|n| n.sheet >= wb.sheets.len()) {
        return false;
    }
    if !b.is_cell() {
        return a.sheet == b.sheet && a.range.intersect(&b.range).is_some() || feeds(wb, &Node::cell(b.sheet, b.range.r1, b.range.c1)).iter().any(|l| l.node.is_some_and(|n| n.sheet == a.sheet && n.range.intersect(&a.range).is_some()));
    }
    feeds(wb, b).iter().any(|l| l.node.is_some_and(|n| n.sheet == a.sheet && n.range.intersect(&a.range).is_some()))
}

/// The tracker's steps by the names of their sheets, so that they can be found again after the
/// workbook has changed (and been undone).
#[derive(Clone, Debug, Default, PartialEq)]
pub struct Tracked {
    /// The way, and last the cell it was started from. None for cells that have been deleted.
    pub steps: Vec<Option<(String, Range)>>,
    pub at: usize,
}

/// A new number for `Workbook::moves`.
pub fn next_move() -> u64 {
    static N: std::sync::atomic::AtomicU64 = std::sync::atomic::AtomicU64::new(1);
    N.fetch_add(1, std::sync::atomic::Ordering::Relaxed)
}

impl Tracked {
    /// What to follow once `now` has taken the place of `was` (undo and redo): the same steps,
    /// unless cells have moved between the two.
    pub fn carry(was: &Workbook, now: &mut Workbook) {
        if was.moves == now.moves || now.tracked.is_none() || was.tracked.is_none() {
            now.tracked = was.tracked.clone();
        }
    }

    pub fn new(wb: &Workbook, trail: &[Node], at: usize, start: Node) -> Tracked {
        Tracked { steps: trail.iter().chain([&start]).map(|n| Some((wb.sheets[n.sheet].name.clone(), n.range))).collect(), at }
    }

    /// Where they are now: the way, and the starting cell.
    pub fn find(&self, wb: &Workbook) -> (Vec<Option<Node>>, Option<Node>) {
        let mut v: Vec<Option<Node>> = self.steps.iter().map(|s| s.as_ref().and_then(|(s, g)| Some(Node { sheet: wb.sheet_index(s)?, range: *g }))).collect();
        let start = v.pop().flatten();
        (v, start)
    }

    pub fn adjust(&mut self, sheet: &str, axis: crate::formula::refs::Axis, at: u32, count: i64) {
        for s in &mut self.steps {
            if let Some((_, g)) = s.as_mut().filter(|x| x.0.eq_ignore_ascii_case(sheet)) {
                match crate::address::parse_range(&crate::formula::refs::adjust_insert_delete(&g.to_a1(), sheet, sheet, axis, at, count)) {
                    Some(n) => *g = n,
                    None => *s = None,
                }
            }
        }
    }

    pub fn rename(&mut self, old: &str, new: &str) {
        for (s, _) in self.steps.iter_mut().flatten().filter(|x| x.0 == old) {
            *s = new.to_string();
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use crate::workbook::Sheet;

    fn book() -> Workbook {
        let mut wb = Workbook::new();
        wb.sheets[0].name = "Data".into();
        wb.sheets.push(Sheet::new("Sums"));
        for (r, v) in ["Amount", "10", "20", "=A3+5"].iter().enumerate() {
            wb.set_input(0, r as u32, 0, v);
        }
        crate::names::set(&mut wb, None, None, "Rate", "0.2", "").unwrap();
        crate::names::set(&mut wb, None, None, "Total", "Sums!$B$1", "").unwrap();
        wb.set_input(1, 0, 0, "Sum");
        wb.set_input(1, 0, 1, "=SUM(Data!A2:A4)");
        wb.set_input(1, 1, 1, "=Total*Rate");
        wb.set_input(1, 2, 1, "=B2+OFFSET(B1,0,0)");
        wb.recalc_full();
        wb
    }

    #[test]
    fn what_feeds_a_cell() {
        let wb = book();
        let f = feeds(&wb, &Node::cell(1, 0, 1));
        assert_eq!(f, [Link { kind: Kind::Range, node: Some(Node { sheet: 0, range: Range::new(1, 0, 3, 0) }), name: String::new() }]);
        // a range is made of its cells
        let r = feeds(&wb, f[0].node.as_ref().unwrap());
        assert_eq!(r.iter().map(|l| l.kind).collect::<Vec<_>>(), [Kind::Input, Kind::Input, Kind::Formula]);
        let f = feeds(&wb, &Node::cell(1, 1, 1));
        assert_eq!((f[0].node, f[0].name.as_str()), (Some(Node::cell(1, 0, 1)), "Total"));
        assert_eq!((f[1].kind, f[1].name.as_str()), (Kind::Constant, "Rate = 0.2"));
        // cells only known once it runs
        let f = feeds(&wb, &Node::cell(1, 2, 1));
        assert!(f.iter().any(|l| l.name == "found by OFFSET" && l.node == Some(Node::cell(1, 0, 1))), "{f:?}");
        assert!(feeds(&wb, &Node::cell(0, 1, 0)).is_empty());
    }

    #[test]
    fn who_uses_a_cell() {
        let mut wb = book();
        let u = Users::new(&wb).uses(&Node::cell(0, 2, 0));
        assert_eq!(u.iter().filter_map(|l| l.node).collect::<Vec<_>>(), [Node::cell(0, 3, 0), Node::cell(1, 0, 1)]);
        // the same formula down a column is one entry
        for r in 0..20u32 {
            wb.set_input(1, r, 4, &format!("=D{}*Data!$A$2", r + 1));
        }
        wb.recalc_full();
        let u = Users::new(&wb).uses(&Node::cell(0, 1, 0));
        assert_eq!(u.iter().filter_map(|l| l.node).collect::<Vec<_>>(), [Node::cell(1, 0, 1), Node { sheet: 1, range: Range::new(0, 4, 19, 4) }]);
    }

    #[test]
    fn the_whole_way() {
        let wb = book();
        let u = Users::new(&wb);
        let r = route(&wb, &u, (1, 0, 1));
        let t: Vec<String> = r.trail.iter().map(|n| address(&wb, n)).collect();
        assert_eq!(t, ["Data!A3", "Data!A4", "Data!A2:A4", "Sums!B1", "Sums!B2", "Sums!B3"].map(String::from), "{r:?}");
        assert_eq!((r.at, r.before.0, r.after), (3, 3, (2, 2)));
        for w in r.trail.windows(2) {
            assert!(joined(&wb, &w[0], &w[1]), "{w:?}");
        }
        assert_eq!(label(&wb, &Node::cell(1, 1, 1)), "");
        assert_eq!(label(&wb, &Node::cell(1, 0, 1)), "Total");
        assert_eq!(label(&wb, &Node::cell(0, 2, 0)), "Amount");
    }

    #[test]
    fn a_long_way_is_quick() {
        let mut wb = Workbook::new();
        wb.set_input(0, 0, 0, "1");
        for r in 1..20_000u32 {
            wb.set_cell_formula(0, r, 0, Some(format!("A{}+1", r)), Value::Empty);
        }
        wb.recalc_full();
        let t = std::time::Instant::now();
        let u = Users::new(&wb);
        let r = route(&wb, &u, (0, 10_000, 0));
        assert_eq!((r.before, r.after), ((10_000, 10_000), (9_999, 9_999)));
        assert_eq!(r.trail.len(), 2 * STEPS + 1);
        eprintln!("long way: {:?}", t.elapsed());
        assert!(t.elapsed().as_secs() < 5);
        // going round in circles ends
        wb.set_input(0, 0, 0, "=A20000");
        wb.recalc_full();
        route(&wb, &Users::new(&wb), (0, 5, 0));
    }

    #[test]
    fn keeps_to_its_cells() {
        let mut wb = book();
        let r = route(&wb, &Users::new(&wb), (1, 0, 1));
        wb.tracked = Some(Tracked::new(&wb, &r.trail, r.at, Node::cell(1, 0, 1)));
        crate::ops::insert_delete(&mut wb, 1, crate::formula::refs::Axis::Rows, 0, 3);
        wb.sheets.insert(0, Sheet::new("New"));
        crate::sheetcopy::rename(&mut wb, 2, "Totals");
        wb.recalc_full();
        let (t, start) = wb.tracked.clone().unwrap().find(&wb);
        assert_eq!(start, Some(Node::cell(2, 3, 1)));
        let t: Vec<Node> = t.into_iter().flatten().collect();
        assert_eq!(t.len(), r.trail.len());
        for w in t.windows(2) {
            assert!(joined(&wb, &w[0], &w[1]), "{w:?}");
        }
        crate::ops::insert_delete(&mut wb, 2, crate::formula::refs::Axis::Rows, 3, -1);
        assert_eq!(wb.tracked.as_ref().unwrap().find(&wb).1, None);
    }

    #[test]
    fn changes_not_calculated_yet() {
        let mut wb = book();
        wb.recalc_full();
        let had = Users::new(&wb).uses(&Node::cell(0, 1, 0)).len();
        // a formula that used it goes and a new one comes, as an undo would do it
        wb.set_input(0, 9, 9, "=A2+1");
        Graph::catch_up(&mut wb);
        assert_eq!(Users::new(&wb).uses(&Node::cell(0, 1, 0)).len(), had + 1);
        wb.sheets[0].cells.remove(&(9, 9));
        Graph::catch_up(&mut wb);
        assert_eq!(Users::new(&wb).uses(&Node::cell(0, 1, 0)).len(), had);
        assert!(wb.sheets[0].cells.has_touched());
    }
}
