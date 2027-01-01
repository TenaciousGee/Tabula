//! Defined names (Formulas > Name Manager): names for cells, values and formulas, for the whole
//! workbook or for one sheet.

use crate::address::{MAX_COLS, MAX_ROWS, Range};
use crate::formula::parser::{Expr, RefKind, RefTok, quote_sheet, rewrite_names, rewrite_refs};
use crate::tables::same;
use crate::value::Value;
use crate::workbook::*;
use std::sync::Arc;

#[derive(Clone, Debug, Default)]
pub struct DefinedName {
    pub name: String,
    /// What it stands for, without the leading =. References that move with the cell using the
    /// name are kept as seen from A1.
    pub refers: String,
    pub comment: String,
    /// Left out of lists (Excel and its add-ins keep some of their own).
    pub hidden: bool,
    /// Other attributes of a file's definition, to be saved with it.
    pub extra: String,
    pub ast: Option<Arc<Expr>>,
    /// Has references that depend on the cell using it.
    pub relative: bool,
    /// Tabula can't work it out (it's in another workbook, or uses functions Tabula doesn't
    /// have): formulas that use it keep the results they were saved with.
    pub frozen: bool,
    /// The cells, when that's all it is: sheet and range.
    pub area: Option<(String, Range)>,
}

impl PartialEq for DefinedName {
    fn eq(&self, o: &Self) -> bool {
        (&self.name, &self.refers, &self.comment, self.hidden, &self.extra) == (&o.name, &o.refers, &o.comment, o.hidden, &o.extra)
    }
}

/// Whether a formula has a function Tabula doesn't know. `own` are the functions with names of
/// their own.
fn unknown_function(e: &Expr, own: &[String]) -> bool {
    let unknown_function = |e: &Expr| unknown_function(e, own);
    use crate::formula::functions::FUNCTION_NAMES;
    match e {
        // names given to functions inside it
        Expr::Func(n, a) if (n == "LAMBDA" || n == "LET") && !a.is_empty() => {
            let mut own = own.to_vec();
            own.extend(a.iter().filter_map(|x| if let Expr::Name(n) = x { Some(n.trim_start_matches("_xlpm.").to_uppercase()) } else { None }));
            a.iter().any(|x| self::unknown_function(x, &own))
        }
        Expr::Call(f, a) => unknown_function(f) || a.iter().any(unknown_function),
        Expr::Func(n, a) => (!FUNCTION_NAMES.contains(&n.as_str()) && !own.contains(n) && !matches!(n.as_str(), "OFFSET" | "CELL" | "INFO" | "RANDARRAY")) || a.iter().any(unknown_function),
        Expr::Neg(x) | Expr::Pct(x) => unknown_function(x),
        Expr::Bin(_, a, b) | Expr::Range(a, b) => unknown_function(a) || unknown_function(b),
        _ => false,
    }
}

fn is_relative(r: &RefTok) -> bool {
    let [c1, r1, c2, r2] = r.abs;
    !r.invalid && !((r.kind == RefKind::Rows || (c1 && c2)) && (r.kind == RefKind::Cols || (r1 && r2)))
}

/// A reference seen from another cell; going off one side of the sheet comes back on the other.
fn moved(r: &RefTok, dr: i64, dc: i64) -> RefTok {
    let mut n = r.clone();
    let m = |v: &mut u32, abs: bool, d: i64, max: u32| {
        if !abs {
            *v = (*v as i64 + d).rem_euclid(max as i64) as u32;
        }
    };
    if r.kind != RefKind::Cols {
        m(&mut n.r1, r.abs[1], dr, MAX_ROWS);
        m(&mut n.r2, r.abs[3], dr, MAX_ROWS);
    }
    if r.kind != RefKind::Rows {
        m(&mut n.c1, r.abs[0], dc, MAX_COLS);
        m(&mut n.c2, r.abs[2], dc, MAX_COLS);
    }
    n
}

fn moved_expr(e: &Expr, dr: i64, dc: i64) -> Expr {
    let b = |x: &Expr| Box::new(moved_expr(x, dr, dc));
    match e {
        Expr::Ref(r) => Expr::Ref(moved(r, dr, dc)),
        Expr::Neg(x) => Expr::Neg(b(x)),
        Expr::Pct(x) => Expr::Pct(b(x)),
        Expr::Bin(o, x, y) => Expr::Bin(*o, b(x), b(y)),
        Expr::Range(x, y) => Expr::Range(b(x), b(y)),
        Expr::Func(n, a) => Expr::Func(n.clone(), a.iter().map(|x| moved_expr(x, dr, dc)).collect()),
        Expr::Call(f, a) => Expr::Call(b(f), a.iter().map(|x| moved_expr(x, dr, dc)).collect()),
        e => e.clone(),
    }
}

/// A formula seen from a cell so many rows and columns away.
pub fn rebase(f: &str, dr: i64, dc: i64) -> String {
    rewrite_refs(f, |r| moved(r, dr, dc))
}

impl DefinedName {
    pub fn new(name: &str, refers: &str) -> DefinedName {
        let mut d = DefinedName { name: name.into(), ..Default::default() };
        d.set(refers.to_string());
        d
    }

    fn set(&mut self, refers: String) {
        let mut relative = false;
        rewrite_refs(&refers, |r| {
            relative |= is_relative(r);
            r.clone()
        });
        self.relative = relative;
        self.ast = crate::formula::parse(&refers).ok().map(Arc::new);
        self.frozen = crate::links::has_external(&refers) || self.ast.as_ref().is_none_or(|a| unknown_function(a, &[self.name.to_uppercase()]));
        self.area = match self.ast.as_deref() {
            Some(Expr::Ref(r)) if !relative && !r.invalid => r.sheet.clone().map(|s| (s, r.range())),
            _ => None,
        };
        self.refers = refers;
    }

    /// The definition as seen from a cell.
    pub fn at(&self, r: u32, c: u32) -> Option<Arc<Expr>> {
        let a = self.ast.as_ref()?;
        Some(if self.relative { Arc::new(moved_expr(a, r as i64, c as i64)) } else { a.clone() })
    }

    /// Whether it's for people to see (Excel's own, such as print titles, aren't).
    pub fn listed(&self) -> bool {
        !self.hidden && !self.name.starts_with("_xlnm.")
    }
}

/// "'My sheet'!Rate" as its sheet and name.
pub fn split(raw: &str) -> (Option<String>, &str) {
    match raw.rsplit_once('!') {
        Some((s, n)) => (Some(s.strip_prefix('\'').and_then(|q| q.strip_suffix('\'')).map(|q| q.replace("''", "'")).unwrap_or_else(|| s.to_string())), n),
        None => (None, raw),
    }
}

/// Where a name used on a sheet is defined: on that sheet, or for the whole workbook (None).
pub fn find(wb: &Workbook, sheet: usize, raw: &str) -> Option<(Option<usize>, usize)> {
    let (on, name) = split(raw);
    let at = |v: &[DefinedName]| v.iter().position(|d| same(&d.name, name));
    let s = match on {
        Some(s) => wb.sheet_index(&s),
        None => Some(sheet),
    };
    if let Some(k) = s.and_then(|s| at(&wb.sheets.get(s)?.names).map(|k| (Some(s), k))) {
        return Some(k);
    }
    at(&wb.names).map(|k| (None, k))
}

pub fn list(wb: &Workbook, scope: Option<usize>) -> &Vec<DefinedName> {
    match scope {
        Some(s) => &wb.sheets[s].names,
        None => &wb.names,
    }
}

fn list_mut(wb: &mut Workbook, scope: Option<usize>) -> &mut Vec<DefinedName> {
    match scope {
        Some(s) => &mut wb.sheets[s].names,
        None => &mut wb.names,
    }
}

pub fn lookup<'a>(wb: &'a Workbook, sheet: usize, raw: &str) -> Option<&'a DefinedName> {
    if wb.names.is_empty() && wb.sheets.iter().all(|s| s.names.is_empty()) {
        return None;
    }
    find(wb, sheet, raw).map(|(s, k)| &list(wb, s)[k])
}

/// The cells a name (or a table's name) stands for, if it's just that.
pub fn area(wb: &Workbook, sheet: usize, raw: &str) -> Option<(usize, Range)> {
    match lookup(wb, sheet, raw) {
        Some(d) => d.area.as_ref().and_then(|(s, r)| Some((wb.sheet_index(s)?, *r))),
        None => crate::tables::resolve_name(wb, raw),
    }
}

/// The name of exactly these cells.
pub fn name_of(wb: &Workbook, sheet: usize, r: Range) -> Option<&str> {
    let on = &wb.sheets[sheet].name;
    wb.sheets[sheet].names.iter().chain(&wb.names).find(|d| d.listed() && d.area.as_ref().is_some_and(|(s, g)| *g == r && same(s, on))).map(|d| d.name.as_str())
}

/// After names change: which formulas have to keep their saved results.
pub fn refresh(wb: &mut Workbook) {
    let own: Vec<String> = wb.names.iter().chain(wb.sheets.iter().flat_map(|s| &s.names)).filter(|d| matches!(d.ast.as_deref(), Some(Expr::Func(f, _)) if f == "LAMBDA")).map(|d| d.name.to_uppercase()).collect();
    if !own.is_empty() {
        for d in wb.names.iter_mut().chain(wb.sheets.iter_mut().flat_map(|s| &mut s.names)) {
            d.frozen = crate::links::has_external(&d.refers) || d.ast.as_ref().is_none_or(|a| unknown_function(a, &own));
        }
    }
    wb.names_frozen = wb.names.iter().chain(wb.sheets.iter().flat_map(|s| &s.names)).any(|d| d.frozen);
}

/// Whether a formula depends on a name Tabula can't work out.
pub fn is_frozen(wb: &Workbook, sheet: usize, e: &Expr) -> bool {
    fn go(wb: &Workbook, sheet: usize, e: &Expr, depth: u32) -> bool {
        match e {
            Expr::Name(n) => lookup(wb, sheet, n).is_some_and(|d| d.frozen || (depth < 20 && d.ast.as_ref().is_some_and(|a| go(wb, sheet, a, depth + 1)))),
            Expr::Neg(x) | Expr::Pct(x) => go(wb, sheet, x, depth),
            Expr::Bin(_, a, b) | Expr::Range(a, b) => go(wb, sheet, a, depth) || go(wb, sheet, b, depth),
            Expr::Func(_, a) => a.iter().any(|x| go(wb, sheet, x, depth)),
            Expr::Call(f, a) => go(wb, sheet, f, depth) || a.iter().any(|x| go(wb, sheet, x, depth)),
            _ => false,
        }
    }
    go(wb, sheet, e, 0)
}

/// Why something can't be a name, or None if it can.
pub fn problem(name: &str) -> Option<String> {
    if name.is_empty() {
        return Some("Type a name, such as VAT_Rate.".into());
    }
    let first = name.chars().next().is_some_and(|c| c.is_alphabetic() || c == '_' || c == '\\');
    let ok = first && name.chars().all(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\' | '?')) && name.chars().count() <= 255;
    let up = name.to_ascii_uppercase();
    let r1c1 = up.starts_with('R') && up[1..].split('C').all(|p| p.chars().all(|c| c.is_ascii_digit())) && up.matches('C').count() <= 1;
    let is_cell = matches!(crate::formula::parse(name), Ok(Expr::Ref(_) | Expr::Bool(_))) || up == "C" || r1c1;
    (!ok || is_cell).then(|| format!("'{}' can't be used as a name. Names start with a letter, have no spaces, and can't look like a cell (such as A1).", name))
}

/// What was typed for a name to refer to, as it's kept: references get their sheet, and those
/// that move are turned to how A1 would see them.
pub fn from_input(wb: &Workbook, sheet: usize, at: (u32, u32), text: &str) -> Result<String, String> {
    let t = text.trim();
    let f = match t.strip_prefix('=') {
        Some(f) => f.trim().to_string(),
        None if t.is_empty() => return Err("Say what the name refers to, such as =Sheet1!$A$1 or =0.2.".into()),
        None if crate::value::parse_number_text(t).is_some() => crate::value::parse_number_text(t).unwrap().0.to_string(),
        None => format!("\"{}\"", t.replace('"', "\"\"")),
    };
    crate::formula::parse(&f).map_err(|e| format!("There's a problem with what the name refers to.\n\n{}", e))?;
    let own = wb.sheets[sheet].name.clone();
    let f = rewrite_refs(&f, |r| {
        let mut r = r.clone();
        if r.sheet.is_none() {
            r.sheet = Some(own.clone());
        }
        r
    });
    Ok(rebase(&f, -(at.0 as i64), -(at.1 as i64)))
}

/// Adds a name, or changes one (`old` is where it is now). Formulas follow a new spelling.
pub fn set(wb: &mut Workbook, old: Option<(Option<usize>, usize)>, scope: Option<usize>, name: &str, refers: &str, comment: &str) -> Result<(), String> {
    if let Some(p) = problem(name) {
        return Err(p);
    }
    if list(wb, scope).iter().enumerate().any(|(k, d)| same(&d.name, name) && old != Some((scope, k))) {
        return Err(format!("The name {} is already in use{}. Choose another.", name, if scope.is_some() { " on that sheet" } else { "" }));
    }
    if crate::tables::find(wb, name).is_some() {
        return Err(format!("There's a table called {}. Choose another name.", name));
    }
    let mut d = DefinedName::new(name, refers);
    d.comment = comment.trim().to_string();
    match old {
        Some((s, k)) => {
            let was = list(wb, s)[k].clone();
            (d.hidden, d.extra) = (was.hidden, was.extra);
            if was.name != name {
                rename_uses(wb, s, &was.name, name);
            }
            list_mut(wb, s)[k] = d;
        }
        None => list_mut(wb, scope).push(d),
    }
    changed(wb);
    Ok(())
}

pub fn remove(wb: &mut Workbook, at: (Option<usize>, usize)) {
    list_mut(wb, at.0).remove(at.1);
    changed(wb);
}

fn changed(wb: &mut Workbook) {
    refresh(wb);
    crate::tables::touch_formulas(wb);
}

/// A name changed in what a validation rule compares with, if that's a formula.
fn rule_text(t: &str, f: &dyn Fn(&str) -> Option<String>) -> String {
    match t.trim().strip_prefix('=') {
        Some(x) => format!("={}", rewrite_names(x, f)),
        None => t.to_string(),
    }
}

fn rename_uses(wb: &mut Workbook, scope: Option<usize>, old: &str, new: &str) {
    let here = |wb: &Workbook, sheet: usize, raw: &str| same(split(raw).1, old) && find(wb, sheet, raw).is_some_and(|f| f.0 == scope);
    let swap = |raw: &str| match raw.rsplit_once('!') {
        Some((s, _)) => format!("{}!{}", s, new),
        None => new.to_string(),
    };
    for si in 0..wb.sheets.len() {
        let edits: Vec<((u32, u32), String)> = wb.sheets[si]
            .cells
            .iter()
            .filter_map(|(k, c)| {
                let f = c.formula.as_deref()?;
                let g = rewrite_names(f, |n| here(wb, si, n).then(|| swap(n)));
                (g != f).then_some((*k, g))
            })
            .collect();
        for (k, g) in edits {
            if let Some(c) = wb.sheets[si].cells.get_mut(&k) {
                c.ast = crate::formula::parse(&g).ok().map(Arc::new);
                c.formula = Some(g);
            }
        }
        let dv: Vec<(String, String)> = wb.sheets[si].validations.iter().map(|v| (v.f1.clone(), v.f2.clone())).map(|(a, b)| (rule_text(&a, &|n| here(wb, si, n).then(|| swap(n))), rule_text(&b, &|n| here(wb, si, n).then(|| swap(n))))).collect();
        for (v, (a, b)) in wb.sheets[si].validations.iter_mut().zip(dv) {
            (v.f1, v.f2) = (a, b);
        }
        let rules: Vec<CfRule> = wb.sheets[si]
            .cond_formats
            .iter()
            .map(|r| {
                let mut x = r.rule.clone();
                x.map_formulas(&|f| rewrite_names(f, |n| here(wb, si, n).then(|| swap(n))));
                x
            })
            .collect();
        for (c, r) in wb.sheets[si].cond_formats.iter_mut().zip(rules) {
            c.rule = r;
        }
    }
    for si in 0..wb.sheets.len() {
        for k in 0..wb.sheets[si].charts.len() {
            for i in 0..wb.sheets[si].charts[k].named.len() {
                let n = wb.sheets[si].charts[k].named[i].0.clone();
                if here(wb, si, &n) {
                    wb.sheets[si].charts[k].named[i].0 = swap(&n);
                }
            }
        }
    }
    let scopes: Vec<Option<usize>> = std::iter::once(None).chain((0..wb.sheets.len()).map(Some)).collect();
    for s in scopes {
        for k in 0..list(wb, s).len() {
            let f = list(wb, s)[k].refers.clone();
            let g = rewrite_names(&f, |n| here(wb, s.unwrap_or(0), n).then(|| swap(n)));
            if g != f {
                list_mut(wb, s)[k].set(g);
            }
        }
    }
}

/// The cells a name stands for at the moment, worked out if it's a formula such as OFFSET.
pub fn cells_now(wb: &Workbook, sheet: usize, raw: &str) -> Option<crate::chart::DataRef> {
    let d = lookup(wb, sheet, raw)?;
    let (s, r) = match &d.area {
        Some((s, r)) => (wb.sheet_index(s)?, *r),
        None if d.relative || d.frozen => return None,
        None => {
            let mut ev = crate::formula::eval::Evaluator::new(wb);
            ev.use_stored = true;
            ev.eval_cells(sheet, d.ast.as_ref()?)?
        }
    };
    Some(crate::chart::DataRef::new(&wb.sheets[s].name, r))
}

/// Charts whose data is given by names follow them.
pub fn follow_charts(wb: &mut Workbook) {
    for si in 0..wb.sheets.len() {
        for k in 0..wb.sheets[si].charts.len() {
            for i in 0..wb.sheets[si].charts[k].named.len() {
                let (n, was) = &wb.sheets[si].charts[k].named[i];
                let Some(now) = cells_now(wb, si, n).filter(|r| r != was) else { continue };
                let ch = &mut wb.sheets[si].charts[k];
                let was = std::mem::replace(&mut ch.named[i].1, now.clone());
                for s in &mut ch.series {
                    for slot in [&mut s.name_ref, &mut s.cats, &mut s.vals].into_iter().flatten() {
                        if *slot == was {
                            *slot = now.clone();
                        }
                    }
                }
            }
        }
    }
}

/// Rewrites every definition, for rows, columns and sheets that are moved, renamed or deleted.
/// `fixed` leaves out those that depend on the cell using them.
pub fn rewrite(wb: &mut Workbook, fixed: bool, f: &dyn Fn(&str) -> String) {
    let mut any = false;
    for d in wb.names.iter_mut().chain(wb.sheets.iter_mut().flat_map(|s| s.names.iter_mut())) {
        if fixed && d.relative {
            continue;
        }
        let g = f(&d.refers);
        if g != d.refers {
            d.set(g);
            any = true;
        }
    }
    if any {
        changed(wb);
    }
}

/// A copied sheet's own names refer to the copy.
pub fn follow_copy(wb: &mut Workbook, si: usize, from: &str) {
    let to = wb.sheets[si].name.clone();
    for d in &mut wb.sheets[si].names {
        let g = crate::formula::refs::rename_sheet(&d.refers, from, &to);
        d.set(g);
    }
    refresh(wb);
}

/// A label as a name: "Unit price (£)" becomes Unit_price.
pub fn from_label(t: &str) -> Option<String> {
    let mut s: String = t.trim().chars().map(|c| if c.is_alphanumeric() || c == '.' { c } else { '_' }).collect();
    while s.contains("__") {
        s = s.replace("__", "_");
    }
    let s = s.trim_end_matches('_').to_string();
    if s.is_empty() {
        return None;
    }
    let s = if problem(&s).is_some() { format!("_{}", s.trim_start_matches('_')) } else { s };
    problem(&s).is_none().then_some(s)
}

/// Create from Selection: names from the labels round the edge of a block, for the cells beside
/// them. Returns how many were made.
pub fn from_selection(wb: &mut Workbook, si: usize, r: Range, top: bool, left: bool, bottom: bool, right: bool) -> usize {
    let own = quote_sheet(&wb.sheets[si].name);
    let inner = Range { r1: r.r1 + top as u32, r2: r.r2.saturating_sub(bottom as u32), c1: r.c1 + left as u32, c2: r.c2.saturating_sub(right as u32) };
    if inner.r1 > inner.r2 || inner.c1 > inner.c2 {
        return 0;
    }
    let mut todo: Vec<(u32, u32, Range)> = vec![];
    for (on, row) in [(top, r.r1), (bottom, r.r2)] {
        if on {
            todo.extend((inner.c1..=inner.c2).map(|c| (row, c, Range { c1: c, c2: c, ..inner })));
        }
    }
    for (on, col) in [(left, r.c1), (right, r.c2)] {
        if on {
            todo.extend((inner.r1..=inner.r2).map(|x| (x, col, Range { r1: x, r2: x, ..inner })));
        }
    }
    let mut n = 0;
    for (lr, lc, g) in todo {
        let Value::Text(t) = wb.sheets[si].value(lr, lc) else { continue };
        let Some(name) = from_label(&t) else { continue };
        let refers = format!("{}!{}", own, absolute(g));
        let old = wb.names.iter().position(|d| same(&d.name, &name)).map(|k| (None, k));
        n += set(wb, old, None, &name, &refers, "").is_ok() as usize;
    }
    n
}

pub fn absolute(g: Range) -> String {
    let a = |r: u32, c: u32| format!("${}${}", crate::address::col_to_letters(c), r + 1);
    if g.is_full_cols() {
        format!("${}:${}", crate::address::col_to_letters(g.c1), crate::address::col_to_letters(g.c2))
    } else if g.is_full_rows() {
        format!("${}:${}", g.r1 + 1, g.r2 + 1)
    } else if (g.r1, g.c1) == (g.r2, g.c2) {
        a(g.r1, g.c1)
    } else {
        format!("{}:{}", a(g.r1, g.c1), a(g.r2, g.c2))
    }
}
