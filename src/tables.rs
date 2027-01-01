//! Excel tables (Insert > Table): a named block of cells with a heading over each column, a
//! style, filter buttons and an optional totals row, and formulas that refer to it by name.

use crate::address::{MAX_COLS, MAX_ROWS, Range};
use crate::formula::parser::{Expr, TableRef, rewrite_tables};
use crate::value::{Value, XlError};
use crate::workbook::*;
use std::borrow::Cow;
use std::sync::Arc;

#[derive(Clone, Debug, Default, PartialEq)]
pub struct TableColumn {
    pub name: String,
    /// The formula every cell of the column has (as in its first cell), for new rows.
    pub formula: Option<String>,
    /// The name its slicers go by, if it has any.
    pub slicer: String,
}

#[derive(Clone, Debug, PartialEq)]
pub struct Table {
    pub name: String,
    /// Headings and totals row included.
    pub range: Range,
    pub header: bool,
    pub totals: bool,
    pub columns: Vec<TableColumn>,
    /// Such as TableStyleMedium2; None shows no style.
    pub style: Option<String>,
    pub first_col: bool,
    pub last_col: bool,
    pub row_stripes: bool,
    pub col_stripes: bool,
    /// The filter buttons. Its range is kept to that of the table without its totals.
    pub filter: Option<AutoFilter>,
}

impl Table {
    /// The rows between the headings and the totals.
    pub fn data(&self) -> Range {
        Range { r1: self.range.r1 + self.header as u32, r2: self.range.r2 - self.totals as u32, ..self.range }
    }
    pub fn without_totals(&self) -> Range {
        Range { r2: self.range.r2 - self.totals as u32, ..self.range }
    }
    /// Moves the table by so many rows and columns.
    pub fn shift(&mut self, rows: i64, cols: i64) {
        let m = |v: u32, d: i64| (v as i64 + d).max(0) as u32;
        let g = self.range;
        self.range = Range { r1: m(g.r1, rows), r2: m(g.r2, rows), c1: m(g.c1, cols), c2: m(g.c2, cols) };
        if let Some(f) = &mut self.filter {
            f.filters = f.filters.drain().map(|(c, x)| (m(c, cols), x)).collect();
        }
        self.fix_filter();
    }
    fn fix_filter(&mut self) {
        let r = self.without_totals();
        if !self.header {
            self.filter = None;
        }
        if let Some(f) = &mut self.filter {
            f.range = r;
            f.filters.retain(|c, _| *c >= r.c1 && *c <= r.c2);
        }
    }
    fn column(&self, name: &str) -> Option<u32> {
        self.columns.iter().position(|c| same(&c.name, name)).map(|i| self.range.c1 + i as u32)
    }
}

pub(crate) fn same(a: &str, b: &str) -> bool {
    a.eq_ignore_ascii_case(b) || (!(a.is_ascii() && b.is_ascii()) && a.to_lowercase() == b.to_lowercase())
}

/// The sheet and table of that name.
pub fn find(wb: &Workbook, name: &str) -> Option<(usize, usize)> {
    wb.sheets.iter().enumerate().find_map(|(i, s)| s.tables.iter().position(|t| same(&t.name, name)).map(|k| (i, k)))
}

pub fn any(wb: &Workbook) -> bool {
    wb.sheets.iter().any(|s| !s.tables.is_empty())
}

/// The cells a reference such as Sales[Amount] or [@Amount] means, from the cell it's used in.
pub fn resolve(wb: &Workbook, r: &TableRef, at: (usize, u32, u32)) -> Result<(usize, Range), XlError> {
    let (si, t) = match &r.table {
        Some(n) => find(wb, n).map(|(s, k)| (s, &wb.sheets[s].tables[k])).ok_or(XlError::Ref)?,
        None => (at.0, wb.sheets[at.0].table_at(at.1, at.2).ok_or(XlError::Ref)?),
    };
    let data = t.data();
    let mut out = t.range;
    if r.this_row {
        if si != at.0 || at.1 < data.r1 || at.1 > data.r2 {
            return Err(XlError::Value);
        }
        (out.r1, out.r2) = (at.1, at.1);
    } else if !r.all {
        let mut rows: Option<(u32, u32)> = None;
        let mut take = |a: u32, b: u32| rows = Some(rows.map_or((a, b), |x| (x.0.min(a), x.1.max(b))));
        if r.headers && t.header {
            take(t.range.r1, t.range.r1);
        }
        if r.data || !(r.headers || r.totals) {
            take(data.r1, data.r2);
        }
        if r.totals && t.totals {
            take(t.range.r2, t.range.r2);
        }
        (out.r1, out.r2) = rows.ok_or(XlError::Ref)?;
    }
    if let Some(a) = &r.c1 {
        let a = t.column(a).ok_or(XlError::Ref)?;
        let b = match &r.c2 {
            Some(b) => t.column(b).ok_or(XlError::Ref)?,
            None => a,
        };
        (out.c1, out.c2) = (a.min(b), a.max(b));
    }
    Ok((si, out))
}

/// A bare name in a formula: a table's name stands for its data.
pub fn resolve_name(wb: &Workbook, name: &str) -> Option<(usize, Range)> {
    let (s, k) = find(wb, name)?;
    Some((s, wb.sheets[s].tables[k].data()))
}

// ---------------------------------------------------------------------------
// Formulas as text
// ---------------------------------------------------------------------------

/// Whether a formula might refer to a table by brackets.
fn has_refs(f: &str) -> bool {
    f.contains('[')
}

/// As a file keeps it: every reference names its table, and @ is spelt [#This Row].
pub fn to_file<'a>(wb: &Workbook, si: usize, r: u32, c: u32, f: &'a str) -> Cow<'a, str> {
    if !has_refs(f) || !any(wb) {
        return Cow::Borrowed(f);
    }
    let own = wb.sheets[si].table_at(r, c).map(|t| t.name.clone());
    Cow::Owned(rewrite_tables(f, |t| {
        let mut t = t.clone();
        if t.table.is_none() {
            t.table = own.clone();
        }
        Some(t.to_text(true))
    }))
}

/// As Excel shows it: [@Amount] inside the table, Sales[@Amount] elsewhere.
pub fn from_file(f: &str, own: Option<&str>) -> String {
    rewrite_tables(f, |t| {
        let mut t = t.clone();
        if t.this_row && t.table.as_deref().zip(own).is_some_and(|(a, b)| same(a, b)) {
            t.table = None;
        }
        Some(t.to_text(false))
    })
}

/// With ordinary references instead of table ones, for files that have no tables.
pub fn to_plain<'a>(wb: &Workbook, si: usize, r: u32, c: u32, f: &'a str) -> Cow<'a, str> {
    if !any(wb) {
        return Cow::Borrowed(f);
    }
    let text = |found: Result<(usize, Range), XlError>, this_row: bool| match found {
        Ok((s, g)) => {
            let sheet = if s == si { String::new() } else { format!("{}!", crate::formula::parser::quote_sheet(&wb.sheets[s].name)) };
            let row = if this_row { "" } else { "$" };
            let a = |r: u32, c: u32| format!("${}{}{}", crate::address::col_to_letters(c), row, r + 1);
            if (g.r1, g.c1) == (g.r2, g.c2) { format!("{}{}", sheet, a(g.r1, g.c1)) } else { format!("{}{}:{}", sheet, a(g.r1, g.c1), a(g.r2, g.c2)) }
        }
        Err(e) => e.as_str().to_string(),
    };
    let f1 = rewrite_tables(f, |t| Some(text(resolve(wb, t, (si, r, c)), t.this_row)));
    let f2 = crate::formula::parser::rewrite_names(&f1, |n| resolve_name(wb, n).map(|g| text(Ok(g), false)));
    if f2 == f { Cow::Borrowed(f) } else { Cow::Owned(f2) }
}

/// A cell's formula ready for a file without tables.
pub fn plain_ast(wb: &Workbook, si: usize, r: u32, c: u32, cell: &Cell) -> Option<Arc<Expr>> {
    let f = cell.formula.as_deref()?;
    match to_plain(wb, si, r, c, f) {
        Cow::Borrowed(_) => cell.ast.clone(),
        Cow::Owned(f) => crate::formula::parse(&f).ok().map(Arc::new),
    }
}

fn mentions(e: &Expr) -> bool {
    match e {
        Expr::Table(_) | Expr::Name(_) => true,
        Expr::Neg(x) | Expr::Pct(x) => mentions(x),
        Expr::Bin(_, a, b) | Expr::Range(a, b) => mentions(a) || mentions(b),
        Expr::Func(_, a) => a.iter().any(mentions),
        _ => false,
    }
}

/// After a table changes shape or name: formulas that use tables are worked out again, from the
/// cells the tables have now.
pub fn touch_formulas(wb: &mut Workbook) {
    for sh in &mut wb.sheets {
        let keys: Vec<(u32, u32)> = sh.cells.iter().filter(|(_, c)| c.ast.as_ref().is_some_and(|a| mentions(a))).map(|(k, _)| *k).collect();
        for k in keys {
            sh.cells.mark_changed(k);
        }
    }
}

/// Changes table references in every formula of the workbook. `f` gets the reference and the
/// name of the table it's in (given, or that of the formula's own cell).
fn rewrite_all(wb: &mut Workbook, f: &dyn Fn(&TableRef, Option<&str>) -> Option<TableRef>) {
    for si in 0..wb.sheets.len() {
        let mut new: Vec<((u32, u32), String)> = vec![];
        let sh = &wb.sheets[si];
        for (k, c) in sh.cells.iter() {
            let Some(text) = c.formula.as_deref().filter(|_| c.ast.as_ref().is_some_and(|a| mentions(a))) else { continue };
            let own = sh.table_at(k.0, k.1).map(|t| t.name.as_str());
            let t1 = rewrite_tables(text, |t| f(t, t.table.as_deref().or(own)).map(|t| t.to_text(false)));
            // a name on its own is the table's data
            let t2 = crate::formula::parser::rewrite_names(&t1, |n| f(&TableRef { table: Some(n.to_string()), ..Default::default() }, Some(n)).and_then(|t| t.table));
            if t2 != text {
                new.push((*k, t2));
            }
        }
        for (k, text) in new {
            if let Some(c) = wb.sheets[si].cells.get_mut(&k) {
                c.ast = crate::formula::parse(&text).ok().map(Arc::new);
                c.formula = Some(text);
            }
        }
        for t in &mut wb.sheets[si].tables {
            let own = t.name.clone();
            for c in &mut t.columns {
                if let Some(x) = &mut c.formula {
                    *x = rewrite_tables(x, |r| f(r, r.table.as_deref().or(Some(&own))).map(|r| r.to_text(false)));
                }
            }
        }
    }
}

// ---------------------------------------------------------------------------
// Making and changing tables
// ---------------------------------------------------------------------------

/// Why a name can't be a table's, or None if it can.
pub fn name_problem(wb: &Workbook, name: &str, own: Option<&str>) -> Option<String> {
    let ok = name.chars().next().is_some_and(|c| c.is_alphabetic() || c == '_' || c == '\\') && name.chars().all(|c| c.is_alphanumeric() || matches!(c, '_' | '.' | '\\')) && name.chars().count() <= 255;
    let is_cell = matches!(crate::formula::parse(name), Ok(Expr::Ref(_) | Expr::Bool(_))) || matches!(name.to_ascii_uppercase().as_str(), "R" | "C");
    if !ok || is_cell {
        return Some(format!("'{}' can't be a table's name. Names start with a letter, have no spaces, and can't look like a cell (such as A1).", name));
    }
    if crate::names::lookup(wb, 0, name).is_some() || wb.sheets.iter().any(|s| s.names.iter().any(|d| same(&d.name, name))) {
        return Some(format!("{} is already in use as a name for something else.", name));
    }
    if find(wb, name).is_some() && !own.is_some_and(|o| same(o, name)) {
        return Some(format!("There's already a table called {}.", name));
    }
    None
}

pub fn free_name(wb: &Workbook, stem: &str) -> String {
    let stem = stem.trim_end_matches(|c: char| c.is_ascii_digit());
    (1..).map(|i| format!("{}{}", if stem.is_empty() { "Table" } else { stem }, i)).find(|n| find(wb, n).is_none() && crate::names::lookup(wb, 0, n).is_none()).unwrap()
}

/// A heading no other column has: "Sales", "Sales2"...
fn free_heading(taken: &[String], want: &str) -> String {
    let want = if want.trim().is_empty() { "Column" } else { want };
    let used = |n: &str| taken.iter().any(|t| same(t, n));
    if want != "Column" && !used(want) {
        return want.to_string();
    }
    (if want == "Column" { 1 } else { 2 }..).map(|i| format!("{}{}", want, i)).find(|n| !used(n)).unwrap()
}

fn shown(wb: &Workbook, si: usize, r: u32, c: u32) -> String {
    match wb.sheets[si].value(r, c) {
        Value::Text(t) => t,
        Value::Empty => String::new(),
        _ => wb.display(si, r, c).text.trim().to_string(),
    }
}

fn set_text(wb: &mut Workbook, si: usize, r: u32, c: u32, t: &str) {
    let cell = wb.sheets[si].cell_mut(r, c);
    cell.value = Value::Text(t.to_string());
    cell.formula = None;
    cell.ast = None;
}

/// Turns a block of cells into a table. Without headings of its own, a row is put in for them.
pub fn create(wb: &mut Workbook, si: usize, range: Range, has_header: bool, style: Option<String>) -> Result<String, String> {
    let mut range = range;
    let sh = &wb.sheets[si];
    let over = |a: &Range| a.r1 <= range.r2 && a.r2 >= range.r1 && a.c1 <= range.c2 && a.c2 >= range.c1;
    if sh.tables.iter().any(|t| over(&t.range)) {
        return Err("A table can't overlap another table.".into());
    }
    if sh.pivots.iter().any(|p| p.out.is_some_and(|o| over(&o))) {
        return Err("A table can't overlap a PivotTable.".into());
    }
    if has_header && range.r1 == range.r2 {
        range.r2 += 1;
    }
    if range.r2 + 1 >= MAX_ROWS || range.c2 >= MAX_COLS {
        return Err("The table doesn't fit on the sheet.".into());
    }
    if !has_header {
        // headings go in a new row above, moving down only what's below
        let below = (range.r2 + 1..=range.r2 + 1).any(|r| (range.c1..=range.c2).any(|c| !sh.is_blank_at(r, c)));
        if below {
            crate::ops::insert_delete(wb, si, crate::formula::refs::Axis::Rows, range.r1, 1);
        } else {
            let clip = crate::ops::copy(wb, si, range, true);
            crate::ops::paste(wb, &clip, si, Range::cell(range.r1 + 1, range.c1), crate::ops::PasteOpts::default());
        }
        range.r2 += 1;
    }
    // merged cells can't be in a table
    let sh = &mut wb.sheets[si];
    sh.merges.retain(|m| !(m.r1 <= range.r2 && m.r2 >= range.r1 && m.c1 <= range.c2 && m.c2 >= range.c1));
    if sh.autofilter.as_ref().is_some_and(|a| a.range.r1 <= range.r2 && a.range.r2 >= range.r1 && a.range.c1 <= range.c2 && a.range.c2 >= range.c1) {
        sh.autofilter = None;
        sh.filtered_rows.clear();
    }
    let mut names: Vec<String> = vec![];
    for c in range.c1..=range.c2 {
        let n = free_heading(&names, &if has_header { shown(wb, si, range.r1, c) } else { String::new() });
        if wb.sheets[si].value(range.r1, c) != Value::Text(n.clone()) || wb.sheets[si].get(range.r1, c).is_some_and(|x| x.formula.is_some()) {
            set_text(wb, si, range.r1, c, &n);
        }
        names.push(n);
    }
    let name = free_name(wb, "Table");
    let mut t = Table {
        name: name.clone(),
        range,
        header: true,
        totals: false,
        columns: names.into_iter().map(|name| TableColumn { name, ..Default::default() }).collect(),
        style: style.or_else(|| Some("TableStyleMedium2".into())),
        first_col: false,
        last_col: false,
        row_stripes: true,
        col_stripes: false,
        filter: Some(AutoFilter { range, filters: Default::default() }),
    };
    // a column whose cells all have the same formula goes on having it
    let d = t.data();
    for (i, col) in t.columns.iter_mut().enumerate() {
        col.formula = common_formula(&wb.sheets[si], d, d.c1 + i as u32);
    }
    wb.sheets[si].tables.push(t);
    touch_formulas(wb);
    Ok(name)
}

/// The formula all of a column's cells share, as its first cell has it.
fn common_formula(sh: &Sheet, d: Range, c: u32) -> Option<String> {
    let first = sh.get(d.r1, c)?.formula.clone()?;
    (d.r1..=d.r2).all(|r| sh.get(r, c).and_then(|x| x.formula.as_deref()).is_some_and(|f| *f == shift(&first, r - d.r1))).then_some(first)
}

fn shift(f: &str, rows: u32) -> String {
    if rows == 0 { f.to_string() } else { crate::formula::refs::shift_formula(f, rows as i64, 0) }
}

/// Back to ordinary cells, which keep the look the style gave them.
pub fn to_range(wb: &mut Workbook, si: usize, k: usize) {
    let name = wb.sheets[si].tables[k].name.clone();
    // formulas that use the table refer to its cells from now on
    for s in 0..wb.sheets.len() {
        let mut new = vec![];
        for (key, c) in wb.sheets[s].cells.iter() {
            let (Some(f), true) = (c.formula.as_deref(), c.ast.as_ref().is_some_and(|a| mentions(a))) else { continue };
            let own = s == si && wb.sheets[s].tables[k].range.contains(key.0, key.1);
            let plain = |t: &TableRef| (t.table.as_deref().map_or(own, |n| same(n, &name))).then(|| t.clone());
            let g = rewrite_tables(f, |t| plain(t).map(|t| to_plain(wb, s, key.0, key.1, &t.to_text(false)).into_owned()));
            let g = crate::formula::parser::rewrite_names(&g, |n| same(n, &name).then(|| to_plain(wb, s, key.0, key.1, n).into_owned()));
            if g != f {
                new.push((*key, g));
            }
        }
        for (key, g) in new {
            if let Some(c) = wb.sheets[s].cells.get_mut(&key) {
                c.ast = crate::formula::parse(&g).ok().map(Arc::new);
                c.formula = Some(g);
            }
        }
    }
    let range = wb.sheets[si].tables[k].range;
    let mut styles = vec![];
    {
        let looks = Looks::new(wb, si);
        for r in range.r1..=range.r2 {
            for c in range.c1..=range.c2 {
                let id = wb.sheets[si].style_id(r, c);
                if let Cow::Owned(s) = looks.style(r, c, wb.style(id)) {
                    styles.push(((r, c), s));
                }
            }
        }
    }
    for ((r, c), s) in styles {
        let id = wb.intern_style(s);
        wb.sheets[si].cell_mut(r, c).style = id;
    }
    let t = wb.sheets[si].tables.remove(k);
    if t.filter.is_some_and(|f| !f.filters.is_empty()) {
        crate::ops::apply_filters(wb, si);
    }
    touch_formulas(wb);
}

pub fn rename(wb: &mut Workbook, si: usize, k: usize, name: &str) -> Result<(), String> {
    let old = wb.sheets[si].tables[k].name.clone();
    if let Some(p) = name_problem(wb, name, Some(&old)) {
        return Err(p);
    }
    rewrite_all(wb, &|t, _| (t.table.as_deref().is_some_and(|n| same(n, &old))).then(|| TableRef { table: Some(name.to_string()), ..t.clone() }));
    wb.sheets[si].tables[k].name = name.to_string();
    touch_formulas(wb);
    Ok(())
}

/// Gives a table another range, which must keep its headings where they are.
pub fn resize(wb: &mut Workbook, si: usize, k: usize, new: Range) -> Result<(), String> {
    let t = wb.sheets[si].tables[k].clone();
    if new.r1 != t.range.r1 || new.r2 < t.range.r1 + (t.header as u32) + (t.totals as u32) || new.c1 > t.range.c2 || new.c2 < t.range.c1 {
        return Err("The headings have to stay in the same row, with at least one row below them, and the new range has to overlap the old one.".into());
    }
    if wb.sheets[si].tables.iter().enumerate().any(|(i, o)| i != k && o.range.r1 <= new.r2 && o.range.r2 >= new.r1 && o.range.c1 <= new.c2 && o.range.c2 >= new.c1) {
        return Err("A table can't overlap another table.".into());
    }
    if t.totals && new.r2 != t.range.r2 {
        return Err("Turn the totals row off first, then change the number of rows.".into());
    }
    let mut names: Vec<String> = t.columns.iter().enumerate().filter(|(i, _)| (new.c1..=new.c2).contains(&(t.range.c1 + *i as u32))).map(|x| x.1.name.clone()).collect();
    let mut cols = vec![];
    for c in new.c1..=new.c2 {
        if (t.range.c1..=t.range.c2).contains(&c) {
            cols.push(t.columns[(c - t.range.c1) as usize].clone());
            continue;
        }
        let n = free_heading(&names, &if t.header { shown(wb, si, new.r1, c) } else { String::new() });
        if t.header && wb.sheets[si].value(new.r1, c) != Value::Text(n.clone()) {
            set_text(wb, si, new.r1, c, &n);
        }
        names.push(n.clone());
        cols.push(TableColumn { name: n, ..Default::default() });
    }
    let n = &mut wb.sheets[si].tables[k];
    n.columns = cols;
    n.range = new;
    n.fix_filter();
    // new rows take the columns' formulas
    if new.r2 > t.range.r2 {
        fill_rows(wb, si, k, t.range.r2 + 1, new.r2);
    }
    touch_formulas(wb);
    Ok(())
}

/// Puts the columns' formulas, and the formats of the row above, in new rows of a table.
fn fill_rows(wb: &mut Workbook, si: usize, k: usize, r1: u32, r2: u32) {
    let t = wb.sheets[si].tables[k].clone();
    let d = t.data();
    for (i, col) in t.columns.iter().enumerate() {
        let c = t.range.c1 + i as u32;
        for r in r1..=r2 {
            let above = if r > d.r1 { wb.sheets[si].style_id(r - 1, c) } else { 0 };
            if above != 0 && wb.sheets[si].style_id(r, c) == 0 {
                wb.sheets[si].cell_mut(r, c).style = above;
            }
            if let Some(f) = &col.formula {
                if wb.sheets[si].is_blank_at(r, c) {
                    let f = shift(f, r - d.r1);
                    wb.set_cell_formula(si, r, c, Some(f), Value::Empty);
                }
            }
        }
    }
}

pub fn set_header(wb: &mut Workbook, si: usize, k: usize, on: bool) {
    let t = wb.sheets[si].tables[k].clone();
    if t.header == on {
        return;
    }
    if on {
        // the row above, if it's free; otherwise a new one
        let free = t.range.r1 > 0 && (t.range.c1..=t.range.c2).all(|c| wb.sheets[si].is_blank_at(t.range.r1 - 1, c)) && wb.sheets[si].tables.iter().all(|o| !(o.range.r1..=o.range.r2).contains(&(t.range.r1 - 1)) || o.range.c2 < t.range.c1 || o.range.c1 > t.range.c2);
        if !free {
            crate::ops::insert_delete(wb, si, crate::formula::refs::Axis::Rows, t.range.r1, 1);
        }
        let n = &mut wb.sheets[si].tables[k];
        n.range.r1 = n.range.r1.saturating_sub(1);
        n.header = true;
        n.filter = Some(AutoFilter { range: n.range, filters: Default::default() });
        n.fix_filter();
        let r = n.range.r1;
        for (i, c) in t.columns.iter().enumerate() {
            set_text(wb, si, r, t.range.c1 + i as u32, &c.name);
        }
    } else {
        for c in t.range.c1..=t.range.c2 {
            wb.sheets[si].cells.remove(&(t.range.r1, c));
        }
        let n = &mut wb.sheets[si].tables[k];
        n.header = false;
        n.range.r1 += 1;
        n.fix_filter();
        crate::ops::apply_filters(wb, si);
    }
    touch_formulas(wb);
}

pub fn set_totals(wb: &mut Workbook, si: usize, k: usize, on: bool) {
    let t = wb.sheets[si].tables[k].clone();
    if t.totals == on || (on && t.range.r2 + 2 >= MAX_ROWS) {
        return;
    }
    let r = t.range.r2 + on as u32;
    if on {
        if (t.range.c1..=t.range.c2).any(|c| !wb.sheets[si].is_blank_at(r, c)) {
            crate::ops::insert_delete(wb, si, crate::formula::refs::Axis::Rows, r, 1);
        }
        let n = &mut wb.sheets[si].tables[k];
        n.range.r2 = r;
        n.totals = true;
        n.fix_filter();
        for c in t.range.c1..=t.range.c2 {
            let above = wb.sheets[si].style_id(r - 1, c);
            if above != 0 {
                wb.sheets[si].cell_mut(r, c).style = above;
            }
        }
        // as in Excel: "Total", and the last column added up (or counted, if it isn't numbers)
        if t.range.c2 > t.range.c1 {
            set_text(wb, si, r, t.range.c1, "Total");
        }
        let d = t.data();
        let numbers = (d.r1..=d.r2).any(|x| matches!(wb.sheets[si].value(x, d.c2), Value::Number(_)));
        let col = TableRef { c1: t.columns.last().map(|c| c.name.clone()), ..Default::default() }.to_text(false);
        wb.set_cell_formula(si, r, t.range.c2, Some(format!("SUBTOTAL({},{})", if numbers { 109 } else { 103 }, col)), Value::Empty);
    } else {
        for c in t.range.c1..=t.range.c2 {
            wb.sheets[si].cells.remove(&(r, c));
        }
        let n = &mut wb.sheets[si].tables[k];
        n.range.r2 = r - 1;
        n.totals = false;
        n.fix_filter();
    }
    touch_formulas(wb);
}

/// A row at the end of a table (Tab in its last cell).
pub fn add_row(wb: &mut Workbook, si: usize, k: usize) -> u32 {
    let t = wb.sheets[si].tables[k].clone();
    let r = t.data().r2 + 1;
    if t.totals || (t.range.c1..=t.range.c2).any(|c| !wb.sheets[si].is_blank_at(r, c)) {
        crate::ops::insert_delete(wb, si, crate::formula::refs::Axis::Rows, r, 1);
    }
    let n = &mut wb.sheets[si].tables[k];
    n.range.r2 = t.range.r2 + 1;
    n.fix_filter();
    fill_rows(wb, si, k, r, r);
    touch_formulas(wb);
    r
}

/// Something was typed or pasted: a table grows to take in cells filled just below or beside
/// it, and a formula typed in an empty column fills the column. Returns whether it did either.
pub fn after_entry(wb: &mut Workbook, si: usize, area: Range) -> bool {
    let mut did = false;
    if wb.sheets[si].tables.is_empty() || (area.r1..=area.r2).take(50).all(|r| (area.c1..=area.c2).take(50).all(|c| wb.sheets[si].is_blank_at(r, c))) {
        return false;
    }
    let grow = wb.sheets[si].tables.iter().enumerate().find_map(|(k, t)| {
        let g = t.range;
        let inside_cols = area.c1 >= g.c1 && area.c1 <= g.c2;
        let inside_rows = area.r1 >= g.r1 && area.r1 <= g.r2;
        if !t.totals && area.r1 == g.r2 + 1 && inside_cols && area.c2 <= g.c2 {
            Some((k, Range { r2: area.r2, ..g }))
        } else if area.c1 == g.c2 + 1 && inside_rows && area.r2 <= g.r2 {
            Some((k, Range { c2: area.c2, ..g }))
        } else {
            None
        }
    });
    if let Some((k, new)) = grow {
        did = resize(wb, si, k, new).is_ok();
    }
    // a formula on its own in a column
    if area.r1 == area.r2 && area.c1 == area.c2 {
        let (r, c) = (area.r1, area.c1);
        let sh = &wb.sheets[si];
        let Some(k) = sh.tables.iter().position(|t| t.data().contains(r, c)) else { return did };
        let Some(f) = sh.get(r, c).and_then(|x| x.formula.clone()) else { return did };
        let t = &sh.tables[k];
        let (d, i) = (t.data(), (c - t.range.c1) as usize);
        let first = crate::formula::refs::shift_formula(&f, d.r1 as i64 - r as i64, 0);
        let old = t.columns[i].formula.clone();
        let alone = (d.r1..=d.r2).all(|x| {
            x == r || sh.is_blank_at(x, c) || old.as_ref().is_some_and(|o| sh.get(x, c).and_then(|y| y.formula.as_deref()) == Some(shift(o, x - d.r1).as_str()))
        });
        if alone && !first.contains("#REF!") {
            for x in d.r1..=d.r2 {
                if x != r {
                    wb.set_cell_formula(si, x, c, Some(shift(&first, x - d.r1)), Value::Empty);
                }
            }
            did |= d.r2 > d.r1 && old.as_ref() != Some(&first);
            wb.sheets[si].tables[k].columns[i].formula = Some(first);
        }
    }
    did
}

/// Headings are the columns' names: when one is edited, formulas follow, and one that's emptied
/// or repeated gets a name of its own.
pub fn sync_headings(wb: &mut Workbook) {
    if !any(wb) {
        return;
    }
    for si in 0..wb.sheets.len() {
        for k in 0..wb.sheets[si].tables.len() {
            let t = &wb.sheets[si].tables[k];
            if !t.header {
                continue;
            }
            let (r, c1, name) = (t.range.r1, t.range.c1, t.name.clone());
            let old: Vec<String> = t.columns.iter().map(|c| c.name.clone()).collect();
            let sh = &wb.sheets[si];
            if old.iter().enumerate().all(|(i, n)| matches!(sh.value_ref(r, c1 + i as u32), Some(Value::Text(t)) if t == n)) {
                continue;
            }
            let mut names = old.clone();
            for i in 0..old.len() {
                let c = c1 + i as u32;
                let now = shown(wb, si, r, c);
                if now != old[i] {
                    let others: Vec<String> = names.iter().enumerate().filter(|x| x.0 != i).map(|x| x.1.clone()).collect();
                    names[i] = free_heading(&others, &now);
                }
                if wb.sheets[si].value(r, c) != Value::Text(names[i].clone()) {
                    set_text(wb, si, r, c, &names[i]);
                }
            }
            let new = |n: &Option<String>| n.as_ref().map(|n| old.iter().position(|o| same(o, n)).map(|i| names[i].clone()).unwrap_or_else(|| n.clone()));
            rewrite_all(wb, &|t, own| {
                (own.is_some_and(|o| same(o, &name)) && t.c1.is_some()).then(|| TableRef { c1: new(&t.c1), c2: new(&t.c2), ..t.clone() })
            });
            for (c, n) in wb.sheets[si].tables[k].columns.iter_mut().zip(names) {
                c.name = n;
            }
        }
    }
}

/// Rows or columns were put in or taken out of a sheet (whose cells have moved already).
pub fn moved(wb: &mut Workbook, si: usize, rows: bool, at: u32, count: i64, shift_range: &dyn Fn(Range) -> Option<Range>) {
    if wb.sheets[si].tables.is_empty() {
        return;
    }
    let mut fill = vec![];
    let old = std::mem::take(&mut wb.sheets[si].tables);
    for mut t in old {
        let Some(new) = shift_range(t.range) else { continue };
        let was = t.range;
        if rows {
            if count < 0 {
                let gone = |r: u32| r >= at && (r as i64) < at as i64 - count;
                // a table loses its headings or totals with their rows
                t.header &= !gone(was.r1);
                t.totals &= !gone(was.r2);
                if new.r2 < new.r1 + t.header as u32 + t.totals as u32 {
                    // no rows are left between them: the table stays with an empty one, if there's room
                    if wb.sheets[si].is_blank_at(new.r2 + 1, new.c1) && !t.totals {
                        t.range = Range { r2: new.r2 + 1, ..new };
                        t.fix_filter();
                        wb.sheets[si].tables.push(t);
                    }
                    continue;
                }
            } else if at > was.r1 && at <= was.r2 {
                fill.push((wb.sheets[si].tables.len(), at, at + count as u32 - 1));
            }
        } else {
            let mut cols = std::mem::take(&mut t.columns);
            if count < 0 {
                let mut c = was.c1;
                cols.retain(|_| {
                    c += 1;
                    let x = c - 1;
                    x < at || x as i64 >= at as i64 - count
                });
            } else if at > was.c1 && at <= was.c2 {
                for i in 0..count as u32 {
                    let names: Vec<String> = cols.iter().map(|c| c.name.clone()).collect();
                    let n = free_heading(&names, "");
                    if t.header {
                        let cell = wb.sheets[si].cell_mut(new.r1, at + i);
                        cell.value = Value::Text(n.clone());
                    }
                    cols.insert((at + i - was.c1) as usize, TableColumn { name: n, ..Default::default() });
                }
            }
            t.columns = cols;
            if let Some(f) = &mut t.filter {
                f.filters = f.filters.drain().filter_map(|(c, x)| shift_range(Range::cell(new.r1, c)).map(|r| (r.c1, x))).collect();
            }
        }
        t.range = new;
        t.fix_filter();
        wb.sheets[si].tables.push(t);
    }
    for (k, a, b) in fill {
        let d = wb.sheets[si].tables[k].data();
        if a >= d.r1 && b <= d.r2 {
            fill_rows(wb, si, k, a, b);
        }
    }
    touch_formulas(wb);
}

/// A copied sheet's tables need names of their own, and its formulas follow them.
pub fn rename_copies(wb: &mut Workbook, si: usize) {
    for k in 0..wb.sheets[si].tables.len() {
        let old = wb.sheets[si].tables[k].name.clone();
        let new = free_name(wb, &old);
        let keys: Vec<(u32, u32)> = wb.sheets[si].cells.iter().filter(|(_, c)| c.ast.as_ref().is_some_and(|a| mentions(a))).map(|(k, _)| *k).collect();
        for key in keys {
            let c = wb.sheets[si].cells.get_mut(&key).unwrap();
            let f = c.formula.clone().unwrap_or_default();
            let g = rewrite_tables(&f, |t| t.table.as_deref().is_some_and(|n| same(n, &old)).then(|| TableRef { table: Some(new.clone()), ..t.clone() }.to_text(false)));
            let g = crate::formula::parser::rewrite_names(&g, |n| same(n, &old).then(|| new.clone()));
            if g != f {
                c.ast = crate::formula::parse(&g).ok().map(Arc::new);
                c.formula = Some(g);
            }
        }
        wb.sheets[si].tables[k].name = new;
    }
}

// ---------------------------------------------------------------------------
// Styles
// ---------------------------------------------------------------------------

/// The look of one part of a table.
#[derive(Clone, Copy, Debug, Default, PartialEq)]
pub struct Part {
    pub fill: Option<u32>,
    pub font_color: Option<u32>,
    pub bold: bool,
    pub italic: bool,
    /// left, right, top, bottom, between columns, between rows
    pub borders: [Border; 6],
    /// How many rows (or columns) a stripe has.
    pub size: u32,
}

#[derive(Clone, Debug, Default, PartialEq)]
pub struct TableStyle {
    pub name: String,
    pub whole: Option<Part>,
    pub header: Option<Part>,
    pub totals: Option<Part>,
    pub first_col: Option<Part>,
    pub last_col: Option<Part>,
    /// First and second stripes.
    pub rows: [Option<Part>; 2],
    pub cols: [Option<Part>; 2],
}

/// Excel's own styles, with the workbook's theme colours.
pub fn builtin(name: &str, theme: &[u32]) -> Option<TableStyle> {
    use crate::io::xlsx_styles::apply_tint;
    let rest = name.strip_prefix("TableStyle")?;
    let split = rest.find(|c: char| c.is_ascii_digit())?;
    let (family, n) = (&rest[..split], rest[split..].parse::<usize>().ok()?);
    let max = match family {
        "Light" => 21,
        "Medium" => 28,
        "Dark" => 11,
        _ => return None,
    };
    if n == 0 || n > max {
        return None;
    }
    let (lt, dk) = (theme[0], theme[1]);
    // each row of seven in the gallery: black, then the six accents
    let k = (n - 1) % 7;
    let accent = if k == 0 { dk } else { theme[3 + k] };
    let tint = |t: f64| if k == 0 { apply_tint(lt, if t > 0.7 { -0.149_98 } else { -0.349_98 }) } else { apply_tint(accent, t) };
    let line = |style: BorderStyle, color: u32| Border { style, color };
    let thin = |c: u32| line(BorderStyle::Thin, c);
    let no = Border::default();
    let fill = |c: u32| Part { fill: Some(c), size: 1, ..Default::default() };
    let bold = Part { bold: true, ..Default::default() };
    let on = |c: u32| Part { fill: Some(c), font_color: Some(lt), bold: true, ..Default::default() };
    let top = |mut p: Part, b: Border| {
        p.borders[2] = b;
        p
    };
    let bottom = |mut p: Part, b: Border| {
        p.borders[3] = b;
        p
    };
    let mut s = TableStyle { name: name.into(), first_col: Some(bold), last_col: Some(bold), ..Default::default() };
    match (family, n) {
        ("Light", 1..=7) => {
            let b = thin(accent);
            let text = if k == 0 { None } else { Some(apply_tint(accent, -0.249_98)) };
            s.whole = Some(Part { font_color: text, borders: [no, no, b, b, no, no], ..Default::default() });
            let bold = Part { font_color: text, ..bold };
            s.header = Some(bottom(bold, b));
            s.totals = Some(top(bold, b));
            s.rows[0] = Some(fill(tint(0.799_98)));
            s.cols[0] = Some(fill(tint(0.799_98)));
        }
        ("Light", 8..=14) => {
            let b = thin(accent);
            s.whole = Some(Part { borders: [b, b, b, b, no, no], ..Default::default() });
            s.header = Some(on(accent));
            s.totals = Some(top(bold, line(BorderStyle::Double, accent)));
            s.rows[0] = Some(Part { borders: [no, no, b, b, no, no], size: 1, ..Default::default() });
            s.cols[0] = Some(Part { borders: [b, b, no, no, no, no], size: 1, ..Default::default() });
        }
        ("Light", _) => {
            let b = thin(accent);
            s.whole = Some(Part { borders: [b; 6], ..Default::default() });
            s.header = Some(bottom(bold, line(BorderStyle::Medium, accent)));
            s.totals = Some(top(bold, line(BorderStyle::Double, accent)));
            s.rows[0] = Some(fill(tint(0.799_98)));
            s.cols[0] = Some(fill(tint(0.799_98)));
        }
        ("Medium", 1..=7) => {
            let b = thin(if k == 0 { dk } else { apply_tint(accent, 0.399_97) });
            s.whole = Some(Part { borders: [b, b, b, b, no, b], ..Default::default() });
            s.header = Some(on(accent));
            s.totals = Some(top(bold, line(BorderStyle::Double, accent)));
            s.rows[0] = Some(fill(tint(0.799_98)));
            s.cols[0] = Some(fill(tint(0.799_98)));
        }
        ("Medium", 8..=14) => {
            let b = thin(lt);
            let thick = line(BorderStyle::Thick, lt);
            s.whole = Some(Part { fill: Some(tint(0.799_98)), borders: [b; 6], ..Default::default() });
            s.header = Some(bottom(on(accent), thick));
            s.totals = Some(top(on(accent), thick));
            s.first_col = Some(on(accent));
            s.last_col = Some(on(accent));
            s.rows[0] = Some(fill(tint(0.599_99)));
            s.cols[0] = Some(fill(tint(0.599_99)));
        }
        ("Medium", 15..=21) => {
            let b = line(BorderStyle::Medium, dk);
            let t = if n == 15 { thin(dk) } else { no };
            s.whole = Some(Part { borders: [t, t, b, b, t, t], ..Default::default() });
            s.header = Some(bottom(on(accent), b));
            s.totals = Some(top(Part::default(), line(BorderStyle::Double, dk)));
            s.first_col = Some(on(accent));
            s.last_col = Some(on(accent));
            let grey = apply_tint(lt, -0.149_98);
            s.rows[0] = Some(fill(grey));
            s.cols[0] = Some(fill(grey));
        }
        ("Medium", _) => {
            let b = thin(if k == 0 { dk } else { apply_tint(accent, 0.399_97) });
            s.whole = Some(Part { fill: Some(tint(0.799_98)), borders: [b; 6], ..Default::default() });
            s.header = Some(bold);
            s.totals = Some(top(bold, line(BorderStyle::Medium, accent)));
            s.rows[0] = Some(fill(tint(0.599_99)));
            s.cols[0] = Some(fill(tint(0.599_99)));
        }
        (_, 1..=7) => {
            let body = if k == 0 { apply_tint(dk, 0.449_99) } else { accent };
            let deep = if k == 0 { apply_tint(dk, 0.249_98) } else { apply_tint(accent, -0.249_98) };
            let b = line(BorderStyle::Medium, lt);
            s.whole = Some(Part { fill: Some(body), font_color: Some(lt), ..Default::default() });
            s.header = Some(bottom(on(dk), b));
            s.totals = Some(top(on(if k == 0 { apply_tint(dk, 0.149_99) } else { apply_tint(accent, -0.499_98) }), b));
            s.first_col = Some(on(deep));
            s.last_col = Some(on(deep));
            s.rows[0] = Some(fill(deep));
            s.cols[0] = Some(fill(deep));
        }
        _ => {
            let (head, body) = match n {
                8 => (dk, None),
                9 => (theme[5], Some(theme[4])),
                10 => (theme[7], Some(theme[6])),
                _ => (theme[9], Some(theme[8])),
            };
            let shade = |t: f64| body.map(|b| apply_tint(b, t)).unwrap_or_else(|| apply_tint(lt, if t > 0.7 { -0.149_98 } else { -0.349_98 }));
            s.whole = Some(Part { fill: Some(shade(0.799_98)), ..Default::default() });
            s.header = Some(on(head));
            s.totals = Some(top(bold, line(BorderStyle::Double, dk)));
            s.rows[0] = Some(fill(shade(0.599_99)));
            s.cols[0] = Some(fill(shade(0.599_99)));
        }
    }
    Some(s)
}

/// Every built-in style, as the gallery lists them.
pub fn builtin_names() -> Vec<String> {
    [("Light", 21), ("Medium", 28), ("Dark", 11)].iter().flat_map(|(f, n)| (1..=*n).map(move |i| format!("TableStyle{}{}", f, i))).collect()
}

pub fn style(wb: &Workbook, name: &str) -> Option<TableStyle> {
    wb.table_styles.iter().find(|s| s.name == name).cloned().or_else(|| builtin(name, wb.theme_colours()))
}

/// The looks tables give the cells of one sheet, ready for asking about many of them.
pub struct Looks<'a> {
    tables: Vec<(&'a Table, TableStyle)>,
    /// Rows that don't show, in order: stripes go by the rows that do.
    hidden: Vec<u32>,
}

impl<'a> Looks<'a> {
    pub fn new(wb: &'a Workbook, si: usize) -> Looks<'a> {
        let sh = &wb.sheets[si];
        let tables: Vec<_> = sh.tables.iter().filter_map(|t| Some((t, style(wb, t.style.as_deref()?)?))).collect();
        let mut hidden = vec![];
        if !tables.is_empty() {
            hidden = sh.hidden_rows.union(&sh.filtered_rows).copied().collect();
            hidden.sort_unstable();
        }
        Looks { tables, hidden }
    }

    pub fn is_empty(&self) -> bool {
        self.tables.is_empty()
    }

    pub fn covers(&self, r: u32, c: u32) -> bool {
        self.tables.iter().any(|t| t.0.range.contains(r, c))
    }

    /// What a table's style gives a cell: left, right, top and bottom borders in the first four.
    fn at(&self, r: u32, c: u32) -> Option<Part> {
        let (t, s) = self.tables.iter().find(|t| t.0.range.contains(r, c))?;
        let (g, d) = (t.range, t.data());
        let mut out = Part::default();
        let mut put = |p: &Option<Part>, area: Range| {
            let Some(p) = p else { return };
            out.fill = p.fill.or(out.fill);
            out.font_color = p.font_color.or(out.font_color);
            out.bold |= p.bold;
            out.italic |= p.italic;
            let b = &p.borders;
            for (i, x) in [if c == area.c1 { b[0] } else { b[4] }, if c == area.c2 { b[1] } else { b[4] }, if r == area.r1 { b[2] } else { b[5] }, if r == area.r2 { b[3] } else { b[5] }].into_iter().enumerate() {
                if x.style != BorderStyle::None {
                    out.borders[i] = x;
                }
            }
        };
        put(&s.whole, g);
        let in_data = r >= d.r1 && r <= d.r2;
        let stripe = |sizes: [u32; 2], i: u32| {
            let (a, b) = (sizes[0].max(1), sizes[1].max(1));
            (i % (a + b) >= a) as usize
        };
        let size = |p: &[Option<Part>; 2]| [p[0].map_or(1, |p| p.size), p[1].map_or(1, |p| p.size)];
        if t.col_stripes && in_data {
            let k = stripe(size(&s.cols), c - g.c1);
            put(&s.cols[k], Range { r1: d.r1, r2: d.r2, c1: c, c2: c });
        }
        if t.row_stripes && in_data {
            let skipped = self.hidden.partition_point(|h| *h < r) - self.hidden.partition_point(|h| *h < d.r1);
            let k = stripe(size(&s.rows), r - d.r1 - skipped as u32);
            put(&s.rows[k], Range { r1: r, r2: r, ..g });
        }
        if t.last_col && c == g.c2 {
            put(&s.last_col, Range { r1: g.r1, r2: g.r2, c1: c, c2: c });
        }
        if t.first_col && c == g.c1 {
            put(&s.first_col, Range { r1: g.r1, r2: g.r2, c1: c, c2: c });
        }
        if t.header && r == g.r1 {
            put(&s.header, Range { r1: r, r2: r, ..g });
        }
        if t.totals && r == g.r2 {
            put(&s.totals, Range { r1: r, r2: r, ..g });
        }
        Some(out)
    }

    /// A cell's own format with its table's beneath it, as it shows.
    pub fn style<'s>(&self, r: u32, c: u32, own: &'s Style) -> Cow<'s, Style> {
        if self.tables.is_empty() {
            return Cow::Borrowed(own);
        }
        let Some(p) = self.at(r, c).filter(|p| *p != Part::default()) else { return Cow::Borrowed(own) };
        let mut s = own.clone();
        // (a cell with a fill of its own has the text colour that goes with it)
        s.font_color = own.font_color.or(if own.fill.is_some() { None } else { p.font_color });
        s.fill = own.fill.or(p.fill);
        s.bold |= p.bold;
        s.italic |= p.italic;
        for (b, n) in [&mut s.left, &mut s.right, &mut s.top, &mut s.bottom].into_iter().zip(p.borders) {
            if b.style == BorderStyle::None {
                *b = n;
            }
        }
        Cow::Owned(s)
    }
}

