//! Spreadsheet commands: clipboard & paste special, sort, filter, remove duplicates,
//! text to columns, insert/delete rows & columns, grouping, fill, find/replace.

use crate::address::{MAX_COLS, MAX_ROWS, Range};
use crate::formula::refs::{self, Axis};
use crate::value::{Value, compare_values};
use crate::workbook::*;
use std::collections::{BTreeMap, HashMap, HashSet};
use std::sync::Arc;

// ---------------------------------------------------------------------------
// Clipboard
// ---------------------------------------------------------------------------

#[derive(Clone, Debug)]
pub struct Clip {
    pub src_sheet: usize,
    pub range: Range,
    pub cells: Vec<Option<Cell>>,
    pub col_widths: Vec<Option<f32>>,
    pub cut: bool,
    pub text: String,
    /// The cells selected, when `range` is only the part of whole rows or columns in use.
    pub full: Range,
    /// validation, conditional formatting, notes and merged areas
    pub extras: crate::carry::Extras,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum PasteWhat {
    All,
    Formulas,
    Values,
    Formats,
    ValuesAndNumberFormats,
    /// values with all of the source formatting (Excel's "Values & Source Formatting")
    ValuesAndFormats,
    AllExceptBorders,
    ColumnWidths,
    Negative,
    Validation,
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum PasteOp {
    None,
    Add,
    Subtract,
    Multiply,
    Divide,
}

#[derive(Clone, Copy, Debug)]
pub struct PasteOpts {
    pub what: PasteWhat,
    pub op: PasteOp,
    pub skip_blanks: bool,
    pub transpose: bool,
}

impl Default for PasteOpts {
    fn default() -> Self {
        PasteOpts { what: PasteWhat::All, op: PasteOp::None, skip_blanks: false, transpose: false }
    }
}

impl Clip {
    /// The cells copied are now further down or along.
    pub fn moved_by(&mut self, rows: u32, cols: u32) {
        for g in [&mut self.range, &mut self.full] {
            g.r1 += rows;
            g.r2 = (g.r2 + rows).min(MAX_ROWS - 1);
            g.c1 += cols;
            g.c2 = (g.c2 + cols).min(MAX_COLS - 1);
        }
        self.extras.moved_by(rows, cols);
    }
}

pub fn copy(wb: &Workbook, sheet: usize, range: Range, cut: bool) -> Clip {
    let sh = &wb.sheets[sheet];
    let full_range = range;
    // clamp whole-row/column selections to the used area
    let (ur, uc) = sh.used_extent();
    let big = range.rows() as u64 * range.cols() as u64 > 2_000_000;
    let mut r = range;
    if big || range.is_full_cols() {
        r.r2 = range.r2.min(ur.max(range.r1 + 1) - 1).max(range.r1);
    }
    if big || range.is_full_rows() {
        r.c2 = range.c2.min(uc.max(range.c1 + 1) - 1).max(range.c1);
    }
    let mut cells = Vec::with_capacity((r.rows() * r.cols()) as usize);
    let mut text = String::new();
    let mut taken = vec![];
    for rr in r.r1..=r.r2 {
        if sh.row_hidden(rr) && !cut {
            // Excel copies hidden rows too, except filtered ones
            if sh.filtered_rows.contains(&rr) {
                continue;
            }
        }
        taken.push(rr);
        let mut line = Vec::new();
        for cc in r.c1..=r.c2 {
            let mut cell = sh.get(rr, cc).cloned();
            if cell.is_none() && sh.is_spill_target(rr, cc) {
                cell = Some(Cell { value: sh.value(rr, cc), style: sh.style_id(rr, cc), ..Default::default() });
            }
            if let Some(c) = cell.as_mut() {
                if c.style == 0 {
                    c.style = sh.style_id(rr, cc);
                }
                // a formula that protection hides is copied as its value
                if crate::protect::formula_hidden(wb, sheet, rr, cc) {
                    c.formula = None;
                    c.ast = None;
                }
            }
            cells.push(cell);
            line.push(wb.display(sheet, rr, cc).text);
        }
        text.push_str(&line.join("\t"));
        text.push('\n');
    }
    let rows = cells.len() as u32 / r.cols();
    let range = Range::new(r.r1, r.c1, r.r1 + rows.max(1) - 1, r.c2);
    let col_widths = (r.c1..=r.c2).map(|c| sh.col_widths.get(&c).copied()).collect();
    let gaps = taken.len() as u32 != r.rows();
    let full = if gaps { Range { c2: full_range.c2, ..range } } else { full_range };
    let extras = crate::carry::take(sh, if gaps { Range { r2: r.r2, ..full_range } } else { full }, gaps.then_some(&taken));
    Clip { src_sheet: sheet, range, cells, col_widths, cut, text, full, extras }
}

fn apply_op(op: PasteOp, old: &Value, new: &Value) -> Value {
    use crate::formula::parser::BinOp;
    let bop = match op {
        PasteOp::None => return new.clone(),
        PasteOp::Add => BinOp::Add,
        PasteOp::Subtract => BinOp::Sub,
        PasteOp::Multiply => BinOp::Mul,
        PasteOp::Divide => BinOp::Div,
    };
    match (old, new) {
        (Value::Text(_), _) | (_, Value::Text(_)) => new.clone(),
        _ => crate::formula::eval::binop(bop, old, new),
    }
}

/// Paste a clip at `dest` (top-left). Returns the pasted range.
pub fn paste(wb: &mut Workbook, clip: &Clip, dest_sheet: usize, dest: Range, opts: PasteOpts) -> Range {
    let (cr, cc) = (clip.range.rows(), clip.range.cols());
    let (pr, pc) = if opts.transpose { (cc, cr) } else { (cr, cc) };
    // the size of what was selected, which may be whole rows or columns
    let (sr, sc) = if opts.transpose { (clip.full.cols(), clip.full.rows()) } else { (clip.full.rows(), clip.full.cols()) };
    // tile when destination selection is an exact multiple
    let (tr, tc) = if dest.rows() % sr == 0 && dest.cols() % sc == 0 && (dest.rows() > sr || dest.cols() > sc) && !clip.cut {
        (dest.rows() / sr, dest.cols() / sc)
    } else {
        (1, 1)
    };
    let out = Range::new(dest.r1, dest.c1, (dest.r1 + sr * (tr - 1) + pr - 1).min(MAX_ROWS - 1), (dest.c1 + sc * (tc - 1) + pc - 1).min(MAX_COLS - 1));
    let all = Range::new(dest.r1, dest.c1, (dest.r1 + sr * tr - 1).min(MAX_ROWS - 1), (dest.c1 + sc * tc - 1).min(MAX_COLS - 1));
    let src_sheet_name = wb.sheets[clip.src_sheet].name.clone();
    if clip.cut && opts.what == PasteWhat::All {
        // tables wholly inside go along
        let src = std::mem::take(&mut wb.sheets[clip.src_sheet].tables);
        let (go, stay): (Vec<_>, Vec<_>) = src.into_iter().partition(|t| clip.range.contains(t.range.r1, t.range.c1) && clip.range.contains(t.range.r2, t.range.c2));
        wb.sheets[clip.src_sheet].tables = stay;
        for mut t in go {
            t.shift(dest.r1 as i64 - clip.range.r1 as i64, dest.c1 as i64 - clip.range.c1 as i64);
            wb.sheets[dest_sheet].tables.push(t);
        }
        // clear source first (handles overlapping moves)
        let sh = &mut wb.sheets[clip.src_sheet];
        for r in clip.range.r1..=clip.range.r2 {
            for c in clip.range.c1..=clip.range.c2 {
                sh.cells.remove(&(r, c));
            }
        }
        crate::carry::clear(sh, clip.full);
    }
    let origin = (dest.r1, dest.c1);
    if opts.what == PasteWhat::Validation {
        crate::carry::put(wb, dest_sheet, all, origin, (sr, sc), &clip.extras, crate::carry::Which::Validation, opts.transpose, None);
        return out;
    }
    if opts.what == PasteWhat::ColumnWidths {
        for j in 0..pc {
            if let Some(Some(w)) = clip.col_widths.get(j as usize) {
                wb.sheets[dest_sheet].col_widths.insert(dest.c1 + j, *w);
            }
        }
        return out;
    }
    for ti in 0..tr {
        for tj in 0..tc {
            for i in 0..cr {
                for j in 0..cc {
                    let src = &clip.cells[(i * cc + j) as usize];
                    let (oi, oj) = if opts.transpose { (j, i) } else { (i, j) };
                    let r = dest.r1 + ti * sr + oi;
                    let c = dest.c1 + tj * sc + oj;
                    if r >= MAX_ROWS || c >= MAX_COLS {
                        continue;
                    }
                    let blank = src.as_ref().map(|s| s.is_blank()).unwrap_or(true);
                    if opts.skip_blanks && blank {
                        continue;
                    }
                    let dr = r as i64 - (clip.range.r1 + i) as i64;
                    let dc = c as i64 - (clip.range.c1 + j) as i64;
                    let src_cell = src.clone().unwrap_or_default();
                    let existing = wb.sheets[dest_sheet].get(r, c).cloned().unwrap_or_default();
                    let mut new = existing.clone();
                    match opts.what {
                        PasteWhat::All | PasteWhat::AllExceptBorders | PasteWhat::Formulas => {
                            if let Some(f) = &src_cell.formula {
                                let nf = if clip.cut { f.clone() } else { refs::shift_formula(f, dr, dc) };
                                new.formula = Some(nf);
                                new.value = Value::Empty;
                            } else {
                                new.formula = None;
                                new.value = apply_op(opts.op, &existing.value, &src_cell.value);
                            }
                            if opts.what != PasteWhat::Formulas {
                                let mut st = wb.style(src_cell.style).clone();
                                if opts.what == PasteWhat::AllExceptBorders {
                                    let cur = wb.style(existing.style).clone();
                                    st.left = cur.left;
                                    st.right = cur.right;
                                    st.top = cur.top;
                                    st.bottom = cur.bottom;
                                }
                                new.style = wb.intern_style(st);
                            }
                        }
                        PasteWhat::Values | PasteWhat::ValuesAndNumberFormats | PasteWhat::ValuesAndFormats => {
                            new.formula = None;
                            new.value = apply_op(opts.op, &existing.value, &src_cell.value);
                            if opts.what == PasteWhat::ValuesAndFormats {
                                new.style = src_cell.style;
                            }
                            if opts.what == PasteWhat::ValuesAndNumberFormats {
                                let mut st = wb.style(existing.style).clone();
                                st.num_fmt = wb.style(src_cell.style).num_fmt.clone();
                                new.style = wb.intern_style(st);
                            }
                        }
                        PasteWhat::Negative => {
                            new.formula = None;
                            new.value = match &src_cell.value {
                                Value::Number(n) => Value::Number(if *n == 0.0 { 0.0 } else { -n }),
                                v => v.clone(),
                            };
                            let mut st = wb.style(existing.style).clone();
                            let sfmt = &wb.style(src_cell.style).num_fmt;
                            if st.num_fmt.eq_ignore_ascii_case("general") {
                                st.num_fmt = sfmt.clone();
                            }
                            new.style = wb.intern_style(st);
                        }
                        PasteWhat::Formats => {
                            new.style = src_cell.style;
                        }
                        PasteWhat::ColumnWidths | PasteWhat::Validation => {}
                    }
                    new.ast = new.formula.as_ref().and_then(|f| crate::formula::parse(f).ok().map(Arc::new));
                    let sh = &mut wb.sheets[dest_sheet];
                    if new.is_blank() && new.style == 0 {
                        sh.cells.remove(&(r, c));
                    } else {
                        sh.cells.insert((r, c), new);
                    }
                }
            }
        }
    }
    if clip.cut && opts.what == PasteWhat::All {
        // re-point references to the moved block
        let dest_name = wb.sheets[dest_sheet].name.clone();
        let (dr, dc) = (dest.r1 as i64 - clip.range.r1 as i64, dest.c1 as i64 - clip.range.c1 as i64);
        let moved = clip.range;
        crate::names::rewrite(wb, true, &|f| {
            crate::formula::parser::rewrite_refs(f, |rt| {
                let mut n = rt.clone();
                if rt.sheet.as_deref().is_some_and(|s| s.eq_ignore_ascii_case(&src_sheet_name)) && !rt.invalid && moved.contains(rt.r1, rt.c1) && moved.contains(rt.r2, rt.c2) {
                    let m = |v: u32, d: i64| (v as i64 + d) as u32;
                    (n.r1, n.r2, n.c1, n.c2) = (m(rt.r1, dr), m(rt.r2, dr), m(rt.c1, dc), m(rt.c2, dc));
                    n.sheet = Some(dest_name.clone());
                }
                n
            })
        });
        wb.rewrite_rules(&|own, f| {
            crate::formula::parser::rewrite_refs(f, |rt| {
                let mut n = rt.clone();
                // (only fixed references: the others follow the cells the rule is on)
                if rt.sheet.as_deref().unwrap_or(own).eq_ignore_ascii_case(&src_sheet_name) && rt.abs == [true; 4] && !rt.invalid && moved.contains(rt.r1, rt.c1) && moved.contains(rt.r2, rt.c2) {
                    let m = |v: u32, d: i64| (v as i64 + d) as u32;
                    (n.r1, n.r2, n.c1, n.c2) = (m(rt.r1, dr), m(rt.r2, dr), m(rt.c1, dc), m(rt.c2, dc));
                    if rt.sheet.is_some() || dest_sheet != clip.src_sheet {
                        n.sheet = Some(dest_name.clone());
                    }
                }
                n
            })
        });
        for si in 0..wb.sheets.len() {
            let own = wb.sheets[si].name.clone();
            let keys: Vec<(u32, u32)> = wb.sheets[si].cells.iter().filter(|(_, c)| c.formula.is_some()).map(|(k, _)| *k).collect();
            for k in keys {
                let f = wb.sheets[si].cells.get(&k).unwrap().formula.clone().unwrap();
                let nf = crate::formula::parser::rewrite_refs(&f, |rt| {
                    let sheet = rt.sheet.clone().unwrap_or(own.clone());
                    let mut n = rt.clone();
                    if sheet.eq_ignore_ascii_case(&src_sheet_name) && !rt.invalid && moved.contains(rt.r1, rt.c1) && moved.contains(rt.r2, rt.c2) {
                        n.r1 = (rt.r1 as i64 + dr) as u32;
                        n.r2 = (rt.r2 as i64 + dr) as u32;
                        n.c1 = (rt.c1 as i64 + dc) as u32;
                        n.c2 = (rt.c2 as i64 + dc) as u32;
                        if !dest_name.eq_ignore_ascii_case(&own) {
                            n.sheet = Some(dest_name.clone());
                        } else if rt.sheet.is_some() {
                            n.sheet = Some(dest_name.clone());
                        }
                    }
                    n
                });
                if nf != f {
                    wb.set_cell_formula(si, k.0, k.1, Some(nf), Value::Empty);
                }
            }
        }
    }
    let which = match opts.what {
        PasteWhat::All | PasteWhat::AllExceptBorders => Some(crate::carry::Which::All),
        PasteWhat::Formats | PasteWhat::ValuesAndFormats => Some(crate::carry::Which::Formats),
        _ => None,
    };
    if let Some(w) = which {
        let from = (clip.cut && opts.what == PasteWhat::All).then_some(crate::carry::Move { from: clip.full, from_sheet: &src_sheet_name });
        crate::carry::put(wb, dest_sheet, all, origin, (sr, sc), &clip.extras, w, opts.transpose, from);
    }
    out
}

/// A rule's formulas are written for its first cell. If that's about to be deleted, they're put as
/// the first cell that stays would have them.
fn reanchor_rules(sh: &mut Sheet, axis: Axis, at: u32, n: u32) {
    let first_left = |ranges: &[Range]| {
        ranges.iter().find_map(|g| {
            let (a, b) = if axis == Axis::Rows { (g.r1, g.r2) } else { (g.c1, g.c2) };
            let a = if (at..at + n).contains(&a) { at + n } else { a };
            (a <= b).then(|| if axis == Axis::Rows { (a, g.c1) } else { (g.r1, a) })
        })
    };
    let shifted = |f: &mut String, was: Range, now: (u32, u32)| {
        if let Some(x) = f.strip_prefix('=') {
            *f = format!("={}", refs::shift_formula(x, now.0 as i64 - was.r1 as i64, now.1 as i64 - was.c1 as i64));
        }
    };
    for v in &mut sh.validations {
        if let (Some(was), Some(now)) = (v.ranges.first().copied(), first_left(&v.ranges)) {
            shifted(&mut v.f1, was, now);
            shifted(&mut v.f2, was, now);
        }
    }
    for cf in &mut sh.cond_formats {
        let was = cf.range;
        if let Some(now) = first_left(&[was]) {
            cf.rule.map_formulas(&|x| refs::shift_formula(x, now.0 as i64 - was.r1 as i64, now.1 as i64 - was.c1 as i64));
        }
    }
}

/// Paste plain text (from another application): tab-separated rows.
pub fn paste_text(wb: &mut Workbook, sheet: usize, r0: u32, c0: u32, text: &str) -> Range {
    let grid: Vec<Vec<crate::htmlclip::PastedCell>> =
        crate::htmlclip::parse_tsv(text).into_iter().map(|r| r.into_iter().map(|t| crate::htmlclip::PastedCell { text: t, ..Default::default() }).collect()).collect();
    paste_grid(wb, sheet, r0, c0, &grid)
}

/// Puts a grid of pasted cells (from text or an HTML table) on the sheet, reading numbers,
/// dates and formulas as typing them would. Bold and italic carry over, and a cell with a line
/// break wraps.
pub fn paste_grid(wb: &mut Workbook, sheet: usize, r0: u32, c0: u32, grid: &[Vec<crate::htmlclip::PastedCell>]) -> Range {
    let mut max_c = 0;
    for (i, row) in grid.iter().enumerate() {
        for (j, cell) in row.iter().enumerate() {
            let (r, c) = (r0 + i as u32, c0 + j as u32);
            if r >= MAX_ROWS || c >= MAX_COLS {
                continue;
            }
            let t = cell.text.trim_end_matches([' ', '\r']);
            wb.set_input(sheet, r, c, t);
            if cell.bold || cell.italic || t.contains('\n') {
                let (b, it, w) = (cell.bold, cell.italic, t.contains('\n'));
                modify_style(wb, sheet, Range::cell(r, c), |s| {
                    s.bold |= b;
                    s.italic |= it;
                    s.wrap |= w;
                });
            }
            max_c = max_c.max(j as u32);
        }
    }
    let n_rows = grid.len().max(1) as u32;
    Range::new(r0, c0, (r0 + n_rows - 1).min(MAX_ROWS - 1), (c0 + max_c).min(MAX_COLS - 1))
}

// ---------------------------------------------------------------------------
// Basic edits
// ---------------------------------------------------------------------------

pub fn clear_contents(wb: &mut Workbook, sheet: usize, r: Range) {
    let sh = &mut wb.sheets[sheet];
    let keys: Vec<(u32, u32)> = cells_in(sh, r);
    for k in keys {
        if let Some(c) = sh.cells.get_mut(&k) {
            c.value = Value::Empty;
            c.formula = None;
            c.ast = None;
            if c.style == 0 {
                sh.cells.remove(&k);
            }
        }
    }
}

pub fn clear_formats(wb: &mut Workbook, sheet: usize, r: Range) {
    let sh = &mut wb.sheets[sheet];
    for k in cells_in(sh, r) {
        if let Some(c) = sh.cells.get_mut(&k) {
            c.style = 0;
            if c.is_blank() {
                sh.cells.remove(&k);
            }
        }
    }
    if r.is_full_cols() {
        for c in r.c1..=r.c2 {
            sh.col_styles.remove(&c);
        }
    }
    if r.is_full_rows() {
        for rr in r.r1..=r.r2 {
            sh.row_styles.remove(&rr);
        }
    }
    sh.cond_formats.retain(|cf| !(r.contains(cf.range.r1, cf.range.c1) && r.contains(cf.range.r2, cf.range.c2)));
}

pub fn cells_in(sh: &Sheet, r: Range) -> Vec<(u32, u32)> {
    let mut v = Vec::new();
    if (r.rows() as u64) * (r.cols() as u64) > sh.cells.len() as u64 * 4 {
        for (k, _) in sh.cells.iter() {
            if r.contains(k.0, k.1) {
                v.push(*k);
            }
        }
    } else {
        for rr in r.r1..=r.r2 {
            for (k, _) in sh.row_cells(rr, r.c1, r.c2) {
                v.push(*k);
            }
        }
    }
    v
}

/// Apply a style modification to every cell in range (whole rows/cols use row/col styles).
pub fn modify_style(wb: &mut Workbook, sheet: usize, r: Range, f: impl Fn(&mut Style)) {
    let mut cache: HashMap<u32, u32> = HashMap::new();
    let mut map = |wb: &mut Workbook, sid: u32| -> u32 {
        if let Some(n) = cache.get(&sid) {
            return *n;
        }
        let mut st = wb.style(sid).clone();
        f(&mut st);
        let n = wb.intern_style(st);
        cache.insert(sid, n);
        n
    };
    if r.is_full_cols() || r.is_full_rows() {
        let existing = cells_in(&wb.sheets[sheet], r);
        if r.is_full_cols() {
            for c in r.c1..=r.c2 {
                let cur = *wb.sheets[sheet].col_styles.get(&c).unwrap_or(&0);
                let n = map(wb, cur);
                wb.sheets[sheet].col_styles.insert(c, n);
            }
        }
        if r.is_full_rows() {
            for rr in r.r1..=r.r2 {
                let cur = *wb.sheets[sheet].row_styles.get(&rr).unwrap_or(&0);
                let n = map(wb, cur);
                wb.sheets[sheet].row_styles.insert(rr, n);
            }
        }
        for k in existing {
            let cur = wb.sheets[sheet].cells.get(&k).unwrap().style;
            if cur != 0 {
                let n = map(wb, cur);
                wb.sheets[sheet].cells.get_mut(&k).unwrap().style = n;
            }
        }
        return;
    }
    for rr in r.r1..=r.r2 {
        for cc in r.c1..=r.c2 {
            let cur = wb.sheets[sheet].style_id(rr, cc);
            let n = map(wb, cur);
            wb.sheets[sheet].cell_mut(rr, cc).style = n;
        }
    }
}

/// Outline border around a range (Excel "Outside Borders" / "Thick Box Border").
pub fn set_borders(wb: &mut Workbook, sheet: usize, r: Range, which: &str, style: BorderStyle, color: u32) {
    let b = Border { style, color };
    let none = Border::default();
    let r = Range::new(r.r1, r.c1, r.r2.min(r.r1 + 100_000), r.c2.min(r.c1 + 1000));
    for rr in r.r1..=r.r2 {
        for cc in r.c1..=r.c2 {
            let (top, bottom, left, right) = (rr == r.r1, rr == r.r2, cc == r.c1, cc == r.c2);
            modify_style(wb, sheet, Range::cell(rr, cc), |s| match which {
                "all" => {
                    s.left = b;
                    s.right = b;
                    s.top = b;
                    s.bottom = b;
                }
                "outside" => {
                    if top {
                        s.top = b;
                    }
                    if bottom {
                        s.bottom = b;
                    }
                    if left {
                        s.left = b;
                    }
                    if right {
                        s.right = b;
                    }
                }
                "inside" => {
                    if !top {
                        s.top = b;
                    }
                    if !bottom {
                        s.bottom = b;
                    }
                    if !left {
                        s.left = b;
                    }
                    if !right {
                        s.right = b;
                    }
                }
                "top" if top => s.top = b,
                "bottom" if bottom => s.bottom = b,
                "left" if left => s.left = b,
                "right" if right => s.right = b,
                "bottom_double" if bottom => s.bottom = Border { style: BorderStyle::Double, color },
                "top_bottom" => {
                    if top {
                        s.top = b;
                    }
                    if bottom {
                        s.bottom = b;
                    }
                }
                "top_double_bottom" => {
                    if top {
                        s.top = Border { style: BorderStyle::Thin, color };
                    }
                    if bottom {
                        s.bottom = Border { style: BorderStyle::Double, color };
                    }
                }
                "none" => {
                    s.left = none;
                    s.right = none;
                    s.top = none;
                    s.bottom = none;
                }
                _ => {}
            });
        }
    }
}

/// Ctrl+D / Ctrl+R
pub fn fill(wb: &mut Workbook, sheet: usize, r: Range, down: bool) {
    let r = Range::new(r.r1, r.c1, r.r2.min(r.r1 + 1_000_000), r.c2.min(r.c1 + 16_384));
    crate::carry::spread(wb, sheet, if down { Range { r2: r.r1, ..r } } else { Range { c2: r.c1, ..r } }, r);
    if down {
        let src_r = r.r1;
        for c in r.c1..=r.c2 {
            let src = wb.sheets[sheet].get(src_r, c).cloned();
            for rr in r.r1 + 1..=r.r2 {
                put_shifted(wb, sheet, &src, rr, c, (rr - src_r) as i64, 0);
            }
        }
    } else {
        let src_c = r.c1;
        for rr in r.r1..=r.r2 {
            let src = wb.sheets[sheet].get(rr, src_c).cloned();
            for c in r.c1 + 1..=r.c2 {
                put_shifted(wb, sheet, &src, rr, c, 0, (c - src_c) as i64);
            }
        }
    }
}

fn put_shifted(wb: &mut Workbook, sheet: usize, src: &Option<Cell>, r: u32, c: u32, dr: i64, dc: i64) {
    let sh = &mut wb.sheets[sheet];
    match src {
        None => {
            sh.cells.remove(&(r, c));
        }
        Some(s) => {
            let mut n = s.clone();
            if let Some(f) = &s.formula {
                let nf = refs::shift_formula(f, dr, dc);
                n.ast = crate::formula::parse(&nf).ok().map(Arc::new);
                n.formula = Some(nf);
            }
            sh.cells.insert((r, c), n);
        }
    }
}

/// Ctrl+Enter: put the same input into every selected cell (formulas shift relatively).
pub fn fill_input(wb: &mut Workbook, sheet: usize, r: Range, input: &str, anchor: (u32, u32)) {
    let r = Range::new(r.r1, r.c1, r.r2.min(r.r1 + 100_000), r.c2.min(r.c1 + 1000));
    for rr in r.r1..=r.r2 {
        for cc in r.c1..=r.c2 {
            if let Some(f) = input.strip_prefix('=') {
                let nf = refs::shift_formula(f, rr as i64 - anchor.0 as i64, cc as i64 - anchor.1 as i64);
                wb.set_input(sheet, rr, cc, &format!("={}", nf));
            } else {
                wb.set_input(sheet, rr, cc, input);
            }
        }
    }
}

// ---------------------------------------------------------------------------
// Sorting
// ---------------------------------------------------------------------------

#[derive(Clone, Debug)]
pub struct SortKey {
    pub col: u32,
    pub ascending: bool,
}

pub fn sort_range(wb: &mut Workbook, sheet: usize, range: Range, keys: &[SortKey], has_header: bool) {
    let start = if has_header { range.r1 + 1 } else { range.r1 };
    if start > range.r2 {
        return;
    }
    let sh = &wb.sheets[sheet];
    // only sort rows up to the last data row
    let (ur, _) = sh.used_extent();
    let end = range.r2.min(ur.saturating_sub(1)).max(start);
    let rows: Vec<u32> = (start..=end).filter(|r| !sh.row_hidden(*r)).collect();
    let mut order = rows.clone();
    order.sort_by(|a, b| {
        for k in keys {
            let va = sh.value(*a, k.col);
            let vb = sh.value(*b, k.col);
            let o = match (va.is_empty(), vb.is_empty()) {
                (true, true) => std::cmp::Ordering::Equal,
                (true, false) => std::cmp::Ordering::Greater, // blanks always last
                (false, true) => std::cmp::Ordering::Less,
                _ => {
                    let o = compare_values(&va, &vb);
                    if k.ascending { o } else { o.reverse() }
                }
            };
            if o != std::cmp::Ordering::Equal {
                return o;
            }
        }
        std::cmp::Ordering::Equal
    });
    // gather row contents
    let mut contents: HashMap<u32, Vec<(u32, Cell)>> = HashMap::new();
    for &r in &rows {
        let v: Vec<(u32, Cell)> = sh.row_cells(r, range.c1, range.c2).map(|((_, c), cell)| (*c, cell.clone())).collect();
        contents.insert(r, v);
    }
    let sh = &mut wb.sheets[sheet];
    for &r in &rows {
        for c in range.c1..=range.c2 {
            sh.cells.remove(&(r, c));
        }
    }
    for (i, &dest) in rows.iter().enumerate() {
        let src = order[i];
        for (c, cell) in contents.remove(&src).unwrap_or_default() {
            let mut cell = cell;
            if let Some(f) = &cell.formula {
                let nf = refs::shift_formula(f, dest as i64 - src as i64, 0);
                cell.ast = crate::formula::parse(&nf).ok().map(Arc::new);
                cell.formula = Some(nf);
            }
            sh.cells.insert((dest, c), cell);
        }
    }
}

/// Region to sort/filter for a selection: the selection itself if multi-cell, else current region.
pub fn data_region(sh: &Sheet, sel: Range) -> Range {
    if let Some(t) = sh.table_at(sel.r1, sel.c1).filter(|_| sel.rows() == 1 && sel.cols() == 1) {
        t.without_totals()
    } else if sel.rows() == 1 && sel.cols() == 1 {
        sh.current_region(sel.r1, sel.c1)
    } else if sel.is_full_cols() || sel.is_full_rows() {
        let (ur, uc) = sh.used_extent();
        Range::new(sel.r1, sel.c1, sel.r2.min(ur.max(1) - 1), sel.c2.min(uc.max(1) - 1))
    } else {
        sel
    }
}

/// Heuristic used by Excel: header if first row is text while second row has numbers/dates in some column,
/// or first row is bold.
pub fn guess_header(wb: &Workbook, sheet: usize, r: Range) -> bool {
    if r.rows() < 2 {
        return false;
    }
    let sh = &wb.sheets[sheet];
    if let Some(t) = sh.table_at(r.r1, r.c1) {
        return t.header && t.range.r1 == r.r1;
    }
    let mut text_first = 0;
    let mut differs = false;
    for c in r.c1..=r.c2 {
        let a = sh.value(r.r1, c);
        let b = sh.value(r.r1 + 1, c);
        if matches!(a, Value::Text(_)) {
            text_first += 1;
        }
        if matches!(a, Value::Text(_)) && !matches!(b, Value::Text(_) | Value::Empty) {
            differs = true;
        }
        if wb.style(sh.style_id(r.r1, c)).bold && !wb.style(sh.style_id(r.r1 + 1, c)).bold {
            differs = true;
        }
    }
    differs || (text_first as u32 == r.cols() && sh.filtered_rows.is_empty() && sh.autofilter.is_some())
}

// ---------------------------------------------------------------------------
// AutoFilter
// ---------------------------------------------------------------------------

pub fn toggle_autofilter(wb: &mut Workbook, sheet: usize, sel: Range) -> bool {
    let sh = &mut wb.sheets[sheet];
    // in a table, its own filter buttons
    if let Some(t) = sh.tables.iter_mut().find(|t| t.range.contains(sel.r1, sel.c1)) {
        let on = t.filter.is_none() && t.header;
        t.filter = on.then(|| AutoFilter { range: t.without_totals(), filters: HashMap::new() });
        apply_filters(wb, sheet);
        return on;
    }
    if sh.autofilter.is_some() {
        sh.autofilter = None;
        apply_filters(wb, sheet);
        return false;
    }
    let reg = data_region(sh, sel);
    sh.autofilter = Some(AutoFilter { range: reg, filters: HashMap::new() });
    true
}

pub fn filter_key(wb: &Workbook, sheet: usize, r: u32, c: u32) -> String {
    wb.display(sheet, r, c).text.trim().to_lowercase()
}

/// Whether a filter on column `c` lets row `r` show.
pub fn filter_passes(wb: &Workbook, sheet: usize, r: u32, c: u32, f: &ColFilter) -> bool {
    let is = |x: &(String, String)| custom_match(&x.0, &x.1, &wb.sheets[sheet].value(r, c), wb.display(sheet, r, c).text.trim());
    match f {
        ColFilter::Values(set) | ColFilter::Kept { keys: set, .. } => set.contains(&filter_key(wb, sheet, r, c)),
        ColFilter::Custom { op, value } => custom_match(op, value, &wb.sheets[sheet].value(r, c), wb.display(sheet, r, c).text.trim()),
        ColFilter::Both { and: true, first, second } => is(first) && is(second),
        ColFilter::Both { first, second, .. } => is(first) || is(second),
        ColFilter::Color { cell, color } => {
            let s = wb.style(wb.sheets[sheet].style_id(r, c));
            *color == if *cell { s.fill } else { s.font_color }
        }
    }
}

pub fn custom_match(op: &str, crit: &str, v: &Value, disp: &str) -> bool {
    let d = disp.to_lowercase();
    let cl = crit.to_lowercase();
    let num = crate::value::parse_number_text(crit).map(|x| x.0);
    let vn = v.as_number_opt();
    let wild = crate::formula::criteria::has_wildcards(&cl);
    match op {
        "equals" if wild => crate::formula::criteria::wildcard_match(&cl, &d),
        "does not equal" if wild => !crate::formula::criteria::wildcard_match(&cl, &d),
        "equals" => d == cl || (num.is_some() && vn == num),
        "does not equal" => !(d == cl || (num.is_some() && vn == num)),
        "contains" => d.contains(&cl),
        "does not contain" => !d.contains(&cl),
        "begins with" => d.starts_with(&cl),
        "ends with" => d.ends_with(&cl),
        "greater than" => matches!((vn, num), (Some(a), Some(b)) if a > b),
        "greater than or equal to" => matches!((vn, num), (Some(a), Some(b)) if a >= b),
        "less than" => matches!((vn, num), (Some(a), Some(b)) if a < b),
        "less than or equal to" => matches!((vn, num), (Some(a), Some(b)) if a <= b),
        _ => true,
    }
}

/// Hides the rows that the sheet's filters, its tables' included, don't let through.
pub fn apply_filters(wb: &mut Workbook, sheet: usize) {
    // the sheet's own filter takes in rows added below (as Excel does when reapplying)
    let sh = &wb.sheets[sheet];
    if let Some(mut range) = sh.autofilter.as_ref().map(|a| a.range) {
        let mut r = range.r2 + 1;
        while r < MAX_ROWS && (range.c1..=range.c2).any(|c| !sh.is_blank_at(r, c)) {
            range.r2 = r;
            r += 1;
        }
        if let Some(a) = wb.sheets[sheet].autofilter.as_mut() {
            a.range = range;
        }
    }
    let mut hidden = HashSet::new();
    for af in wb.sheets[sheet].filters().filter(|a| !a.filters.is_empty()) {
        for r in af.range.r1 + 1..=af.range.r2 {
            if !af.filters.iter().all(|(c, f)| filter_passes(wb, sheet, r, *c, f)) {
                hidden.insert(r);
            }
        }
    }
    // tables' slicers stay where they are, whatever rows go or come back above them
    let held: Vec<(usize, f32)> = wb.sheets[sheet].slicers.iter().enumerate().filter(|(_, s)| crate::slicer::table_of(wb, &s.cache).is_some_and(|t| t.0 == sheet)).map(|(i, s)| (i, (0..s.row).map(|r| wb.sheets[sheet].row_height(r)).sum::<f32>() + s.dy)).collect();
    let sh = &mut wb.sheets[sheet];
    if sh.filtered_rows == hidden {
        return;
    }
    sh.filtered_rows = hidden;
    for (i, mut y) in held {
        let mut r = 0;
        while r + 1 < MAX_ROWS && y >= sh.row_height(r) {
            y -= sh.row_height(r);
            r += 1;
        }
        (sh.slicers[i].row, sh.slicers[i].dy) = (r, y);
    }
}

/// Distinct display values of a filter column (lower-cased key, shown text), sorted.
/// `row` is that of the headings.
pub fn filter_values(wb: &Workbook, sheet: usize, row: u32, col: u32) -> Vec<(String, String)> {
    let Some(af) = wb.sheets[sheet].filter_button(row, col) else { return vec![] };
    let mut seen: BTreeMap<String, (Value, String)> = BTreeMap::new();
    let mut r2 = af.range.r2;
    let sh = &wb.sheets[sheet];
    let own = sh.autofilter.as_ref().is_some_and(|a| a.range == af.range);
    while own && r2 + 1 < MAX_ROWS && (af.range.c1..=af.range.c2).any(|c| !sh.is_blank_at(r2 + 1, c)) {
        r2 += 1;
    }
    for r in af.range.r1 + 1..=r2 {
        // values from other columns' filters only (Excel shows values visible under other filters)
        let hidden_by_other = af.filters.iter().any(|(c, f)| {
            *c != col
                && !filter_passes(wb, sheet, r, *c, f)
        });
        if hidden_by_other {
            continue;
        }
        let disp = wb.display(sheet, r, col).text.trim().to_string();
        seen.entry(disp.to_lowercase()).or_insert((sh.value(r, col), disp));
    }
    let mut v: Vec<(String, Value, String)> = seen.into_iter().map(|(k, (v, d))| (k, v, d)).collect();
    v.sort_by(|a, b| crate::formula::functions::sort_cmp(&a.1, &b.1));
    v.into_iter().map(|(k, _, d)| (k, if d.is_empty() { "(Blanks)".to_string() } else { d })).collect()
}

// ---------------------------------------------------------------------------
// Remove duplicates
// ---------------------------------------------------------------------------

pub fn remove_duplicates(wb: &mut Workbook, sheet: usize, range: Range, cols: &[u32], has_header: bool) -> (usize, usize) {
    let start = if has_header { range.r1 + 1 } else { range.r1 };
    let sh = &wb.sheets[sheet];
    let (ur, _) = sh.used_extent();
    let end = range.r2.min(ur.saturating_sub(1));
    if start > end {
        return (0, 0);
    }
    let mut seen = HashSet::new();
    let mut keep = Vec::new();
    let mut removed = 0;
    for r in start..=end {
        let key: Vec<String> = cols
            .iter()
            .map(|c| match sh.value(r, *c) {
                Value::Text(t) => format!("t:{}", t.to_lowercase()),
                Value::Number(n) => format!("n:{}", crate::value::round15(n)),
                v => format!("{:?}", v),
            })
            .collect();
        if seen.insert(key) {
            keep.push(r);
        } else {
            removed += 1;
        }
    }
    let mut rows: Vec<Vec<(u32, Cell)>> = Vec::new();
    for &r in &keep {
        rows.push(sh.row_cells(r, range.c1, range.c2).map(|((_, c), cell)| (*c, cell.clone())).collect());
    }
    let sh = &mut wb.sheets[sheet];
    for r in start..=end {
        for c in range.c1..=range.c2 {
            sh.cells.remove(&(r, c));
        }
    }
    for (i, row) in rows.into_iter().enumerate() {
        let dest = start + i as u32;
        let src = keep[i];
        for (c, mut cell) in row {
            if let Some(f) = &cell.formula {
                let nf = refs::shift_formula(f, dest as i64 - src as i64, 0);
                cell.ast = crate::formula::parse(&nf).ok().map(Arc::new);
                cell.formula = Some(nf);
            }
            sh.cells.insert((dest, c), cell);
        }
    }
    let result = (removed, keep.len());
    // a table gets shorter by the rows that went
    let sh = &wb.sheets[sheet];
    if let Some(k) = sh.tables.iter().position(|t| t.without_totals() == range && !t.totals) {
        let mut new = sh.tables[k].range;
        new.r2 = new.r2.saturating_sub(result.0 as u32);
        let _ = crate::tables::resize(wb, sheet, k, new);
    }
    result
}

// ---------------------------------------------------------------------------
// Text to columns
// ---------------------------------------------------------------------------

#[derive(Clone, Debug)]
pub enum SplitMode {
    Delimited { delims: Vec<char>, consecutive: bool, qualifier: Option<char> },
    Fixed { breaks: Vec<usize> },
}

pub fn split_line(s: &str, mode: &SplitMode) -> Vec<String> {
    match mode {
        SplitMode::Fixed { breaks } => {
            let ch: Vec<char> = s.chars().collect();
            let mut out = Vec::new();
            let mut prev = 0;
            let mut bs = breaks.clone();
            bs.sort();
            for b in bs {
                if b > prev && b <= ch.len() {
                    out.push(ch[prev..b].iter().collect::<String>());
                    prev = b;
                }
            }
            out.push(ch[prev.min(ch.len())..].iter().collect());
            out.into_iter().map(|x| x.trim().to_string()).collect()
        }
        SplitMode::Delimited { delims, consecutive, qualifier } => {
            let mut out = Vec::new();
            let mut cur = String::new();
            let mut in_q = false;
            let mut last_was_delim = false;
            let chars: Vec<char> = s.chars().collect();
            let mut i = 0;
            while i < chars.len() {
                let c = chars[i];
                if Some(c) == *qualifier {
                    if in_q && i + 1 < chars.len() && chars[i + 1] == c {
                        cur.push(c);
                        i += 2;
                        continue;
                    }
                    in_q = !in_q;
                    i += 1;
                    last_was_delim = false;
                    continue;
                }
                if !in_q && delims.contains(&c) {
                    if !(*consecutive && last_was_delim) {
                        out.push(std::mem::take(&mut cur));
                    }
                    last_was_delim = true;
                } else {
                    cur.push(c);
                    last_was_delim = false;
                }
                i += 1;
            }
            out.push(cur);
            out
        }
    }
}

/// Column data format for Text to Columns (wizard step 3).
#[derive(Clone, Debug, PartialEq)]
pub enum ColFmt {
    General,
    Text,
    /// Date with the order of parts, e.g. "DMY", "MDY", "YMD", "MYD", "DYM", "YDM"
    Date(String),
    Skip,
}

#[derive(Clone, Debug)]
pub struct TcOptions {
    pub mode: SplitMode,
    pub formats: Vec<ColFmt>,
    pub decimal_sep: char,
    pub thousands_sep: char,
    pub trailing_minus: bool,
}

fn month_from(s: &str) -> Option<u32> {
    const M: [&str; 12] = ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "oct", "nov", "dec"];
    let l = s.to_lowercase();
    if l.len() < 3 {
        return None;
    }
    M.iter().position(|m| l.starts_with(m)).map(|i| i as u32 + 1)
}

/// Parse a date given the order of its parts (Text to Columns "Date" column format).
pub fn parse_date_order(s: &str, order: &str) -> Option<f64> {
    let parts: Vec<&str> = s.split(|c: char| !c.is_alphanumeric()).filter(|p| !p.is_empty()).collect();
    let (time_part, date_parts) = if parts.len() > 3 { (s.split_whitespace().nth(1), &parts[..3]) } else { (None, &parts[..]) };
    if date_parts.len() != 3 || order.len() != 3 {
        return None;
    }
    let (mut y, mut m, mut d) = (None, None, None);
    for (p, o) in date_parts.iter().zip(order.chars()) {
        match o {
            'D' => d = p.parse::<u32>().ok(),
            'M' => m = p.parse::<u32>().ok().or_else(|| month_from(p)),
            'Y' => {
                let v: i32 = p.parse().ok()?;
                y = Some(if p.len() <= 2 { if v < 30 { 2000 + v } else { 1900 + v } } else { v });
            }
            _ => return None,
        }
    }
    let serial = crate::numfmt::date_to_serial(y?, m?, d?)?;
    let t = time_part.and_then(|t| crate::numfmt::parse_datetime_text(t)).map(|x| x.0.fract()).unwrap_or(0.0);
    Some(serial + t)
}

/// Convert one split field according to Excel's column data formats.
pub fn put_converted(wb: &mut Workbook, sheet: usize, r: u32, c: u32, field: &str, fmt: &ColFmt, o: &TcOptions) {
    match fmt {
        ColFmt::Skip => {}
        ColFmt::Text => {
            let cur = wb.sheets[sheet].style_id(r, c);
            let mut st = wb.style(cur).clone();
            st.num_fmt = "@".into();
            let sid = wb.intern_style(st);
            let cell = wb.sheets[sheet].cell_mut(r, c);
            cell.value = if field.is_empty() { Value::Empty } else { Value::Text(field.to_string()) };
            cell.formula = None;
            cell.ast = None;
            cell.style = sid;
        }
        ColFmt::Date(order) => match parse_date_order(field.trim(), order) {
            Some(n) => {
                let cur = wb.sheets[sheet].style_id(r, c);
                let mut st = wb.style(cur).clone();
                if !crate::numfmt::is_date_format(&st.num_fmt) {
                    st.num_fmt = if n.fract() != 0.0 { "dd/mm/yyyy hh:mm".into() } else { "dd/mm/yyyy".into() };
                }
                let sid = wb.intern_style(st);
                let cell = wb.sheets[sheet].cell_mut(r, c);
                cell.value = Value::Number(n);
                cell.formula = None;
                cell.ast = None;
                cell.style = sid;
            }
            None => wb.set_input(sheet, r, c, &format!("'{}", field)),
        },
        ColFmt::General => {
            let t = field.trim();
            let mut norm: String = t.chars().filter(|ch| *ch != o.thousands_sep || o.thousands_sep == o.decimal_sep).collect();
            if o.decimal_sep != '.' {
                norm = norm.replace('.', "\u{0}").replace(o.decimal_sep, ".").replace("\u{0}", "");
            }
            if o.trailing_minus && norm.ends_with('-') && norm.len() > 1 {
                norm = format!("-{}", &norm[..norm.len() - 1]);
            }
            let is_num = !norm.is_empty() && norm.parse::<f64>().is_ok();
            if is_num {
                wb.set_input(sheet, r, c, &norm);
            } else if field.is_empty() {
                wb.set_input(sheet, r, c, "");
            } else {
                wb.set_input(sheet, r, c, field);
            }
        }
    }
}

/// Destination cells (other than the source cells) that already hold data.
pub fn tc_conflicts(wb: &Workbook, sheet: usize, range: Range, o: &TcOptions, dest: (u32, u32)) -> bool {
    let sh = &wb.sheets[sheet];
    let (ur, _) = sh.used_extent();
    let end = range.r2.min(ur.saturating_sub(1));
    let out_cols = o.formats.iter().filter(|f| **f != ColFmt::Skip).count().max(1) as u32;
    for r in range.r1..=end {
        let v = sh.value(r, range.c1);
        if v.is_empty() {
            continue;
        }
        let n = split_line(&v.display_raw(), &o.mode).len() as u32;
        let dr = dest.0 + (r - range.r1);
        for j in 0..n.min(out_cols.max(n)) {
            let c = dest.1 + j;
            if (dr, c) == (r, range.c1) {
                continue;
            }
            if c < MAX_COLS && !sh.is_blank_at(dr, c) {
                return true;
            }
        }
    }
    false
}

/// Full Text to Columns with per-column formats and number options. Returns columns written.
pub fn text_to_columns_ex(wb: &mut Workbook, sheet: usize, range: Range, o: &TcOptions, dest: (u32, u32)) -> u32 {
    let col = range.c1;
    let (ur, _) = wb.sheets[sheet].used_extent();
    let end = range.r2.min(ur.saturating_sub(1));
    let mut maxn = 0;
    for r in range.r1..=end {
        let v = wb.sheets[sheet].value(r, col);
        if v.is_empty() {
            continue;
        }
        let parts = split_line(&v.display_raw(), &o.mode);
        let dr = dest.0 + (r - range.r1);
        let mut out_c = dest.1;
        // the source cell is replaced by the first output column
        if (dr, dest.1) != (r, col) || o.formats.first() == Some(&ColFmt::Skip) {
            if dest == (range.r1, col) {
                wb.set_input(sheet, r, col, "");
            }
        }
        for (j, p) in parts.iter().enumerate() {
            let f = o.formats.get(j).cloned().unwrap_or(ColFmt::General);
            if f == ColFmt::Skip {
                continue;
            }
            if out_c < MAX_COLS {
                put_converted(wb, sheet, dr, out_c, p, &f, o);
            }
            out_c += 1;
        }
        maxn = maxn.max(out_c - dest.1);
    }
    maxn
}

/// "Convert to Text": Text to Columns with Delimited, Tab and column format Text,
/// applied to every column of the selection. Numbers, dates and formula results
/// become text exactly as Excel's wizard leaves them.
pub fn convert_to_text(wb: &mut Workbook, sheet: usize, range: Range) {
    let (_, uc) = wb.sheets[sheet].used_extent();
    let last = range.c2.min(uc.saturating_sub(1));
    let o = TcOptions {
        mode: SplitMode::Delimited { delims: vec!['\t'], consecutive: false, qualifier: Some('"') },
        formats: vec![ColFmt::Text],
        decimal_sep: '.',
        thousands_sep: ',',
        trailing_minus: true,
    };
    // right to left so a cell holding a tab never spills over a column still to be done
    for c in (range.c1..=last).rev() {
        let r = Range { c1: c, c2: c, ..range };
        text_to_columns_ex(wb, sheet, r, &o, (range.r1, c));
    }
}

/// Returns number of columns produced.
pub fn text_to_columns(wb: &mut Workbook, sheet: usize, range: Range, mode: &SplitMode, dest: (u32, u32)) -> u32 {
    let col = range.c1;
    let (ur, _) = wb.sheets[sheet].used_extent();
    let end = range.r2.min(ur.saturating_sub(1));
    let mut maxn = 0;
    for r in range.r1..=end {
        let v = wb.sheets[sheet].value(r, col);
        if v.is_empty() {
            continue;
        }
        let s = v.display_raw();
        let parts = split_line(&s, mode);
        maxn = maxn.max(parts.len() as u32);
        let dr = dest.0 + (r - range.r1);
        for (j, p) in parts.iter().enumerate() {
            let c = dest.1 + j as u32;
            if c < MAX_COLS {
                wb.set_input(sheet, dr, c, p);
            }
        }
    }
    maxn
}

// ---------------------------------------------------------------------------
// Insert / delete rows & columns
// ---------------------------------------------------------------------------

fn shift_map<V: Clone>(m: &HashMap<u32, V>, at: u32, count: i64) -> HashMap<u32, V> {
    let mut out = HashMap::new();
    for (k, v) in m {
        let k = *k as i64;
        if k < at as i64 {
            out.insert(k as u32, v.clone());
        } else if count < 0 && k < at as i64 - count {
            // deleted
        } else {
            let nk = k + count;
            if nk >= 0 && nk < MAX_ROWS.max(MAX_COLS) as i64 {
                out.insert(nk as u32, v.clone());
            }
        }
    }
    out
}

fn shift_set(s: &HashSet<u32>, at: u32, count: i64) -> HashSet<u32> {
    let m: HashMap<u32, ()> = s.iter().map(|k| (*k, ())).collect();
    shift_map(&m, at, count).into_keys().collect()
}

fn shift_range(r: Range, axis: Axis, at: u32, count: i64) -> Option<Range> {
    let (lo, hi) = if axis == Axis::Rows { (r.r1, r.r2) } else { (r.c1, r.c2) };
    let (lo, hi) = (lo as i64, hi as i64);
    let at = at as i64;
    let (nlo, nhi) = if count > 0 {
        (if lo >= at { lo + count } else { lo }, if hi >= at { hi + count } else { hi })
    } else {
        let del_end = at - count - 1;
        let m = |v: i64| if v < at { Some(v) } else if v > del_end { Some(v + count) } else { None };
        match (m(lo), m(hi)) {
            (Some(a), Some(b)) => (a, b),
            (None, Some(b)) => (at, b),
            (Some(a), None) => (a, at - 1),
            (None, None) => return None,
        }
    };
    if nhi < nlo {
        return None;
    }
    let max = if axis == Axis::Rows { MAX_ROWS } else { MAX_COLS } as i64 - 1;
    let nhi = nhi.min(max);
    Some(if axis == Axis::Rows { Range::new(nlo as u32, r.c1, nhi as u32, r.c2) } else { Range::new(r.r1, nlo as u32, r.r2, nhi as u32) })
}

pub fn insert_delete(wb: &mut Workbook, sheet: usize, axis: Axis, at: u32, count: i64) {
    let target = wb.sheets[sheet].name.clone();
    wb.moves = crate::trace::next_move();
    if let Some(t) = &mut wb.tracked {
        t.adjust(&target, axis, at, count);
    }
    // adjust formulas in every sheet
    for si in 0..wb.sheets.len() {
        let own = wb.sheets[si].name.clone();
        let keys: Vec<(u32, u32)> = wb.sheets[si].cells.iter().filter(|(_, c)| c.formula.is_some()).map(|(k, _)| *k).collect();
        for k in keys {
            let f = wb.sheets[si].cells.get(&k).unwrap().formula.clone().unwrap();
            let nf = refs::adjust_insert_delete(&f, &own, &target, axis, at, count);
            if nf != f {
                let cell = wb.sheets[si].cells.get_mut(&k).unwrap();
                cell.ast = crate::formula::parse(&nf).ok().map(Arc::new);
                cell.formula = Some(nf);
            }
        }
    }
    if count < 0 {
        reanchor_rules(&mut wb.sheets[sheet], axis, at, (-count) as u32);
    }
    wb.rewrite_rules(&|own, f| refs::adjust_insert_delete(f, own, &target, axis, at, count));
    crate::names::rewrite(wb, true, &|f| refs::adjust_insert_delete(f, "", &target, axis, at, count));
    // chart series and PivotTable sources that point at the changed sheet
    wb.for_each_ref_mut(|r| {
        if !r.sheet.eq_ignore_ascii_case(&target) {
            return true;
        }
        match shift_range(r.range, axis, at, count) {
            Some(n) => {
                r.range = n;
                true
            }
            None => false,
        }
    });
    let sh = &mut wb.sheets[sheet];
    // notes move with their cells; notes in deleted rows/columns go with them
    let old_notes = std::mem::take(&mut sh.comments);
    for ((r, c), cm) in old_notes {
        let k = if axis == Axis::Rows { r } else { c };
        let nk = if k < at {
            Some(k)
        } else if count < 0 && (k as i64) < at as i64 - count {
            None
        } else {
            Some((k as i64 + count) as u32)
        };
        if let Some(nk) = nk {
            sh.comments.insert(if axis == Axis::Rows { (nk, c) } else { (r, nk) }, cm);
        }
    }
    // charts and PivotTables placed on this sheet move with their anchor cells
    for ch in sh.charts.iter_mut() {
        let k = if axis == Axis::Rows { &mut ch.row } else { &mut ch.col };
        if *k >= at {
            *k = (*k as i64 + count).max(at as i64) as u32;
        }
    }
    for s in sh.slicers.iter_mut() {
        let k = if axis == Axis::Rows { &mut s.row } else { &mut s.col };
        if *k >= at {
            *k = (*k as i64 + count).max(at as i64) as u32;
        }
    }
    for p in sh.pivots.iter_mut() {
        let k = if axis == Axis::Rows { &mut p.anchor.0 } else { &mut p.anchor.1 };
        if *k >= at {
            *k = (*k as i64 + count).max(at as i64) as u32;
        }
        p.out = p.out.and_then(|o| shift_range(o, axis, at, count));
    }
    sh.kept_pivots.retain_mut(|p| shift_range(p.at, axis, at, count).map(|n| p.at = n).is_some());
    let old = std::mem::take(&mut sh.cells);
    for ((r, c), cell) in old {
        let (k, kmax) = if axis == Axis::Rows { (r, MAX_ROWS) } else { (c, MAX_COLS) };
        let nk = if k < at {
            Some(k as i64)
        } else if count < 0 && (k as i64) < at as i64 - count {
            None
        } else {
            Some(k as i64 + count)
        };
        if let Some(nk) = nk {
            if nk >= 0 && nk < kmax as i64 {
                let key = if axis == Axis::Rows { (nk as u32, c) } else { (r, nk as u32) };
                sh.cells.insert(key, cell);
            }
        }
    }
    sh.cells.mark_all_changed();
    // data validation areas move with their cells
    for v in sh.validations.iter_mut() {
        v.ranges = v.ranges.iter().filter_map(|g| shift_range(*g, axis, at, count)).collect();
    }
    sh.validations.retain(|v| !v.ranges.is_empty());
    for e in &mut sh.edit_ranges {
        e.ranges = e.ranges.iter().filter_map(|g| shift_range(*g, axis, at, count)).collect();
    }
    sh.links.retain_mut(|l| shift_range(l.range, axis, at, count).map(|g| l.range = g).is_some());
    if axis == Axis::Rows {
        sh.row_heights = shift_map(&sh.row_heights, at, count);
        sh.row_styles = shift_map(&sh.row_styles, at, count);
        sh.row_outline = shift_map(&sh.row_outline, at, count);
        sh.hidden_rows = shift_set(&sh.hidden_rows, at, count);
        sh.filtered_rows = shift_set(&sh.filtered_rows, at, count);
        sh.collapsed_rows = shift_set(&sh.collapsed_rows, at, count);
    } else {
        sh.col_widths = shift_map(&sh.col_widths, at, count);
        sh.col_styles = shift_map(&sh.col_styles, at, count);
        sh.col_outline = shift_map(&sh.col_outline, at, count);
        sh.hidden_cols = shift_set(&sh.hidden_cols, at, count);
        sh.collapsed_cols = shift_set(&sh.collapsed_cols, at, count);
    }
    sh.merges = sh.merges.iter().filter_map(|m| shift_range(*m, axis, at, count)).collect();
    // the print area and manual page breaks move with the rows and columns
    sh.print_area = sh.print_area.and_then(|r| shift_range(r, axis, at, count));
    {
        let brk = if axis == Axis::Rows { &mut sh.page.row_breaks } else { &mut sh.page.col_breaks };
        let (a, n) = (at as i64, count);
        *brk = brk
            .iter()
            .filter_map(|b| {
                let b = *b as i64;
                if b < a {
                    Some(b)
                } else if n < 0 && b < a - n {
                    // its row was deleted: the break goes to where the next row now is
                    Some(a)
                } else {
                    Some(b + n)
                }
            })
            .filter(|b| *b > 0)
            .map(|b| b as u32)
            .collect();
        brk.dedup();
    }
    for cf in sh.cond_formats.iter_mut() {
        if let Some(r) = shift_range(cf.range, axis, at, count) {
            cf.range = r;
        }
    }
    if let Some(af) = sh.autofilter.as_mut() {
        match shift_range(af.range, axis, at, count) {
            Some(r) => {
                if axis == Axis::Cols {
                    af.filters = af.filters.drain().filter_map(|(c, f)| shift_range(Range::cell(0, c), Axis::Cols, at, count).map(|r| (r.c1, f))).collect();
                }
                af.range = r;
            }
            None => sh.autofilter = None,
        }
    }
    crate::tables::moved(wb, sheet, axis == Axis::Rows, at, count, &|r| shift_range(r, axis, at, count));
}

// ---------------------------------------------------------------------------
// Grouping (outline)
// ---------------------------------------------------------------------------

pub fn group(sh: &mut Sheet, rows: bool, lo: u32, hi: u32, ungroup: bool) {
    let map = if rows { &mut sh.row_outline } else { &mut sh.col_outline };
    for i in lo..=hi {
        let l = map.get(&i).copied().unwrap_or(0);
        if ungroup {
            if l <= 1 {
                map.remove(&i);
            } else {
                map.insert(i, l - 1);
            }
        } else if l < 7 {
            map.insert(i, l + 1);
        }
    }
    if ungroup {
        // ungrouping reveals the rows/cols again
        for i in lo..=hi {
            if rows {
                if !sh.row_outline.contains_key(&i) {
                    sh.hidden_rows.remove(&i);
                }
            } else if !sh.col_outline.contains_key(&i) {
                sh.hidden_cols.remove(&i);
            }
        }
    }
}

/// Contiguous groups at each level: (level, start, end).
pub fn outline_groups(map: &HashMap<u32, u8>) -> Vec<(u8, u32, u32)> {
    let mut out = Vec::new();
    let max = map.values().copied().max().unwrap_or(0);
    for lvl in 1..=max {
        let mut idx: Vec<u32> = map.iter().filter(|(_, l)| **l >= lvl).map(|(i, _)| *i).collect();
        idx.sort();
        let mut cur: Option<(u32, u32)> = None;
        for i in idx {
            match cur {
                Some((s, e)) if e + 1 == i => cur = Some((s, i)),
                Some((s, e)) => {
                    out.push((lvl, s, e));
                    cur = Some((i, i));
                }
                None => cur = Some((i, i)),
            }
        }
        if let Some((s, e)) = cur {
            out.push((lvl, s, e));
        }
    }
    out
}

/// Collapse (hide) or expand a group.
pub fn set_group_collapsed(sh: &mut Sheet, rows: bool, level: u8, start: u32, end: u32, collapse: bool) {
    let levels = if rows { sh.row_outline.clone() } else { sh.col_outline.clone() };
    for i in start..=end {
        if collapse {
            if rows { sh.hidden_rows.insert(i); } else { sh.hidden_cols.insert(i); }
        } else {
            // expanding shows rows unless an inner collapsed group still hides them
            let inner_collapsed = levels.get(&i).map(|l| *l > level).unwrap_or(false) && {
                let set = if rows { &sh.collapsed_rows } else { &sh.collapsed_cols };
                outline_groups(&levels).iter().any(|(l, s, e)| *l > level && i >= *s && i <= *e && set.contains(&(e + 1)))
            };
            if !inner_collapsed {
                if rows { sh.hidden_rows.remove(&i); } else { sh.hidden_cols.remove(&i); }
            }
        }
    }
    let set = if rows { &mut sh.collapsed_rows } else { &mut sh.collapsed_cols };
    if collapse { set.insert(end + 1); } else { set.remove(&(end + 1)); }
}

/// Show outline to a given level (the "1 2 3" buttons).
pub fn show_outline_level(sh: &mut Sheet, rows: bool, level: u8) {
    let levels = if rows { sh.row_outline.clone() } else { sh.col_outline.clone() };
    for (l, s, e) in outline_groups(&levels) {
        set_group_collapsed(sh, rows, l, s, e, l >= level);
    }
    if level as usize > levels.values().copied().max().unwrap_or(0) as usize {
        for (l, s, e) in outline_groups(&levels) {
            set_group_collapsed(sh, rows, l, s, e, false);
        }
    }
}

// ---------------------------------------------------------------------------
// Find / replace
// ---------------------------------------------------------------------------

pub fn find_next(wb: &Workbook, sheet: usize, from: (u32, u32), what: &str, match_case: bool, whole: bool, in_formulas: bool) -> Option<(u32, u32)> {
    let sh = &wb.sheets[sheet];
    let needle = if match_case { what.to_string() } else { what.to_lowercase() };
    let test = |r: u32, c: u32| -> bool {
        let hay = if in_formulas { wb.input_text(sheet, r, c) } else { wb.display(sheet, r, c).text };
        let hay = if match_case { hay } else { hay.to_lowercase() };
        if crate::formula::criteria::has_wildcards(&needle) {
            if whole { crate::formula::criteria::wildcard_match(&needle, &hay) } else { crate::formula::criteria::wildcard_find(&needle, &hay, 0).is_some() }
        } else if whole {
            hay == needle
        } else {
            hay.contains(&needle)
        }
    };
    let keys: Vec<(u32, u32)> = sh.cells.keys().copied().chain(sh.spill.keys().copied()).collect();
    let mut sorted: Vec<(u32, u32)> = keys;
    sorted.sort();
    sorted.dedup();
    let after = sorted.iter().filter(|k| **k > from).chain(sorted.iter().filter(|k| **k <= from));
    for k in after {
        if test(k.0, k.1) {
            return Some(*k);
        }
    }
    None
}

pub fn replace_all(wb: &mut Workbook, sheet: usize, what: &str, with: &str, match_case: bool) -> usize {
    let keys: Vec<(u32, u32)> = wb.sheets[sheet].cells.keys().copied().collect();
    let mut n = 0;
    for (r, c) in keys {
        let input = wb.input_text(sheet, r, c);
        let new = if match_case {
            input.replace(what, with)
        } else {
            let re = regex::RegexBuilder::new(&regex::escape(what)).case_insensitive(true).build().unwrap();
            re.replace_all(&input, regex::NoExpand(with)).to_string()
        };
        if new != input {
            wb.set_input(sheet, r, c, &new);
            n += 1;
        }
    }
    n
}

/// Alt+= : build a SUM formula for the cell from the numbers above (or to the left).
pub fn autosum_formula(wb: &Workbook, sheet: usize, r: u32, c: u32) -> String {
    let sh = &wb.sheets[sheet];
    let is_num = |r: u32, c: u32| matches!(sh.value(r, c), Value::Number(_));
    if r > 0 && is_num(r - 1, c) {
        let mut top = r - 1;
        while top > 0 && is_num(top - 1, c) {
            top -= 1;
        }
        return format!("=SUM({}:{})", crate::address::CellRef::new(top, c).to_a1(), crate::address::CellRef::new(r - 1, c).to_a1());
    }
    if c > 0 && is_num(r, c - 1) {
        let mut left = c - 1;
        while left > 0 && is_num(r, left - 1) {
            left -= 1;
        }
        return format!("=SUM({}:{})", crate::address::CellRef::new(r, left).to_a1(), crate::address::CellRef::new(r, c - 1).to_a1());
    }
    "=SUM()".into()
}

/// Ctrl+Arrow navigation (jump to edge of data region).
pub fn ctrl_jump(sh: &Sheet, r: u32, c: u32, dr: i32, dc: i32) -> (u32, u32) {
    let max_r = MAX_ROWS - 1;
    let max_c = MAX_COLS - 1;
    let blank = |r: u32, c: u32| sh.is_blank_at(r, c);
    let step = |r: u32, c: u32| -> Option<(u32, u32)> {
        let nr = r as i64 + dr as i64;
        let nc = c as i64 + dc as i64;
        if nr < 0 || nc < 0 || nr > max_r as i64 || nc > max_c as i64 { None } else { Some((nr as u32, nc as u32)) }
    };
    let Some((nr, nc)) = step(r, c) else { return (r, c) };
    let (ur, uc) = sh.used_extent();
    if !blank(r, c) && !blank(nr, nc) {
        // move to last non-blank in the run
        let (mut cr, mut cc) = (nr, nc);
        while let Some((xr, xc)) = step(cr, cc) {
            if blank(xr, xc) {
                break;
            }
            cr = xr;
            cc = xc;
        }
        return (cr, cc);
    }
    // move to next non-blank
    let (mut cr, mut cc) = (nr, nc);
    loop {
        if !blank(cr, cc) {
            return (cr, cc);
        }
        // beyond used area => jump to edge
        if (dr > 0 && cr >= ur) || (dc > 0 && cc >= uc) {
            return if dr > 0 { (max_r, c) } else if dc > 0 { (r, max_c) } else { (cr, cc) };
        }
        match step(cr, cc) {
            Some((xr, xc)) => {
                cr = xr;
                cc = xc;
            }
            None => return (cr, cc),
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    #[test]
    fn split() {
        let m = SplitMode::Delimited { delims: vec![','], consecutive: false, qualifier: Some('"') };
        assert_eq!(split_line("a,\"b,c\",d", &m), vec!["a", "b,c", "d"]);
        let f = SplitMode::Fixed { breaks: vec![2, 4] };
        assert_eq!(split_line("abcdef", &f), vec!["ab", "cd", "ef"]);
    }
}
