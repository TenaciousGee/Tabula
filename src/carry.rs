//! What cells have besides their contents and format, taken along when they're copied, moved or
//! filled: data validation, conditional formatting, notes and merged areas.

use crate::address::Range;
use crate::formula::parser::rewrite_refs;
use crate::formula::refs::shift_formula;
use crate::validation::{Validation, subtract};
use crate::weblinks::WebLink;
use crate::workbook::*;

/// Taken from copied cells. Places are counted from the first cell copied; the formulas of rules
/// are as the sheet's cell `(row, column)` given with them would have them.
#[derive(Clone, Debug, Default)]
pub struct Extras {
    checks: Vec<(Validation, (u32, u32))>,
    conds: Vec<(CondFormat, (u32, u32))>,
    notes: Vec<((u32, u32), Comment)>,
    merges: Vec<Range>,
    links: Vec<WebLink>,
}

impl Extras {
    pub fn moved_by(&mut self, rows: u32, cols: u32) {
        for at in self.checks.iter_mut().map(|x| &mut x.1).chain(self.conds.iter_mut().map(|x| &mut x.1)) {
            *at = (at.0 + rows, at.1 + cols);
        }
    }
}

fn map_rule(rule: &mut CfRule, f: &dyn Fn(&str) -> String) {
    rule.map_formulas(f);
}

fn map_check(v: &mut Validation, f: &dyn Fn(&str) -> String) {
    for t in [&mut v.f1, &mut v.f2] {
        if let Some(x) = t.trim().strip_prefix('=') {
            *t = format!("={}", f(x));
        }
    }
}

fn moved(g: Range, dr: i64, dc: i64) -> Range {
    Range { r1: (g.r1 as i64 + dr) as u32, r2: (g.r2 as i64 + dr) as u32, c1: (g.c1 as i64 + dc) as u32, c2: (g.c2 as i64 + dc) as u32 }
}

/// Takes a block's extras. `rows` are the sheet's rows that were copied, if some were left out.
pub fn take(sh: &Sheet, r: Range, rows: Option<&Vec<u32>>) -> Extras {
    let mut x = Extras::default();
    // a block of the sheet as the rows and columns copied
    let place = |g: &Range| -> Vec<Range> {
        let Some(g) = g.intersect(&r) else { return vec![] };
        let (a, b) = match rows {
            Some(rows) => (rows.partition_point(|x| *x < g.r1), rows.partition_point(|x| *x <= g.r2)),
            None => ((g.r1 - r.r1) as usize, (g.r2 - r.r1) as usize + 1),
        };
        if a == b { vec![] } else { vec![Range { r1: a as u32, r2: b as u32 - 1, c1: g.c1 - r.c1, c2: g.c2 - r.c1 }] }
    };
    let at = |g: &Range| (rows.map_or(g.r1 + r.r1, |rows| rows[g.r1 as usize]), g.c1 + r.c1);
    for v in &sh.validations {
        let ranges: Vec<Range> = v.ranges.iter().flat_map(place).collect();
        let (Some(first), Some(was)) = (ranges.first(), v.ranges.first()) else { continue };
        let now = at(first);
        let mut n = Validation { ranges: ranges.clone(), ..v.clone() };
        map_check(&mut n, &|f| shift_formula(f, now.0 as i64 - was.r1 as i64, now.1 as i64 - was.c1 as i64));
        x.checks.push((n, now));
    }
    for cf in &sh.cond_formats {
        for g in place(&cf.range) {
            let now = at(&g);
            let mut n = CondFormat { range: g, ..cf.clone() };
            map_rule(&mut n.rule, &|f| shift_formula(f, now.0 as i64 - cf.range.r1 as i64, now.1 as i64 - cf.range.c1 as i64));
            x.conds.push((n, now));
        }
    }
    for (k, cm) in sh.comments.range((r.r1, 0)..=(r.r2, u32::MAX)).filter(|x| r.contains(x.0.0, x.0.1)) {
        for g in place(&Range::cell(k.0, k.1)) {
            x.notes.push(((g.r1, g.c1), cm.clone()));
        }
    }
    x.links = sh.links.iter().flat_map(|l| place(&l.range).into_iter().map(|range| WebLink { range, ..l.clone() })).collect();
    x.merges = sh.merges.iter().filter(|m| r.contains(m.r1, m.c1) && r.contains(m.r2, m.c2)).flat_map(place).filter(|m| m.rows() * m.cols() > 1).collect();
    x
}

pub fn drop_conds(sh: &mut Sheet, r: Range) {
    if sh.cond_formats.iter().all(|c| c.range.intersect(&r).is_none()) {
        return;
    }
    let old = std::mem::take(&mut sh.cond_formats);
    for cf in old {
        // what's left is still one rule
        let left = subtract(cf.range, r);
        let group = if cf.group == 0 && left.len() > 1 { new_cf_group() } else { cf.group };
        for g in left {
            let mut n = CondFormat { range: g, group, ..cf.clone() };
            map_rule(&mut n.rule, &|f| shift_formula(f, g.r1 as i64 - cf.range.r1 as i64, g.c1 as i64 - cf.range.c1 as i64));
            sh.cond_formats.push(n);
        }
    }
}

/// Leaves a block with none, as when its cells are moved away or cleared.
pub fn clear(sh: &mut Sheet, r: Range) {
    sh.set_validation(&[r], None);
    sh.clear_links(r);
    drop_conds(sh, r);
    sh.comments.retain(|k, _| !r.contains(k.0, k.1));
    sh.merges.retain(|m| m.intersect(&r).is_none());
}

/// Which of them to put down.
#[derive(Clone, Copy, PartialEq)]
pub enum Which {
    All,
    /// what goes with formatting: conditional formatting and merged areas
    Formats,
    Validation,
    /// what filling copies: rules, but not notes or merged areas
    Rules,
}

/// Where the cells came from, when they've been moved rather than copied.
pub struct Move<'a> {
    pub from: Range,
    pub from_sheet: &'a str,
}

/// Puts extras on `out`, repeating them every `size` (rows, columns) counted from `origin`.
#[allow(clippy::too_many_arguments)]
pub fn put(wb: &mut Workbook, si: usize, out: Range, origin: (u32, u32), size: (u32, u32), x: &Extras, which: Which, transpose: bool, cut: Option<Move>) {
    let here = wb.sheets[si].name.clone();
    let sh = &mut wb.sheets[si];
    let turn = |g: &Range| if transpose { Range { r1: g.c1, r2: g.c2, c1: g.r1, c2: g.r2 } } else { *g };
    let whole = Range { r1: 0, c1: 0, r2: size.0 - 1, c2: size.1 - 1 };
    let tiles = |a: u32, b: u32, o: u32, n: u32| (a as i64 - o as i64).div_euclid(n as i64)..=(b as i64 - o as i64).div_euclid(n as i64);
    // every place a block goes; one that covers all the cells copied covers all those pasted
    let places = |g: Range| -> Vec<Range> {
        if g == whole {
            return vec![out];
        }
        let mut v = vec![];
        for i in tiles(out.r1, out.r2, origin.0, size.0) {
            for j in tiles(out.c1, out.c2, origin.1, size.1) {
                let (dr, dc) = (origin.0 as i64 + i * size.0 as i64, origin.1 as i64 + j * size.1 as i64);
                if dr + (g.r2 as i64) < out.r1 as i64 || dc + (g.c2 as i64) < out.c1 as i64 {
                    continue;
                }
                let t = Range { r1: (g.r1 as i64 + dr).max(out.r1 as i64) as u32, c1: (g.c1 as i64 + dc).max(out.c1 as i64) as u32, ..moved(g, dr, dc) };
                if let Some(t) = t.intersect(&out).filter(|_| t.r1 <= t.r2 && t.c1 <= t.c2) {
                    v.push(t);
                }
                if v.len() >= 20_000 {
                    return v;
                }
            }
        }
        v
    };
    // a formula as cell `to` has it, from how `from` had it
    let carried = |f: &str, from: (u32, u32), to: (u32, u32), g: Range| -> String {
        // (its block may have been cut short, so that this isn't the first cell of it)
        let part = |to: u32, o: u32, n: u32, g: u32| (to as i64 - o as i64).rem_euclid(n as i64) - g as i64;
        let (pr, pc) = (part(to.0, origin.0, size.0, g.r1), part(to.1, origin.1, size.1, g.c1));
        let (dr, dc) = (to.0 as i64 - from.0 as i64 - pr, to.1 as i64 - from.1 as i64 - pc);
        let f = &shift_formula(f, pr, pc);
        let Some(m) = &cut else { return shift_formula(f, dr, dc) };
        let across = !m.from_sheet.eq_ignore_ascii_case(&here);
        rewrite_refs(f, |r| {
            let mut n = r.clone();
            if r.invalid || !r.sheet.as_deref().unwrap_or(m.from_sheet).eq_ignore_ascii_case(m.from_sheet) {
                return n;
            }
            if m.from.contains(r.r1, r.c1) && m.from.contains(r.r2, r.c2) {
                // moved along with the rule
                let g = moved(Range { r1: r.r1, r2: r.r2, c1: r.c1, c2: r.c2 }, dr, dc);
                (n.r1, n.r2, n.c1, n.c2) = (g.r1, g.r2, g.c1, g.c2);
                if r.sheet.is_some() {
                    n.sheet = Some(here.clone());
                }
            } else if across {
                n.sheet = Some(m.from_sheet.to_string());
            }
            n
        })
    };
    if matches!(which, Which::All | Which::Validation | Which::Rules) {
        sh.set_validation(&[out], None);
        for (v, from) in &x.checks {
            let ranges: Vec<Range> = v.ranges.iter().map(turn).flat_map(&places).collect();
            let Some(first) = ranges.first() else { continue };
            let first = (first.r1, first.c1);
            let g = turn(&v.ranges[0]);
            let mut n = Validation { ranges: vec![], ..v.clone() };
            map_check(&mut n, &|f| carried(f, *from, first, g));
            // cells next to others with the same rule join them
            let same = sh.validations.iter().position(|e| {
                let a = e.ranges[0];
                let mut m = n.clone();
                map_check(&mut m, &|f| shift_formula(f, a.r1 as i64 - first.0 as i64, a.c1 as i64 - first.1 as i64));
                m.ranges = e.ranges.clone();
                m == *e
            });
            match same {
                Some(k) => sh.validations[k].ranges.extend(ranges),
                None => sh.validations.push(Validation { ranges, ..n }),
            }
        }
    }
    if matches!(which, Which::All | Which::Formats | Which::Rules) {
        drop_conds(sh, out);
        for (cf, from) in &x.conds {
            for g in places(turn(&cf.range)) {
                let mut n = CondFormat { range: g, ..cf.clone() };
                map_rule(&mut n.rule, &|f| carried(f, *from, (g.r1, g.c1), turn(&cf.range)));
                crate::condfmt::join(sh, n);
            }
        }
    }
    if matches!(which, Which::All | Which::Formats) && !x.merges.is_empty() {
        sh.merges.retain(|m| m.intersect(&out).is_none());
        for m in &x.merges {
            let m = turn(m);
            // (one that covers everything is repeated, not stretched)
            let all: Vec<Range> = if m == whole {
                (0..out.rows() / size.0).flat_map(|i| (0..out.cols() / size.1).map(move |j| (i, j))).take(20_000).map(|(i, j)| moved(m, (out.r1 + i * size.0) as i64, (out.c1 + j * size.1) as i64)).collect()
            } else {
                places(m)
            };
            sh.merges.extend(all);
        }
    }
    if which == Which::All {
        sh.clear_links(out);
        for l in &x.links {
            for range in places(turn(&l.range)) {
                sh.links.push(WebLink { range, ..l.clone() });
            }
        }
        for (k, cm) in &x.notes {
            for g in places(turn(&Range::cell(k.0, k.1))) {
                for (r, c) in (g.r1..=g.r2).flat_map(|r| (g.c1..=g.c2).map(move |c| (r, c))).take(20_000) {
                    sh.comments.insert((r, c), cm.clone());
                }
            }
        }
    }
}

/// Filling `src` out to `out` copies its rules to the new cells.
pub fn spread(wb: &mut Workbook, si: usize, src: Range, out: Range) {
    let sh = &wb.sheets[si];
    if sh.validations.is_empty() && sh.cond_formats.is_empty() {
        return;
    }
    let x = take(sh, src, None);
    for g in subtract(out, src) {
        put(wb, si, g, (src.r1, src.c1), (src.rows(), src.cols()), &x, Which::Rules, false, None);
    }
}
