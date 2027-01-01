//! Conditional formatting evaluation for the visible area.

use crate::address::Range;
use crate::formula::eval::{Ctx, Evaluator, Shared};
use crate::value::{Value, compare_values, parse_number_text};
use crate::workbook::*;
use std::cell::RefCell;
use std::collections::HashMap;
use std::rc::Rc;
use std::sync::Arc;

#[derive(Clone, Debug, Default, PartialEq)]
pub struct CfResult {
    pub fill: Option<u32>,
    pub font_color: Option<u32>,
    pub bold: bool,
    pub italic: bool,
    pub bar: Option<Bar>,
    pub strike: bool,
    pub underline: Underline,
    pub num_fmt: Option<String>,
    /// left, right, top, bottom
    pub borders: [Border; 4],
    pub icon: Option<&'static crate::cf_icons::Icon>,
    /// show the icon only, without the value
    pub hide_value: bool,
}

pub(crate) fn lerp(a: u32, b: u32, t: f64) -> u32 {
    let ch = |s: u32| {
        let x = ((a >> s) & 255) as f64;
        let y = ((b >> s) & 255) as f64;
        ((x + (y - x) * t).round() as u32) & 255
    };
    (ch(16) << 16) | (ch(8) << 8) | ch(0)
}

/// The periods of "Dates Occurring": Excel's name, and how it's shown.
pub const PERIODS: [(&str, &str); 10] = [
    ("yesterday", "Yesterday"),
    ("today", "Today"),
    ("tomorrow", "Tomorrow"),
    ("last7Days", "In the last 7 days"),
    ("lastWeek", "Last week"),
    ("thisWeek", "This week"),
    ("nextWeek", "Next week"),
    ("lastMonth", "Last month"),
    ("thisMonth", "This month"),
    ("nextMonth", "Next month"),
];

/// Today's date as a day number.
pub fn today() -> i64 {
    use chrono::Datelike;
    chrono::Local::now().date_naive().num_days_from_ce() as i64 - 693_594
}

fn year_month(day: i64) -> i32 {
    use chrono::Datelike;
    chrono::NaiveDate::from_num_days_from_ce_opt((day + 693_594) as i32).map_or(0, |d| d.year() * 12 + d.month0() as i32)
}

/// Is a day in a period, counted from `now`? Weeks start on Sunday, as they do for Excel's rules.
pub fn in_period(period: &str, day: i64, now: i64) -> bool {
    let week = now - (now - 1).rem_euclid(7);
    match period {
        "yesterday" => day == now - 1,
        "today" => day == now,
        "tomorrow" => day == now + 1,
        "last7Days" => (now - 6..=now).contains(&day),
        "lastWeek" => (week - 7..week).contains(&day),
        "thisWeek" => (week..week + 7).contains(&day),
        "nextWeek" => (week + 7..week + 14).contains(&day),
        "lastMonth" => year_month(day) == year_month(now) - 1,
        "thisMonth" => year_month(day) == year_month(now),
        "nextMonth" => year_month(day) == year_month(now) + 1,
        _ => false,
    }
}

/// A rule with all of its areas, as the rules manager and files have it. Its formulas are for
/// `base`, the top left of the areas together.
#[derive(Clone, Debug, PartialEq)]
pub struct CfItem {
    pub ranges: Vec<Range>,
    pub rule: CfRule,
    pub format: CfFormat,
    pub stop_if_true: bool,
}

pub fn base_of(ranges: &[Range]) -> (u32, u32) {
    (ranges.iter().map(|r| r.r1).min().unwrap_or(0), ranges.iter().map(|r| r.c1).min().unwrap_or(0))
}

fn shifted(rule: &CfRule, from: (u32, u32), to: (u32, u32)) -> CfRule {
    crate::io::xlsx_styles::shift_rule(rule, to.0 as i64 - from.0 as i64, to.1 as i64 - from.1 as i64)
}

/// A sheet's rules, first the one that counts most.
pub fn items(list: &[CondFormat]) -> Vec<CfItem> {
    let mut out: Vec<CfItem> = vec![];
    let mut done = vec![false; list.len()];
    for i in 0..list.len() {
        if done[i] {
            continue;
        }
        let a = &list[i];
        let at = (a.range.r1, a.range.c1);
        let mut ranges = vec![a.range];
        if a.group != 0 {
            for j in i + 1..list.len() {
                let b = &list[j];
                if !done[j] && b.group == a.group && b.format == a.format && b.stop_if_true == a.stop_if_true && shifted(&b.rule, (b.range.r1, b.range.c1), at) == a.rule {
                    done[j] = true;
                    ranges.push(b.range);
                }
            }
        }
        let rule = shifted(&a.rule, at, base_of(&ranges));
        if ranges.len() > 1 && format!("{:?}", rule).contains("#REF!") && !format!("{:?}", a.rule).contains("#REF!") {
            // it can't be written for the corner: one each
            for r in ranges {
                out.push(CfItem { ranges: vec![r], rule: shifted(&a.rule, at, (r.r1, r.c1)), format: a.format.clone(), stop_if_true: a.stop_if_true });
            }
            continue;
        }
        out.push(CfItem { ranges, rule, format: a.format.clone(), stop_if_true: a.stop_if_true });
    }
    out
}

pub fn from_items(items: &[CfItem]) -> Vec<CondFormat> {
    let mut out = vec![];
    for i in items {
        let base = base_of(&i.ranges);
        let group = if i.ranges.len() > 1 { new_cf_group() } else { 0 };
        for r in &i.ranges {
            out.push(CondFormat { range: *r, group, rule: shifted(&i.rule, base, (r.r1, r.c1)), format: i.format.clone(), stop_if_true: i.stop_if_true });
        }
    }
    out
}

/// The points of any colour scale.
pub fn scale_stops(r: &CfRule) -> Vec<CfStop> {
    let st = |kind, value: &str, color| CfStop { kind, value: value.into(), color, at_least: true };
    match r {
        CfRule::ColorScale2 { min, max } => vec![st(CfKind::Min, "", *min), st(CfKind::Max, "", *max)],
        CfRule::ColorScale3 { min, mid, max } => vec![st(CfKind::Min, "", *min), st(CfKind::Percentile, "50", *mid), st(CfKind::Max, "", *max)],
        CfRule::ColorScale { stops } => stops.clone(),
        _ => vec![],
    }
}

/// A colour scale from its points, as simply as it can be said.
pub fn scale_rule(s: Vec<CfStop>) -> Option<CfRule> {
    match s.as_slice() {
        [a, b] if a.kind == CfKind::Min && b.kind == CfKind::Max => Some(CfRule::ColorScale2 { min: a.color, max: b.color }),
        [a, m, b] if a.kind == CfKind::Min && b.kind == CfKind::Max && m.kind == CfKind::Percentile && m.value == "50" => Some(CfRule::ColorScale3 { min: a.color, mid: m.color, max: b.color }),
        [_, _, ..] => Some(CfRule::ColorScale { stops: s }),
        _ => None,
    }
}

/// The formula that says the same as a rule, as Excel writes it: `cell` is the first cell, `all`
/// the whole area (needed only by those that compare its cells).
pub fn as_formula(rule: &CfRule, cell: &str, all: &str) -> Option<String> {
    let q = |t: &str| match t.strip_prefix('=') {
        Some(f) => f.to_string(),
        None => format!("\"{}\"", t.replace('"', "\"\"")),
    };
    Some(match rule {
        CfRule::Formula(f) => f.trim_start_matches('=').to_string(),
        CfRule::Blanks => format!("LEN(TRIM({}))=0", cell),
        CfRule::NoBlanks => format!("LEN(TRIM({}))>0", cell),
        CfRule::Errors => format!("ISERROR({})", cell),
        CfRule::NoErrors => format!("NOT(ISERROR({}))", cell),
        CfRule::Duplicate => format!("COUNTIF({},{})>1", all, cell),
        CfRule::Unique => format!("COUNTIF({},{})=1", all, cell),
        CfRule::Average { above, equal, std } => {
            let op = format!("{}{}", if *above { ">" } else { "<" }, if *equal { "=" } else { "" });
            let far = if *std > 0 { format!("{}STDEVP({})*{}", if *above { "+" } else { "-" }, all, std) } else { String::new() };
            format!("{}{}AVERAGE({}){}", cell, op, all, far)
        }
        CfRule::Top { n, percent: false, bottom } => format!("{}{}({},{})", cell, if *bottom { "<=SMALL" } else { ">=LARGE" }, all, n),
        CfRule::Top { n, percent: true, bottom } => format!("{}{}({},MAX(1,INT(COUNT({})*{}/100)))", cell, if *bottom { "<=SMALL" } else { ">=LARGE" }, all, all, n),
        CfRule::TextContains(t) => format!("NOT(ISERROR(SEARCH({},{})))", q(t), cell),
        CfRule::TextNotContains(t) => format!("ISERROR(SEARCH({},{}))", q(t), cell),
        CfRule::BeginsWith(t) => format!("LEFT({},LEN({}))={}", cell, q(t), q(t)),
        CfRule::EndsWith(t) => format!("RIGHT({},LEN({}))={}", cell, q(t), q(t)),
        CfRule::Date(p) => {
            let month = |by: &str| format!("AND(MONTH({0})=MONTH(EDATE(TODAY(),0{1})),YEAR({0})=YEAR(EDATE(TODAY(),0{1})))", cell, by);
            match p.as_str() {
                "today" => format!("FLOOR({},1)=TODAY()", cell),
                "yesterday" => format!("FLOOR({},1)=TODAY()-1", cell),
                "tomorrow" => format!("FLOOR({},1)=TODAY()+1", cell),
                "last7Days" => format!("AND(TODAY()-FLOOR({0},1)<=6,FLOOR({0},1)<=TODAY())", cell),
                "lastWeek" => format!("AND(TODAY()-ROUNDDOWN({0},0)>=(WEEKDAY(TODAY())),TODAY()-ROUNDDOWN({0},0)<(WEEKDAY(TODAY())+7))", cell),
                "thisWeek" => format!("AND(TODAY()-ROUNDDOWN({0},0)<=WEEKDAY(TODAY())-1,ROUNDDOWN({0},0)-TODAY()<=7-WEEKDAY(TODAY()))", cell),
                "nextWeek" => format!("AND(ROUNDDOWN({0},0)-TODAY()>(7-WEEKDAY(TODAY())),ROUNDDOWN({0},0)-TODAY()<=(14-WEEKDAY(TODAY())))", cell),
                "lastMonth" => month("-1"),
                "nextMonth" => month("+1"),
                _ => format!("AND(MONTH({0})=MONTH(TODAY()),YEAR({0})=YEAR(TODAY()))", cell),
            }
        }
        _ => return None,
    })
}

/// Adds a pasted rule to a sheet: to the same rule, if it has it already.
pub fn join(sh: &mut Sheet, mut n: CondFormat) {
    let at = (n.range.r1, n.range.c1);
    let same = |e: &CondFormat| e.format == n.format && e.stop_if_true == n.stop_if_true && shifted(&n.rule, at, (e.range.r1, e.range.c1)) == e.rule;
    let Some(i) = sh.cond_formats.iter().rposition(same) else {
        n.group = 0;
        sh.cond_formats.push(n);
        return;
    };
    let e = sh.cond_formats[i].range;
    let g = n.range;
    if e.c1 == g.c1 && e.c2 == g.c2 && e.r2 + 1 == g.r1 {
        sh.cond_formats[i].range.r2 = g.r2;
    } else if e.r1 == g.r1 && e.r2 == g.r2 && e.c2 + 1 == g.c1 {
        sh.cond_formats[i].range.c2 = g.c2;
    } else {
        if sh.cond_formats[i].group == 0 {
            sh.cond_formats[i].group = new_cf_group();
        }
        n.group = sh.cond_formats[i].group;
        sh.cond_formats.insert(i + 1, n);
    }
}

/// A data bar in a cell: where it runs from and to (parts of the width), and its line at nought.
#[derive(Clone, Debug, PartialEq)]
pub struct Bar {
    pub from: f32,
    pub to: f32,
    pub color: u32,
    pub gradient: bool,
    pub border: Option<u32>,
    /// It grows leftwards.
    pub left: bool,
    pub axis: Option<(f32, u32)>,
}

fn bar(b: &DataBar, n: f64, lo: f64, hi: f64) -> Bar {
    let negative = n < 0.0;
    // where nought is, for an axis
    let zero = match b.axis {
        2 => None,
        1 => Some(0.5),
        _ if lo < 0.0 && hi > 0.0 => Some((-lo / (hi - lo)) as f32),
        _ if lo < 0.0 && hi <= 0.0 => Some(1.0),
        _ => None,
    };
    let (mut from, mut left) = (0.0f32, false);
    let mut to;
    match zero {
        Some(z) => {
            if negative {
                let t = if lo < 0.0 { (n / lo).clamp(0.0, 1.0) as f32 } else { 0.0 };
                (from, to, left) = (z - z * t, z, true);
            } else {
                let t = if hi > 0.0 { (n / hi).clamp(0.0, 1.0) as f32 } else { 0.0 };
                (from, to) = (z, z + (1.0 - z) * t);
            }
        }
        None => to = if hi > lo { ((n - lo) / (hi - lo)).clamp(0.0, 1.0) as f32 } else { 1.0 },
    }
    let mut axis = zero.filter(|_| lo < 0.0 || b.axis == 1).map(|z| (z, b.axis_color));
    if b.direction == 2 {
        (from, to, left) = (1.0 - to, 1.0 - from, !left);
        axis = axis.map(|a| (1.0 - a.0, a.1));
    }
    let (color, border) = if negative { (b.neg_color.unwrap_or(b.color), b.border.and(b.neg_border.or(b.border))) } else { (b.color, b.border) };
    Bar { from, to, color, gradient: b.gradient, border, left, axis }
}

struct Stats {
    sorted: Vec<f64>,
    min: f64,
    max: f64,
    avg: f64,
    std: f64,
    counts: HashMap<String, usize>,
    top_threshold: Option<f64>,
}

fn key(v: &Value) -> String {
    match v {
        Value::Text(t) => format!("t{}", t.to_lowercase()),
        Value::Number(n) => format!("n{}", n),
        v => format!("{:?}", v),
    }
}

fn rule_range(wb: &Workbook, sheet: usize, r: Range) -> Range {
    let (ur, uc) = wb.sheets[sheet].used_extent();
    Range::new(r.r1, r.c1, r.r2.min(ur.max(r.r1 + 1) - 1).max(r.r1), r.c2.min(uc.max(r.c1 + 1) - 1).max(r.c1))
}

fn stats(wb: &Workbook, sheet: usize, ranges: &[Range], rule: &CfRule) -> Stats {
    let sh = &wb.sheets[sheet];
    let mut nums = Vec::new();
    let mut counts = HashMap::new();
    for rg in ranges {
        for r in rg.r1..=rg.r2 {
            for c in rg.c1..=rg.c2 {
                if let Some(v) = sh.value_ref(r, c) {
                    if let Value::Number(n) = v {
                        nums.push(*n);
                    }
                    if !v.is_empty() {
                        *counts.entry(key(v)).or_insert(0) += 1;
                    }
                }
            }
        }
    }
    let min = nums.iter().cloned().fold(f64::INFINITY, f64::min);
    let max = nums.iter().cloned().fold(f64::NEG_INFINITY, f64::max);
    let avg = if nums.is_empty() { 0.0 } else { nums.iter().sum::<f64>() / nums.len() as f64 };
    let std = if nums.is_empty() { 0.0 } else { (nums.iter().map(|n| (n - avg).powi(2)).sum::<f64>() / nums.len() as f64).sqrt() };
    let mut sorted = nums.clone();
    sorted.sort_by(|a, b| a.total_cmp(b));
    let top_threshold = if let CfRule::Top { n, percent, bottom } = rule {
        let mut s = nums.clone();
        s.sort_by(|a, b| if *bottom { a.partial_cmp(b).unwrap() } else { b.partial_cmp(a).unwrap() });
        let k = if *percent { ((s.len() as f64) * (*n as f64) / 100.0).floor().max(1.0) as usize } else { *n as usize };
        if s.is_empty() || k == 0 { None } else { Some(s[(k - 1).min(s.len() - 1)]) }
    } else {
        None
    };
    Stats { sorted, min, max, avg, std, counts, top_threshold }
}

impl Stats {
    /// PERCENTILE.INC
    fn percentile(&self, p: f64) -> f64 {
        if self.sorted.is_empty() {
            return 0.0;
        }
        let x = (p / 100.0).clamp(0.0, 1.0) * (self.sorted.len() - 1) as f64;
        let i = x.floor() as usize;
        let j = (i + 1).min(self.sorted.len() - 1);
        self.sorted[i] + (self.sorted[j] - self.sorted[i]) * (x - i as f64)
    }

    /// The value a point of a colour scale or icon set stands for.
    fn stop(&self, s: &CfStop, ev: &Evaluator, sheet: usize, base: (u32, u32)) -> f64 {
        let n = || match s.value.trim().parse::<f64>() {
            Ok(n) => n,
            Err(_) => eval_with(ev, sheet, base.0, base.1, s.value.trim_start_matches('=')).to_number().unwrap_or(0.0),
        };
        match s.kind {
            CfKind::Min | CfKind::Auto => self.min,
            CfKind::Max => self.max,
            CfKind::Percent => self.min + (self.max - self.min) * n() / 100.0,
            CfKind::Percentile => self.percentile(n()),
            CfKind::Number | CfKind::Formula => n(),
        }
    }
}

fn operand(ev: &Evaluator, sheet: usize, r: u32, c: u32, base: (u32, u32), s: &str) -> Value {
    if let Some(f) = s.strip_prefix('=') {
        let shifted = crate::formula::refs::shift_formula(f, r as i64 - base.0 as i64, c as i64 - base.1 as i64);
        return eval_with(ev, sheet, r, c, &shifted);
    }
    match parse_number_text(s) {
        Some((n, _)) => Value::Number(n),
        None => Value::Text(s.to_string()),
    }
}

fn eval_with(ev: &Evaluator, sheet: usize, r: u32, c: u32, f: &str) -> Value {
    let Ok(ast) = crate::formula::parse(f) else { return Value::Error(crate::value::XlError::Name) };
    let ctx = Ctx { ev, sheet, row: r, col: c, vars: None };
    let v = ctx.eval(&ast);
    ctx.scalar(&v)
}

/// Rows and columns are worked out in tiles of this size, each kept until something changes.
const TILE: (u32, u32) = (64, 32);

/// What the kept results depend on.
#[derive(PartialEq)]
struct Stamp {
    cells: Vec<u64>,
    sheet: usize,
    rules: Vec<CondFormat>,
    hidden: usize,
    day: i64,
}

struct Kept {
    stamp: Stamp,
    shared: Arc<Shared>,
    stats: HashMap<usize, Rc<(Stats, Vec<f64>)>>,
    tiles: HashMap<(u32, u32), Rc<HashMap<(u32, u32), CfResult>>>,
}

/// Evaluate all rules touching `visible` and return per-cell overrides. Results are kept, so
/// scrolling and moving about cost next to nothing until a cell or a rule changes.
pub fn evaluate(wb: &Workbook, sheet: usize, visible: Range) -> HashMap<(u32, u32), CfResult> {
    thread_local! {
        static KEPT: RefCell<Option<Kept>> = const { RefCell::new(None) };
    }
    let sh = &wb.sheets[sheet];
    let mut out: HashMap<(u32, u32), CfResult> = HashMap::new();
    if sh.cond_formats.is_empty() {
        return out;
    }
    KEPT.with(|k| {
        let mut k = k.borrow_mut();
        let stamp = Stamp { cells: wb.sheets.iter().map(|s| s.cells.version()).collect(), sheet, rules: sh.cond_formats.clone(), hidden: sh.hidden_rows.len() + sh.filtered_rows.len(), day: today() };
        if k.as_ref().map(|k| k.stamp != stamp).unwrap_or(true) {
            *k = Some(Kept { stamp, shared: Arc::new(Shared::new(wb)), stats: HashMap::new(), tiles: HashMap::new() });
        }
        let Kept { shared, stats, tiles, .. } = k.as_mut().unwrap();
        for tr in visible.r1 / TILE.0..=visible.r2 / TILE.0 {
            for tc in visible.c1 / TILE.1..=visible.c2 / TILE.1 {
                let t = tiles.entry((tr, tc)).or_insert_with(|| {
                    let area = Range::new(tr * TILE.0, tc * TILE.1, tr * TILE.0 + TILE.0 - 1, tc * TILE.1 + TILE.1 - 1);
                    if (area.r1..=area.r2).all(|r| sh.row_hidden(r)) { Rc::default() } else { Rc::new(evaluate_area(wb, sheet, area, shared, stats)) }
                });
                out.extend(t.iter().filter(|(p, _)| visible.contains(p.0, p.1)).map(|(p, r)| (*p, r.clone())));
            }
        }
    });
    out
}

fn evaluate_area(wb: &Workbook, sheet: usize, visible: Range, shared: &Arc<Shared>, kept: &mut HashMap<usize, Rc<(Stats, Vec<f64>)>>) -> HashMap<(u32, u32), CfResult> {
    let sh = &wb.sheets[sheet];
    let mut out: HashMap<(u32, u32), CfResult> = HashMap::new();
    let mut ev = Evaluator::with_shared(wb, shared.clone());
    ev.use_stored = true;
    let day = today();
    let mut stopped: std::collections::HashSet<(u32, u32)> = Default::default();
    for (ci, cf) in sh.cond_formats.iter().enumerate() {
        let Some(vis) = cf.range.intersect(&visible) else { continue };
        let needs_stats = matches!(cf.rule, CfRule::Duplicate | CfRule::Unique | CfRule::Top { .. } | CfRule::Average { .. } | CfRule::ColorScale2 { .. } | CfRule::ColorScale3 { .. } | CfRule::DataBar(_) | CfRule::ColorScale { .. } | CfRule::IconSet { .. });
        let base = (cf.range.r1, cf.range.c1);
        // a rule's areas are looked at together
        let first = if cf.group == 0 { ci } else { sh.cond_formats.iter().position(|x| x.group == cf.group).unwrap_or(ci) };
        let both = needs_stats.then(|| {
            kept.entry(first)
                .or_insert_with(|| {
                    let ranges: Vec<Range> = sh.cond_formats.iter().enumerate().filter(|(i, x)| *i == ci || (cf.group != 0 && x.group == cf.group)).map(|(_, x)| rule_range(wb, sheet, x.range)).collect();
                    let s = stats(wb, sheet, &ranges, &cf.rule);
                    let points = match &cf.rule {
                        CfRule::ColorScale { stops } | CfRule::IconSet { stops, .. } => stops.iter().map(|x| s.stop(x, &ev, sheet, base)).collect(),
                        CfRule::DataBar(b) => {
                            let lo = if b.min.kind == CfKind::Auto { s.min.min(0.0) } else { s.stop(&b.min, &ev, sheet, base) };
                            let hi = if b.max.kind == CfKind::Auto { s.max.max(0.0) } else { s.stop(&b.max, &ev, sheet, base) };
                            vec![lo, hi]
                        }
                        _ => vec![],
                    };
                    Rc::new((s, points))
                })
                .clone()
        });
        let st = both.as_ref().map(|b| &b.0);
        let points: &[f64] = both.as_ref().map(|b| b.1.as_slice()).unwrap_or(&[]);
        for r in vis.r1..=vis.r2 {
            if sh.row_hidden(r) {
                continue;
            }
            for c in vis.c1..=vis.c2 {
                if stopped.contains(&(r, c)) {
                    continue;
                }
                let v = sh.value(r, c);
                let mut res = CfResult::default();
                let matched = match &cf.rule {
                    CfRule::CellIs { op, v1, v2 } => {
                        if v.is_empty() {
                            false
                        } else {
                            let a = operand(&ev, sheet, r, c, base, v1);
                            use std::cmp::Ordering::*;
                            let o = compare_values(&v, &a);
                            match op.as_str() {
                                ">" => o == Greater,
                                "<" => o == Less,
                                ">=" => o != Less,
                                "<=" => o != Greater,
                                "=" => o == Equal,
                                "<>" => o != Equal,
                                "between" | "not between" => {
                                    let b = operand(&ev, sheet, r, c, base, v2);
                                    let (lo, hi) = if compare_values(&a, &b) == Greater { (b, a) } else { (a, b) };
                                    let inside = compare_values(&v, &lo) != Less && compare_values(&v, &hi) != Greater;
                                    if op == "between" { inside } else { !inside }
                                }
                                _ => false,
                            }
                        }
                    }
                    CfRule::TextContains(t) | CfRule::TextNotContains(t) | CfRule::BeginsWith(t) | CfRule::EndsWith(t) => {
                        let t = if t.starts_with('=') { operand(&ev, sheet, r, c, base, t).to_text().unwrap_or_default() } else { t.clone() }.to_lowercase();
                        let x = wb.display(sheet, r, c).text.to_lowercase();
                        match &cf.rule {
                            CfRule::TextContains(_) => !t.is_empty() && x.contains(&t),
                            CfRule::TextNotContains(_) => !x.contains(&t),
                            CfRule::BeginsWith(_) => !t.is_empty() && x.starts_with(&t),
                            _ => !t.is_empty() && x.ends_with(&t),
                        }
                    }
                    CfRule::Date(p) => matches!(&v, Value::Number(n) if in_period(p, n.floor() as i64, day)),
                    CfRule::Duplicate => !v.is_empty() && st.as_ref().unwrap().counts.get(&key(&v)).copied().unwrap_or(0) > 1,
                    CfRule::Unique => !v.is_empty() && st.as_ref().unwrap().counts.get(&key(&v)).copied().unwrap_or(0) == 1,
                    CfRule::Top { bottom, .. } => match (&v, st.as_ref().unwrap().top_threshold) {
                        (Value::Number(n), Some(t)) => if *bottom { *n <= t } else { *n >= t },
                        _ => false,
                    },
                    CfRule::Average { above, equal, std } => match &v {
                        Value::Number(n) => {
                            let s = st.as_ref().unwrap();
                            let a = s.avg + s.std * *std as f64 * if *above { 1.0 } else { -1.0 };
                            (*equal && *n == a) || if *above { *n > a } else { *n < a }
                        }
                        _ => false,
                    },
                    CfRule::Blanks => v.is_empty() || matches!(&v, Value::Text(t) if t.trim().is_empty()),
                    CfRule::NoBlanks => !(v.is_empty() || matches!(&v, Value::Text(t) if t.trim().is_empty())),
                    CfRule::Errors => v.is_error(),
                    CfRule::NoErrors => !v.is_error(),
                    CfRule::Formula(f) => {
                        let f = f.strip_prefix('=').unwrap_or(f);
                        let shifted = crate::formula::refs::shift_formula(f, r as i64 - base.0 as i64, c as i64 - base.1 as i64);
                        matches!(eval_with(&ev, sheet, r, c, &shifted).to_bool(), Ok(true))
                    }
                    CfRule::ColorScale2 { min, max } => {
                        if let (Value::Number(n), Some(s)) = (&v, st.as_ref()) {
                            let t = if s.max > s.min { (n - s.min) / (s.max - s.min) } else { 0.5 };
                            res.fill = Some(lerp(*min, *max, t));
                        }
                        false
                    }
                    CfRule::ColorScale3 { min, mid, max } => {
                        if let (Value::Number(n), Some(s)) = (&v, st.as_ref()) {
                            let p50 = s.percentile(50.0);
                            res.fill = Some(if *n <= p50 {
                                lerp(*min, *mid, if p50 > s.min { (n - s.min) / (p50 - s.min) } else { 1.0 })
                            } else {
                                lerp(*mid, *max, if s.max > p50 { (n - p50) / (s.max - p50) } else { 1.0 })
                            });
                        }
                        false
                    }
                    CfRule::ColorScale { stops } => {
                        if let Value::Number(n) = &v {
                            let last = points.len() - 1;
                            let i = (1..last).find(|i| *n <= points[*i]).unwrap_or(last);
                            let (lo, hi) = (points[i - 1], points[i]);
                            let t = if hi > lo { ((n - lo) / (hi - lo)).clamp(0.0, 1.0) } else if *n >= hi { 1.0 } else { 0.0 };
                            res.fill = Some(lerp(stops[i - 1].color, stops[i].color, t));
                        }
                        false
                    }
                    CfRule::IconSet { set, stops, reverse, show_value, icons } => {
                        if let Value::Number(n) = &v {
                            let i = (1..stops.len()).rev().find(|i| if stops[*i].at_least { *n >= points[*i] } else { *n > points[*i] }).unwrap_or(0);
                            let i = if *reverse { stops.len() - 1 - i } else { i };
                            res.icon = match icons {
                                Some(v) => v.get(i).cloned().flatten().map(|(s, k)| crate::cf_icons::get(&s, k as usize)),
                                None => Some(crate::cf_icons::get(set, i)),
                            };
                            res.hide_value = !show_value;
                        }
                        false
                    }
                    CfRule::DataBar(b) => {
                        if let (Value::Number(n), [lo, hi]) = (&v, points) {
                            res.bar = Some(bar(b, *n, *lo, *hi));
                            res.hide_value = !b.show_value;
                        }
                        false
                    }
                };
                if matched {
                    res.fill = cf.format.fill;
                    res.font_color = cf.format.font_color;
                    res.bold = cf.format.bold;
                    res.italic = cf.format.italic;
                    res.strike = cf.format.strike;
                    res.underline = cf.format.underline;
                    res.num_fmt = cf.format.num_fmt.clone();
                    res.borders = cf.format.borders;
                    if cf.stop_if_true {
                        stopped.insert((r, c));
                    }
                }
                if res != CfResult::default() {
                    let e = out.entry((r, c)).or_default();
                    // earlier rules take precedence
                    if e.fill.is_none() {
                        e.fill = res.fill;
                    }
                    if e.font_color.is_none() {
                        e.font_color = res.font_color;
                    }
                    e.bold |= res.bold;
                    e.italic |= res.italic;
                    e.strike |= res.strike;
                    if e.underline == Underline::None {
                        e.underline = res.underline;
                    }
                    if e.num_fmt.is_none() {
                        e.num_fmt = res.num_fmt;
                    }
                    for (a, b) in e.borders.iter_mut().zip(res.borders) {
                        if a.style == BorderStyle::None {
                            *a = b;
                        }
                    }
                    if e.icon.is_none() {
                        e.icon = res.icon;
                    }
                    if e.bar.is_none() {
                        e.bar = res.bar;
                    }
                    e.hide_value |= res.hide_value;
                }
            }
        }
    }
    out
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn periods() {
        // Wednesday 30 December 2026
        let now = chrono::NaiveDate::from_ymd_opt(2026, 12, 30).unwrap();
        let n = |y, m, d| (chrono::NaiveDate::from_ymd_opt(y, m, d).unwrap() - now).num_days() + 46386;
        assert_eq!(n(1970, 1, 1), 25569);
        let is = |p: &str, d: i64| in_period(p, d, 46386);
        assert!(is("today", 46386) && is("yesterday", 46385) && is("tomorrow", 46387));
        assert!(is("last7Days", n(2026, 12, 24)) && !is("last7Days", n(2026, 12, 23)));
        assert!(is("thisWeek", n(2026, 12, 27)) && is("thisWeek", n(2027, 1, 2)) && !is("thisWeek", n(2027, 1, 3)));
        assert!(is("lastWeek", n(2026, 12, 20)) && is("nextWeek", n(2027, 1, 9)));
        assert!(is("nextMonth", n(2027, 1, 31)) && is("lastMonth", n(2026, 11, 1)) && is("thisMonth", n(2026, 12, 1)));
    }

    #[test]
    fn bars_around_nought() {
        let mut b = DataBar::new(0x638EC6);
        let x = bar(&b, 10.0, -10.0, 30.0);
        assert_eq!((x.from, x.left, x.axis), (0.25, false, Some((0.25, 0))));
        assert!((x.to - 0.5).abs() < 1e-6);
        let x = bar(&b, -5.0, -10.0, 30.0);
        assert_eq!((x.from, x.to, x.left, x.color), (0.125, 0.25, true, 0xFF0000));
        b.axis = 1;
        assert_eq!(bar(&b, 30.0, -10.0, 30.0).to, 1.0);
        b.axis = 2;
        assert_eq!((bar(&b, 10.0, -10.0, 30.0).to, bar(&b, 10.0, -10.0, 30.0).axis), (0.5, None));
        b.axis = 0;
        b.direction = 2;
        assert_eq!(bar(&b, 15.0, 0.0, 30.0).from, 0.5);
    }

    #[test]
    fn several_areas_are_one_rule() {
        let mut wb = Workbook::new();
        for (r, c, v) in [(0, 0, 1.0), (1, 0, 9.0), (0, 2, 5.0), (1, 2, 20.0)] {
            wb.sheets[0].cell_mut(r, c).value = Value::Number(v);
        }
        let item = |rule| CfItem { ranges: vec![Range::new(0, 0, 1, 0), Range::new(0, 2, 1, 2)], rule, format: CfFormat { bold: true, ..Default::default() }, stop_if_true: false };
        let top = item(CfRule::Top { n: 1, percent: false, bottom: false });
        wb.sheets[0].cond_formats = from_items(std::slice::from_ref(&top));
        assert_eq!(items(&wb.sheets[0].cond_formats), [top]);
        let r = evaluate(&wb, 0, Range::new(0, 0, 9, 9));
        assert_eq!(r.keys().copied().collect::<Vec<_>>(), [(1, 2)]);
        // a formula is for the corner of them all
        let f = item(CfRule::Formula("=A1>4".into()));
        wb.sheets[0].cond_formats = from_items(std::slice::from_ref(&f));
        assert_eq!(wb.sheets[0].cond_formats[1].rule, CfRule::Formula("=C1>4".into()));
        assert_eq!(items(&wb.sheets[0].cond_formats), [f]);
        assert_eq!(evaluate(&wb, 0, Range::new(0, 0, 9, 9)).len(), 3);
    }
}
