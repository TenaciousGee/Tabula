//! Conditional formatting evaluation for the visible area.

use crate::address::Range;
use crate::formula::eval::{Ctx, Evaluator};
use crate::value::{Value, compare_values, parse_number_text};
use crate::workbook::*;
use std::collections::HashMap;

#[derive(Clone, Debug, Default, PartialEq)]
pub struct CfResult {
    pub fill: Option<u32>,
    pub font_color: Option<u32>,
    pub bold: bool,
    pub italic: bool,
    /// data bar: fraction of width and colour
    pub bar: Option<(f32, u32)>,
}

fn lerp(a: u32, b: u32, t: f64) -> u32 {
    let ch = |s: u32| {
        let x = ((a >> s) & 255) as f64;
        let y = ((b >> s) & 255) as f64;
        ((x + (y - x) * t).round() as u32) & 255
    };
    (ch(16) << 16) | (ch(8) << 8) | ch(0)
}

struct Stats {
    nums: Vec<f64>,
    min: f64,
    max: f64,
    avg: f64,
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

fn stats(wb: &Workbook, sheet: usize, rg: Range, rule: &CfRule) -> Stats {
    let sh = &wb.sheets[sheet];
    let mut nums = Vec::new();
    let mut counts = HashMap::new();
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
    let min = nums.iter().cloned().fold(f64::INFINITY, f64::min);
    let max = nums.iter().cloned().fold(f64::NEG_INFINITY, f64::max);
    let avg = if nums.is_empty() { 0.0 } else { nums.iter().sum::<f64>() / nums.len() as f64 };
    let top_threshold = if let CfRule::Top { n, percent, bottom } = rule {
        let mut s = nums.clone();
        s.sort_by(|a, b| if *bottom { a.partial_cmp(b).unwrap() } else { b.partial_cmp(a).unwrap() });
        let k = if *percent { ((s.len() as f64) * (*n as f64) / 100.0).floor().max(1.0) as usize } else { *n as usize };
        if s.is_empty() || k == 0 { None } else { Some(s[(k - 1).min(s.len() - 1)]) }
    } else {
        None
    };
    Stats { nums, min, max, avg, counts, top_threshold }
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
    let ctx = Ctx { ev, sheet, row: r, col: c };
    let v = ctx.eval(&ast);
    ctx.scalar(&v)
}

/// Evaluate all rules touching `visible` and return per-cell overrides.
pub fn evaluate(wb: &Workbook, sheet: usize, visible: Range) -> HashMap<(u32, u32), CfResult> {
    let sh = &wb.sheets[sheet];
    let mut out: HashMap<(u32, u32), CfResult> = HashMap::new();
    if sh.cond_formats.is_empty() {
        return out;
    }
    let mut ev = Evaluator::new(wb);
    ev.use_stored = true;
    let mut stopped: std::collections::HashSet<(u32, u32)> = Default::default();
    for cf in sh.cond_formats.iter() {
        let Some(vis) = cf.range.intersect(&visible) else { continue };
        let needs_stats = matches!(cf.rule, CfRule::Duplicate | CfRule::Unique | CfRule::Top { .. } | CfRule::Average { .. } | CfRule::ColorScale2 { .. } | CfRule::ColorScale3 { .. } | CfRule::DataBar { .. });
        let st = if needs_stats { Some(stats(wb, sheet, rule_range(wb, sheet, cf.range), &cf.rule)) } else { None };
        let base = (cf.range.r1, cf.range.c1);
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
                    CfRule::TextContains(t) => wb.display(sheet, r, c).text.to_lowercase().contains(&t.to_lowercase()),
                    CfRule::BeginsWith(t) => wb.display(sheet, r, c).text.to_lowercase().starts_with(&t.to_lowercase()),
                    CfRule::EndsWith(t) => wb.display(sheet, r, c).text.to_lowercase().ends_with(&t.to_lowercase()),
                    CfRule::Duplicate => !v.is_empty() && st.as_ref().unwrap().counts.get(&key(&v)).copied().unwrap_or(0) > 1,
                    CfRule::Unique => !v.is_empty() && st.as_ref().unwrap().counts.get(&key(&v)).copied().unwrap_or(0) == 1,
                    CfRule::Top { bottom, .. } => match (&v, st.as_ref().unwrap().top_threshold) {
                        (Value::Number(n), Some(t)) => if *bottom { *n <= t } else { *n >= t },
                        _ => false,
                    },
                    CfRule::Average { above } => match &v {
                        Value::Number(n) => {
                            let a = st.as_ref().unwrap().avg;
                            if *above { *n > a } else { *n < a }
                        }
                        _ => false,
                    },
                    CfRule::Blanks => v.is_empty() || matches!(&v, Value::Text(t) if t.trim().is_empty()),
                    CfRule::NoBlanks => !(v.is_empty() || matches!(&v, Value::Text(t) if t.trim().is_empty())),
                    CfRule::Errors => v.is_error(),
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
                            let mut sorted = s.nums.clone();
                            sorted.sort_by(|a, b| a.partial_cmp(b).unwrap());
                            let p50 = if sorted.is_empty() { 0.0 } else { let l = sorted.len(); if l % 2 == 1 { sorted[l / 2] } else { (sorted[l / 2 - 1] + sorted[l / 2]) / 2.0 } };
                            res.fill = Some(if *n <= p50 {
                                lerp(*min, *mid, if p50 > s.min { (n - s.min) / (p50 - s.min) } else { 1.0 })
                            } else {
                                lerp(*mid, *max, if s.max > p50 { (n - p50) / (s.max - p50) } else { 1.0 })
                            });
                        }
                        false
                    }
                    CfRule::DataBar { color } => {
                        if let (Value::Number(n), Some(s)) = (&v, st.as_ref()) {
                            let lo = s.min.min(0.0);
                            let t = if s.max > lo { (n - lo) / (s.max - lo) } else { 1.0 };
                            res.bar = Some((t.clamp(0.0, 1.0) as f32, *color));
                        }
                        false
                    }
                };
                if matched {
                    res.fill = cf.format.fill;
                    res.font_color = cf.format.font_color;
                    res.bold = cf.format.bold;
                    res.italic = cf.format.italic;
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
                    if e.bar.is_none() {
                        e.bar = res.bar;
                    }
                }
            }
        }
    }
    out
}
