//! Excel-style AutoFill (fill handle): number/date trends, month steps, day & month names,
//! quarters, numbered text ("Item 7"), ordinals ("1st"), and pattern copying with relative formulas.

use crate::address::{MAX_COLS, MAX_ROWS, Range};
use crate::formula::refs::shift_formula;
use crate::numfmt::{is_date_format, serial_to_ymd};
use crate::value::{Value, round15};
use crate::workbook::{Cell, Workbook};
use std::sync::Arc;

const LISTS: &[&[&str]] = &[
    &["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"],
    &["Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"],
    &["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
    &["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
];

#[derive(Clone, Copy, PartialEq)]
enum Case {
    Upper,
    Lower,
    Title,
}

enum Series {
    Copy,
    Linear { a: f64, b: f64 },
    Months { base: f64, step: i64 },
    List { list: &'static [&'static str], idx0: i64, step: i64, case: Case },
    Numbered { prefix: String, suffix: String, start: i64, step: i64, width: usize, wrap4: bool },
    Ordinal { start: i64, step: i64 },
}

fn case_of(s: &str) -> Case {
    if s.chars().any(|c| c.is_alphabetic()) && s.chars().filter(|c| c.is_alphabetic()).all(|c| c.is_uppercase()) && s.chars().filter(|c| c.is_alphabetic()).count() > 1 {
        Case::Upper
    } else if s.chars().next().map(|c| c.is_uppercase()).unwrap_or(false) {
        Case::Title
    } else {
        Case::Lower
    }
}

fn apply_case(s: &str, c: Case) -> String {
    match c {
        Case::Upper => s.to_uppercase(),
        Case::Lower => s.to_lowercase(),
        Case::Title => s.to_string(),
    }
}

fn split_number(s: &str) -> Option<(String, i64, usize, String)> {
    // prefix + digits (+ optional non-digit suffix is not supported by Excel; only trailing digits)
    let b = s.as_bytes();
    let mut end = b.len();
    while end > 0 && !b[end - 1].is_ascii_digit() {
        end -= 1;
    }
    if end == 0 {
        return None;
    }
    let mut start = end;
    while start > 0 && b[start - 1].is_ascii_digit() {
        start -= 1;
    }
    let suffix = &s[end..];
    // Excel increments the last number only when it ends the text
    if !suffix.is_empty() {
        return None;
    }
    let digits = &s[start..end];
    if digits.len() > 15 {
        return None;
    }
    let n: i64 = digits.parse().ok()?;
    let width = if digits.starts_with('0') && digits.len() > 1 { digits.len() } else { 0 };
    Some((s[..start].to_string(), n, width, suffix.to_string()))
}

fn ordinal(s: &str) -> Option<i64> {
    let l = s.to_ascii_lowercase();
    for suf in ["st", "nd", "rd", "th"] {
        if let Some(n) = l.strip_suffix(suf) {
            if !n.is_empty() && n.bytes().all(|c| c.is_ascii_digit()) {
                return n.parse().ok();
            }
        }
    }
    None
}

fn ordinal_text(n: i64) -> String {
    let n = n.abs();
    let suf = if (11..=13).contains(&(n % 100)) {
        "th"
    } else {
        match n % 10 {
            1 => "st",
            2 => "nd",
            3 => "rd",
            _ => "th",
        }
    };
    format!("{}{}", n, suf)
}

fn constant_step(v: &[i64]) -> Option<i64> {
    if v.len() < 2 {
        return Some(1);
    }
    let st = v[1] - v[0];
    if v.windows(2).all(|w| w[1] - w[0] == st) { Some(st) } else { None }
}

fn analyse(wb: &Workbook, seq: &[Option<Cell>], ctrl: bool) -> Series {
    if seq.iter().any(|c| c.as_ref().map(|c| c.formula.is_some() || c.value.is_empty()).unwrap_or(true)) {
        return Series::Copy;
    }
    let vals: Vec<&Value> = seq.iter().map(|c| &c.as_ref().unwrap().value).collect();
    let fmt = &wb.style(seq[0].as_ref().unwrap().style).num_fmt;
    if vals.iter().all(|v| matches!(v, Value::Number(_))) {
        let nums: Vec<f64> = vals.iter().map(|v| v.as_number_opt().unwrap()).collect();
        let date = is_date_format(fmt);
        if nums.len() == 1 {
            // Excel: a single date increments by a day; a single number copies (Ctrl reverses)
            return if date != ctrl { Series::Linear { a: nums[0], b: 1.0 } } else { Series::Copy };
        }
        if ctrl {
            return Series::Copy;
        }
        if date {
            let ymd: Vec<(i32, u32, u32)> = nums.iter().filter_map(|n| serial_to_ymd(*n)).collect();
            if ymd.len() == nums.len() && ymd.iter().all(|d| d.2 == ymd[0].2) {
                let months: Vec<i64> = ymd.iter().map(|d| d.0 as i64 * 12 + d.1 as i64).collect();
                if let Some(st) = constant_step(&months) {
                    if st != 0 {
                        return Series::Months { base: nums[0], step: st };
                    }
                }
            }
        }
        // least-squares linear trend, as Excel's AutoFill uses
        let n = nums.len() as f64;
        let mx = (n - 1.0) / 2.0;
        let my = nums.iter().sum::<f64>() / n;
        let sxy: f64 = nums.iter().enumerate().map(|(i, y)| (i as f64 - mx) * (y - my)).sum();
        let sxx: f64 = (0..nums.len()).map(|i| (i as f64 - mx).powi(2)).sum();
        let b = if sxx == 0.0 { 0.0 } else { sxy / sxx };
        return Series::Linear { a: my - b * mx, b };
    }
    if !vals.iter().all(|v| matches!(v, Value::Text(_))) || ctrl {
        return Series::Copy;
    }
    let texts: Vec<&str> = vals.iter().map(|v| if let Value::Text(t) = v { t.as_str() } else { "" }).collect();
    // day / month names
    for list in LISTS {
        let idx: Option<Vec<i64>> = texts.iter().map(|t| list.iter().position(|x| x.eq_ignore_ascii_case(t.trim())).map(|i| i as i64)).collect();
        if let Some(idx) = idx {
            let step = if idx.len() == 1 { Some(1) } else { constant_step(&idx) };
            if let Some(step) = step {
                return Series::List { list, idx0: idx[0], step, case: case_of(texts[0]) };
            }
        }
    }
    // ordinals 1st, 2nd ...
    let ords: Option<Vec<i64>> = texts.iter().map(|t| ordinal(t)).collect();
    if let Some(o) = ords {
        if let Some(st) = constant_step(&o) {
            return Series::Ordinal { start: o[0], step: st };
        }
    }
    // text ending with a number
    let parts: Option<Vec<(String, i64, usize, String)>> = texts.iter().map(|t| split_number(t)).collect();
    if let Some(p) = parts {
        if p.iter().all(|x| x.0 == p[0].0) && !p[0].0.is_empty() {
            let nums: Vec<i64> = p.iter().map(|x| x.1).collect();
            if let Some(st) = constant_step(&nums) {
                let pre = p[0].0.trim_end().to_ascii_lowercase();
                let wrap4 = matches!(pre.as_str(), "q" | "qtr" | "quarter") && nums.iter().all(|n| (1..=4).contains(n));
                return Series::Numbered { prefix: p[0].0.clone(), suffix: p[0].3.clone(), start: nums[0], step: st, width: p[0].2, wrap4 };
            }
        }
    }
    Series::Copy
}

fn add_months(base: f64, months: i64) -> Option<f64> {
    let (y, m, d) = serial_to_ymd(base)?;
    let total = y as i64 * 12 + (m as i64 - 1) + months;
    let ny = total.div_euclid(12) as i32;
    let nm = total.rem_euclid(12) as u32 + 1;
    let mut dd = d;
    while chrono::NaiveDate::from_ymd_opt(ny, nm, dd).is_none() && dd > 28 {
        dd -= 1;
    }
    crate::numfmt::date_to_serial(ny, nm, dd).map(|s| s + base.fract())
}

fn value_at(s: &Series, pos: i64) -> Option<Value> {
    Some(match s {
        Series::Copy => return None,
        Series::Linear { a, b } => Value::Number(round15(a + b * pos as f64)),
        Series::Months { base, step } => Value::Number(add_months(*base, step * pos)?),
        Series::List { list, idx0, step, case } => {
            let i = (idx0 + step * pos).rem_euclid(list.len() as i64) as usize;
            Value::Text(apply_case(list[i], *case))
        }
        Series::Numbered { prefix, suffix, start, step, width, wrap4 } => {
            let mut n = start + step * pos;
            if *wrap4 {
                n = (n - 1).rem_euclid(4) + 1;
            }
            let n = n.abs();
            let num = if *width > 0 { format!("{:0w$}", n, w = *width) } else { n.to_string() };
            Value::Text(format!("{}{}{}", prefix, num, suffix))
        }
        Series::Ordinal { start, step } => Value::Text(ordinal_text(start + step * pos)),
    })
}

#[derive(Clone, Copy, Debug, PartialEq)]
pub enum Dir {
    Down,
    Up,
    Right,
    Left,
}

/// Fill from `src` so that the filled block becomes `dst` (which contains `src`, or is smaller to erase).
/// Returns the final range.
pub fn autofill(wb: &mut Workbook, sheet: usize, src: Range, dst: Range, ctrl: bool) -> Range {
    let (dir, n) = if dst.r2 > src.r2 {
        (Dir::Down, dst.r2 - src.r2)
    } else if dst.r1 < src.r1 {
        (Dir::Up, src.r1 - dst.r1)
    } else if dst.c2 > src.c2 {
        (Dir::Right, dst.c2 - src.c2)
    } else if dst.c1 < src.c1 {
        (Dir::Left, src.c1 - dst.c1)
    } else {
        // shrinking: erase the cells dragged back over
        if dst != src {
            let sh = &mut wb.sheets[sheet];
            for r in src.r1..=src.r2 {
                for c in src.c1..=src.c2 {
                    if !dst.contains(r, c) {
                        if let Some(cell) = sh.cells.get_mut(&(r, c)) {
                            cell.value = Value::Empty;
                            cell.formula = None;
                            cell.ast = None;
                        }
                    }
                }
            }
        }
        return dst;
    };
    crate::carry::spread(wb, sheet, src, dst);
    let vertical = matches!(dir, Dir::Down | Dir::Up);
    let lanes: Vec<u32> = if vertical { (src.c1..=src.c2).collect() } else { (src.r1..=src.r2).collect() };
    let len = if vertical { src.rows() } else { src.cols() } as i64;
    for lane in lanes {
        let seq: Vec<Option<Cell>> = (0..len as u32)
            .map(|i| {
                let (r, c) = if vertical { (src.r1 + i, lane) } else { (lane, src.c1 + i) };
                let sh = &wb.sheets[sheet];
                let mut cell = sh.get(r, c).cloned();
                if cell.is_none() && sh.is_spill_target(r, c) {
                    cell = Some(Cell { value: sh.value(r, c), ..Default::default() });
                }
                if let Some(cl) = cell.as_mut() {
                    if cl.style == 0 {
                        cl.style = sh.style_id(r, c);
                    }
                }
                cell
            })
            .collect();
        let series = analyse(wb, &seq, ctrl);
        for k in 1..=n as i64 {
            let pos = match dir {
                Dir::Down | Dir::Right => len - 1 + k,
                _ => -k,
            };
            let src_i = pos.rem_euclid(len) as u32;
            let (sr, sc) = if vertical { (src.r1 + src_i, lane) } else { (lane, src.c1 + src_i) };
            let (tr, tc) = match dir {
                Dir::Down => (src.r2 + k as u32, lane),
                Dir::Up => (src.r1 - k as u32, lane),
                Dir::Right => (lane, src.c2 + k as u32),
                Dir::Left => (lane, src.c1 - k as u32),
            };
            if tr >= MAX_ROWS || tc >= MAX_COLS {
                continue;
            }
            let template = seq[src_i as usize].clone();
            let sh = &mut wb.sheets[sheet];
            match template {
                None => {
                    sh.cells.remove(&(tr, tc));
                }
                Some(t) => {
                    let mut cell = t.clone();
                    if let Some(v) = value_at(&series, pos) {
                        cell.value = v;
                        cell.formula = None;
                        cell.ast = None;
                    } else if let Some(f) = &t.formula {
                        let nf = shift_formula(f, tr as i64 - sr as i64, tc as i64 - sc as i64);
                        cell.ast = crate::formula::parse(&nf).ok().map(Arc::new);
                        cell.formula = Some(nf);
                        cell.value = Value::Empty;
                    }
                    sh.cells.insert((tr, tc), cell);
                }
            }
        }
    }
    dst
}

/// Double-click on the fill handle: fill down to the last row the sheet has data in. It stops short
/// of anything further down in the same columns (a total, say), but a column already filled in is
/// filled again.
pub fn auto_extent(wb: &Workbook, sheet: usize, src: Range) -> Option<Range> {
    let sh = &wb.sheets[sheet];
    let own = |c: u32| (src.c1..=src.c2).contains(&c);
    let below = |r: u32| (src.c1..=src.c2).any(|c| !sh.is_blank_at(r, c));
    let others = sh.cells.iter().filter(|((r, c), x)| !own(*c) && *r > src.r2 && !(x.value.is_empty() && x.formula.is_none())).map(|(k, _)| k.0);
    let mut end = others.chain(sh.spill.keys().filter(|k| !own(k.1)).map(|k| k.0)).max().unwrap_or(0);
    if src.r2 + 1 < MAX_ROWS && below(src.r2 + 1) {
        // the block under it goes with it, however far the rest goes
        let mut r = src.r2 + 1;
        while r + 1 < MAX_ROWS && below(r + 1) {
            r += 1;
        }
        end = if end > src.r2 { end.min(r) } else { r };
    } else if let Some(r) = (src.r2 + 1..=end).find(|r| below(*r)) {
        end = r - 1;
    }
    (end > src.r2).then(|| Range::new(src.r1, src.c1, end, src.c2))
}

#[cfg(test)]
mod tests {
    use super::*;
    fn run(inputs: &[&str], n: u32, ctrl: bool) -> Vec<String> {
        let mut wb = Workbook::new();
        for (i, t) in inputs.iter().enumerate() {
            wb.set_input(0, i as u32, 0, t);
        }
        let len = inputs.len() as u32;
        autofill(&mut wb, 0, Range::new(0, 0, len - 1, 0), Range::new(0, 0, len - 1 + n, 0), ctrl);
        wb.recalc();
        (len..len + n).map(|r| wb.display(0, r, 0).text).collect()
    }
    #[test]
    fn double_click_goes_to_the_last_row() {
        let mut wb = Workbook::new();
        // data in A1:A3 and A6:A9, a formula in C1
        for r in [0, 1, 2, 5, 6, 7, 8] {
            wb.set_input(0, r, 0, "5");
        }
        wb.set_input(0, 0, 2, "=A1*2");
        let c1 = Range::cell(0, 2);
        assert_eq!(auto_extent(&wb, 0, c1), Some(Range::new(0, 2, 8, 2)));
        // not over a total further down
        wb.set_input(0, 7, 2, "9");
        assert_eq!(auto_extent(&wb, 0, c1), Some(Range::new(0, 2, 6, 2)));
        // but a filled column is filled again
        wb.set_input(0, 7, 2, "");
        for r in 1..9 {
            wb.set_input(0, r, 2, "1");
        }
        assert_eq!(auto_extent(&wb, 0, c1), Some(Range::new(0, 2, 8, 2)));
        assert_eq!(auto_extent(&wb, 0, Range::cell(8, 2)), None);
    }

    #[test]
    fn series() {
        assert_eq!(run(&["1", "2", "3"], 2, false), vec!["4", "5"]);
        assert_eq!(run(&["5"], 2, false), vec!["5", "5"]);
        assert_eq!(run(&["5"], 2, true), vec!["6", "7"]);
        assert_eq!(run(&["2", "4"], 2, false), vec!["6", "8"]);
        assert_eq!(run(&["Jan"], 3, false), vec!["Feb", "Mar", "Apr"]);
        assert_eq!(run(&["November"], 3, false), vec!["December", "January", "February"]);
        assert_eq!(run(&["MON", "WED"], 2, false), vec!["FRI", "SUN"]);
        assert_eq!(run(&["Item 9"], 2, false), vec!["Item 10", "Item 11"]);
        assert_eq!(run(&["Q3"], 3, false), vec!["Q4", "Q1", "Q2"]);
        assert_eq!(run(&["INV-007"], 1, false), vec!["INV-008"]);
        assert_eq!(run(&["1st"], 3, false), vec!["2nd", "3rd", "4th"]);
        assert_eq!(run(&["31/01/2024"], 1, false), vec!["01/02/2024"]);
        assert_eq!(run(&["15/01/2024", "15/02/2024"], 2, false), vec!["15/03/2024", "15/04/2024"]);
        assert_eq!(run(&["a", "b"], 3, false), vec!["a", "b", "a"]);
        assert_eq!(run(&["=ROW()*10"], 2, false), vec!["20", "30"]);
    }
}
