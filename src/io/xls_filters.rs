//! A sheet's filter in .xls files. A column's filter there is one or two conditions, so a longer
//! list of ticked values, or a filter by colour, can't be held: its rows stay hidden, and that's all.

use super::xls::xl_string16;
use super::xlsx_filters::custom;
use super::xlsx_styles::parse_xml;
use crate::address::Range;
use crate::ops::filter_key;
use crate::value::{Value, parse_number_text};
use crate::workbook::*;
use std::collections::HashSet;

enum Test {
    Blank,
    Full,
    Number(f64),
    Text(String),
}

/// Comparisons as numbered in the file, from 1.
const OPS: [&str; 6] = ["lessThan", "equal", "lessThanOrEqual", "greaterThan", "notEqual", "greaterThanOrEqual"];

/// A column's conditions, and whether either will do. None if they can't be held.
fn conditions(wb: &Workbook, si: usize, range: Range, c: u32, f: &ColFilter) -> Option<(Vec<(u8, Test)>, bool)> {
    let one = |op: &str, value: &str| -> Option<(u8, Test)> {
        let n = parse_xml(custom(op, value).as_bytes())?;
        let n = n.kid("customFilter")?;
        let (op, v) = (n.get("operator").unwrap_or("equal"), n.get("val").unwrap_or(""));
        let op = OPS.iter().position(|o| *o == op)? as u8 + 1;
        Some(match v {
            " " if op == 2 => (2, Test::Blank),
            " " => (5, Test::Full),
            v => (op, v.parse::<f64>().map(Test::Number).unwrap_or_else(|_| Test::Text(v.to_string()))),
        })
    };
    match f {
        ColFilter::Custom { op, value } => Some((vec![one(op, value)?], false)),
        ColFilter::Both { and, first, second } => Some((vec![one(&first.0, &first.1)?, one(&second.0, &second.1)?], !and)),
        ColFilter::Values(set) => {
            let mut all: Vec<(String, Test)> = vec![];
            for r in range.r1 + 1..=range.r2 {
                let key = filter_key(wb, si, r, c);
                if all.iter().any(|a| a.0 == key) {
                    continue;
                }
                if all.len() > 2000 {
                    return None;
                }
                let t = match wb.sheets[si].value(r, c) {
                    _ if key.is_empty() => Test::Blank,
                    Value::Number(n) => Test::Number(n),
                    _ => Test::Text(wb.display(si, r, c).text.trim().replace('~', "~~").replace('*', "~*").replace('?', "~?")),
                };
                all.push((key, t));
            }
            for k in set.iter().filter(|k| !all.iter().any(|a| a.0 == **k)).cloned().collect::<Vec<_>>() {
                let t = if k.is_empty() { Test::Blank } else { parse_number_text(&k).map(|n| Test::Number(n.0)).unwrap_or(Test::Text(k.clone())) };
                all.push((k, t));
            }
            let (yes, no): (Vec<_>, Vec<_>) = all.into_iter().partition(|a| set.contains(&a.0));
            if yes.len() <= 2 && !yes.is_empty() {
                Some((yes.into_iter().map(|a| (2, a.1)).collect(), true))
            } else if no.len() <= 2 && !no.is_empty() {
                // everything but one or two
                Some((no.into_iter().map(|a| (5, if matches!(a.1, Test::Blank) { Test::Full } else { a.1 })).collect(), false))
            } else {
                None
            }
        }
        _ => None,
    }
}

pub fn range_fits(r: Range) -> bool {
    r.r2 < 65536 && r.c2 < 256
}

/// Whether a sheet's filter can be held whole.
pub fn fits(wb: &Workbook, si: usize) -> bool {
    wb.sheets[si].autofilter.as_ref().is_none_or(|a| range_fits(a.range) && a.filters.iter().all(|(c, f)| conditions(wb, si, a.range, *c, f).is_some()))
}

/// The columns of a sheet's filter, each of which has a drop-down arrow, and whether it's in use.
pub fn arrows(sh: &Sheet) -> Vec<(u32, u32, bool)> {
    sh.autofilter.as_ref().filter(|a| range_fits(a.range)).map(|a| (a.range.c1..=a.range.c2).map(|c| (a.range.r1, c, a.filters.contains_key(&c))).collect()).unwrap_or_default()
}

/// The records a sheet's filter needs, other than the arrows.
pub fn records(wb: &Workbook, si: usize) -> Vec<(u16, Vec<u8>)> {
    let Some(a) = wb.sheets[si].autofilter.as_ref().filter(|a| range_fits(a.range)) else { return vec![] };
    let mut out = vec![];
    if !a.filters.is_empty() {
        out.push((0x009B, vec![])); // FILTERMODE
    }
    out.push((0x009D, (a.range.cols() as u16).to_le_bytes().to_vec())); // AUTOFILTERINFO
    let mut cols: Vec<_> = a.filters.iter().collect();
    cols.sort_by_key(|x| *x.0);
    for (c, f) in cols {
        let Some((tests, either)) = conditions(wb, si, a.range, *c, f) else { continue };
        let mut grbit = (either && tests.len() > 1) as u16;
        let (mut d, mut texts): (Vec<u8>, Vec<u8>) = (vec![], vec![]);
        for k in 0..2 {
            let mut x = [0u8; 10];
            if let Some((op, t)) = tests.get(k) {
                if *op == 2 {
                    grbit |= 4 << k;
                }
                x[1] = *op;
                match t {
                    Test::Blank => x[0] = 0x0C,
                    Test::Full => x[0] = 0x0E,
                    Test::Number(n) => {
                        x[0] = 4;
                        x[2..].copy_from_slice(&n.to_le_bytes());
                    }
                    Test::Text(s) => {
                        // (its length goes with the comparison, its characters after both)
                        let s = xl_string16(s, 255);
                        x[0] = 6;
                        x[6] = s[0];
                        x[7] = !tests_wild(t) as u8;
                        texts.extend(&s[2..]);
                    }
                }
            }
            d.extend(x);
        }
        let mut r = ((c - a.range.c1) as u16).to_le_bytes().to_vec();
        r.extend(grbit.to_le_bytes());
        r.extend(d);
        r.extend(texts);
        out.push((0x009E, r)); // AUTOFILTER
    }
    out
}

fn tests_wild(t: &Test) -> bool {
    matches!(t, Test::Text(s) if s.contains(['*', '?']))
}

/// An AUTOFILTER record as the filterColumn element an .xlsx file would have.
pub fn to_xml(d: &[u8]) -> Option<String> {
    let u16a = |i: usize| d.get(i..i + 2).map(|b| u16::from_le_bytes([b[0], b[1]]));
    let (col, grbit) = (u16a(0)?, u16a(2)?);
    let esc = |s: &str| s.replace('&', "&amp;").replace('<', "&lt;").replace('>', "&gt;").replace('"', "&quot;");
    if grbit & 0x10 != 0 {
        return Some(format!("<filterColumn colId=\"{}\"><top10 val=\"{}\"{}{}/></filterColumn>", col, grbit >> 7, if grbit & 0x20 == 0 { " top=\"0\"" } else { "" }, if grbit & 0x40 != 0 { " percent=\"1\"" } else { "" }));
    }
    let mut at = 24;
    let mut tests = vec![];
    for k in 0..2 {
        let x = d.get(4 + k * 10..14 + k * 10)?;
        let op = OPS.get((x[1] as usize).wrapping_sub(1)).copied().unwrap_or("equal");
        let v = match x[0] {
            0 => continue,
            2 => {
                // a number squeezed into four bytes
                let n = u32::from_le_bytes([x[2], x[3], x[4], x[5]]);
                let v = if n & 2 != 0 { (n as i32 >> 2) as f64 } else { f64::from_bits(((n & !3) as u64) << 32) };
                (if n & 1 != 0 { v / 100.0 } else { v }).to_string()
            }
            4 => f64::from_le_bytes(x[2..].try_into().ok()?).to_string(),
            6 => {
                let n = x[6] as usize;
                let wide = d.get(at)? & 1 != 0;
                let b = d.get(at + 1..at + 1 + if wide { n * 2 } else { n })?;
                at += 1 + b.len();
                if wide { String::from_utf16_lossy(&b.chunks_exact(2).map(|c| u16::from_le_bytes([c[0], c[1]])).collect::<Vec<_>>()) } else { b.iter().map(|c| *c as char).collect() }
            }
            8 if x[3] == 0 => if x[2] != 0 { "TRUE".into() } else { "FALSE".into() },
            0x0C | 0x0E => " ".into(),
            _ => return None,
        };
        tests.push((if x[0] == 0x0E { "notEqual" } else { op }, v));
    }
    let plain = |v: &str| !v.contains(['*', '?', '~']);
    let either = grbit & 3 != 0 || tests.len() < 2;
    // ticked values
    if !tests.is_empty() && either && tests.iter().all(|t| t.0 == "equal" && plain(&t.1)) {
        let blank = tests.iter().any(|t| t.1 == " ");
        let list: String = tests.iter().filter(|t| t.1 != " ").map(|t| format!("<filter val=\"{}\"/>", esc(&t.1))).collect();
        return Some(format!("<filterColumn colId=\"{}\"><filters{}>{}</filters></filterColumn>", col, if blank { " blank=\"1\"" } else { "" }, list));
    }
    let list: String = tests.iter().map(|t| format!("<customFilter operator=\"{}\" val=\"{}\"/>", t.0, esc(&t.1))).collect();
    Some(format!("<filterColumn colId=\"{}\"><customFilters{}>{}</customFilters></filterColumn>", col, if either { "" } else { " and=\"1\"" }, list))
}

/// Applies the filters read from a sheet to its rows.
pub fn apply(wb: &mut Workbook, si: usize, columns: &[String]) {
    let Some(range) = wb.sheets[si].autofilter.as_ref().map(|a| a.range) else { return };
    // one column may be described twice, by an older and a newer record
    let mut seen = HashSet::new();
    let xml: String = columns.iter().rev().filter(|c| seen.insert(c.split('>').next().unwrap_or("").to_string())).cloned().collect();
    let Some(n) = parse_xml(format!("<autoFilter>{}</autoFilter>", xml).as_bytes()) else { return };
    let Some(n) = n.kid("autoFilter") else { return };
    let f = super::xlsx_filters::apply(wb, si, range, n);
    if let Some(a) = &mut wb.sheets[si].autofilter {
        a.filters = f;
    }
}
